use lopdf::{Document, Object, ObjectId, dictionary};
use std::collections::BTreeMap;
use std::error::Error;
use std::path::Path;

type Res<T> = Result<T, Box<dyn Error>>;

const INHERITED: [&[u8]; 4] = [b"Resources", b"MediaBox", b"CropBox", b"Rotate"];

/// A page range (1-based, inclusive) of one input file.
pub struct Source<'a> {
    pub path: &'a Path,
    pub start: u32,
    pub end: u32,
}

/// One output page: page `page` of source `src`, rotated clockwise by `rotate` degrees.
#[derive(Debug, PartialEq, Clone, Copy)]
pub struct Pick {
    pub src: usize,
    pub page: u32,
    pub rotate: i64,
}

fn pick(src: usize, page: u32) -> Pick {
    Pick { src, page, rotate: 0 }
}

pub fn page_count(path: &Path) -> Res<usize> {
    Ok(Document::load(path)?.get_pages().len())
}

pub fn merge(sources: &[Source], out: &Path) -> Res<()> {
    let picks: Vec<Pick> = sources
        .iter()
        .enumerate()
        .flat_map(|(i, s)| (s.start..=s.end).map(move |n| pick(i, n)))
        .collect();
    combine(&paths(sources), &picks, out)
}

pub fn interleave(sources: &[Source], out: &Path) -> Res<()> {
    combine(&paths(sources), &interleave_picks(sources), out)
}

/// Round-robin over the sources until all their pages are used.
fn interleave_picks(sources: &[Source]) -> Vec<Pick> {
    let mut picks = Vec::new();
    let longest = sources.iter().map(|s| s.end + 1 - s.start).max().unwrap_or(0);
    for offset in 0..longest {
        for (i, s) in sources.iter().enumerate() {
            if s.start + offset <= s.end {
                picks.push(pick(i, s.start + offset));
            }
        }
    }
    picks
}

/// Write one output file per extract.
pub fn split(input: &Path, extracts: &[(&Path, u32, u32)]) -> Res<()> {
    for &(out, start, end) in extracts {
        let picks: Vec<Pick> = (start..=end).map(|n| pick(0, n)).collect();
        combine(&[input], &picks, out)?;
    }
    Ok(())
}

/// `parts` are (start, end, number of 90° clockwise turns); overlapping parts add up.
pub fn rotate(input: &Path, parts: &[(u32, u32, i64)], out: &Path) -> Res<()> {
    let count = page_count(input)? as u32;
    let mut turns = vec![0i64; count as usize];
    for &(start, end, t) in parts {
        for page in start..=end.min(count) {
            turns[page as usize - 1] += t * 90;
        }
    }
    let picks: Vec<Pick> = (1..=count)
        .map(|n| Pick { src: 0, page: n, rotate: turns[n as usize - 1] })
        .collect();
    combine(&[input], &picks, out)
}

/// Recto 1..n interleaved with the verso scan, which comes out in reverse page order.
fn reorder_picks(recto: u32, verso: u32) -> Result<Vec<Pick>, String> {
    if verso != recto && verso + 1 != recto {
        return Err(format!(
            "Recto has {recto} pages, so verso must have {recto} or {} pages (found {verso}).",
            recto.saturating_sub(1)
        ));
    }
    let mut picks = Vec::new();
    for i in 0..recto {
        picks.push(pick(0, i + 1));
        if i < verso {
            picks.push(pick(1, verso - i));
        }
    }
    Ok(picks)
}

pub fn reorder(recto: &Path, verso: &Path, out: &Path) -> Res<()> {
    let picks = reorder_picks(page_count(recto)? as u32, page_count(verso)? as u32)?;
    combine(&[recto, verso], &picks, out)
}

fn paths<'a>(sources: &[Source<'a>]) -> Vec<&'a Path> {
    sources.iter().map(|s| s.path).collect()
}

fn inherited(d: &Document, page: ObjectId) -> Vec<(Vec<u8>, Object)> {
    let mut found: Vec<(Vec<u8>, Object)> = Vec::new();
    let (mut cur, mut hops) = (page, 0);
    // hops bounds the walk so a malformed Parent cycle can't loop forever
    while let (Ok(dict), true) = (d.get_dictionary(cur), hops < 64) {
        for k in INHERITED {
            if !found.iter().any(|(f, _)| f == k) {
                if let Ok(v) = dict.get(k) {
                    found.push((k.to_vec(), v.clone()));
                }
            }
        }
        match dict.get(b"Parent").and_then(Object::as_reference) {
            Ok(p) => cur = p,
            Err(_) => break,
        }
        hops += 1;
    }
    found
}

/// Build `out` from the picked pages of the source files, in the given order.
fn combine(paths: &[&Path], picks: &[Pick], out: &Path) -> Res<()> {
    let mut doc = Document::with_version("1.5");
    let mut next_id = 1;
    let mut sources: Vec<BTreeMap<u32, ObjectId>> = Vec::new();

    for p in paths {
        let mut d = Document::load(p)?;
        d.renumber_objects_with(next_id);
        next_id = d.max_id + 1;
        let pages = d.get_pages();
        // Pages inherit these from their Pages ancestors, which we drop: copy them onto the page.
        for &id in pages.values() {
            let attrs = inherited(&d, id);
            if let Some(Object::Dictionary(page)) = d.objects.get_mut(&id) {
                for (k, v) in attrs {
                    if !page.has(&k) {
                        page.set(k, v);
                    }
                }
            }
        }
        sources.push(pages);
        doc.objects.extend(d.objects);
    }

    let pages_id = (next_id, 0);
    let catalog_id = (next_id + 1, 0);
    doc.max_id = next_id + 1;

    let mut kids = Vec::with_capacity(picks.len());
    for p in picks {
        let id = *sources
            .get(p.src)
            .and_then(|m| m.get(&p.page))
            .ok_or_else(|| format!("page {} does not exist", p.page))?;
        if let Some(Object::Dictionary(page)) = doc.objects.get_mut(&id) {
            page.set("Parent", Object::Reference(pages_id));
            if p.rotate % 360 != 0 {
                let current = page.get(b"Rotate").and_then(Object::as_i64).unwrap_or(0);
                page.set("Rotate", (current + p.rotate).rem_euclid(360));
            }
        }
        kids.push(Object::Reference(id));
    }

    doc.objects.insert(
        pages_id,
        dictionary! { "Type" => "Pages", "Count" => kids.len() as i64, "Kids" => kids }.into(),
    );
    doc.objects.insert(
        catalog_id,
        dictionary! { "Type" => "Catalog", "Pages" => pages_id }.into(),
    );
    doc.trailer.set("Root", catalog_id);
    doc.prune_objects();
    doc.compress();
    doc.save(out)?;
    Ok(())
}

#[cfg(test)]
mod tests {
    use super::*;
    use std::path::PathBuf;

    /// Pages are identified by MediaBox width: page n has width 100 + n.
    fn make_pdf(name: &str, ids: &[i64], mediabox_on_parent: bool) -> PathBuf {
        let path = std::env::temp_dir().join(format!("pdfchopper-{}-{name}.pdf", std::process::id()));
        let mut doc = Document::with_version("1.5");
        let pages_id = doc.new_object_id();
        let mut kids = Vec::new();
        for n in ids {
            let mut page = dictionary! { "Type" => "Page", "Parent" => pages_id };
            if !mediabox_on_parent {
                page.set("MediaBox", vec![0.into(), 0.into(), (100 + n).into(), 100.into()]);
            }
            kids.push(Object::Reference(doc.add_object(page)));
        }
        let mut pages = dictionary! { "Type" => "Pages", "Count" => kids.len() as i64, "Kids" => kids };
        if mediabox_on_parent {
            pages.set("MediaBox", vec![0.into(), 0.into(), (100 + ids[0]).into(), 100.into()]);
        }
        doc.objects.insert(pages_id, pages.into());
        let catalog = doc.add_object(dictionary! { "Type" => "Catalog", "Pages" => pages_id });
        doc.trailer.set("Root", catalog);
        doc.save(&path).unwrap();
        path
    }

    fn ids(path: &Path) -> Vec<i64> {
        let d = Document::load(path).unwrap();
        d.get_pages()
            .values()
            .map(|&id| {
                let mb = d.get_dictionary(id).unwrap().get(b"MediaBox").unwrap().as_array().unwrap();
                mb[2].as_i64().unwrap() - 100
            })
            .collect()
    }

    fn rotations(path: &Path) -> Vec<i64> {
        let d = Document::load(path).unwrap();
        d.get_pages()
            .values()
            .map(|&id| d.get_dictionary(id).unwrap().get(b"Rotate").and_then(Object::as_i64).unwrap_or(0))
            .collect()
    }

    fn out(name: &str) -> PathBuf {
        std::env::temp_dir().join(format!("pdfchopper-{}-{name}.pdf", std::process::id()))
    }

    #[test]
    fn reorder_equal_counts() {
        let a = make_pdf("r1", &[1, 3, 5], false);
        let b = make_pdf("r2", &[6, 4, 2], false);
        let o = out("r-out");
        reorder(&a, &b, &o).unwrap();
        assert_eq!(ids(&o), [1, 2, 3, 4, 5, 6]);
    }

    #[test]
    fn reorder_verso_one_shorter() {
        let a = make_pdf("s1", &[1, 3, 5], false);
        let b = make_pdf("s2", &[4, 2], false);
        let o = out("s-out");
        reorder(&a, &b, &o).unwrap();
        assert_eq!(ids(&o), [1, 2, 3, 4, 5]);
    }

    #[test]
    fn reorder_mismatch_errors() {
        assert!(reorder_picks(3, 1).is_err());
    }

    #[test]
    fn merge_respects_ranges_and_order() {
        let a = make_pdf("m1", &[1, 2, 3], false);
        let b = make_pdf("m2", &[4, 5], false);
        let o = out("m-out");
        merge(
            &[Source { path: &b, start: 2, end: 2 }, Source { path: &a, start: 1, end: 2 }],
            &o,
        )
        .unwrap();
        assert_eq!(ids(&o), [5, 1, 2]);
    }

    #[test]
    fn interleave_uneven_ranges() {
        let a = make_pdf("i1", &[1, 2, 3], false);
        let b = make_pdf("i2", &[4, 5], false);
        let o = out("i-out");
        interleave(
            &[Source { path: &a, start: 1, end: 3 }, Source { path: &b, start: 1, end: 2 }],
            &o,
        )
        .unwrap();
        assert_eq!(ids(&o), [1, 4, 2, 5, 3]);
    }

    #[test]
    fn split_writes_each_extract() {
        let a = make_pdf("p1", &[1, 2, 3, 4], false);
        let (o1, o2) = (out("p-out1"), out("p-out2"));
        split(&a, &[(&o1, 1, 2), (&o2, 3, 4)]).unwrap();
        assert_eq!(ids(&o1), [1, 2]);
        assert_eq!(ids(&o2), [3, 4]);
    }

    #[test]
    fn rotate_adds_overlapping_parts() {
        let a = make_pdf("t1", &[1, 2, 3], false);
        let o = out("t-out");
        rotate(&a, &[(1, 2, 1), (2, 3, 3)], &o).unwrap();
        assert_eq!(ids(&o), [1, 2, 3]);
        assert_eq!(rotations(&o), [90, 0, 270]);
    }

    #[test]
    fn inherited_mediabox_survives() {
        let a = make_pdf("h1", &[7, 7], true);
        let o = out("h-out");
        merge(&[Source { path: &a, start: 1, end: 2 }], &o).unwrap();
        assert_eq!(ids(&o), [7, 7]);
    }
}
