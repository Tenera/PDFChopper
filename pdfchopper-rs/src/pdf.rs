use lopdf::{Dictionary, Document, Object, ObjectId, dictionary};
use std::collections::{BTreeMap, HashSet};
use std::error::Error;
use std::path::{Path, PathBuf};

type Res<T> = Result<T, Box<dyn Error>>;

/// Things that went through but that the user should know about (e.g. a page may be missing an image).
pub type Warnings = Vec<String>;

const INHERITED: [&[u8]; 4] = [b"Resources", b"MediaBox", b"CropBox", b"Rotate"];

#[cfg(test)]
thread_local! {
    /// How many times `load` parsed a file on this thread (tests assert we don't parse twice).
    static LOADS: std::cell::Cell<usize> = const { std::cell::Cell::new(0) };
}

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

fn name(p: &Path) -> String {
    p.file_name().map_or(String::new(), |n| n.to_string_lossy().into_owned())
}

/// Do these paths name the same file? Case-insensitive on Windows, where `A.pdf` and `a.PDF` are one file.
/// shortcut: ASCII case only and no symlink resolution; use `fs::canonicalize` if that ever misleads.
pub fn same_file(a: &Path, b: &Path) -> bool {
    let key = |p: &Path| {
        p.components()
            .map(|c| if cfg!(windows) { c.as_os_str().to_ascii_lowercase() } else { c.as_os_str().to_owned() })
            .collect::<Vec<_>>()
    };
    key(a) == key(b)
}

pub fn page_count(path: &Path) -> Res<usize> {
    Ok(load(path)?.get_pages().len())
}

pub fn merge(sources: &[Source], out: &Path) -> Res<Warnings> {
    let picks: Vec<Pick> = sources
        .iter()
        .enumerate()
        .flat_map(|(i, s)| (s.start..=s.end).map(move |n| pick(i, n)))
        .collect();
    combine(&paths(sources), &picks, out)
}

pub fn interleave(sources: &[Source], out: &Path) -> Res<Warnings> {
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

/// Write one output file per extract (`path` is the output file). The input is parsed once.
pub fn split(input: &Path, extracts: &[Source]) -> Res<Warnings> {
    // Check everything before writing anything: an extract on top of the input (or of another
    // extract) would destroy data.
    for (i, e) in extracts.iter().enumerate() {
        if same_file(e.path, input) {
            return Err(format!("Extract '{}' would overwrite the file being split.", name(e.path)).into());
        }
        if extracts[..i].iter().any(|p| same_file(p.path, e.path)) {
            return Err(format!("'{}' is listed twice; the second extract would overwrite the first.", name(e.path)).into());
        }
    }
    let loaded = load_all(&[input])?;
    let mut warnings = Warnings::new();
    for e in extracts {
        let picks: Vec<Pick> = (e.start..=e.end).map(|n| pick(0, n)).collect();
        warnings.extend(write(loaded.clone(), &picks, e.path)?);
    }
    Ok(warnings)
}

/// `parts` are (start, end, number of 90° clockwise turns); overlapping parts add up.
pub fn rotate(input: &Path, parts: &[(u32, u32, i64)], out: &Path) -> Res<Warnings> {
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

pub fn reorder(recto: &Path, verso: &Path, out: &Path) -> Res<Warnings> {
    if same_file(recto, verso) {
        return Err("Recto and verso are the same file. Select the two scans.".into());
    }
    let picks = reorder_picks(page_count(recto)? as u32, page_count(verso)? as u32)?;
    combine(&[recto, verso], &picks, out)
}

fn paths<'a>(sources: &[Source<'a>]) -> Vec<&'a Path> {
    sources.iter().map(|s| s.path).collect()
}

/// Number of references that point at objects that were not loaded.
fn dangling_refs(d: &Document) -> usize {
    fn walk(o: &Object, d: &Document, n: &mut usize) {
        match o {
            Object::Reference(id) => *n += usize::from(!d.objects.contains_key(id)),
            Object::Array(a) => a.iter().for_each(|x| walk(x, d, n)),
            Object::Dictionary(m) => m.iter().for_each(|(_, v)| walk(v, d, n)),
            Object::Stream(s) => s.dict.iter().for_each(|(_, v)| walk(v, d, n)),
            _ => {}
        }
    }
    let mut n = 0;
    d.objects.values().for_each(|o| walk(o, d, &mut n));
    n
}

/// Some scanners write a tab (or spaces) before `endstream`. lopdf then silently drops the whole
/// stream object, which leaves the page without content. Returns the bytes with that
/// whitespace removed, or None if there was nothing to remove.
fn strip_blanks_before_endstream(raw: &[u8]) -> Option<Vec<u8>> {
    let mut out = Vec::with_capacity(raw.len());
    let (mut changed, mut i) = (false, 0);
    while i < raw.len() {
        if raw[i] == b'\n' || raw[i] == b'\r' {
            let mut j = i + 1;
            while j < raw.len() && (raw[j] == b' ' || raw[j] == b'\t') {
                j += 1;
            }
            if j > i + 1 && raw[j..].starts_with(b"endstream") {
                out.push(raw[i]);
                i = j;
                changed = true;
                continue;
            }
        }
        out.push(raw[i]);
        i += 1;
    }
    changed.then_some(out)
}

/// Load a PDF; if it has unresolved references, retry with the scanner `endstream` quirk fixed
/// and keep whichever load resolves more.
fn load(path: &Path) -> Res<Document> {
    #[cfg(test)]
    LOADS.with(|c| c.set(c.get() + 1));
    let raw = std::fs::read(path)?;
    let doc = Document::load_mem(&raw)?;
    if dangling_refs(&doc) == 0 {
        return Ok(doc);
    }
    if let Some(fixed) = strip_blanks_before_endstream(&raw) {
        if let Ok(retry) = Document::load_mem(&fixed) {
            if dangling_refs(&retry) < dangling_refs(&doc) {
                return Ok(retry);
            }
        }
    }
    Ok(doc)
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

/// The pages of one or more source files, parsed once and renumbered into one id space.
#[derive(Clone)]
struct Loaded {
    objects: BTreeMap<ObjectId, Object>,
    /// Per source: page number -> page object.
    pages: Vec<BTreeMap<u32, ObjectId>>,
    names: Vec<String>,
    next_id: u32,
}

fn load_all(paths: &[&Path]) -> Res<Loaded> {
    let mut l = Loaded { objects: BTreeMap::new(), pages: Vec::new(), names: Vec::new(), next_id: 1 };
    for p in paths {
        let mut d = load(p)?;
        // A reference to an object that was not loaded must not survive renumbering: it could end
        // up pointing at a different object. Turn it into null instead.
        let known: HashSet<ObjectId> = d.objects.keys().copied().collect();
        d.traverse_objects(|o| {
            if matches!(o, Object::Reference(id) if !known.contains(id)) {
                *o = Object::Null;
            }
        });
        d.renumber_objects_with(l.next_id);
        l.next_id = d.max_id + 1;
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
        l.pages.push(pages);
        l.names.push(name(p));
        l.objects.extend(d.objects);
    }
    Ok(l)
}

/// Resolve a direct or indirect dictionary.
fn dict_of<'a>(doc: &'a Document, o: &'a Object) -> Option<&'a Dictionary> {
    match o {
        Object::Dictionary(d) => Some(d),
        Object::Reference(r) => match doc.objects.get(r) {
            Some(Object::Dictionary(d)) => Some(d),
            _ => None,
        },
        _ => None,
    }
}

/// Did the page lose (some of) its content streams? /Contents can be a stream, an array, or a
/// reference to an array (scanners use that); lost references were turned into null.
fn content_lost(doc: &Document, page: &Dictionary) -> bool {
    let null_in = |a: &[Object]| a.iter().any(|x| matches!(x, Object::Null));
    match page.get(b"Contents") {
        Ok(Object::Null) => true,
        Ok(Object::Array(a)) => null_in(a),
        Ok(Object::Reference(r)) => matches!(doc.objects.get(r), Some(Object::Array(a)) if null_in(a)),
        _ => false,
    }
}

/// Did the page lose an image/form (XObject) or its whole /Resources?
fn images_lost(doc: &Document, page: &Dictionary) -> bool {
    match page.get(b"Resources") {
        Ok(Object::Null) => true,
        Ok(r) => dict_of(doc, r).is_some_and(|res| match res.get(b"XObject") {
            Ok(Object::Null) => true,
            Ok(x) => dict_of(doc, x).is_some_and(|xo| xo.iter().any(|(_, v)| matches!(v, Object::Null))),
            Err(_) => false,
        }),
        Err(_) => false,
    }
}

/// Write `doc` to a temp file next to `out`, then move it into place, so a failed save never
/// leaves a half-written file (or destroys an existing one).
fn save_atomically(doc: &mut Document, out: &Path) -> Res<()> {
    let mut tmp = out.as_os_str().to_owned();
    tmp.push(".tmp");
    let tmp = PathBuf::from(tmp);
    let saved = doc.save(&tmp).map(drop).map_err(Box::<dyn Error>::from);
    let moved = saved.and_then(|()| std::fs::rename(&tmp, out).map_err(Into::into));
    if moved.is_err() {
        let _ = std::fs::remove_file(&tmp);
    }
    moved
}

/// Build `out` from the picked pages of the loaded sources, in the given order.
fn write(l: Loaded, picks: &[Pick], out: &Path) -> Res<Warnings> {
    let mut doc = Document::with_version("1.5");
    doc.objects = l.objects;
    let pages_id = (l.next_id, 0);
    let catalog_id = (l.next_id + 1, 0);
    doc.max_id = l.next_id + 1;

    let mut warnings = Warnings::new();
    let mut kids = Vec::with_capacity(picks.len());
    for p in picks {
        let id = *l
            .pages
            .get(p.src)
            .and_then(|m| m.get(&p.page))
            .ok_or_else(|| format!("page {} does not exist", p.page))?;
        if let Ok(page) = doc.get_dictionary(id) {
            if content_lost(&doc, page) {
                return Err(format!(
                    "Page {} of '{}' has missing content (the file looks damaged); not writing a blank page.",
                    p.page, l.names[p.src]
                )
                .into());
            }
            if images_lost(&doc, page) {
                warnings.push(format!("Page {} of '{}' may be missing an image.", p.page, l.names[p.src]));
            }
        }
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
    save_atomically(&mut doc, out)?;
    Ok(warnings)
}

fn combine(paths: &[&Path], picks: &[Pick], out: &Path) -> Res<Warnings> {
    write(load_all(paths)?, picks, out)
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
        split(&a, &[Source { path: &o1, start: 1, end: 2 }, Source { path: &o2, start: 3, end: 4 }]).unwrap();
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

    /// Hand-built one-page PDF (offsets are exact). `quirk` puts a tab before `endstream` like some
    /// scanners do; `contents_ref` lets a test point /Contents at a missing object.
    fn raw_pdf(content: &str, quirk: bool, contents_ref: u32) -> Vec<u8> {
        let tab = if quirk { "\t" } else { "" };
        let objs = [
            "<</Type/Catalog/Pages 2 0 R>>".to_string(),
            "<</Type/Pages/Kids[3 0 R]/Count 1>>".to_string(),
            format!("<</Type/Page/Parent 2 0 R/MediaBox[0 0 100 100]/Contents {contents_ref} 0 R>>"),
        ];
        let mut out = b"%PDF-1.4\n".to_vec();
        let mut offsets = Vec::new();
        for (i, o) in objs.iter().enumerate() {
            offsets.push(out.len());
            out.extend(format!("{} 0 obj\n{o}\nendobj\n", i + 1).bytes());
        }
        offsets.push(out.len());
        let len = content.len();
        out.extend(format!("4 0 obj\n<</Length {len}>>\nstream\n{content}\n{tab}endstream\nendobj\n").bytes());
        let xref = out.len();
        out.extend(b"xref\n0 5\n0000000000 65535 f \n");
        for o in offsets {
            out.extend(format!("{o:010} 00000 n \n").bytes());
        }
        out.extend(format!("trailer\n<</Size 5/Root 1 0 R>>\nstartxref\n{xref}\n%%EOF\n").bytes());
        out
    }

    fn write_raw(name: &str, bytes: &[u8]) -> PathBuf {
        let path = out(name);
        std::fs::write(&path, bytes).unwrap();
        path
    }

    fn page_contents(path: &Path) -> Vec<Vec<u8>> {
        let d = Document::load(path).unwrap();
        d.get_pages().values().map(|&id| d.get_page_content(id).trim_ascii_end().to_vec()).collect()
    }

    #[test]
    fn scanner_tab_before_endstream_keeps_page_content() {
        let bytes = raw_pdf("q /ImA Do Q", true, 4);
        // documents the lopdf problem: loaded as-is, the content stream is silently lost
        assert!(dangling_refs(&Document::load_mem(&bytes).unwrap()) > 0);

        let a = write_raw("q1", &bytes);
        let b = write_raw("q2", &raw_pdf("q /ImB Do Q", false, 4));
        let o = out("q-out");
        merge(
            &[Source { path: &a, start: 1, end: 1 }, Source { path: &b, start: 1, end: 1 }],
            &o,
        )
        .unwrap();
        assert_eq!(page_contents(&o), [b"q /ImA Do Q".to_vec(), b"q /ImB Do Q".to_vec()]);
    }

    #[test]
    fn missing_page_content_is_an_error_not_a_blank_page() {
        let a = write_raw("d1", &raw_pdf("q /ImA Do Q", false, 9));
        let o = out("d-out");
        let err = merge(&[Source { path: &a, start: 1, end: 1 }], &o).unwrap_err();
        assert!(err.to_string().contains("missing content"), "{err}");
    }
}

/// Regression tests found by the code audit (each failed before its fix).
#[cfg(test)]
mod regressions {
    use super::*;

    /// objects[i] is the body of object i+1 (object 1 must be the catalog). Offsets are exact.
    fn build_pdf(objects: &[String]) -> Vec<u8> {
        let mut out = b"%PDF-1.4\n".to_vec();
        let mut offs = Vec::new();
        for (i, o) in objects.iter().enumerate() {
            offs.push(out.len());
            out.extend(format!("{} 0 obj\n{o}\nendobj\n", i + 1).bytes());
        }
        let xref = out.len();
        out.extend(format!("xref\n0 {}\n0000000000 65535 f \n", objects.len() + 1).bytes());
        for o in offs {
            out.extend(format!("{o:010} 00000 n \n").bytes());
        }
        out.extend(
            format!("trailer\n<</Size {}/Root 1 0 R>>\nstartxref\n{xref}\n%%EOF\n", objects.len() + 1).bytes(),
        );
        out
    }

    fn stream(body: &str) -> String {
        format!("<</Length {}>>\nstream\n{body}\nendstream", body.len())
    }

    fn tmp(name: &str) -> PathBuf {
        std::env::temp_dir().join(format!("pdfchopper-r-{}-{name}.pdf", std::process::id()))
    }

    fn write_file(name: &str, bytes: &[u8]) -> PathBuf {
        let p = tmp(name);
        std::fs::write(&p, bytes).unwrap();
        p
    }

    /// n pages; page k (1-based) has MediaBox width 100+k and a small content stream.
    fn pages_pdf(n: usize, rotate_on_parent: Option<i64>) -> Vec<u8> {
        let mut objs: Vec<String> = vec!["<</Type/Catalog/Pages 2 0 R>>".into()];
        let kids: String = (0..n).map(|k| format!("{} 0 R ", 3 + 2 * k)).collect();
        let rot = rotate_on_parent.map_or(String::new(), |r| format!("/Rotate {r}"));
        objs.push(format!("<</Type/Pages/Kids[{kids}]/Count {n}{rot}>>"));
        for k in 0..n {
            objs.push(format!(
                "<</Type/Page/Parent 2 0 R/MediaBox[0 0 {} 100]/Contents {} 0 R>>",
                101 + k,
                4 + 2 * k
            ));
            objs.push(stream("q Q"));
        }
        build_pdf(&objs)
    }

    fn widths(path: &Path) -> Vec<i64> {
        let d = Document::load(path).unwrap();
        d.get_pages()
            .values()
            .map(|&id| d.get_dictionary(id).unwrap().get(b"MediaBox").unwrap().as_array().unwrap()[2].as_i64().unwrap() - 100)
            .collect()
    }

    #[test]
    fn lost_content_behind_an_indirect_contents_array_is_an_error() {
        let objs: Vec<String> = vec![
            "<</Type/Catalog/Pages 2 0 R>>".into(),
            "<</Type/Pages/Kids[3 0 R]/Count 1/MediaBox[0 0 100 100]>>".into(),
            "<</Type/Page/Parent 2 0 R/Contents 4 0 R>>".into(),
            "[9 0 R]".into(), // object 9 does not exist: the page lost all its content
        ];
        let a = write_file("lc", &build_pdf(&objs));
        let err = merge(&[Source { path: &a, start: 1, end: 1 }], &tmp("lc-out")).unwrap_err();
        assert!(err.to_string().contains("missing content"), "{err}");
    }

    #[test]
    fn split_parses_the_input_once() {
        let a = write_file("sp", &pages_pdf(6, None));
        let outs: Vec<PathBuf> = (0..6).map(|i| tmp(&format!("sp-out{i}"))).collect();
        let extracts: Vec<Source> = outs
            .iter()
            .enumerate()
            .map(|(i, p)| Source { path: p, start: i as u32 + 1, end: i as u32 + 1 })
            .collect();
        let before = LOADS.with(|c| c.get());
        split(&a, &extracts).unwrap();
        assert_eq!(LOADS.with(|c| c.get()) - before, 1);
        assert_eq!(widths(&outs[4]), [5]);
    }

    #[test]
    fn split_refuses_an_extract_on_top_of_the_input() {
        let a = write_file("so", &pages_pdf(4, None));
        let o2 = tmp("so-out2");
        let err = split(&a, &[Source { path: &a, start: 1, end: 2 }, Source { path: &o2, start: 3, end: 4 }]).unwrap_err();
        assert!(err.to_string().contains("overwrite"), "{err}");
        assert_eq!(widths(&a), [1, 2, 3, 4], "the input must be untouched");
        assert!(!o2.exists(), "nothing may be written when the request is refused");
    }

    #[test]
    fn split_refuses_the_same_extract_twice() {
        let a = write_file("sd", &pages_pdf(4, None));
        let o = tmp("sd-out");
        let err = split(&a, &[Source { path: &o, start: 1, end: 2 }, Source { path: &o, start: 3, end: 4 }]).unwrap_err();
        assert!(err.to_string().contains("twice"), "{err}");
    }

    #[test]
    fn same_file_ignores_case_only_on_windows() {
        let (a, b) = (Path::new("C:/x/Extract.pdf"), Path::new("C:/x/EXTRACT.PDF"));
        assert_eq!(same_file(a, b), cfg!(windows));
        assert!(same_file(a, a));
        assert!(!same_file(a, Path::new("C:/x/Other.pdf")));
    }

    #[test]
    fn a_lost_image_is_reported_as_a_warning() {
        let objs: Vec<String> = vec![
            "<</Type/Catalog/Pages 2 0 R>>".into(),
            "<</Type/Pages/Kids[3 0 R]/Count 1/MediaBox[0 0 100 100]>>".into(),
            "<</Type/Page/Parent 2 0 R/Contents 4 0 R/Resources<</XObject<</Im1 9 0 R>>>>>>".into(),
            stream("q /Im1 Do Q"),
        ];
        let a = write_file("li", &build_pdf(&objs));
        let warnings = merge(&[Source { path: &a, start: 1, end: 1 }], &tmp("li-out")).unwrap();
        assert_eq!(warnings.len(), 1);
        assert!(warnings[0].contains("image"), "{warnings:?}");
    }

    #[test]
    fn a_complete_file_gives_no_warnings() {
        let a = write_file("nw", &pages_pdf(2, None));
        assert!(merge(&[Source { path: &a, start: 1, end: 2 }], &tmp("nw-out")).unwrap().is_empty());
    }

    #[test]
    fn reorder_rejects_the_same_file_twice() {
        let a = write_file("rs", &pages_pdf(3, None));
        let err = reorder(&a, &a, &tmp("rs-out")).unwrap_err();
        assert!(err.to_string().contains("same file"), "{err}");
    }

    #[test]
    fn rotate_adds_to_a_rotate_inherited_from_the_pages_node() {
        let a = write_file("ri", &pages_pdf(2, Some(90)));
        let o = tmp("ri-out");
        rotate(&a, &[(1, 1, 1)], &o).unwrap();
        let d = Document::load(&o).unwrap();
        let r: Vec<i64> = d
            .get_pages()
            .values()
            .map(|&id| d.get_dictionary(id).unwrap().get(b"Rotate").and_then(Object::as_i64).unwrap_or(0))
            .collect();
        assert_eq!(r, [180, 90]);
    }

    #[test]
    fn a_failed_save_leaves_an_existing_output_untouched() {
        let a = write_file("as", &pages_pdf(2, None));
        let out = write_file("as-out", b"previous good content");
        // a directory where the temp file must go makes the save fail
        let mut blocker = out.as_os_str().to_owned();
        blocker.push(".tmp");
        let blocker = PathBuf::from(blocker);
        std::fs::create_dir_all(&blocker).unwrap();

        assert!(merge(&[Source { path: &a, start: 1, end: 2 }], &out).is_err());
        assert_eq!(std::fs::read(&out).unwrap(), b"previous good content");
        std::fs::remove_dir_all(&blocker).unwrap();
    }

    #[test]
    fn a_successful_save_leaves_no_temp_file() {
        let a = write_file("nt", &pages_pdf(2, None));
        let out = tmp("nt-out");
        merge(&[Source { path: &a, start: 1, end: 2 }], &out).unwrap();
        let mut t = out.as_os_str().to_owned();
        t.push(".tmp");
        assert!(out.exists() && !PathBuf::from(t).exists());
    }
}
