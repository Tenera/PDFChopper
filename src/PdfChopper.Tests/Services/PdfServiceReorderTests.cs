using System;
using System.IO;
using System.Linq;
using FluentAssertions;
using PdfChopper.Services;
using PdfSharp.Drawing;
using PdfSharp.Pdf;
using PdfSharp.Pdf.IO;
using Xunit;

namespace PdfChopper.Tests.Services;

public class PdfServiceReorderTests : IDisposable
{
    private readonly string _tempDir = TestHelper.CreateTempDir();
    private readonly PdfService _sut = new();

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, true);
    }

    private string CreateIdentifiablePdf(int pageCount)
    {
        var path = Path.Combine(_tempDir, $"{Guid.NewGuid()}.pdf");
        using var doc = new PdfDocument();
        for (var i = 1; i <= pageCount; i++)
        {
            var page = new PdfPage { Width = XUnit.FromPoint(100 + i) };
            doc.AddPage(page);
        }
        doc.Save(path);
        return path;
    }

    private static double GetPageWidth(string path, int pageIndex)
    {
        using var doc = PdfReader.Open(path, PdfDocumentOpenMode.Import);
        return doc.Pages[pageIndex].Width.Point;
    }

    private string Out => Path.Combine(_tempDir, "reordered.pdf");

    private double[] Widths(string path)
    {
        using var doc = PdfReader.Open(path, PdfDocumentOpenMode.Import);
        return doc.Pages.Cast<PdfPage>().Select(p => p.Width.Point).ToArray();
    }

    // Recto = pages 1,3,5.. ; verso = even pages in reverse. Page n has width 100+n.
    private string Pdf(params int[] pageNumbers)
    {
        var path = Path.Combine(_tempDir, $"{Guid.NewGuid()}.pdf");
        using var doc = new PdfDocument();
        foreach (var n in pageNumbers)
            doc.AddPage(new PdfPage { Width = XUnit.FromPoint(100 + n) });
        doc.Save(path);
        return path;
    }

    [Fact]
    public void Reorder_EqualCounts_InterleavesCorrectly()
    {
        _sut.Reorder(Pdf(1, 3, 5), Pdf(6, 4, 2), Out);

        Widths(Out).Should().Equal(101, 102, 103, 104, 105, 106);
    }

    [Fact]
    public void Reorder_VersoOneShorter_InterleavesCorrectly()
    {
        _sut.Reorder(Pdf(1, 3, 5), Pdf(4, 2), Out);

        Widths(Out).Should().Equal(101, 102, 103, 104, 105);
    }

    [Fact]
    public void Reorder_MismatchedCounts_Throws()
    {
        var act = () => _sut.Reorder(Pdf(1, 3, 5), Pdf(2), Out);

        act.Should().Throw<InvalidOperationException>();
    }
}
