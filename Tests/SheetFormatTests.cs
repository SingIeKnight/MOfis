using ClosedXML.Excel;
using MOfis.Sheet;

namespace MOfis.Tests;

public class SheetFormatTests(Xunit.Abstractions.ITestOutputHelper output)
{
    [Theory]
    [InlineData("0.00", 1, "0.000")]
    [InlineData("0.00", -1, "0.0")]
    [InlineData("0.0", -1, "0")]
    [InlineData("0", 1, "0.0")]
    [InlineData("#,##0", 1, "#,##0.0")]
    [InlineData("#,##0.00 \"₺\"", 1, "#,##0.000 \"₺\"")]
    [InlineData("#,##0.00 \"₺\"", -1, "#,##0.0 \"₺\"")]
    [InlineData("0%", 1, "0.0%")]
    [InlineData("0.00E+00", -1, "0.0E+00")]
    [InlineData("0.00;[Red]-0.00", 1, "0.000;[Red]-0.000")]
    [InlineData("_-* #,##0.00 \"₺\"_-;-* #,##0.00 \"₺\"_-;_-* \"-\"?? \"₺\"_-;_-@_-", 1, "_-* #,##0.000 \"₺\"_-;-* #,##0.000 \"₺\"_-;_-* \"-\"??? \"₺\"_-;_-@_-")]
    [InlineData("_-* #,##0.00 \"₺\"_-;-* #,##0.00 \"₺\"_-;_-* \"-\"?? \"₺\"_-;_-@_-", -1, "_-* #,##0.0 \"₺\"_-;-* #,##0.0 \"₺\"_-;_-* \"-\"? \"₺\"_-;_-@_-")]
    public void ChangeDecimals(string code, int delta, string expected) => Assert.Equal(expected, SheetFormat.ChangeDecimals(code, delta));

    [Fact]
    public void ChangeDecimals_EdgeCases()
    {
        Assert.Null(SheetFormat.ChangeDecimals("0", -1));
        Assert.Null(SheetFormat.ChangeDecimals("dd.mm.yyyy", 1));
        Assert.Null(SheetFormat.ChangeDecimals("@", 1));
        Assert.Equal("0.000", SheetFormat.ChangeDecimals("General", 1, 1.25));
        Assert.Equal("0.0", SheetFormat.ChangeDecimals("General", -1, 1.25));
        Assert.Equal("0.0", SheetFormat.ChangeDecimals("General", 1, 7));
        Assert.Null(SheetFormat.ChangeDecimals("General", -1, 7));
    }

    /// Her secenegin gorunen metni (Turkce Excel ile ayni olmali) ve adinin geri okunmasi.
    [Fact]
    public void NumberFormats_DisplayAndName()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var got = new Dictionary<string, string>();
        int r = 1;
        foreach (var f in SheetFormat.NumberFormats)
        {
            var c = ws.Cell(r++, 1);
            c.Value = f.Name.Contains("tarih") || f.Name == "Saat" ? new DateTime(2026, 11, 21, 14, 5, 9) : 1234.5;
            SheetFormat.SetNumberFormat(c.Style, f);
            got[f.Name] = SheetDisplay.Text(c);
            output.WriteLine($"{f.Name,-12} {got[f.Name]}");
            Assert.Equal(f.Name, SheetFormat.FormatName(c.Style.NumberFormat));
        }
        Assert.Equal("1234,5", got["Genel"]);
        Assert.Equal("1234,50", got["Sayı"]);
        Assert.Equal("1.234,50 ₺", got["Para birimi"]);
        Assert.Equal("21.11.2026", got["Kısa tarih"]);
        Assert.Equal("21 Kasım 2026 Cumartesi", got["Uzun tarih"]);
        Assert.Equal("14:05:09", got["Saat"]);
        Assert.Equal("123450,00%", got["Yüzde"]);
        Assert.Equal("1234 1/2", got["Kesir"]);
        Assert.Equal("1,23E+03", got["Bilimsel"]);
    }

    [Fact]
    public void CellSnap_RestoresStyle_EvenAcrossWorkbooks()
    {
        var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var c = ws.Cell(2, 2);
        c.Value = 5;
        c.Style.Font.Bold = true;
        c.Style.NumberFormat.Format = "0.00";
        var before = CellSnap.Take(c);
        c.Style.Font.Bold = false;
        c.Style.Fill.BackgroundColor = XLColor.Red;
        c.Style.NumberFormat.Format = "0%";
        var after = CellSnap.Take(c);

        before.Restore(ws);
        Assert.True(c.Style.Font.Bold);
        Assert.Equal(XLFillPatternValues.None, c.Style.Fill.PatternType);
        Assert.Equal("0.00", c.Style.NumberFormat.Format);

        // Kitap geri al adimindan sonra eski kitap kapatilir; anlik goruntu yeni kitapta da calismali.
        var fresh = SheetEngine.Load(SheetEngine.Snapshot(wb));
        wb.Dispose();
        after.Restore(fresh.Worksheet("S"));
        var fc = fresh.Worksheet("S").Cell(2, 2);
        Assert.False(fc.Style.Font.Bold);
        Assert.Equal("0%", fc.Style.NumberFormat.Format);
        Assert.Equal(XLColor.Red, fc.Style.Fill.BackgroundColor);
        fresh.Dispose();
    }

    /// Ayni kitabin art arda anlik goruntusu ve yuklenen kitabin yeniden anlik goruntusu calismali.
    [Fact]
    public void Snapshot_AfterFileSave()
    {
        // Kayittan sonra kitap kopyasi (yazi boyutu, birlestirme geri al adimi) alinabilmeli.
        var path = Path.Combine(Path.GetTempPath(), "mofis-snap-" + Guid.NewGuid().ToString("N") + ".xlsx");
        try
        {
            using var wb = new XLWorkbook();
            wb.AddWorksheet("S").Cell(1, 1).Value = 1;
            SheetIO.Save(wb, path, 0);
            Assert.True(SheetEngine.Snapshot(wb).Length > 0);
            wb.Worksheet("S").Range("A1:B1").Merge();
            SheetIO.Save(wb, path, 0);
            Assert.True(SheetEngine.Snapshot(wb).Length > 0);
            using var opened = SheetIO.Load(path).Workbook;
            Assert.True(SheetEngine.Snapshot(opened).Length > 0);
            Assert.Single(opened.Worksheet("S").MergedRanges);
        }
        finally { File.Delete(path); }
    }

    [Fact]
    public void Snapshot_Repeatable()
    {
        using var wb = new XLWorkbook();
        wb.AddWorksheet("S").Cell(1, 1).Value = 1;
        var a = SheetEngine.Snapshot(wb);
        wb.Worksheet("S").Cell(1, 1).Value = 2;
        var b = SheetEngine.Snapshot(wb);
        using var loaded = SheetEngine.Load(a);
        loaded.Worksheet("S").Cell(2, 1).Value = 3;
        var c = SheetEngine.Snapshot(loaded);
        var d = SheetEngine.Snapshot(loaded);
        using var back = SheetEngine.Load(d);
        Assert.Equal(1.0, back.Worksheet("S").Cell(1, 1).GetDouble());
        Assert.Equal(3.0, back.Worksheet("S").Cell(2, 1).GetDouble());
        Assert.True(b.Length > 0 && c.Length > 0);
    }

    [Fact]
    public void UndoStack_LimitsBookSteps()
    {
        var stack = new UndoStack();
        stack.Push(new UndoStep("S", [], []));
        for (int i = 0; i < UndoStack.MaxBookSteps + 3; i++)
        {
            stack.Push(UndoStep.Workbook("S", [1, 2, 3], null));
            stack.Push(new UndoStep("S", [], []));
        }
        // En eski kitap adimlari (ve onlardan onceki adimlar) atildi; atilan son kitap adimindan sonraki hucre adimi kalir.
        Assert.Equal(UndoStack.MaxBookSteps * 2 + 1, stack.Count);
    }

    /// Tum sutun/satir bicimi: hucre olusturmadan sutun stiline yazilir, yeni hucre bu stili alir,
    /// cizimdeki sorgular bos kayit olusturmaz.
    [Fact]
    public void WholeColumnStyle_InheritedAndNoBloat()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell(1, 1).Value = "x";
        var sel = new CellRange(1, 3, SheetGrid.MaxRow, 3);
        SheetFormat.StyleOf(ws, sel).Fill.BackgroundColor = XLColor.Yellow;
        SheetFormat.StyleOf(ws, sel).Font.Bold = true;
        Assert.Single(ws.CellsUsed(XLCellsUsedOptions.All));

        var typed = ws.Cell(500, 3);
        typed.Value = 1;
        output.WriteLine($"yeni hucre kalin={typed.Style.Font.Bold} dolgu={typed.Style.Fill.BackgroundColor}");
        Assert.True(typed.Style.Font.Bold);

        int colsBefore = ws.Columns().Count();
        _ = ws.Columns().Where(c => c.ColumnNumber() is >= 40 and <= 60).Select(c => c.Style.Fill.PatternType).ToList();
        _ = ws.RowsUsed(XLCellsUsedOptions.All, r => r.RowNumber() > 100).Select(r => r.Style.Fill.PatternType).ToList();
        Assert.Equal(colsBefore, ws.Columns().Count());

        var rowSel = new CellRange(7, 1, 7, SheetGrid.MaxCol);
        SheetFormat.StyleOf(ws, rowSel).Fill.BackgroundColor = XLColor.Green;
        bool rowSeen = ws.RowsUsed(XLCellsUsedOptions.All, r => r.RowNumber() == 7).Any();
        output.WriteLine($"stil-yalniz satir RowsUsed(All) icinde: {rowSeen}");
        Assert.True(rowSeen);
    }

    [Fact]
    public void Merge_KeepsTopLeft_AndSavesValid()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        ws.Cell(1, 1).Value = "Başlık";
        ws.Cell(1, 2).Value = "silinir";
        var r = new CellRange(1, 1, 2, 3);
        Assert.True(SheetFormat.MergeLosesData(ws, r));
        SheetFormat.Merge(ws, r, center: true);
        Assert.Single(ws.MergedRanges);
        Assert.Equal("Başlık", ws.Cell(1, 1).GetString());
        Assert.True(ws.Cell(1, 2).IsEmpty());
        Assert.Equal(XLAlignmentHorizontalValues.Center, ws.Cell(1, 1).Style.Alignment.Horizontal);
        Assert.Equal(new CellRange(1, 1, 2, 3), SheetFormat.ExpandToMerges(ws, new CellRange(2, 2, 2, 2)));

        var book = SheetEngine.Snapshot(wb);
        using var back = SheetEngine.Load(book);
        Assert.Single(back.Worksheet("S").MergedRanges);
        Assert.Equal(1, SheetFormat.Unmerge(back.Worksheet("S"), new CellRange(2, 3, 2, 3)));
        Assert.Empty(back.Worksheet("S").MergedRanges);

        using var ms = new MemoryStream(book);
        using var pkg = DocumentFormat.OpenXml.Packaging.SpreadsheetDocument.Open(ms, false);
        var errors = new DocumentFormat.OpenXml.Validation.OpenXmlValidator(DocumentFormat.OpenXml.FileFormatVersions.Office2019).Validate(pkg).ToList();
        foreach (var e in errors) output.WriteLine(e.Description);
        Assert.Empty(errors);
    }

    /// Excel kenarlik rengini "otomatik" (indeks 64) yazar; beyaz degil varsayilan (siyah) cizilmeli.
    [Fact]
    public void AutomaticColor_IsDefault()
    {
        using var wb = new XLWorkbook();
        Assert.Null(SheetDisplay.ToWpf(XLColor.FromIndex(64), wb));
        Assert.Equal(System.Windows.Media.Color.FromRgb(255, 0, 0), SheetDisplay.ToWpf(XLColor.FromIndex(2), wb));
        Assert.Equal("Calibri", SheetDisplay.FontOrFallback("Böyle Bir Yazı Tipi Yok"));
        Assert.Equal("Calibri", SheetDisplay.FontOrFallback(""));
    }

    [Fact]
    public void Borders_AndClearFormats()
    {
        using var wb = new XLWorkbook();
        var ws = wb.AddWorksheet("S");
        var rng = ws.Range(2, 2, 4, 4);
        SheetFormat.ApplyBorder(rng, BorderKind.All);
        Assert.Equal(XLBorderStyleValues.Thin, ws.Cell(3, 3).Style.Border.LeftBorder);
        SheetFormat.ApplyBorder(rng, BorderKind.ThickOutside);
        Assert.Equal(XLBorderStyleValues.Medium, ws.Cell(2, 2).Style.Border.TopBorder);
        Assert.Equal(XLBorderStyleValues.Thin, ws.Cell(3, 3).Style.Border.TopBorder);
        ws.Cell(3, 3).Value = 2.5;
        ws.Cell(3, 3).Style.Font.Bold = true;
        ws.Cell(3, 3).Style.NumberFormat.Format = "0.00";

        SheetFormat.ResetStyle(SheetFormat.StyleOf(ws, new CellRange(2, 2, 4, 4)), wb.Style);
        var c = ws.Cell(3, 3);
        Assert.Equal(2.5, c.GetDouble());
        Assert.False(c.Style.Font.Bold);
        Assert.Equal(XLBorderStyleValues.None, c.Style.Border.LeftBorder);
        Assert.True(SheetDisplay.IsGeneral(c.Style.NumberFormat));
    }
}
