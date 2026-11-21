using System.Text;
using ClosedXML.Excel;

namespace MOfis.Sheet;

public enum BorderKind { Bottom, Top, Left, Right, All, Outside, ThickOutside, None }

/// Sayi bicimi menusundeki bir secenek. Code null ise yerlesik bicim kimligi (Id) kullanilir.
public sealed record NumberFormatChoice(string Name, int Id, string? Code);

/// Hucre bicimlendirme yardimcilari (pencereden bagimsiz, test edilebilir).
public static class SheetFormat
{
    /// Bu kadar hucreye kadar geri al hucre hucre saklanir; daha buyuk secimlerde kitabin tamami saklanir.
    public const int CellStepLimit = 20000;

    public const string CurrencyCode = "#,##0.00 \"₺\"";
    public const string ThousandsCode = "#,##0.00";
    public const string PercentCode = "0%";

    public static readonly NumberFormatChoice[] NumberFormats =
    [
        new("Genel", 0, null),
        new("Sayı", 0, "0.00"),
        new("Para birimi", 0, CurrencyCode),
        new("Muhasebe", 0, "_-* #,##0.00 \"₺\"_-;-* #,##0.00 \"₺\"_-;_-* \"-\"?? \"₺\"_-;_-@_-"),
        new("Kısa tarih", 14, null),
        new("Uzun tarih", 0, "d mmmm yyyy dddd"),
        new("Saat", 0, "hh:mm:ss"),
        new("Yüzde", 0, "0.00%"),
        new("Kesir", 0, "# ?/?"),
        new("Bilimsel", 0, "0.00E+00"),
        new("Metin", 0, "@"),
    ];

    // ================================================================ hedef stil

    /// Secimin stili. Tum sutun/satir secimlerinde hucre hucre degil, sutun/satir stiline yazilir.
    public static IXLStyle StyleOf(IXLWorksheet ws, CellRange r)
    {
        if (r.IsWholeColumns && r.IsWholeRows) return ws.Style;
        if (r.IsWholeColumns) return ws.Columns(r.C1, r.C2).Style;
        if (r.IsWholeRows) return ws.Rows(r.R1, r.R2).Style;
        return ws.Range(r.R1, r.C1, r.R2, r.C2).Style;
    }

    /// Secime degen birlesik araliklari da kapsayacak sekilde genisletir (Excel gibi).
    public static CellRange ExpandToMerges(IXLWorksheet ws, CellRange r)
    {
        if (r.IsWholeColumns || r.IsWholeRows) return r;
        bool changed = true;
        while (changed)
        {
            changed = false;
            foreach (var m in ws.MergedRanges)
            {
                var a = m.RangeAddress;
                var mr = new CellRange(a.FirstAddress.RowNumber, a.FirstAddress.ColumnNumber, a.LastAddress.RowNumber, a.LastAddress.ColumnNumber);
                if (!Intersects(r, mr)) continue;
                var u = CellRange.Of(Math.Min(r.R1, mr.R1), Math.Min(r.C1, mr.C1), Math.Max(r.R2, mr.R2), Math.Max(r.C2, mr.C2));
                if (u != r) { r = u; changed = true; }
            }
        }
        return r;
    }

    public static bool Intersects(CellRange a, CellRange b) => a.R1 <= b.R2 && b.R1 <= a.R2 && a.C1 <= b.C2 && b.C1 <= a.C2;

    // ================================================================ sayi bicimi

    public static void SetNumberFormat(IXLStyle st, NumberFormatChoice f)
    {
        if (f.Code != null) st.NumberFormat.Format = f.Code;
        else st.NumberFormat.NumberFormatId = f.Id;
    }

    public static void SetNumberFormat(IXLStyle st, string code)
    {
        if (code.Length == 0 || code.Equals("General", StringComparison.OrdinalIgnoreCase)) st.NumberFormat.NumberFormatId = 0;
        else st.NumberFormat.Format = code;
    }

    /// Bicim kutusunda gosterilecek ad ("Özel" = listede yok).
    public static string FormatName(IXLNumberFormat nf)
    {
        if (SheetDisplay.IsGeneral(nf)) return "Genel";
        foreach (var f in NumberFormats)
        {
            if (f.Code != null ? nf.Format == f.Code : string.IsNullOrEmpty(nf.Format) && nf.NumberFormatId == f.Id) return f.Name;
        }
        if (string.IsNullOrEmpty(nf.Format) && nf.NumberFormatId == 49) return "Metin";
        return "Özel";
    }

    /// Hucrenin gecerli bicim kodu (yerlesik kimlikler de koda cevrilir).
    public static string CodeOf(IXLNumberFormat nf)
    {
        if (!string.IsNullOrEmpty(nf.Format)) return nf.Format;
        return nf.NumberFormatId switch
        {
            0 => "General",
            1 => "0",
            2 => "0.00",
            3 => "#,##0",
            4 => "#,##0.00",
            9 => "0%",
            10 => "0.00%",
            11 => "0.00E+00",
            12 => "# ?/?",
            49 => "@",
            _ => "",
        };
    }

    /// Ondalik artir (+1) / azalt (-1). Genel bicimde gorunen ondalik sayisindan baslar.
    /// Degismeyecekse (tarih, metin, ondaliksiz azaltma) null doner.
    public static string? ChangeDecimals(string code, int delta, double? value = null)
    {
        if (code.Length == 0 || code.Equals("General", StringComparison.OrdinalIgnoreCase))
        {
            int shown = 0;
            if (value is { } v)
            {
                var s = SheetDisplay.FormatGeneral(v);
                int comma = s.IndexOf(',');
                if (comma >= 0 && !s.Contains('E')) shown = s.Length - comma - 1;
            }
            int n = Math.Max(0, shown + delta);
            if (n == shown && delta < 0) return null;
            return n == 0 ? "0" : "0." + new string('0', n);
        }

        var sections = SplitSections(code);
        bool any = false;
        for (int i = 0; i < sections.Count; i++)
        {
            var changed = ChangeSectionDecimals(sections[i], delta);
            if (changed != null) { sections[i] = changed; any = true; }
        }
        return any ? string.Join(";", sections) : null;
    }

    private static List<string> SplitSections(string code)
    {
        var list = new List<string>();
        var sb = new StringBuilder();
        bool quote = false, bracket = false;
        for (int i = 0; i < code.Length; i++)
        {
            char ch = code[i];
            if (ch == '\\' && i + 1 < code.Length && !quote) { sb.Append(ch).Append(code[++i]); continue; }
            if (ch == '"' && !bracket) quote = !quote;
            else if (ch == '[' && !quote) bracket = true;
            else if (ch == ']' && !quote) bracket = false;
            else if (ch == ';' && !quote && !bracket) { list.Add(sb.ToString()); sb.Clear(); continue; }
            sb.Append(ch);
        }
        list.Add(sb.ToString());
        return list;
    }

    private static string? ChangeSectionDecimals(string s, int delta)
    {
        // Tirnak/koseli parantez/kacis disindaki karakterlerin konumlari.
        var plain = new List<int>();
        bool quote = false, bracket = false;
        for (int i = 0; i < s.Length; i++)
        {
            char ch = s[i];
            if (quote) { if (ch == '"') quote = false; continue; }
            if (bracket) { if (ch == ']') bracket = false; continue; }
            if (ch == '"') { quote = true; continue; }
            if (ch == '[') { bracket = true; continue; }
            if (ch == '\\' || ch == '_' || ch == '*') { i++; continue; }
            plain.Add(i);
        }
        // Tarih/saat ya da metin bolumu: dokunma.
        foreach (int i in plain)
            if ("dmyhsDMYHS@".Contains(s[i])) return null;

        // Bilimsel gosterimde yalnizca E oncesi (mantis) degisir.
        int end = s.Length;
        foreach (int i in plain)
            if (s[i] is 'E' or 'e') { end = i; break; }

        int dot = -1, last = -1;
        foreach (int i in plain)
        {
            if (i >= end) break;
            if (s[i] == '.' && dot < 0) dot = i;
            if (s[i] is '0' or '#' or '?') last = i;
        }
        if (last < 0) return null;

        // Yalnizca '?' iceren bolum (muhasebe bicimindeki sifir bolumu "-"??): ondalik sayisi ? adedidir.
        bool onlyQ = true;
        foreach (int i in plain)
            if (i < end && s[i] is '0' or '#') { onlyQ = false; break; }
        if (onlyQ && dot < 0)
        {
            int q = 0;
            foreach (int i in plain) if (i < end && s[i] == '?') q++;
            if (delta > 0) return s.Insert(last + 1, "?");
            return q > 0 ? s.Remove(last, 1) : null;
        }

        if (delta > 0)
        {
            return dot >= 0 && dot < last
                ? s.Insert(last + 1, "0")
                : s.Insert(last + 1, ".0");
        }
        if (dot < 0 || dot > last) return null;
        int decimals = 0;
        foreach (int i in plain)
            if (i > dot && i <= last && s[i] is '0' or '#' or '?') decimals++;
        return decimals > 1 ? s.Remove(last, 1) : s.Remove(last, 1).Remove(dot, 1);
    }

    /// Bicimleri temizle: kitabin varsayilan stiline dondurur (icerik kalir).
    public static void ResetStyle(IXLStyle st, IXLStyle defaults)
    {
        st.Font = defaults.Font;
        st.Fill = defaults.Fill;
        st.Border = defaults.Border;
        st.Alignment = defaults.Alignment;
        st.NumberFormat = defaults.NumberFormat;
    }

    // ================================================================ kenarlik

    public static void ApplyBorder(IXLRange rng, BorderKind kind)
    {
        const XLBorderStyleValues thin = XLBorderStyleValues.Thin;
        switch (kind)
        {
            case BorderKind.Bottom: rng.LastRow().Style.Border.BottomBorder = thin; break;
            case BorderKind.Top: rng.FirstRow().Style.Border.TopBorder = thin; break;
            case BorderKind.Left: rng.FirstColumn().Style.Border.LeftBorder = thin; break;
            case BorderKind.Right: rng.LastColumn().Style.Border.RightBorder = thin; break;
            case BorderKind.All:
                rng.Style.Border.OutsideBorder = thin;
                rng.Style.Border.InsideBorder = thin;
                break;
            case BorderKind.Outside: rng.Style.Border.OutsideBorder = thin; break;
            case BorderKind.ThickOutside: rng.Style.Border.OutsideBorder = XLBorderStyleValues.Medium; break;
            case BorderKind.None:
                rng.Style.Border.OutsideBorder = XLBorderStyleValues.None;
                rng.Style.Border.InsideBorder = XLBorderStyleValues.None;
                break;
        }
    }

    // ================================================================ birlestirme

    /// Birlestirmede silinecek (sol ust disindaki) dolu hucre var mi?
    public static bool MergeLosesData(IXLWorksheet ws, CellRange r) =>
        ws.Range(r.R1, r.C1, r.R2, r.C2).CellsUsed(XLCellsUsedOptions.Contents)
          .Any(c => c.Address.RowNumber != r.R1 || c.Address.ColumnNumber != r.C1);

    /// Excel gibi: yalnizca sol ust hucrenin degeri kalir.
    public static void Merge(IXLWorksheet ws, CellRange r, bool center)
    {
        Unmerge(ws, r);
        var rng = ws.Range(r.R1, r.C1, r.R2, r.C2);
        foreach (var c in rng.CellsUsed(XLCellsUsedOptions.Contents).ToList())
            if (c.Address.RowNumber != r.R1 || c.Address.ColumnNumber != r.C1) c.Clear(XLClearOptions.Contents);
        rng.Merge();
        if (center) rng.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
    }

    public static int Unmerge(IXLWorksheet ws, CellRange r)
    {
        int n = 0;
        foreach (var m in ws.MergedRanges.ToList())
        {
            var a = m.RangeAddress;
            if (!Intersects(r, new CellRange(a.FirstAddress.RowNumber, a.FirstAddress.ColumnNumber, a.LastAddress.RowNumber, a.LastAddress.ColumnNumber))) continue;
            m.Unmerge();
            n++;
        }
        return n;
    }
}
