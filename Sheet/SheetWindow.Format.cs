using System.Globalization;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Input;
using System.Windows.Media;
using ClosedXML.Excel;
using MOfis.Common;
using MOfis.Writer;

namespace MOfis.Sheet;

/// Hesap penceresi: hucre bicimlendirme (Giris sekmesi Yazi Tipi / Hizalama / Sayi gruplari).
public partial class SheetWindow
{
    private static readonly double[] Sizes = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
    private bool _syncFormat;

    private void InitFormatUi()
    {
        BorderBtn.Content = SheetIcons.Borders();
        FillIcon.Content = SheetIcons.Fill();
        VTopBtn.Content = SheetIcons.VAlign(0);
        VMidBtn.Content = SheetIcons.VAlign(1);
        VBottomBtn.Content = SheetIcons.VAlign(2);
        WrapIcon.Content = SheetIcons.Wrap();
        MergeIcon.Content = SheetIcons.Merge();
        AlignLeftBtn.Content = LineIcons.Align(TextAlignment.Left);
        AlignCenterBtn.Content = LineIcons.Align(TextAlignment.Center);
        AlignRightBtn.Content = LineIcons.Align(TextAlignment.Right);

        FontBox.ItemsSource = Fonts.SystemFontFamilies.Select(f => f.Source).Distinct().OrderBy(s => s, StringComparer.CurrentCulture).ToList();
        SizeBox.ItemsSource = Sizes.Select(FormatSize).ToList();
        FontBox.SelectionChanged += (_, _) => { if (!_syncFormat && FontBox.IsDropDownOpen) ApplyFontName(FontBox.SelectedItem as string); };
        FontBox.DropDownClosed += (_, _) => { if (!_syncFormat) ApplyFontName(FontBox.SelectedItem as string ?? FontBox.Text); };
        FontBox.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter) { ApplyFontName(FontBox.Text); View.Focus(); e.Handled = true; }
            else if (e.Key == Key.Escape) { View.Focus(); UpdateFormatUi(); e.Handled = true; }
        };
        SizeBox.DropDownClosed += (_, _) => { if (!_syncFormat && SizeBox.SelectedItem is string s) ApplyFontSize(s); };
        SizeBox.PreviewKeyDown += (_, e) =>
        {
            if (e.Key == Key.Enter) { ApplyFontSize(SizeBox.Text); View.Focus(); e.Handled = true; }
            else if (e.Key == Key.Escape) { View.Focus(); UpdateFormatUi(); e.Handled = true; }
        };

        NumFmtBox.ItemsSource = SheetFormat.NumberFormats.Select(f => f.Name).ToList();
        NumFmtBox.DropDownClosed += (_, _) =>
        {
            if (_syncFormat || NumFmtBox.SelectedIndex < 0) return;
            var f = SheetFormat.NumberFormats[NumFmtBox.SelectedIndex];
            ApplyNumberFormat(st => SheetFormat.SetNumberFormat(st, f));
            View.Focus();
        };
    }

    private static string FormatSize(double pt) => pt.ToString("0.#", CultureInfo.CurrentCulture);

    /// Secim degisince seritteki dugmeler etkin hucrenin bicimini gosterir.
    private void UpdateFormatUi()
    {
        if (View.Sheet == null) return;
        _syncFormat = true;
        try
        {
            var st = Sheet.Cell(View.ActiveRow, View.ActiveCol).Style;
            if (!FontBox.IsKeyboardFocusWithin) FontBox.Text = st.Font.FontName;
            if (!SizeBox.IsKeyboardFocusWithin) SizeBox.Text = FormatSize(st.Font.FontSize);
            BoldBtn.IsChecked = st.Font.Bold;
            ItalicBtn.IsChecked = st.Font.Italic;
            UnderlineBtn.IsChecked = st.Font.Underline != XLFontUnderlineValues.None;
            var h = st.Alignment.Horizontal;
            AlignLeftBtn.IsChecked = h == XLAlignmentHorizontalValues.Left;
            AlignCenterBtn.IsChecked = h is XLAlignmentHorizontalValues.Center or XLAlignmentHorizontalValues.CenterContinuous;
            AlignRightBtn.IsChecked = h == XLAlignmentHorizontalValues.Right;
            var v = st.Alignment.Vertical;
            VTopBtn.IsChecked = v == XLAlignmentVerticalValues.Top;
            VMidBtn.IsChecked = v == XLAlignmentVerticalValues.Center;
            VBottomBtn.IsChecked = v == XLAlignmentVerticalValues.Bottom;
            WrapBtn.IsChecked = st.Alignment.WrapText;
            MergeBtn.IsChecked = View.MergeAt(View.ActiveRow, View.ActiveCol) != null;
            var name = SheetFormat.FormatName(st.NumberFormat);
            NumFmtBox.SelectedIndex = Array.FindIndex(SheetFormat.NumberFormats, f => f.Name == name);
            NumFmtBox.Text = name;
        }
        finally
        {
            _syncFormat = false;
        }
    }

    private IXLStyle ActiveStyle => Sheet.Cell(View.ActiveRow, View.ActiveCol).Style;

    /// Secili hucrelere (birlesik araliklar dahil) bicim uygular. Buyuk secimlerde ya da book=true ise
    /// geri al icin kitabin tamami saklanir.
    private void ApplyFormat(Action<IXLStyle> apply, bool book = false)
    {
        if (View.Sheet == null || !CommitIfEditing()) return;
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        void Change() => apply(SheetFormat.StyleOf(Sheet, sel));
        if (!book && sel.Count <= SheetFormat.CellStepLimit) ApplyChange([sel], Change);
        else ApplyWorkbookChange(Change);
        UpdateFormatUi();
    }

    // ================================================================ yazi tipi

    private void Bold_Click(object sender, RoutedEventArgs e) => ToggleBold();
    private void Italic_Click(object sender, RoutedEventArgs e) => ToggleItalic();
    private void Underline_Click(object sender, RoutedEventArgs e) => ToggleUnderline();

    private void ToggleBold() { bool on = !ActiveStyle.Font.Bold; ApplyFormat(st => st.Font.Bold = on); }
    private void ToggleItalic() { bool on = !ActiveStyle.Font.Italic; ApplyFormat(st => st.Font.Italic = on); }

    private void ToggleUnderline()
    {
        var u = ActiveStyle.Font.Underline == XLFontUnderlineValues.None ? XLFontUnderlineValues.Single : XLFontUnderlineValues.None;
        ApplyFormat(st => st.Font.Underline = u);
    }

    private void ApplyFontName(string? name)
    {
        if (string.IsNullOrWhiteSpace(name) || View.Sheet == null) return;
        name = name.Trim();
        if (name == ActiveStyle.Font.FontName && View.Selection.IsSingle) return;
        ApplyFormat(st => st.Font.FontName = name);
    }

    private void ApplyFontSize(string? text)
    {
        if (View.Sheet == null || string.IsNullOrWhiteSpace(text)) return;
        text = text.Trim();
        if (!double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out var pt) &&
            !double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out pt) || pt < 1 || pt > 409)
        {
            MessageBox.Show("Yazı tipi boyutu 1 ile 409 arasında bir sayı olmalı.", AppInfo.SheetName, MessageBoxButton.OK, MessageBoxImage.Information);
            UpdateFormatUi();
            return;
        }
        pt = Math.Round(pt * 2) / 2;
        SetFontSize(pt);
    }

    /// Boyut degisince satir yuksekligi de buyuyebilir; bu yuzden kitap adimi olarak saklanir.
    private void SetFontSize(double pt)
    {
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        ApplyFormat(st => st.Font.FontSize = pt, book: true);
        GrowRowsForFont(sel);
    }

    private void Grow_Click(object sender, RoutedEventArgs e) => StepFontSize(+1);
    private void Shrink_Click(object sender, RoutedEventArgs e) => StepFontSize(-1);

    private void StepFontSize(int dir)
    {
        if (View.Sheet == null) return;
        double cur = ActiveStyle.Font.FontSize;
        double next = dir > 0
            ? Sizes.FirstOrDefault(s => s > cur, Math.Min(409, cur + 10))
            : Sizes.LastOrDefault(s => s < cur, Math.Max(1, cur - 1));
        SetFontSize(next);
    }

    /// Excel gibi: elle ayarlanmamis satirlar buyuk yaziya gore uzar (yalnizca buyutur).
    private void GrowRowsForFont(CellRange sel)
    {
        if (sel.IsWholeColumns) return;
        int r2 = Math.Min(sel.R2, sel.R1 + 2000);
        bool changed = false;
        for (int r = sel.R1; r <= r2; r++)
        {
            var row = Sheet.Row(r);
            double max = 0;
            foreach (var c in row.CellsUsed(XLCellsUsedOptions.All)) max = Math.Max(max, c.Style.Font.FontSize);
            if (max <= 0) max = row.Style.Font.FontSize;
            double need = Math.Ceiling(max * 1.36 * 4) / 4; // Calibri 11 -> 15 pt
            if (need > row.Height + 0.01)
            {
                row.Height = need;
                changed = true;
            }
        }
        if (changed)
        {
            View.LoadLayout();
            AfterContentChange();
        }
    }

    // ================================================================ renkler, kenarlik

    private static XLColor ToXl(Color c) => XLColor.FromArgb(c.R, c.G, c.B);

    private void Fill_Click(object sender, RoutedEventArgs e) =>
        Pickers.ShowColors(FillBtn, "Dolgu yok", false, c =>
        {
            if (c is { } col)
            {
                FillBar.Background = SheetDisplay.Brush(col);
                ApplyFormat(st =>
                {
                    st.Fill.PatternType = XLFillPatternValues.Solid;
                    st.Fill.BackgroundColor = ToXl(col);
                });
            }
            else
            {
                ApplyFormat(st => st.Fill.PatternType = XLFillPatternValues.None);
            }
        });

    private void FontColor_Click(object sender, RoutedEventArgs e) =>
        Pickers.ShowColors(FontColorBtn, "Otomatik", false, c =>
        {
            if (c is { } col)
            {
                FontColorBar.Background = SheetDisplay.Brush(col);
                ApplyFormat(st => st.Font.FontColor = ToXl(col));
            }
            else
            {
                ApplyFormat(st => st.Font.FontColor = XLColor.FromTheme(XLThemeColor.Text1));
            }
        });

    private void Border_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = BorderBtn, Placement = PlacementMode.Bottom };
        void Item(string header, BorderKind kind)
        {
            var mi = new MenuItem { Header = header };
            mi.Click += (_, _) => ApplyBorder(kind);
            menu.Items.Add(mi);
        }
        Item("Alt kenarlık", BorderKind.Bottom);
        Item("Üst kenarlık", BorderKind.Top);
        Item("Sol kenarlık", BorderKind.Left);
        Item("Sağ kenarlık", BorderKind.Right);
        menu.Items.Add(new Separator());
        Item("Kenarlık yok", BorderKind.None);
        Item("Tüm kenarlıklar", BorderKind.All);
        Item("Dış kenarlıklar", BorderKind.Outside);
        Item("Kalın dış kenarlık", BorderKind.ThickOutside);
        menu.IsOpen = true;
    }

    /// Kenarlik araligin kenarlarina gore cizilir; tum satir/sutun seciminde kullanilan alanla sinirlanir.
    private void ApplyBorder(BorderKind kind)
    {
        if (View.Sheet == null || !CommitIfEditing()) return;
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        if (sel.IsWholeColumns || sel.IsWholeRows)
        {
            if (SheetOps.ClipToUsed(Sheet, sel) is not { } used)
            {
                StatusText.Text = "Kenarlık için önce veri olan hücreleri seçin";
                return;
            }
            sel = used;
        }
        void Change() => SheetFormat.ApplyBorder(Sheet.Range(sel.R1, sel.C1, sel.R2, sel.C2), kind);
        // Kenar hucrelerin komsulari da etkilenmez; anlik goruntu secimin bir hucre disini da kapsar.
        var snap = CellRange.Of(Math.Max(1, sel.R1 - 1), Math.Max(1, sel.C1 - 1), Math.Min(SheetGrid.MaxRow, sel.R2 + 1), Math.Min(SheetGrid.MaxCol, sel.C2 + 1));
        if (snap.Count <= SheetFormat.CellStepLimit) ApplyChange([snap], Change);
        else ApplyWorkbookChange(Change);
        UpdateFormatUi();
    }

    // ================================================================ hizalama

    private void HAlign_Click(object sender, RoutedEventArgs e)
    {
        var want = sender == AlignLeftBtn ? XLAlignmentHorizontalValues.Left
                 : sender == AlignCenterBtn ? XLAlignmentHorizontalValues.Center
                 : XLAlignmentHorizontalValues.Right;
        // Ayni dugmeye ikinci kez basmak "Genel" hizaya dondurur (Excel gibi).
        var cur = ActiveStyle.Alignment.Horizontal;
        if (cur == want || (want == XLAlignmentHorizontalValues.Center && cur == XLAlignmentHorizontalValues.CenterContinuous))
            want = XLAlignmentHorizontalValues.General;
        ApplyFormat(st => st.Alignment.Horizontal = want);
    }

    private void VAlign_Click(object sender, RoutedEventArgs e)
    {
        var want = sender == VTopBtn ? XLAlignmentVerticalValues.Top
                 : sender == VMidBtn ? XLAlignmentVerticalValues.Center
                 : XLAlignmentVerticalValues.Bottom;
        ApplyFormat(st => st.Alignment.Vertical = want);
    }

    private void Wrap_Click(object sender, RoutedEventArgs e)
    {
        bool on = !ActiveStyle.Alignment.WrapText;
        ApplyFormat(st => st.Alignment.WrapText = on);
    }

    private void Merge_Click(object sender, RoutedEventArgs e)
    {
        if (View.Sheet == null) return;
        if (View.MergeAt(View.ActiveRow, View.ActiveCol) != null && View.Selection == SheetFormat.ExpandToMerges(Sheet, new CellRange(View.ActiveRow, View.ActiveCol, View.ActiveRow, View.ActiveCol)))
            Unmerge();
        else
            DoMerge(center: true);
    }

    private void MergeMenu_Click(object sender, RoutedEventArgs e)
    {
        var menu = new ContextMenu { PlacementTarget = MergeMenuBtn, Placement = PlacementMode.Bottom };
        void Item(string header, Action action)
        {
            var mi = new MenuItem { Header = header };
            mi.Click += (_, _) => action();
            menu.Items.Add(mi);
        }
        Item("Birleştir ve ortala", () => DoMerge(center: true));
        Item("Hücreleri birleştir", () => DoMerge(center: false));
        Item("Birleştirmeyi kaldır", Unmerge);
        menu.IsOpen = true;
    }

    private void DoMerge(bool center)
    {
        if (View.Sheet == null || !CommitIfEditing()) return;
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        if (sel.IsWholeColumns || sel.IsWholeRows)
        {
            MessageBox.Show("Tüm satırlar ya da sütunlar birleştirilemez. Birleştirmek istediğiniz hücreleri seçin.", AppInfo.SheetName, MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }
        if (sel.IsSingle) return;
        if (SheetFormat.MergeLosesData(Sheet, sel) &&
            MessageBox.Show("Hücreleri birleştirmek yalnızca sol üstteki değeri tutar, diğer değerler silinir.\n\nDevam edilsin mi?",
                AppInfo.SheetName, MessageBoxButton.OKCancel, MessageBoxImage.Warning) != MessageBoxResult.OK)
            return;
        if (ApplyWorkbookChange(() => SheetFormat.Merge(Sheet, sel, center)))
            View.SelectRange(sel);
        UpdateFormatUi();
    }

    private void Unmerge()
    {
        if (View.Sheet == null || !CommitIfEditing()) return;
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        if (!Sheet.MergedRanges.Any(m => SheetFormat.Intersects(sel, new CellRange(
                m.RangeAddress.FirstAddress.RowNumber, m.RangeAddress.FirstAddress.ColumnNumber,
                m.RangeAddress.LastAddress.RowNumber, m.RangeAddress.LastAddress.ColumnNumber))))
            return;
        ApplyWorkbookChange(() => SheetFormat.Unmerge(Sheet, sel));
        UpdateFormatUi();
    }

    // ================================================================ sayi bicimi

    private void Currency_Click(object sender, RoutedEventArgs e) => ApplyNumberFormat(SheetFormat.CurrencyCode);
    private void Percent_Click(object sender, RoutedEventArgs e) => ApplyNumberFormat(SheetFormat.PercentCode);
    private void Thousands_Click(object sender, RoutedEventArgs e) => ApplyNumberFormat(SheetFormat.ThousandsCode);

    private void ApplyNumberFormat(string code) => ApplyNumberFormat(st => SheetFormat.SetNumberFormat(st, code));

    /// Sayi bicimi + Excel gibi: varsayilan genislikteki sutunlar sigmayan sayilara gore genisler.
    private void ApplyNumberFormat(Action<IXLStyle> apply)
    {
        if (View.Sheet == null) return;
        var sel = SheetFormat.ExpandToMerges(Sheet, View.Selection);
        ApplyFormat(apply);
        WidenForNumbers(sel);
    }

    private void WidenForNumbers(CellRange sel)
    {
        if (sel.IsWholeRows || SheetOps.ClipToUsed(Sheet, sel) is not { } used || used.C2 - used.C1 > 50) return;
        bool changed = false;
        for (int c = used.C1; c <= used.C2; c++)
        {
            var column = Sheet.Column(c);
            if (Math.Abs(column.Width - Sheet.ColumnWidth) > 0.01) continue; // elle ayarlanmis sutuna dokunma
            double need = 0;
            foreach (var cell in Sheet.Range(used.R1, c, Math.Min(used.R2, used.R1 + 5000), c).CellsUsed(XLCellsUsedOptions.Contents))
            {
                XLCellValue v;
                try { v = cell.Value; } catch { continue; }
                if (v.IsNumber || v.IsDateTime || v.IsTimeSpan) need = Math.Max(need, View.MeasureCell(cell));
            }
            if (need <= View.Cols.Size(c)) continue;
            column.Width = Math.Round((need - 5) / 7.0, 2);
            View.Cols.Set(c, SheetGrid.CharsToPx(column.Width));
            changed = true;
        }
        if (changed) AfterContentChange();
    }
    private void DecInc_Click(object sender, RoutedEventArgs e) => StepDecimals(+1);
    private void DecDec_Click(object sender, RoutedEventArgs e) => StepDecimals(-1);

    private void StepDecimals(int delta)
    {
        if (View.Sheet == null) return;
        var cell = Sheet.Cell(View.ActiveRow, View.ActiveCol);
        XLCellValue v;
        try { v = cell.Value; } catch { v = Blank.Value; }
        var code = SheetFormat.ChangeDecimals(SheetFormat.CodeOf(cell.Style.NumberFormat), delta, v.IsNumber ? v.GetNumber() : null);
        if (code == null) return;
        ApplyNumberFormat(code);
    }

    private void ClearFormats_Click(object sender, RoutedEventArgs e) => ApplyFormat(st => SheetFormat.ResetStyle(st, Sheet.Workbook.Style));
}
