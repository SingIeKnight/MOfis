using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace MOfis.Sheet;

/// Hesap seridi icin kucuk cizgi ikonlari (16x16). Writer.LineIcons ile ayni cizgi dili.
public static class SheetIcons
{
    private static Brush Ink => (Brush)Application.Current.Resources["TextBrush"];

    private static Canvas Canvas16() => new() { Width = 16, Height = 16, SnapsToDevicePixels = true };

    private static void Add(Canvas c, string data, bool fill = true, double stroke = 1.2)
    {
        var p = new System.Windows.Shapes.Path { Data = Geometry.Parse(data) };
        if (fill) p.Fill = Ink;
        else { p.Stroke = Ink; p.StrokeThickness = stroke; }
        c.Children.Add(p);
    }

    /// Dikey hizalama: 0 ust, 1 orta, 2 alt.
    public static UIElement VAlign(int pos)
    {
        var c = Canvas16();
        Add(c, "M1,1.5 L15,1.5 M1,14.5 L15,14.5", fill: false, stroke: 1);
        double y = pos switch { 0 => 4, 1 => 6.5, _ => 9 };
        Add(c, FormattableString.Invariant($"M4,{y} L12,{y} L12,{y + 1.6} L4,{y + 1.6} Z M5.5,{y + 2.6} L10.5,{y + 2.6} L10.5,{y + 4.2} L5.5,{y + 4.2} Z"));
        return c;
    }

    public static UIElement Wrap()
    {
        var c = Canvas16();
        Add(c, "M1,2.5 L15,2.5 L15,4.1 L1,4.1 Z M1,12 L7,12 L7,13.6 L1,13.6 Z");
        Add(c, "M1,8 L12,8 A2.5,2.5 0 0 1 12,13 L9,13", fill: false, stroke: 1.5);
        Add(c, "M9.6,10.6 L7.2,12.8 L9.6,15 Z");
        return c;
    }

    public static UIElement Merge()
    {
        var c = Canvas16();
        Add(c, "M1.5,3.5 L14.5,3.5 L14.5,12.5 L1.5,12.5 Z", fill: false, stroke: 1);
        Add(c, "M3.5,8 L12.5,8", fill: false, stroke: 1.3);
        Add(c, "M3,8 L5.6,5.6 L5.6,10.4 Z M13,8 L10.4,5.6 L10.4,10.4 Z");
        return c;
    }

    public static UIElement Borders()
    {
        var c = Canvas16();
        Add(c, "M1.5,1.5 L14.5,1.5 L14.5,14.5 L1.5,14.5 Z M8,1.5 L8,14.5 M1.5,8 L14.5,8", fill: false, stroke: 1);
        return c;
    }

    public static UIElement Fill()
    {
        var c = Canvas16();
        Add(c, "M7,1.5 L12.5,7 L7.5,12 L2,6.5 Z", fill: false, stroke: 1.2);
        Add(c, "M13.5,9 C13.5,9 15,11 15,12 A1.5,1.5 0 0 1 12,12 C12,11 13.5,9 13.5,9 Z");
        return c;
    }
}
