using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.App.Services;

/// <summary>
/// Renders a MathNode AST to a crisp high-DPI PNG preview image for Word MathType OLE objects.
/// </summary>
public static class EquationBitmapRenderer
{
    public sealed record RenderedPng(byte[] PngBytes, double WidthPt, double HeightPt);

    private sealed record LayoutBox(
        double Width,
        double Ascent,
        double Descent,
        Action<Graphics, float, float> Draw)
    {
        public double Height => Ascent + Descent;
    }

    public static RenderedPng Render(MathNode node, double baseFontPt = 12.0)
    {
        const float dpiScale = 3.0f; // 3x supersampling (288 DPI equivalent) for sharp Word display
        using var measureBmp = new Bitmap(1, 1);
        using var measureG = Graphics.FromImage(measureBmp);
        measureG.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

        var box = Measure(measureG, node, baseFontPt);
        double padPt = 2.0;
        double widthPt = Math.Max(10.0, box.Width + padPt * 2);
        double heightPt = Math.Max(12.0, box.Height + padPt * 2);

        int pxW = Math.Max(16, (int)Math.Ceiling(widthPt * (96.0 / 72.0) * dpiScale));
        int pxH = Math.Max(16, (int)Math.Ceiling(heightPt * (96.0 / 72.0) * dpiScale));

        using var bmp = new Bitmap(pxW, pxH, PixelFormat.Format32bppArgb);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
        g.Clear(Color.Transparent);
        g.ScaleTransform((float)(96.0 / 72.0 * dpiScale), (float)(96.0 / 72.0 * dpiScale));

        box.Draw(g, (float)padPt, (float)(padPt + box.Ascent));

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return new RenderedPng(ms.ToArray(), widthPt, heightPt);
    }

    private static LayoutBox Measure(Graphics g, MathNode node, double fontSizePt)
    {
        switch (node)
        {
            case MathRowNode row:
            {
                if (row.Children.Count == 0)
                    return new LayoutBox(fontSizePt * 0.5, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

                var boxes = row.Children.Select(c => Measure(g, c, fontSizePt)).ToList();
                double w = boxes.Sum(b => b.Width);
                double asc = boxes.Max(b => b.Ascent);
                double desc = boxes.Max(b => b.Descent);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    double cx = x;
                    foreach (var b in boxes)
                    {
                        b.Draw(gr, (float)cx, baseline);
                        cx += b.Width;
                    }
                });
            }

            case MathFractionNode frac:
            {
                double subPt = Math.Max(6.0, fontSizePt * 0.85);
                var num = Measure(g, frac.Numerator, subPt);
                var den = Measure(g, frac.Denominator, subPt);
                double w = Math.Max(num.Width, den.Width) + 6.0;
                double gap = 2.0;
                double midOffset = fontSizePt * 0.3;
                double asc = num.Height + gap + midOffset;
                double desc = Math.Max(0, den.Height + gap - midOffset);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    float barY = (float)(baseline - midOffset);
                    if (frac.HasBar)
                    {
                        using var pen = new Pen(Color.Black, (float)Math.Max(0.7, fontSizePt * 0.06));
                        gr.DrawLine(pen, x + 1f, barY, (float)(x + w - 1f), barY);
                    }
                    num.Draw(gr, (float)(x + (w - num.Width) / 2.0), (float)(barY - gap - num.Descent));
                    den.Draw(gr, (float)(x + (w - den.Width) / 2.0), (float)(barY + gap + den.Ascent));
                });
            }

            case MathRadicalNode rad:
            {
                var body = Measure(g, rad.Radicand, fontSizePt);
                var idx = rad.Index is not null ? Measure(g, rad.Index, fontSizePt * 0.6) : null;
                double hookW = fontSizePt * 0.7;
                double idxW = idx is not null ? Math.Max(0, idx.Width - hookW * 0.3) : 0;
                double w = idxW + hookW + body.Width + 3.0;
                double asc = body.Ascent + 3.5;
                double desc = body.Descent + 1.0;
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    float topY = (float)(baseline - body.Ascent - 2.5);
                    float botY = (float)(baseline + body.Descent);
                    float leftX = (float)(x + idxW);
                    float kneeX = leftX + (float)(hookW * 0.45);
                    float topX = leftX + (float)hookW;
                    using var pen = new Pen(Color.Black, (float)Math.Max(0.7, fontSizePt * 0.06))
                    {
                        LineJoin = LineJoin.Round
                    };
                    gr.DrawLines(pen, [
                        new PointF(leftX, (topY + botY) * 0.55f),
                        new PointF(kneeX, botY),
                        new PointF(topX, topY),
                        new PointF((float)(x + w - 1), topY)
                    ]);
                    if (idx is not null)
                        idx.Draw(gr, x, (float)(topY + idx.Ascent * 0.6));
                    body.Draw(gr, topX + 1.5f, baseline);
                });
            }

            case MathScriptNode scr:
            {
                var baseBox = Measure(g, scr.Base, fontSizePt);
                double subPt = Math.Max(6.0, fontSizePt * 0.7);
                var sup = scr.Superscript is not null ? Measure(g, scr.Superscript, subPt) : null;
                var sub = scr.Subscript is not null ? Measure(g, scr.Subscript, subPt) : null;
                double scrW = Math.Max(sup?.Width ?? 0, sub?.Width ?? 0);
                double w = baseBox.Width + scrW + 1.0;
                double asc = Math.Max(baseBox.Ascent, sup is not null ? baseBox.Ascent * 0.55 + sup.Height : 0);
                double desc = Math.Max(baseBox.Descent, sub is not null ? baseBox.Descent + sub.Height * 0.6 : 0);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    baseBox.Draw(gr, x, baseline);
                    float sx = (float)(x + baseBox.Width + 0.5);
                    if (sup is not null)
                        sup.Draw(gr, sx, (float)(baseline - baseBox.Ascent * 0.45 - sup.Descent));
                    if (sub is not null)
                        sub.Draw(gr, sx, (float)(baseline + sub.Ascent * 0.55));
                });
            }

            case MathFenceNode fence:
            {
                var inner = Measure(g, fence.Content, fontSizePt);
                var open = MeasureText(g, fence.OpenDelimiter, fontSizePt, "Cambria Math", FontStyle.Regular);
                var close = MeasureText(g, fence.CloseDelimiter, fontSizePt, "Cambria Math", FontStyle.Regular);
                double w = open.Width + inner.Width + close.Width;
                double asc = Math.Max(inner.Ascent, Math.Max(open.Ascent, close.Ascent));
                double desc = Math.Max(inner.Descent, Math.Max(open.Descent, close.Descent));
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    open.Draw(gr, x, baseline);
                    inner.Draw(gr, (float)(x + open.Width), baseline);
                    close.Draw(gr, (float)(x + open.Width + inner.Width), baseline);
                });
            }

            case MathLargeOpNode op:
            {
                string sym = op.Kind switch
                {
                    LargeOpKind.Sum => "\u2211",
                    LargeOpKind.Product => "\u220F",
                    LargeOpKind.Integral => "\u222B",
                    LargeOpKind.DoubleIntegral => "\u222C",
                    LargeOpKind.TripleIntegral => "\u222D",
                    LargeOpKind.ContourIntegral => "\u222E",
                    LargeOpKind.Union => "\u22C3",
                    LargeOpKind.Intersection => "\u22C2",
                    _ => string.IsNullOrEmpty(op.OperatorSymbol) ? "\u2211" : op.OperatorSymbol
                };
                var symBox = MeasureText(g, sym, fontSizePt * 1.4, "Cambria Math", FontStyle.Regular);
                var body = op.Body is not null ? Measure(g, op.Body, fontSizePt) : null;
                double w = symBox.Width + (body?.Width ?? 0) + 2.0;
                double asc = Math.Max(symBox.Ascent, body?.Ascent ?? 0);
                double desc = Math.Max(symBox.Descent, body?.Descent ?? 0);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    symBox.Draw(gr, x, baseline);
                    body?.Draw(gr, (float)(x + symBox.Width + 2.0), baseline);
                });
            }

            case MathIdentifierNode id:
            {
                var st = id.Variant is MathVariant.Bold or MathVariant.BoldItalic ? FontStyle.Bold : FontStyle.Regular;
                if (id.Variant is MathVariant.Italic or MathVariant.BoldItalic)
                    st |= FontStyle.Italic;
                return MeasureText(g, id.Text, id.FontSizePt ?? fontSizePt, id.FontFamily ?? "Times New Roman", st);
            }

            case MathNumberNode num:
                return MeasureText(g, num.Text, num.FontSizePt ?? fontSizePt, num.FontFamily ?? "Times New Roman", FontStyle.Regular);

            case MathOperatorNode op:
                return MeasureText(g, $" {op.Text} ", op.FontSizePt ?? fontSizePt, op.FontFamily ?? "Cambria Math", FontStyle.Regular);

            case MathTextNode txt:
            {
                var st = FontStyle.Regular;
                if (txt.IsBold) st |= FontStyle.Bold;
                if (txt.IsItalic) st |= FontStyle.Italic;
                return MeasureText(g, txt.Text, txt.FontSizePt ?? fontSizePt, txt.FontFamily ?? "Times New Roman", st);
            }

            case MathSpaceNode:
                return new LayoutBox(fontSizePt * 0.3, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

            default:
                return new LayoutBox(fontSizePt * 0.5, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });
        }
    }

    private static LayoutBox MeasureText(Graphics g, string text, double fontSizePt, string fontFamily, FontStyle style)
    {
        if (string.IsNullOrEmpty(text))
            return new LayoutBox(2.0, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

        if (string.Equals(fontFamily, "Times New Roman", StringComparison.OrdinalIgnoreCase) &&
            text.Any(c => c is >= '\u0980' and <= '\u09FF'))
        {
            fontFamily = "Nirmala UI";
        }

        using var font = new Font(fontFamily, (float)fontSizePt, style, GraphicsUnit.Point);
        using var fmt = new StringFormat(StringFormat.GenericTypographic)
        {
            FormatFlags = StringFormatFlags.MeasureTrailingSpaces
        };
        var size = g.MeasureString(text, font, PointF.Empty, fmt);
        double asc = fontSizePt * 0.82;
        double desc = Math.Max(fontSizePt * 0.2, size.Height - asc);
        return new LayoutBox(Math.Max(2.0, size.Width + 2.5), asc, desc, (gr, x, baseline) =>
        {
            using var drawFont = new Font(fontFamily, (float)fontSizePt, style, GraphicsUnit.Point);
            using var drawFmt = new StringFormat(StringFormat.GenericTypographic)
            {
                FormatFlags = StringFormatFlags.MeasureTrailingSpaces
            };
            gr.DrawString(text, drawFont, Brushes.Black, x, (float)(baseline - asc), drawFmt);
        });
    }
}
