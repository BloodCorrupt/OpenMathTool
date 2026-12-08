using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Runtime.InteropServices;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.App.Services;

/// <summary>
/// Renders a MathNode AST to a crisp high-DPI PNG preview image for Word MathType OLE objects.
/// </summary>
public static class EquationBitmapRenderer
{
    public sealed record RenderedPng(byte[] PngBytes, double WidthPt, double HeightPt);
    public sealed record RenderedEmf(byte[] EmfBytes, double WidthPt, double HeightPt);
    public sealed record RenderedWmf(byte[] WmfBytes, double WidthPt, double HeightPt);

    [DllImport("gdiplus.dll")]
    private static extern int GdipEmfToWmfBits(
        IntPtr hemf,
        uint cbData16,
        byte[]? pData16,
        int iMapMode,
        int eFlags);

    [DllImport("gdi32.dll")]
    [return: MarshalAs(UnmanagedType.Bool)]
    private static extern bool DeleteEnhMetaFile(IntPtr hemf);

    private sealed record LayoutBox(
        double Width,
        double Ascent,
        double Descent,
        Action<Graphics, float, float> Draw)
    {
        public double Height => Ascent + Descent;
    }

    private const double OuterPadPt = 2.5;

    private static (LayoutBox Box, double WidthPt, double HeightPt) MeasureRoot(
        MathNode node,
        double baseFontPt,
        bool useVectorTextOutlines = false)
    {
        using var measureBmp = new Bitmap(1, 1);
        measureBmp.SetResolution(96f, 96f);
        using var measureG = Graphics.FromImage(measureBmp);
        measureG.PageUnit = GraphicsUnit.Point;
        measureG.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

        var box = Measure(measureG, node, baseFontPt, useVectorTextOutlines);
        double widthPt = Math.Max(10.0, box.Width + OuterPadPt * 2);
        double heightPt = Math.Max(12.0, box.Height + OuterPadPt * 2);
        return (box, widthPt, heightPt);
    }

    public static RenderedPng Render(MathNode node, double baseFontPt = 12.0)
    {
        const float dpiScale = 6.0f; // 6x supersampling (576 DPI equivalent) for ultra-crisp Word display
        var (box, widthPt, heightPt) = MeasureRoot(node, baseFontPt);

        int pxW = Math.Max(16, (int)Math.Ceiling(widthPt * (96.0 / 72.0) * dpiScale));
        int pxH = Math.Max(16, (int)Math.Ceiling(heightPt * (96.0 / 72.0) * dpiScale));

        using var bmp = new Bitmap(pxW, pxH, PixelFormat.Format32bppArgb);
        bmp.SetResolution(96f, 96f);
        using var g = Graphics.FromImage(bmp);
        g.PageUnit = GraphicsUnit.Point;
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
        g.Clear(Color.Transparent);
        g.ScaleTransform(dpiScale, dpiScale);

        box.Draw(g, (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));

        using var ms = new MemoryStream();
        bmp.Save(ms, ImageFormat.Png);
        return new RenderedPng(ms.ToArray(), widthPt, heightPt);
    }

    public static RenderedEmf RenderEmf(MathNode node, double baseFontPt = 12.0)
    {
        var (box, widthPt, heightPt) = MeasureRoot(node, baseFontPt);

        using var measureBmp = new Bitmap(1, 1);
        measureBmp.SetResolution(96f, 96f);
        using var refG = Graphics.FromImage(measureBmp);
        using var ms = new MemoryStream();
        IntPtr hdc = refG.GetHdc();
        try
        {
            using var metafile = new Metafile(
                ms,
                hdc,
                new RectangleF(0, 0, (float)widthPt, (float)heightPt),
                MetafileFrameUnit.Point,
                EmfType.EmfPlusDual);
            using var g = Graphics.FromImage(metafile);
            g.PageUnit = GraphicsUnit.Point;
            g.SmoothingMode = SmoothingMode.AntiAlias;
            g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

            box.Draw(g, (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));
        }
        finally
        {
            refG.ReleaseHdc(hdc);
        }

        return new RenderedEmf(ms.ToArray(), widthPt, heightPt);
    }

    public static RenderedWmf RenderWmf(MathNode node, double baseFontPt = 12.0)
    {
        const int mmAnisotropic = 8;
        const int emfToWmfBitsFlagsIncludePlaceable = 2;

        var (box, widthPt, heightPt) = MeasureRoot(node, baseFontPt, useVectorTextOutlines: true);

        // Scale the intermediate EMF so GdipEmfToWmfBits quantizes WMF 16-bit coordinates
        // at sub-point (~1/16 pt) resolution instead of coarse ~1 pt integer steps.
        int wmfScale = Math.Clamp((int)Math.Floor(16000.0 / Math.Max(widthPt, heightPt)), 1, 16);

        using var measureBmp = new Bitmap(1, 1);
        measureBmp.SetResolution(96f, 96f);
        using var refG = Graphics.FromImage(measureBmp);
        using var emfMs = new MemoryStream();
        IntPtr hdc = refG.GetHdc();
        IntPtr hemf = IntPtr.Zero;
        try
        {
            using var metafile = new Metafile(
                emfMs,
                hdc,
                new RectangleF(0, 0, (float)(widthPt * wmfScale), (float)(heightPt * wmfScale)),
                MetafileFrameUnit.Point,
                EmfType.EmfOnly);
            using (var g = Graphics.FromImage(metafile))
            {
                g.PageUnit = GraphicsUnit.Point;
                g.ScaleTransform(wmfScale, wmfScale);
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

                box.Draw(g, (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));
            }

            hemf = metafile.GetHenhmetafile();
            int bufSize = GdipEmfToWmfBits(hemf, 0, null, mmAnisotropic, emfToWmfBitsFlagsIncludePlaceable);
            if (bufSize <= 0)
                throw new InvalidOperationException("Failed to convert equation EMF to placeable WMF.");

            var wmfBytes = new byte[bufSize];
            int written = GdipEmfToWmfBits(hemf, (uint)bufSize, wmfBytes, mmAnisotropic, emfToWmfBitsFlagsIncludePlaceable);
            if (written <= 0)
                throw new InvalidOperationException("Failed to read WMF bits from equation EMF.");
            if (written < bufSize)
                Array.Resize(ref wmfBytes, written);

            // Update the 22-byte Aldus Placeable Metafile header's 'inch' field (bytes 14..15)
            // and XOR checksum (bytes 20..21) so physical size matches widthPt x heightPt.
            if (wmfScale > 1 && wmfBytes.Length >= 22 && BitConverter.ToUInt32(wmfBytes, 0) == 0x9AC6CDD7u)
            {
                ushort oldInch = BitConverter.ToUInt16(wmfBytes, 14);
                ushort newInch = (ushort)Math.Min(ushort.MaxValue, oldInch * wmfScale);
                wmfBytes[14] = (byte)(newInch & 0xFF);
                wmfBytes[15] = (byte)((newInch >> 8) & 0xFF);

                ushort checksum = 0;
                for (int i = 0; i < 20; i += 2)
                    checksum ^= BitConverter.ToUInt16(wmfBytes, i);
                wmfBytes[20] = (byte)(checksum & 0xFF);
                wmfBytes[21] = (byte)((checksum >> 8) & 0xFF);
            }

            return new RenderedWmf(wmfBytes, widthPt, heightPt);
        }
        finally
        {
            if (hemf != IntPtr.Zero)
                DeleteEnhMetaFile(hemf);
            refG.ReleaseHdc(hdc);
        }
    }

    private static LayoutBox Measure(Graphics g, MathNode node, double fontSizePt, bool useVectorTextOutlines = false)
    {
        switch (node)
        {
            case MathRowNode row:
            {
                if (row.Children.Count == 0)
                    return new LayoutBox(fontSizePt * 0.5, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

                var boxes = new List<LayoutBox>(row.Children.Count);
                var gaps = new List<double>(Math.Max(0, row.Children.Count - 1));
                for (int i = 0; i < row.Children.Count; i++)
                {
                    var child = row.Children[i];
                    if (i > 0)
                        gaps.Add(GetSiblingGap(row.Children[i - 1], child, fontSizePt));

                    if (i == 0 && child is MathOperatorNode { Text: "-" or "+" or "\u2212" } unaryOp)
                    {
                        string sym = unaryOp.Text == "-" ? "\u2212" : unaryOp.Text;
                        boxes.Add(MeasureText(g, sym, unaryOp.FontSizePt ?? fontSizePt, unaryOp.FontFamily ?? "Cambria Math", FontStyle.Regular, useVectorTextOutlines));
                    }
                    else
                    {
                        boxes.Add(Measure(g, child, fontSizePt, useVectorTextOutlines));
                    }
                }
                double w = boxes.Sum(b => b.Width) + gaps.Sum();
                double asc = boxes.Max(b => b.Ascent);
                double desc = boxes.Max(b => b.Descent);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    double cx = x;
                    for (int i = 0; i < boxes.Count; i++)
                    {
                        if (i > 0)
                            cx += gaps[i - 1];
                        boxes[i].Draw(gr, (float)cx, baseline);
                        cx += boxes[i].Width;
                    }
                });
            }

            case MathFractionNode frac:
            {
                double subPt = Math.Max(6.0, fontSizePt * 0.85);
                var num = Measure(g, frac.Numerator, subPt, useVectorTextOutlines);
                var den = Measure(g, frac.Denominator, subPt, useVectorTextOutlines);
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
                var body = Measure(g, rad.Radicand, fontSizePt, useVectorTextOutlines);
                var idx = rad.Index is not null ? Measure(g, rad.Index, fontSizePt * 0.6, useVectorTextOutlines) : null;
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
                var baseBox = Measure(g, scr.Base, fontSizePt, useVectorTextOutlines);
                double subPt = Math.Max(6.0, fontSizePt * 0.65);
                var sup = scr.Superscript is not null ? Measure(g, scr.Superscript, subPt, useVectorTextOutlines) : null;
                var sub = scr.Subscript is not null ? Measure(g, scr.Subscript, subPt, useVectorTextOutlines) : null;
                double scrW = Math.Max(sup?.Width ?? 0, sub?.Width ?? 0);
                double w = baseBox.Width + scrW + 1.0;
                double asc = Math.Max(baseBox.Ascent, sup is not null ? baseBox.Ascent * 0.42 + sup.Height * 0.85 : 0);
                double desc = Math.Max(baseBox.Descent, sub is not null ? baseBox.Descent + sub.Height * 0.45 : 0);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    baseBox.Draw(gr, x, baseline);
                    float sx = (float)(x + baseBox.Width + 0.5);
                    if (sup is not null)
                        sup.Draw(gr, sx, (float)(baseline - baseBox.Ascent * 0.38 - sup.Descent));
                    if (sub is not null)
                        sub.Draw(gr, sx, (float)(baseline + sub.Ascent * 0.48));
                });
            }

            case MathFenceNode fence:
            {
                var inner = Measure(g, fence.Content, fontSizePt, useVectorTextOutlines);
                double delimW = Math.Max(fontSizePt * 0.52, Math.Min(fontSizePt * 0.78, inner.Height * 0.24));
                double innerPad = fontSizePt * 0.20;
                double outerPad = Math.Max(0.8, fontSizePt * 0.06);
                double w = outerPad * 2 + delimW * 2 + inner.Width + innerPad * 2;
                double vertPad = Math.Max(1.0, fontSizePt * 0.10);
                double asc = inner.Ascent + vertPad;
                double desc = inner.Descent + vertPad;
                double tipInset = Math.Max(0.6, fontSizePt * 0.05);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    float topY = (float)(baseline - asc + tipInset);
                    float botY = (float)(baseline + desc - tipInset);
                    float midY = (topY + botY) * 0.5f;
                    using var pen = new Pen(Color.Black, (float)Math.Max(0.85, fontSizePt * 0.07))
                    {
                        StartCap = LineCap.Round,
                        EndCap = LineCap.Round
                    };
                    DrawFenceDelim(gr, pen, fence.OpenDelimiter, x + outerPad, (float)delimW, topY, botY, midY);
                    inner.Draw(gr, (float)(x + outerPad + delimW + innerPad), baseline);
                    DrawFenceDelim(gr, pen, fence.CloseDelimiter, (float)(x + outerPad + delimW + innerPad * 2 + inner.Width), (float)delimW, topY, botY, midY);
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
                var symBox = MeasureText(g, sym, fontSizePt * 1.4, "Cambria Math", FontStyle.Regular, useVectorTextOutlines);
                double limPt = Math.Max(6.0, fontSizePt * 0.6);
                var upBox = op.UpperLimit is not null ? Measure(g, op.UpperLimit, limPt, useVectorTextOutlines) : null;
                var loBox = op.LowerLimit is not null ? Measure(g, op.LowerLimit, limPt, useVectorTextOutlines) : null;
                var body = op.Body is not null ? Measure(g, op.Body, fontSizePt, useVectorTextOutlines) : null;

                double opColW = Math.Max(symBox.Width, Math.Max(upBox?.Width ?? 0, loBox?.Width ?? 0));
                double upH = upBox is not null ? upBox.Height + 1.0 : 0;
                double loH = loBox is not null ? loBox.Height + 1.0 : 0;
                double w = opColW + (body is not null ? body.Width + 2.0 : 1.0);
                double asc = Math.Max(symBox.Ascent + upH, body?.Ascent ?? 0);
                double desc = Math.Max(symBox.Descent + loH, body?.Descent ?? 0);
                return new LayoutBox(w, asc, desc, (gr, x, baseline) =>
                {
                    if (upBox is not null)
                        upBox.Draw(gr, (float)(x + (opColW - upBox.Width) / 2.0), (float)(baseline - symBox.Ascent - 1.0 - upBox.Descent));
                    symBox.Draw(gr, (float)(x + (opColW - symBox.Width) / 2.0), baseline);
                    if (loBox is not null)
                        loBox.Draw(gr, (float)(x + (opColW - loBox.Width) / 2.0), (float)(baseline + symBox.Descent + 1.0 + loBox.Ascent));
                    body?.Draw(gr, (float)(x + opColW + 2.0), baseline);
                });
            }

            case MathMatrixNode mat:
            {
                int rows = mat.RowCount;
                int cols = mat.ColumnCount;
                if (rows == 0 || cols == 0)
                    return new LayoutBox(fontSizePt, fontSizePt, fontSizePt * 0.2, (_, _, _) => { });

                double cellPt = fontSizePt;
                var grid = new LayoutBox[rows, cols];
                var colW = new double[cols];
                var rowAsc = new double[rows];
                var rowDesc = new double[rows];

                for (int r = 0; r < rows; r++)
                {
                    for (int c = 0; c < cols; c++)
                    {
                        var cellBox = Measure(g, mat.Rows[r][c], cellPt, useVectorTextOutlines);
                        grid[r, c] = cellBox;
                        colW[c] = Math.Max(colW[c], cellBox.Width);
                        rowAsc[r] = Math.Max(rowAsc[r], cellBox.Ascent);
                        rowDesc[r] = Math.Max(rowDesc[r], cellBox.Descent);
                    }
                }

                double colGap = fontSizePt * 0.58;
                double rowGap = fontSizePt * 0.12;
                double padX = fontSizePt * 0.14;
                double padY = fontSizePt * 0.08;
                double topLeadingTrim = fontSizePt * 0.22;
                double innerW = colW.Sum() + Math.Max(0, cols - 1) * colGap;
                double effFirstAsc = Math.Max(fontSizePt * 0.45, rowAsc[0] - topLeadingTrim);
                double innerH = effFirstAsc + rowDesc[0];
                for (int r = 1; r < rows; r++)
                    innerH += rowGap + rowAsc[r] + rowDesc[r];

                double totalW = innerW + padX * 2;

                // Align the visual center of the matrix rows (halfway between first and last row baselines)
                // with the Cambria Math axis (~0.25 * fontSizePt above baseline) so det, =, and ad - bc sit dead-center.
                double firstRowCenter = effFirstAsc - fontSizePt * 0.25;
                double lastRowCenter = innerH - rowDesc[rows - 1] - fontSizePt * 0.25;
                double visualMid = (firstRowCenter + lastRowCenter) * 0.5;
                double asc = visualMid + fontSizePt * 0.25 + padY;
                double desc = Math.Max(0, innerH - visualMid - fontSizePt * 0.25) + padY;

                return new LayoutBox(totalW, asc, desc, (gr, x, baseline) =>
                {
                    double curY = baseline - asc + padY;
                    for (int r = 0; r < rows; r++)
                    {
                        double rAsc = r == 0 ? effFirstAsc : rowAsc[r];
                        double rowBaseline = curY + rAsc;
                        double curX = x + padX;
                        for (int c = 0; c < cols; c++)
                        {
                            var cb = grid[r, c];
                            cb.Draw(gr, (float)(curX + (colW[c] - cb.Width) / 2.0), (float)rowBaseline);
                            curX += colW[c] + colGap;
                        }
                        curY += rAsc + rowDesc[r] + rowGap;
                    }
                });
            }

            case MathAccentNode acc:
            {
                var baseBox = Measure(g, acc.Base, fontSizePt, useVectorTextOutlines);
                string mark = acc.Kind switch
                {
                    AccentKind.Hat => "\u02C6",
                    AccentKind.Tilde => "~",
                    AccentKind.Bar or AccentKind.Overline => "\u00AF",
                    AccentKind.Vec or AccentKind.OverArrow => "\u2192",
                    AccentKind.Dot => "\u02D9",
                    AccentKind.DoubleDot => "\u00A8",
                    _ => acc.Symbol ?? "\u02C6"
                };
                var markBox = MeasureText(g, mark, fontSizePt * 0.7, "Cambria Math", FontStyle.Regular, useVectorTextOutlines);
                double asc = baseBox.Ascent + markBox.Height * 0.5;
                return new LayoutBox(Math.Max(baseBox.Width, markBox.Width), asc, baseBox.Descent, (gr, x, baseline) =>
                {
                    baseBox.Draw(gr, x, baseline);
                    markBox.Draw(gr, (float)(x + (baseBox.Width - markBox.Width) / 2.0), (float)(baseline - baseBox.Ascent - markBox.Descent * 0.2));
                });
            }

            case MathIdentifierNode id:
            {
                var st = id.Variant is MathVariant.Bold or MathVariant.BoldItalic ? FontStyle.Bold : FontStyle.Regular;
                if (id.Variant is MathVariant.Italic or MathVariant.BoldItalic)
                    st |= FontStyle.Italic;
                return MeasureText(g, id.Text, id.FontSizePt ?? fontSizePt, id.FontFamily ?? "Times New Roman", st, useVectorTextOutlines);
            }

            case MathNumberNode num:
                return MeasureText(g, num.Text, num.FontSizePt ?? fontSizePt, num.FontFamily ?? "Times New Roman", FontStyle.Regular, useVectorTextOutlines);

            case MathOperatorNode op:
            {
                string opText = op.Text == "-" ? "\u2212" : op.Text;
                return MeasureText(g, $" {opText} ", op.FontSizePt ?? fontSizePt, op.FontFamily ?? "Cambria Math", FontStyle.Regular, useVectorTextOutlines);
            }

            case MathTextNode txt:
            {
                var st = FontStyle.Regular;
                if (txt.IsBold) st |= FontStyle.Bold;
                if (txt.IsItalic) st |= FontStyle.Italic;
                return MeasureText(g, txt.Text, txt.FontSizePt ?? fontSizePt, txt.FontFamily ?? "Times New Roman", st, useVectorTextOutlines);
            }

            case MathSpaceNode:
                return new LayoutBox(fontSizePt * 0.3, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

            default:
                return new LayoutBox(fontSizePt * 0.5, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });
        }
    }

    private static double GetSiblingGap(MathNode prev, MathNode next, double fontSizePt)
    {
        if (prev is MathIdentifierNode { Variant: MathVariant.Normal, Text.Length: > 1 } &&
            next is MathFenceNode or MathMatrixNode)
            return fontSizePt * 0.14;

        if (prev is MathFenceNode && next is not MathOperatorNode)
            return fontSizePt * 0.14;

        return 0;
    }

    private static void DrawFenceDelim(Graphics g, Pen pen, string delim, double x, float width, float topY, float botY, float midY)
    {
        float fx = (float)x;
        float span = Math.Max(4f, botY - topY);
        if (delim is "(" or ")")
        {
            // Draw a smooth filled typographic crescent parenthesis (thin tips, fuller belly)
            // instead of a uniform-width wireframe Bezier that looks angular at small sizes.
            float bellyThick = Math.Max(0.90f, Math.Min(1.45f, span * 0.042f));
            float tipOffset = Math.Max(0.20f, bellyThick * 0.20f);
            float lx = fx + 0.4f;
            float rx = fx + Math.Max(3.5f, width) - 0.4f;
            float curveW = Math.Max(2.5f, rx - lx);

            using var path = new GraphicsPath();
            if (delim == "(")
            {
                float outerCtrlX = lx - curveW / 3f;
                float innerCtrlX = outerCtrlX + bellyThick * 1.3333f;
                path.AddBezier(
                    rx, topY,
                    outerCtrlX, topY + span * 0.08f,
                    outerCtrlX, botY - span * 0.08f,
                    rx, botY);
                path.AddLine(rx, botY, rx, botY - tipOffset);
                path.AddBezier(
                    rx, botY - tipOffset,
                    innerCtrlX, botY - span * 0.14f,
                    innerCtrlX, topY + span * 0.14f,
                    rx, topY + tipOffset);
                path.CloseFigure();
            }
            else
            {
                float outerCtrlX = rx + curveW / 3f;
                float innerCtrlX = outerCtrlX - bellyThick * 1.3333f;
                path.AddBezier(
                    lx, topY,
                    outerCtrlX, topY + span * 0.08f,
                    outerCtrlX, botY - span * 0.08f,
                    lx, botY);
                path.AddLine(lx, botY, lx, botY - tipOffset);
                path.AddBezier(
                    lx, botY - tipOffset,
                    innerCtrlX, botY - span * 0.14f,
                    innerCtrlX, topY + span * 0.14f,
                    lx, topY + tipOffset);
                path.CloseFigure();
            }

            g.FillPath(Brushes.Black, path);
        }
        else if (delim is "[" or "]")
        {
            float dir = delim == "[" ? Math.Min(4f, width * 0.6f) : -Math.Min(4f, width * 0.6f);
            float vx = delim == "[" ? fx + 1f : fx + width - 1f;
            g.DrawLines(pen, [new PointF(vx + dir, topY), new PointF(vx, topY), new PointF(vx, botY), new PointF(vx + dir, botY)]);
        }
        else if (delim is "|" or "‖")
        {
            float cx = fx + width * 0.5f;
            g.DrawLine(pen, cx, topY, cx, botY);
            if (delim == "‖")
                g.DrawLine(pen, cx + 2.5f, topY, cx + 2.5f, botY);
        }
        else
        {
            float lx = fx + 0.5f;
            float rx = fx + Math.Max(3.5f, width) - 0.5f;
            float cx = (lx + rx) * 0.5f;
            float quarterY = span * 0.22f;
            if (delim == "{")
            {
                g.DrawBezier(pen, rx, topY, cx, topY, cx, midY - quarterY * 0.3f, lx, midY);
                g.DrawBezier(pen, lx, midY, cx, midY + quarterY * 0.3f, cx, botY, rx, botY);
            }
            else
            {
                g.DrawBezier(pen, lx, topY, cx, topY, cx, midY - quarterY * 0.3f, rx, midY);
                g.DrawBezier(pen, rx, midY, cx, midY + quarterY * 0.3f, cx, botY, lx, botY);
            }
        }
    }

    private static LayoutBox MeasureText(
        Graphics g,
        string text,
        double fontSizePt,
        string fontFamily,
        FontStyle style,
        bool useVectorTextOutlines = false)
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
        var ff = font.FontFamily;
        float em = Math.Max(1f, ff.GetEmHeight(style));
        double asc = fontSizePt * (ff.GetCellAscent(style) / em);
        double desc = Math.Max(fontSizePt * 0.2, fontSizePt * (ff.GetCellDescent(style) / em));
        double extraPad = (text.Any(c => c is >= '\u0980' and <= '\u09FF') || text.EndsWith(' '))
            ? 2.5
            : (style & FontStyle.Italic) != 0
                ? fontSizePt * 0.14
                : 0.3;
        return new LayoutBox(Math.Max(2.0, size.Width + extraPad), asc, desc, (gr, x, baseline) =>
        {
            using var drawFont = new Font(fontFamily, (float)fontSizePt, style, GraphicsUnit.Point);
            using var drawFmt = new StringFormat(StringFormat.GenericTypographic)
            {
                FormatFlags = StringFormatFlags.MeasureTrailingSpaces
            };
            if (useVectorTextOutlines)
            {
                using var path = new GraphicsPath();
                path.AddString(
                    text,
                    drawFont.FontFamily,
                    (int)style,
                    (float)fontSizePt,
                    new PointF(x, (float)(baseline - asc)),
                    drawFmt);
                if (path.PointCount > 0)
                    gr.FillPath(Brushes.Black, path);
            }
            else
            {
                gr.DrawString(text, drawFont, Brushes.Black, x, (float)(baseline - asc), drawFmt);
            }
        });
    }
}
