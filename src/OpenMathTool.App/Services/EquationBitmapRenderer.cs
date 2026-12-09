using System.Drawing;
using System.Drawing.Drawing2D;
using System.Drawing.Imaging;
using System.Drawing.Text;
using System.Text;
using OpenMathTool.Core.Ast;

namespace OpenMathTool.App.Services;

/// <summary>
/// Renders a MathNode AST to a crisp high-DPI PNG preview image for Word MathType OLE objects.
/// </summary>
public static class EquationBitmapRenderer
{
    public sealed record RenderedPng(byte[] PngBytes, double WidthPt, double HeightPt);
    public sealed record RenderedEmf(byte[] EmfBytes, double WidthPt, double HeightPt);
    public sealed record RenderedWmf(byte[] WmfBytes, double WidthPt, double HeightPt, double DescentPt = 0.0);

    private interface IRenderTarget
    {
        void DrawText(string text, double fontSizePt, string fontFamily, FontStyle style, float x, float baseline, double asc, double boxWidth, double boxHeight);
        void DrawLine(float x1, float y1, float x2, float y2, float thicknessPt);
        void DrawLines(PointF[] points, float thicknessPt);
        void DrawFenceDelim(string delim, double x, float width, float topY, float botY, float midY, float penWidthPt, double fontSizePt);
    }

    private sealed class GdiRenderTarget(Graphics g) : IRenderTarget
    {
        public void DrawText(string text, double fontSizePt, string fontFamily, FontStyle style, float x, float baseline, double asc, double boxWidth, double boxHeight)
        {
            using var drawFont = new Font(fontFamily, (float)fontSizePt, style, GraphicsUnit.Point);
            using var drawFmt = new StringFormat(StringFormat.GenericTypographic)
            {
                FormatFlags = StringFormatFlags.MeasureTrailingSpaces
            };
            g.DrawString(text, drawFont, Brushes.Black, x, (float)(baseline - asc), drawFmt);
        }

        public void DrawLine(float x1, float y1, float x2, float y2, float thicknessPt)
        {
            using var pen = new Pen(Color.Black, thicknessPt);
            g.DrawLine(pen, x1, y1, x2, y2);
        }

        public void DrawLines(PointF[] points, float thicknessPt)
        {
            using var pen = new Pen(Color.Black, thicknessPt) { LineJoin = LineJoin.Round };
            g.DrawLines(pen, points);
        }

        public void DrawFenceDelim(string delim, double x, float width, float topY, float botY, float midY, float penWidthPt, double fontSizePt)
        {
            using var pen = new Pen(Color.Black, penWidthPt)
            {
                StartCap = LineCap.Round,
                EndCap = LineCap.Round
            };
            EquationBitmapRenderer.DrawFenceDelim(g, pen, delim, x, width, topY, botY, midY);
        }
    }

    private sealed class WmfRenderTarget : IRenderTarget
    {
        private const int UnitsPerPt = 32;
        private const int InchUnits = UnitsPerPt * 72; // 2304

        private readonly List<byte[]> _records = [];
        private readonly short _bboxW;
        private readonly short _bboxH;
        private readonly bool[] _objectSlots = new bool[16];
        private int _maxObjects;
        private int _maxRecordWords;

        private static readonly Dictionary<char, byte> SymbolCharMap = new()
        {
            ['\u2212'] = 0x2D,
            ['-'] = 0x2D,
            ['='] = 0x3D,
            ['+'] = 0x2B,
            ['\u00B1'] = 0xB1, // ±
            ['\u00D7'] = 0xB4, // ×
            ['\u00F7'] = 0xB8, // ÷
            ['\u2264'] = 0xA3, // ≤
            ['\u2265'] = 0xB3, // ≥
            ['\u2260'] = 0xB9, // ≠
            ['\u2261'] = 0xBA, // ≡
            ['\u2248'] = 0xBB, // ≈
            ['\u221E'] = 0xA5, // ∞
            ['\u2190'] = 0xAC, // ←
            ['\u2192'] = 0xAE, // →
            ['\u2194'] = 0xAB, // ↔
            ['\u21D0'] = 0xDC, // ⇐
            ['\u21D2'] = 0xDE, // ⇒
            ['\u21D4'] = 0xDB, // ⇔
            ['\u2208'] = 0xCE, // ∈
            ['\u2209'] = 0xCF, // ∉
            ['\u2282'] = 0xCC, // ⊂
            ['\u2283'] = 0xC9, // ⊃
            ['\u2286'] = 0xCD, // ⊆
            ['\u2287'] = 0xCA, // ⊇
            ['\u222A'] = 0xC8, // ∪
            ['\u2229'] = 0xC7, // ∩
            ['\u2200'] = 0x22, // ∀
            ['\u2203'] = 0x24, // ∃
            ['\u2202'] = 0xB6, // ∂
            ['\u2207'] = 0xD1, // ∇
            ['\u22C5'] = 0xD7, // ⋅
            ['\u00AC'] = 0xD8, // ¬
            ['\u2227'] = 0xD9, // ∧
            ['\u2228'] = 0xDA, // ∨
            ['\u2211'] = 0xE5, // ∑
            ['\u220F'] = 0xD5, // ∏
            ['\u222B'] = 0xF2, // ∫
            ['\u2220'] = 0xD0, // ∠
            ['\u00B0'] = 0xB0, // °
            ['\u2218'] = 0xB0, // ∘
            ['\u22A5'] = 0x5E, // ⊥
            ['\u2245'] = 0x40, // ≅
            ['\u223C'] = 0x7E, // ∼
            ['\u221D'] = 0xB5, // ∝
            ['\u2234'] = 0x5C, // ∴
            ['\u2032'] = 0xA2, // ′
            ['\u2033'] = 0xB2, // ″
            ['\u221A'] = 0xD6, // √
            ['\u03B1'] = 0x61, // α
            ['\u03B2'] = 0x62, // β
            ['\u03B3'] = 0x67, // γ
            ['\u03B4'] = 0x64, // δ
            ['\u03B5'] = 0x65, // ε
            ['\u03B6'] = 0x7A, // ζ
            ['\u03B7'] = 0x68, // η
            ['\u03B8'] = 0x71, // θ
            ['\u03B9'] = 0x69, // ι
            ['\u03BA'] = 0x6B, // κ
            ['\u03BB'] = 0x6C, // λ
            ['\u03BC'] = 0x6D, // μ
            ['\u03BD'] = 0x6E, // ν
            ['\u03BE'] = 0x78, // ξ
            ['\u03C0'] = 0x70, // π
            ['\u03C1'] = 0x72, // ρ
            ['\u03C3'] = 0x73, // σ
            ['\u03C4'] = 0x74, // τ
            ['\u03C5'] = 0x75, // υ
            ['\u03C6'] = 0x66, // φ
            ['\u03C7'] = 0x63, // χ
            ['\u03C8'] = 0x79, // ψ
            ['\u03C9'] = 0x77, // ω
            ['\u0393'] = 0x47, // Γ
            ['\u0394'] = 0x44, // Δ
            ['\u0398'] = 0x51, // Θ
            ['\u039B'] = 0x4C, // Λ
            ['\u039E'] = 0x58, // Ξ
            ['\u03A0'] = 0x50, // Π
            ['\u03A3'] = 0x53, // Σ
            ['\u03A6'] = 0x46, // Φ
            ['\u03A8'] = 0x59, // Ψ
            ['\u03A9'] = 0x57, // Ω
        };

        public WmfRenderTarget(double widthPt, double heightPt)
        {
            _bboxW = (short)Math.Clamp(Math.Round(widthPt * UnitsPerPt), 1, short.MaxValue);
            _bboxH = (short)Math.Clamp(Math.Round(heightPt * UnitsPerPt), 1, short.MaxValue);

            AddRecord(0x0103, (ushort)8); // META_SETMAPMODE(MM_ANISOTROPIC)
            AddRecord(0x0102, (ushort)1); // META_SETBKMODE(TRANSPARENT)
            AddRecord(0x0107, (ushort)3); // META_SETSTRETCHBLTMODE(COLORONCOLOR)
            AddRecord(0x0209, (uint)0x00000000); // META_SETTEXTCOLOR(black)
            AddRecord(0x012E, (ushort)0x0018); // META_SETTEXTALIGN(TA_BASELINE | TA_LEFT)
            AddRecord(0x020B, (short)0, (short)0); // META_SETWINDOWORG(0, 0)
            AddRecord(0x020C, _bboxH, _bboxW); // META_SETWINDOWEXT(y, x)
        }

        private static short ToUnit(double pt) => (short)Math.Clamp(Math.Round(pt * UnitsPerPt), short.MinValue, short.MaxValue);

        private ushort AllocObject()
        {
            for (int i = 0; i < _objectSlots.Length; i++)
            {
                if (!_objectSlots[i])
                {
                    _objectSlots[i] = true;
                    _maxObjects = Math.Max(_maxObjects, i + 1);
                    return (ushort)i;
                }
            }
            throw new InvalidOperationException("WMF object table exhausted.");
        }

        private void FreeObject(ushort idx)
        {
            AddRecord(0x01F0, idx); // META_DELETEOBJECT
            if (idx < _objectSlots.Length)
                _objectSlots[idx] = false;
        }

        private void AddRecord(ushort func, params object[] args)
        {
            using var ms = new MemoryStream();
            using var bw = new BinaryWriter(ms, Encoding.ASCII, leaveOpen: true);
            bw.Write(0u); // placeholder RecordSize (in WORDs)
            bw.Write(func);
            foreach (var arg in args)
            {
                switch (arg)
                {
                    case byte b: bw.Write(b); break;
                    case short s: bw.Write(s); break;
                    case ushort us: bw.Write(us); break;
                    case int i: bw.Write(i); break;
                    case uint ui: bw.Write(ui); break;
                    case byte[] bytes: bw.Write(bytes); break;
                }
            }
            if ((ms.Length & 1) != 0)
                bw.Write((byte)0);

            var rec = ms.ToArray();
            uint words = (uint)(rec.Length / 2);
            BitConverter.GetBytes(words).CopyTo(rec, 0);
            _maxRecordWords = Math.Max(_maxRecordWords, (int)words);
            _records.Add(rec);
        }

        private ushort CreateAndSelectFont(string faceName, double fontSizePt, FontStyle style, byte charSet)
        {
            ushort idx = AllocObject();
            short lfHeight = (short)-Math.Max(1, Math.Round(fontSizePt * UnitsPerPt));
            short lfWeight = (style & FontStyle.Bold) != 0 ? (short)700 : (short)400;
            byte lfItalic = (style & FontStyle.Italic) != 0 ? (byte)1 : (byte)0;

            var fontBytes = new byte[50];
            BitConverter.GetBytes(lfHeight).CopyTo(fontBytes, 0);
            BitConverter.GetBytes(lfWeight).CopyTo(fontBytes, 8);
            fontBytes[10] = lfItalic;
            fontBytes[13] = charSet; // lfCharSet: 0=ANSI, 2=SYMBOL
            var faceAscii = Encoding.ASCII.GetBytes(faceName);
            Array.Copy(faceAscii, 0, fontBytes, 18, Math.Min(31, faceAscii.Length));

            AddRecord(0x02FB, fontBytes); // META_CREATEFONTINDIRECT
            AddRecord(0x012D, idx); // META_SELECTOBJECT
            return idx;
        }

        private void EmitExtTextOut(short x, short y, byte[] bytes)
        {
            if (bytes.Length == 0)
                return;
            AddRecord(0x0A32, y, x, (short)bytes.Length, (ushort)0, bytes);
        }

        public void DrawText(string text, double fontSizePt, string fontFamily, FontStyle style, float x, float baseline, double asc, double boxWidth, double boxHeight)
        {
            if (string.IsNullOrWhiteSpace(text))
                return;

            // Check if this is an operator/math string whose characters map cleanly to Symbol or ASCII
            if (text.Any(c => c > '\u00FF'))
            {
                if (TryMapToSymbolBytes(text, out var symBytes))
                {
                    ushort symIdx = CreateAndSelectFont("Symbol", fontSizePt, FontStyle.Regular, charSet: 2);
                    try
                    {
                        float drawX = CenterSymbolX(x, boxWidth, fontSizePt, symBytes);
                        EmitExtTextOut(ToUnit(drawX), ToUnit(baseline), symBytes);
                    }
                    finally
                    {
                        FreeObject(symIdx);
                    }
                    return;
                }

                // Fallback for Bangla or arbitrary Unicode > 0xFF: 6x supersampled anti-aliased DIB via META_DIBSTRETCHBLT
                EmitDibTextBitmap(text, fontSizePt, fontFamily, style, x, baseline, asc, boxWidth, boxHeight);
                return;
            }

            bool isSymbolFace = string.Equals(fontFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase)
                && text.Trim().Length > 0
                && text.Trim().All(c => SymbolCharMap.ContainsKey(c) || c == ' ');
            string wmfFace = isSymbolFace ? "Symbol" : (string.Equals(fontFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase) ? "Times New Roman" : fontFamily);
            byte charSet = isSymbolFace ? (byte)2 : (byte)0;
            byte[] asciiBytes = isSymbolFace
                ? text.Select(c => SymbolCharMap.TryGetValue(c, out byte b) ? b : (byte)' ').ToArray()
                : Encoding.Latin1.GetBytes(text);

            ushort fontIdx = CreateAndSelectFont(wmfFace, fontSizePt, isSymbolFace ? FontStyle.Regular : style, charSet);
            try
            {
                float drawX = isSymbolFace ? CenterSymbolX(x, boxWidth, fontSizePt, asciiBytes) : x;
                EmitExtTextOut(ToUnit(drawX), ToUnit(baseline), asciiBytes);
            }
            finally
            {
                FreeObject(fontIdx);
            }
        }

        private static float CenterSymbolX(float x, double boxWidth, double fontSizePt, byte[] symBytes)
        {
            if (boxWidth <= 0 || symBytes.Length == 0)
                return x;

            // Measure the Symbol PUA glyphs at fontSizePt so Symbol operators (=, -) sit centered in their Cambria Math box
            using var mb = new Bitmap(1, 1);
            mb.SetResolution(96f, 96f);
            using var mg = Graphics.FromImage(mb);
            mg.PageUnit = GraphicsUnit.Point;
            using var symFont = new Font("Symbol", (float)fontSizePt, FontStyle.Regular, GraphicsUnit.Point);
            using var fmt = new StringFormat(StringFormat.GenericTypographic)
            {
                FormatFlags = StringFormatFlags.MeasureTrailingSpaces
            };
            var chars = symBytes.Select(b => b == (byte)' ' ? ' ' : (char)(0xF000 + b)).ToArray();
            var sz = mg.MeasureString(new string(chars), symFont, PointF.Empty, fmt);
            return (float)(x + Math.Max(0, (boxWidth - sz.Width) * 0.5));
        }

        private static bool TryMapToSymbolBytes(string text, out byte[] bytes)
        {
            var list = new List<byte>(text.Length);
            foreach (char c in text)
            {
                if (c == ' ')
                {
                    list.Add((byte)' ');
                }
                else if (SymbolCharMap.TryGetValue(c, out byte sym))
                {
                    list.Add(sym);
                }
                else
                {
                    bytes = [];
                    return false;
                }
            }
            bytes = [.. list];
            return true;
        }

        private void EmitDibTextBitmap(string text, double fontSizePt, string fontFamily, FontStyle style, float x, float baseline, double asc, double boxWidth, double boxHeight)
        {
            const float scale = 3.0f; // 288 DPI equivalent: 4x smaller WMF while keeping anti-aliased Bangla smooth
            double dibWidthPt = Math.Max(2.0, boxWidth);
            double dibHeightPt = Math.Max(4.0, boxHeight);

            int pxW = Math.Max(2, (int)Math.Ceiling(dibWidthPt * (96.0 / 72.0) * scale));
            int pxH = Math.Max(2, (int)Math.Ceiling(dibHeightPt * (96.0 / 72.0) * scale));

            using var bmp = new Bitmap(pxW, pxH, PixelFormat.Format24bppRgb);
            bmp.SetResolution(96f, 96f);
            using (var g = Graphics.FromImage(bmp))
            {
                g.PageUnit = GraphicsUnit.Point;
                g.SmoothingMode = SmoothingMode.AntiAlias;
                g.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;
                g.Clear(Color.White);
                g.ScaleTransform(scale, scale);

                using var drawFont = new Font(fontFamily, (float)fontSizePt, style, GraphicsUnit.Point);
                using var drawFmt = new StringFormat(StringFormat.GenericTypographic)
                {
                    FormatFlags = StringFormatFlags.MeasureTrailingSpaces
                };
                g.DrawString(text, drawFont, Brushes.Black, 0f, 0f, drawFmt);
            }

            int dibStride = (pxW * 3 + 3) & ~3;
            int imageBytes = dibStride * pxH;
            var dib = new byte[40 + imageBytes];

            // BITMAPINFOHEADER (40 bytes, bottom-up 24bpp BI_RGB)
            BitConverter.GetBytes(40u).CopyTo(dib, 0);
            BitConverter.GetBytes(pxW).CopyTo(dib, 4);
            BitConverter.GetBytes(pxH).CopyTo(dib, 8);
            BitConverter.GetBytes((ushort)1).CopyTo(dib, 12);
            BitConverter.GetBytes((ushort)24).CopyTo(dib, 14);
            BitConverter.GetBytes(0u).CopyTo(dib, 16);
            BitConverter.GetBytes((uint)imageBytes).CopyTo(dib, 20);

            var bmpData = bmp.LockBits(new Rectangle(0, 0, pxW, pxH), ImageLockMode.ReadOnly, PixelFormat.Format24bppRgb);
            try
            {
                int rowCopyBytes = pxW * 3;
                for (int row = 0; row < pxH; row++)
                {
                    int srcRow = pxH - 1 - row; // bottom-up DIB order
                    IntPtr srcPtr = IntPtr.Add(bmpData.Scan0, srcRow * bmpData.Stride);
                    System.Runtime.InteropServices.Marshal.Copy(srcPtr, dib, 40 + row * dibStride, rowCopyBytes);
                }
            }
            finally
            {
                bmp.UnlockBits(bmpData);
            }

            // META_DIBSTRETCHBLT (0x0B41): dwRop, srcH, srcW, ySrc, xSrc, destH, destW, yDest, xDest, DIB
            AddRecord(
                0x0B41,
                0x00CC0020u, // SRCCOPY
                (short)pxH,
                (short)pxW,
                (short)0,
                (short)0,
                ToUnit(dibHeightPt),
                ToUnit(dibWidthPt),
                ToUnit(baseline - asc),
                ToUnit(x),
                dib);
        }

        public void DrawLine(float x1, float y1, float x2, float y2, float thicknessPt)
        {
            ushort penIdx = AllocObject();
            short penW = (short)Math.Max(1, Math.Round(thicknessPt * UnitsPerPt));
            AddRecord(0x02FA, (ushort)0, penW, (short)0, (uint)0x00000000); // META_CREATEPENINDIRECT(PS_SOLID)
            AddRecord(0x012D, penIdx);
            try
            {
                AddRecord(0x0214, ToUnit(y1), ToUnit(x1)); // META_MOVETO(y, x)
                AddRecord(0x0213, ToUnit(y2), ToUnit(x2)); // META_LINETO(y, x)
            }
            finally
            {
                FreeObject(penIdx);
            }
        }

        public void DrawLines(PointF[] points, float thicknessPt)
        {
            if (points.Length < 2)
                return;
            ushort penIdx = AllocObject();
            short penW = (short)Math.Max(1, Math.Round(thicknessPt * UnitsPerPt));
            AddRecord(0x02FA, (ushort)0, penW, (short)0, (uint)0x00000000);
            AddRecord(0x012D, penIdx);
            try
            {
                AddRecord(0x0214, ToUnit(points[0].Y), ToUnit(points[0].X));
                for (int i = 1; i < points.Length; i++)
                    AddRecord(0x0213, ToUnit(points[i].Y), ToUnit(points[i].X));
            }
            finally
            {
                FreeObject(penIdx);
            }
        }

        public void DrawFenceDelim(string delim, double x, float width, float topY, float botY, float midY, float penWidthPt, double fontSizePt)
        {
            if (delim is "|" or "\u2016")
            {
                float cx = (float)x + width * 0.5f;
                DrawLine(cx, topY, cx, botY, penWidthPt);
                if (delim == "\u2016")
                    DrawLine(cx + 2.5f, topY, cx + 2.5f, botY, penWidthPt);
                return;
            }

            byte topCh, midCh, botCh;
            switch (delim)
            {
                case "(": topCh = 0xE6; midCh = 0xE7; botCh = 0xE8; break;
                case ")": topCh = 0xF6; midCh = 0xF7; botCh = 0xF8; break;
                case "[": topCh = 0xE9; midCh = 0xEA; botCh = 0xEB; break;
                case "]": topCh = 0xF9; midCh = 0xFA; botCh = 0xFB; break;
                case "{": topCh = 0xEC; midCh = 0xED; botCh = 0xEE; break;
                case "}": topCh = 0xFC; midCh = 0xFD; botCh = 0xFE; break;
                default:
                    // Fallback line brackets for < > or unknown delimiters
                    DrawLine((float)(x + width * 0.5), topY, (float)(x + width * 0.5), botY, penWidthPt);
                    return;
            }

            float span = botY - topY;
            if (span <= fontSizePt * 1.35f && delim is "(" or ")" or "[" or "]" or "{" or "}")
            {
                ushort idx = CreateAndSelectFont("Times New Roman", fontSizePt, FontStyle.Regular, charSet: 0);
                try
                {
                    float glyphX = (float)(x + Math.Max(0, (width - fontSizePt * 0.35) * 0.5));
                    float glyphBaseline = midY + (float)(fontSizePt * 0.32);
                    EmitExtTextOut(ToUnit(glyphX), ToUnit(glyphBaseline), [(byte)delim[0]]);
                }
                finally
                {
                    FreeObject(idx);
                }
                return;
            }

            ushort symIdx = CreateAndSelectFont("Symbol", fontSizePt, FontStyle.Regular, charSet: 2);
            try
            {
                // Center the ~0.38*em Symbol piece inside the allocated delimiter width
                float pieceX = (float)(x + Math.Max(0, (width - fontSizePt * 0.38) * 0.5));
                short px = ToUnit(pieceX);

                // In Symbol font at fontPt, top/bot/stem pieces each span roughly 1.0*fontPt above baseline
                float topBaseline = topY + (float)(fontSizePt * 0.92);
                float botBaseline = botY - (float)(fontSizePt * 0.08);
                EmitExtTextOut(px, ToUnit(topBaseline), [topCh]);
                EmitExtTextOut(px, ToUnit(botBaseline), [botCh]);

                if (delim is "{" or "}")
                {
                    // Curly braces have top hook (topCh), middle cusp (midCh), bottom hook (botCh), and extender 0xEF
                    float midBaseline = midY + (float)(fontSizePt * 0.42);
                    EmitExtTextOut(px, ToUnit(midBaseline), [midCh]);
                    float step = (float)(fontSizePt * 0.65);
                    for (float y = topBaseline + step; y < midBaseline - fontSizePt * 0.25f; y += step)
                        EmitExtTextOut(px, ToUnit(y), [0xEF]);
                    for (float y = midBaseline + step; y < botBaseline - fontSizePt * 0.25f; y += step)
                        EmitExtTextOut(px, ToUnit(y), [0xEF]);
                }
                else
                {
                    float spanMid = botBaseline - topBaseline;
                    if (spanMid > fontSizePt * 1.05f)
                    {
                        int count = Math.Max(1, (int)Math.Ceiling(spanMid / (fontSizePt * 0.85f)) - 1);
                        float step = spanMid / (count + 1);
                        for (int i = 1; i <= count; i++)
                            EmitExtTextOut(px, ToUnit(topBaseline + step * i), [midCh]);
                    }
                }
            }
            finally
            {
                FreeObject(symIdx);
            }
        }

        public byte[] Build()
        {
            // Append META_EOF (3 words, func=0x0000)
            var eof = new byte[] { 3, 0, 0, 0, 0, 0 };
            _maxRecordWords = Math.Max(_maxRecordWords, 3);

            int bodyBytes = _records.Sum(r => r.Length) + eof.Length;
            uint totalWords = (uint)((18 + bodyBytes) / 2);

            using var ms = new MemoryStream(22 + 18 + bodyBytes);
            using var bw = new BinaryWriter(ms, Encoding.ASCII, leaveOpen: true);

            // 22-byte Aldus Placeable Metafile header
            bw.Write(0x9AC6CDD7u);
            bw.Write((ushort)0);
            bw.Write((short)0);
            bw.Write((short)0);
            bw.Write(_bboxW);
            bw.Write(_bboxH);
            bw.Write((ushort)InchUnits);
            bw.Write(0u);
            bw.Flush();

            var hdr = ms.ToArray();
            ushort checksum = 0;
            for (int i = 0; i < 20; i += 2)
                checksum ^= BitConverter.ToUInt16(hdr, i);
            bw.Write(checksum);

            // 18-byte standard WMF header
            bw.Write((ushort)1); // mtType: memory metafile
            bw.Write((ushort)9); // mtHeaderSize in words
            bw.Write((ushort)0x0300); // mtVersion 3.0
            bw.Write(totalWords);
            bw.Write((ushort)Math.Max(1, _maxObjects));
            bw.Write((uint)_maxRecordWords);
            bw.Write((ushort)0); // mtNoParameters

            foreach (var rec in _records)
                bw.Write(rec);
            bw.Write(eof);
            bw.Flush();
            return ms.ToArray();
        }
    }

    private sealed record LayoutBox(
        double Width,
        double Ascent,
        double Descent,
        Action<IRenderTarget, float, float> Draw)
    {
        public double Height => Ascent + Descent;
    }

    private const double OuterPadPt = 2.5;

    private static (LayoutBox Box, double WidthPt, double HeightPt) MeasureRoot(
        MathNode node,
        double baseFontPt)
    {
        using var measureBmp = new Bitmap(1, 1);
        measureBmp.SetResolution(96f, 96f);
        using var measureG = Graphics.FromImage(measureBmp);
        measureG.PageUnit = GraphicsUnit.Point;
        measureG.TextRenderingHint = TextRenderingHint.AntiAliasGridFit;

        var box = Measure(measureG, node, baseFontPt);
        double rightOverhangPt = Math.Max(1.5, baseFontPt * 0.14);
        double widthPt = Math.Max(10.0, box.Width + OuterPadPt * 2 + rightOverhangPt);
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

        box.Draw(new GdiRenderTarget(g), (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));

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

            box.Draw(new GdiRenderTarget(g), (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));
        }
        finally
        {
            refG.ReleaseHdc(hdc);
        }

        return new RenderedEmf(ms.ToArray(), widthPt, heightPt);
    }

    public static RenderedWmf RenderWmf(MathNode node, double baseFontPt = 12.0)
    {
        var (box, widthPt, heightPt) = MeasureRoot(node, baseFontPt);
        var wmf = new WmfRenderTarget(widthPt, heightPt);
        box.Draw(wmf, (float)OuterPadPt, (float)(OuterPadPt + box.Ascent));
        return new RenderedWmf(wmf.Build(), widthPt, heightPt, OuterPadPt + box.Descent);
    }

    private static LayoutBox Measure(Graphics g, MathNode node, double fontSizePt)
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
                        boxes.Add(MeasureText(g, sym, unaryOp.FontSizePt ?? fontSizePt, unaryOp.FontFamily ?? "Cambria Math", FontStyle.Regular));
                    }
                    else
                    {
                        boxes.Add(Measure(g, child, fontSizePt));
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
                        gr.DrawLine(x + 1f, barY, (float)(x + w - 1f), barY, (float)Math.Max(0.7, fontSizePt * 0.06));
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
                    gr.DrawLines([
                        new PointF(leftX, (topY + botY) * 0.55f),
                        new PointF(kneeX, botY),
                        new PointF(topX, topY),
                        new PointF((float)(x + w - 1), topY)
                    ], (float)Math.Max(0.7, fontSizePt * 0.06));
                    if (idx is not null)
                        idx.Draw(gr, x, (float)(topY + idx.Ascent * 0.6));
                    body.Draw(gr, topX + 1.5f, baseline);
                });
            }

            case MathScriptNode scr:
            {
                var baseBox = Measure(g, scr.Base, fontSizePt);
                double subPt = Math.Max(6.0, fontSizePt * 0.65);
                var sup = scr.Superscript is not null ? Measure(g, scr.Superscript, subPt) : null;
                var sub = scr.Subscript is not null ? Measure(g, scr.Subscript, subPt) : null;
                double scrW = Math.Max(sup?.Width ?? 0, sub?.Width ?? 0);
                double w = baseBox.Width + scrW + 1.0;
                double asc = Math.Max(baseBox.Ascent, sup is not null ? baseBox.Ascent * 0.38 + sup.Height : 0);
                double desc = Math.Max(baseBox.Descent, sub is not null ? sub.Ascent * 0.48 + sub.Descent : 0);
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
                var inner = Measure(g, fence.Content, fontSizePt);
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
                    float penW = (float)Math.Max(0.85, fontSizePt * 0.07);
                    gr.DrawFenceDelim(fence.OpenDelimiter, x + outerPad, (float)delimW, topY, botY, midY, penW, fontSizePt);
                    inner.Draw(gr, (float)(x + outerPad + delimW + innerPad), baseline);
                    gr.DrawFenceDelim(fence.CloseDelimiter, (float)(x + outerPad + delimW + innerPad * 2 + inner.Width), (float)delimW, topY, botY, midY, penW, fontSizePt);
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
                double limPt = Math.Max(6.0, fontSizePt * 0.6);
                var upBox = op.UpperLimit is not null ? Measure(g, op.UpperLimit, limPt) : null;
                var loBox = op.LowerLimit is not null ? Measure(g, op.LowerLimit, limPt) : null;
                var body = op.Body is not null ? Measure(g, op.Body, fontSizePt) : null;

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
                        var cellBox = Measure(g, mat.Rows[r][c], cellPt);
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
                var baseBox = Measure(g, acc.Base, fontSizePt);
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
                var markBox = MeasureText(g, mark, fontSizePt * 0.7, "Cambria Math", FontStyle.Regular);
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
                return MeasureText(g, id.Text, id.FontSizePt ?? fontSizePt, id.FontFamily ?? "Times New Roman", st);
            }

            case MathNumberNode num:
                return MeasureText(g, num.Text, num.FontSizePt ?? fontSizePt, num.FontFamily ?? "Times New Roman", FontStyle.Regular);

            case MathOperatorNode op:
            {
                string opText = op.Text == "-" ? "\u2212" : op.Text;
                return MeasureText(g, $" {opText} ", op.FontSizePt ?? fontSizePt, op.FontFamily ?? "Cambria Math", FontStyle.Regular);
            }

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

    private static double GetSiblingGap(MathNode prev, MathNode next, double fontSizePt)
    {
        if (prev is (MathIdentifierNode { Variant: MathVariant.Normal, Text.Length: > 1 } or MathTextNode) &&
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

    private static readonly Lazy<HashSet<string>> InstalledFontFamilies = new(() =>
    {
        using var collection = new InstalledFontCollection();
        return collection.Families.Select(f => f.Name).ToHashSet(StringComparer.OrdinalIgnoreCase);
    });

    private static string ResolveFontFamily(string? fontFamily, string text)
    {
        bool hasBangla = text.Any(c => c is >= '\u0980' and <= '\u09FF');
        if (hasBangla &&
            (string.IsNullOrWhiteSpace(fontFamily) ||
             string.Equals(fontFamily, "Times New Roman", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(fontFamily, "Cambria Math", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(fontFamily, "Calibri", StringComparison.OrdinalIgnoreCase) ||
             string.Equals(fontFamily, "Arial", StringComparison.OrdinalIgnoreCase)))
        {
            return "Nirmala UI";
        }

        string candidate = string.IsNullOrWhiteSpace(fontFamily) ? "Times New Roman" : fontFamily.Trim();
        var installed = InstalledFontFamilies.Value;
        if (installed.Contains(candidate))
            return candidate;

        foreach (string suffix in new[] { " Normal", " Regular", " Bold", " Italic" })
        {
            if (candidate.EndsWith(suffix, StringComparison.OrdinalIgnoreCase))
            {
                string stripped = candidate[..^suffix.Length].TrimEnd();
                if (installed.Contains(stripped))
                    return stripped;
            }
        }

        return hasBangla ? "Nirmala UI" : "Times New Roman";
    }

    private static LayoutBox MeasureText(
        Graphics g,
        string text,
        double fontSizePt,
        string fontFamily,
        FontStyle style)
    {
        if (string.IsNullOrEmpty(text))
            return new LayoutBox(2.0, fontSizePt * 0.8, fontSizePt * 0.2, (_, _, _) => { });

        fontFamily = ResolveFontFamily(fontFamily, text);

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
            : 0.3;
        double boxW = Math.Max(2.0, size.Width + extraPad);
        double boxH = asc + desc;
        return new LayoutBox(boxW, asc, desc, (target, x, baseline) =>
        {
            target.DrawText(text, fontSizePt, fontFamily, style, x, baseline, asc, boxW, boxH);
        });
    }
}
