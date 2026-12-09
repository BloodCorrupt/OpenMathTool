using System.Drawing;
using System.Drawing.Drawing2D;
using System.Runtime.InteropServices;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Generates crisp GDI+ icons for Word 2007-365 RibbonX getImage callbacks
/// and marshals them to OLE IPictureDisp without requiring stdole.dll PIAs.
/// </summary>
public static class RibbonImageProvider
{
    private static readonly Guid IID_IPictureDisp = new("7BF80981-BF32-101A-8BBB-00AA00300CAB");

    [StructLayout(LayoutKind.Sequential)]
    private struct PICTDESC_BITMAP
    {
        public int cbSizeOfStruct;
        public int picType;
        public IntPtr hbitmap;
        public IntPtr hpal;
    }

    [DllImport("oleaut32.dll", PreserveSig = false)]
    private static extern void OleCreatePictureIndirect(
        ref PICTDESC_BITMAP pictdesc,
        ref Guid refiid,
        [MarshalAs(UnmanagedType.Bool)] bool fOwn,
        [MarshalAs(UnmanagedType.IDispatch)] out object ppvObj);

    public static object? GetPictureDispForControl(string controlId)
    {
        try
        {
            using var bmp = CreateIconBitmap(controlId);
            IntPtr hBitmap = bmp.GetHbitmap();
            var desc = new PICTDESC_BITMAP
            {
                cbSizeOfStruct = Marshal.SizeOf<PICTDESC_BITMAP>(),
                picType = 1, // PICTYPE_BITMAP
                hbitmap = hBitmap,
                hpal = IntPtr.Zero
            };

            Guid iid = IID_IPictureDisp;
            OleCreatePictureIndirect(ref desc, ref iid, true, out object pictureDisp);
            return pictureDisp;
        }
        catch
        {
            return null;
        }
    }

    private static Bitmap CreateIconBitmap(string controlId)
    {
        var bmp = new Bitmap(32, 32);
        using var g = Graphics.FromImage(bmp);
        g.SmoothingMode = SmoothingMode.AntiAlias;
        g.Clear(Color.Transparent);

        Color accent = Color.FromArgb(0x1E, 0x64, 0xC8);
        Color dark = Color.FromArgb(0x2B, 0x2B, 0x2B);
        Color green = Color.FromArgb(0x1D, 0x7A, 0x46);

        switch (controlId)
        {
            case "InsertInlineBtn":
                DrawBadge(g, accent, "x²");
                break;
            case "InsertDisplayBtn":
                DrawBadge(g, accent, "[x]");
                break;
            case "InsertRightNumBtn":
                DrawBadge(g, accent, "(1)");
                break;
            case "EditSelectedBtn":
                DrawBadge(g, green, "✎");
                break;
            case "InsertSymbolBtn":
                DrawBadge(g, dark, "Ω");
                break;
            case "InsertNumberBtn":
                DrawBadge(g, dark, "#1");
                break;
            case "InsertRefBtn":
                DrawBadge(g, dark, "↗");
                break;
            case "ChaptersBtn":
                DrawBadge(g, dark, "§");
                break;
            case "PrevEqBtn":
                DrawBadge(g, accent, "◀");
                break;
            case "NextEqBtn":
                DrawBadge(g, accent, "▶");
                break;
            case "PrefsBtn":
                DrawBadge(g, dark, "⚙");
                break;
            case "FormatEqBtn":
                DrawBadge(g, dark, "Aa");
                break;
            case "ScanConvertBtn":
            case "ConvertEquationsMenu":
            case "ConvertOmmlToMtSelBtn":
            case "ConvertOmmlToMtDocBtn":
            case "ConvertMtToOmmlSelBtn":
            case "ConvertMtToOmmlDocBtn":
                DrawBadge(g, green, "⇄");
                break;
            case "ExportEqBtn":
                DrawBadge(g, accent, "⤓");
                break;
            case "ToggleTexBtn":
                DrawBadge(g, green, "TeX");
                break;
            default:
                DrawBadge(g, accent, "∑");
                break;
        }

        return bmp;
    }

    private static void DrawBadge(Graphics g, Color color, string text)
    {
        using var bgBrush = new SolidBrush(Color.FromArgb(245, 248, 255));
        using var borderPen = new Pen(color, 1.8f);
        using var textBrush = new SolidBrush(color);

        g.FillRectangle(bgBrush, 2, 2, 28, 28);
        g.DrawRectangle(borderPen, 2, 2, 28, 28);

        float fontSize = text.Length >= 3 ? 8.5f : (text.Length == 2 ? 10.5f : 13f);
        using var font = new Font("Segoe UI", fontSize, FontStyle.Bold);
        var sf = new StringFormat { Alignment = StringAlignment.Center, LineAlignment = StringAlignment.Center };
        g.DrawString(text, font, textBrush, new RectangleF(2, 2, 28, 28), sf);
    }
}
