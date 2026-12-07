using OpenMathTool.App.Models;

namespace OpenMathTool.App.Services;

public interface IMathEngineService
{
    string ToLatex(RowNode root);
    RowNode FromLatex(string latex);

    string ToMathMl(RowNode root);
    RowNode FromMathMl(string mathMl);

    string ToOmml(RowNode root);
    RowNode FromOmml(string omml);

    string ToSvg(RowNode root, bool darkTheme = false);
    RowNode FromSvg(string svg);

    byte[] ToMtef(RowNode root);
    RowNode FromMtef(byte[] mtefBytes);

    RowNode LoadFile(string path);
    void SaveFile(string path, RowNode root, string? formatOverride = null);
}
