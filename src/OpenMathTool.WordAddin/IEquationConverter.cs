namespace OpenMathTool.WordAddin;

/// <summary>
/// Target format for equation conversion.
/// </summary>
public enum ConversionDirection
{
    MathTypeToOmml,
    OmmlToMathTypeOle,
    OmmlToMathTypeSvg
}

/// <summary>
/// Placement mode when inserting an equation into Word.
/// </summary>
public enum EquationPlacement
{
    Inline,
    Display,
    RightNumbered
}

/// <summary>
/// Abstraction over equation format conversions (backed by OpenMathTool.Core).
/// </summary>
public interface IEquationConverter
{
    string ConvertMtefBytesToOmml(byte[] mtefBytes);
    string ConvertSvgToOmml(string svgContent);
    string ConvertOmmlToSvg(string ommlXml);
    byte[] ConvertOmmlToMtefBytes(string ommlXml);
    string ConvertLatexToOmml(string latex);
    string ConvertOmmlToLatex(string ommlXml);
    string ConvertOmmlToMathMl(string ommlXml);
    string ConvertOmmlToMathTypeOleFlatOpc(string ommlOrFlatOpcXml);
}
