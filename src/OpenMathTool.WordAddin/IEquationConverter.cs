namespace OpenMathTool.WordAddin;

/// <summary>
/// Target format for equation conversion.
/// </summary>
public enum ConversionDirection
{
    MathTypeToOmml,
    OmmlToMathTypeSvg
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
}
