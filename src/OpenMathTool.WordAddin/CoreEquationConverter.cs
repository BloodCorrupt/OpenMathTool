using OpenMathTool.Core.Converters;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Implements <see cref="IEquationConverter"/> using OpenMathTool.Core's
/// MTEF, OMML, LaTeX, MathML, and SVG-MathType converters.
/// </summary>
public sealed class CoreEquationConverter : IEquationConverter
{
    public string ConvertMtefBytesToOmml(byte[] mtefBytes)
    {
        var ast = MtefConverter.FromBytes(mtefBytes);
        return OmmlConverter.ToOmml(ast);
    }

    public string ConvertSvgToOmml(string svgContent)
    {
        var ast = SvgMathConverter.FromSvg(svgContent);
        return OmmlConverter.ToOmml(ast);
    }

    public string ConvertOmmlToSvg(string ommlXml)
    {
        var ast = OmmlConverter.FromOmml(ommlXml);
        return SvgMathConverter.ToSvg(ast, embedMetadata: true);
    }

    public byte[] ConvertOmmlToMtefBytes(string ommlXml)
    {
        var ast = OmmlConverter.FromOmml(ommlXml);
        return MtefConverter.ToBytes(ast, includeOleHeader: true);
    }

    public string ConvertLatexToOmml(string latex)
    {
        var ast = LatexConverter.FromLatex(latex);
        return OmmlConverter.ToOmml(ast);
    }

    public string ConvertOmmlToLatex(string ommlXml)
    {
        var ast = OmmlConverter.FromOmml(ommlXml);
        return LatexConverter.ToLatex(ast);
    }

    public string ConvertOmmlToMathMl(string ommlXml)
    {
        var ast = OmmlConverter.FromOmml(ommlXml);
        return MathMlConverter.ToMathMl(ast);
    }

    public string ConvertOmmlToMathTypeOleFlatOpc(string ommlOrFlatOpcXml)
    {
        string wrapped = FlatOpcPackageHelper.WrapOmmlForInsertXml(ommlOrFlatOpcXml);
        return AppLauncher.RunCliConvertXml("omml2mtef", wrapped);
    }
}
