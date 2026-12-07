namespace OpenMathTool.WordAddin;

/// <summary>
/// Scope for Scan &amp; Convert operations in Word.
/// </summary>
public enum ScanScope
{
    WholeDocument,
    SelectedSection
}

/// <summary>
/// Summary of equations found in a Word scope.
/// </summary>
public sealed record ScanSummary(
    int WordOmmlCount,
    int MathTypeOleCount,
    int SvgMathTypeCount)
{
    public int Total => WordOmmlCount + MathTypeOleCount + SvgMathTypeCount;
}

/// <summary>
/// Pure dynamic late-binding bridge to Microsoft Word 2007-365 COM objects (zero PIAs).
/// </summary>
public sealed class WordComBridge
{
    private const int WdInlineShapeEmbeddedOleObject = 1;
    private const int WdInlineShapePicture = 3;

    private readonly dynamic _application;
    private readonly IEquationConverter _converter;

    public WordComBridge(dynamic application, IEquationConverter converter)
    {
        _application = application ?? throw new ArgumentNullException(nameof(application));
        _converter = converter ?? throw new ArgumentNullException(nameof(converter));
    }

    public bool HasActiveDocument
    {
        get
        {
            try
            {
                return _application.Documents.Count > 0;
            }
            catch
            {
                return false;
            }
        }
    }

    /// <summary>
    /// Launches OpenMathTool.App.exe and inserts the resulting OMML equation at the current cursor.
    /// </summary>
    public bool InsertEquationFromApp()
    {
        if (!HasActiveDocument)
            return false;

        string? omml = AppLauncher.LaunchForNewEquation("omml");
        if (string.IsNullOrWhiteSpace(omml))
            return false;

        dynamic selection = _application.Selection;
        dynamic range = selection.Range;
        range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(omml));
        return true;
    }

    /// <summary>
    /// Auto-detects the selected equation (Word OMML, MathType OLE, or Embedded SVG-MathType),
    /// opens it in OpenMathTool.App.exe, and writes the edited equation back in-place.
    /// </summary>
    public bool EditSelectedEquation(out string statusMessage)
    {
        if (!HasActiveDocument)
        {
            statusMessage = "No active Word document.";
            return false;
        }

        dynamic selection = _application.Selection;
        dynamic range = selection.Range;

        // 1. Check Word OMML equations in selection
        try
        {
            dynamic omaths = range.OMaths;
            if ((int)omaths.Count > 0)
            {
                dynamic omath = omaths.Item(1);
                string flatOpc = (string)omath.Range.WordOpenXML;
                var elements = FlatOpcPackageHelper.ExtractOmmlElements(flatOpc);
                if (elements.Count > 0)
                {
                    string? updated = AppLauncher.LaunchForEdit(elements[0], "omml", "omml");
                    if (string.IsNullOrWhiteSpace(updated))
                    {
                        statusMessage = "Edit cancelled.";
                        return false;
                    }

                    omath.Range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(updated));
                    statusMessage = "Updated Word OMML equation.";
                    return true;
                }
            }
        }
        catch
        {
            // Fall through to InlineShapes detection
        }

        // 2. Check InlineShapes (MathType OLE or SVG-MathType)
        try
        {
            dynamic shapes = range.InlineShapes;
            if ((int)shapes.Count > 0)
            {
                dynamic shape = shapes.Item(1);
                int shapeType = (int)shape.Type;

                if (shapeType == WdInlineShapeEmbeddedOleObject)
                {
                    string? progId = null;
                    try { progId = (string)shape.OLEFormat.ProgID; } catch { }

                    if (FlatOpcPackageHelper.IsMathTypeProgId(progId))
                    {
                        string flatOpc = (string)shape.Range.WordOpenXML;
                        var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc)
                            .FirstOrDefault(d => d.Kind == EquationKind.MathTypeOle);

                        if (detected?.MtefBytes is null)
                        {
                            statusMessage = "Could not extract Equation Native stream from MathType OLE object.";
                            return false;
                        }

                        string? updatedOmml = AppLauncher.LaunchForEditBytes(detected.MtefBytes, "mtef", "omml");
                        if (string.IsNullOrWhiteSpace(updatedOmml))
                        {
                            statusMessage = "Edit cancelled.";
                            return false;
                        }

                        shape.Range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(updatedOmml));
                        statusMessage = "Updated MathType OLE equation to Word OMML.";
                        return true;
                    }
                }

                // Check for embedded SVG-MathType image
                string shapeXml = (string)shape.Range.WordOpenXML;
                var svgDetected = FlatOpcPackageHelper.ScanFlatOpc(shapeXml)
                    .FirstOrDefault(d => d.Kind == EquationKind.SvgMathType);
                if (svgDetected?.SvgContent is not null)
                {
                    string? updatedSvg = AppLauncher.LaunchForEdit(svgDetected.SvgContent, "svg", "svg");
                    if (string.IsNullOrWhiteSpace(updatedSvg))
                    {
                        statusMessage = "Edit cancelled.";
                        return false;
                    }

                    ReplaceInlineShapeWithSvg(shape, updatedSvg);
                    statusMessage = "Updated SVG-MathType equation.";
                    return true;
                }
            }
        }
        catch (Exception ex)
        {
            statusMessage = $"Error inspecting selection: {ex.Message}";
            return false;
        }

        statusMessage = "No Word OMML, MathType OLE, or SVG-MathType equation found in the current selection.";
        return false;
    }

    /// <summary>
    /// Scans either the whole document or the selected section and returns equation counts.
    /// </summary>
    public ScanSummary Scan(ScanScope scope)
    {
        if (!HasActiveDocument)
            return new ScanSummary(0, 0, 0);

        dynamic targetRange = GetScopeRange(scope);
        string flatOpc = (string)targetRange.WordOpenXML;
        var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc);

        return new ScanSummary(
            detected.Count(d => d.Kind == EquationKind.WordOmml),
            detected.Count(d => d.Kind == EquationKind.MathTypeOle),
            detected.Count(d => d.Kind == EquationKind.SvgMathType));
    }

    /// <summary>
    /// Converts equations in the specified scope in-place.
    /// Returns the number of equations converted.
    /// </summary>
    public int ConvertEquations(ScanScope scope, ConversionDirection direction, bool includeOle, bool includeSvg, bool includeOmml)
    {
        if (!HasActiveDocument)
            return 0;

        dynamic targetRange = GetScopeRange(scope);
        int converted = 0;

        if (direction == ConversionDirection.MathTypeToOmml)
        {
            // Iterate InlineShapes backwards so replacing shapes does not invalidate indices
            dynamic shapes = targetRange.InlineShapes;
            int count = (int)shapes.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic shape = shapes.Item(i);
                int shapeType = (int)shape.Type;

                if (includeOle && shapeType == WdInlineShapeEmbeddedOleObject)
                {
                    string? progId = null;
                    try { progId = (string)shape.OLEFormat.ProgID; } catch { }

                    if (FlatOpcPackageHelper.IsMathTypeProgId(progId))
                    {
                        string flatOpc = (string)shape.Range.WordOpenXML;
                        var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc)
                            .FirstOrDefault(d => d.Kind == EquationKind.MathTypeOle);

                        if (detected?.MtefBytes is not null)
                        {
                            string omml = _converter.ConvertMtefBytesToOmml(detected.MtefBytes);
                            shape.Range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(omml));
                            converted++;
                            continue;
                        }
                    }
                }

                if (includeSvg && (shapeType == WdInlineShapePicture || shapeType != WdInlineShapeEmbeddedOleObject))
                {
                    string flatOpc = (string)shape.Range.WordOpenXML;
                    var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc)
                        .FirstOrDefault(d => d.Kind == EquationKind.SvgMathType);

                    if (detected?.SvgContent is not null)
                    {
                        string omml = _converter.ConvertSvgToOmml(detected.SvgContent);
                        shape.Range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(omml));
                        converted++;
                    }
                }
            }
        }
        else if (direction == ConversionDirection.OmmlToMathTypeSvg && includeOmml)
        {
            dynamic omaths = targetRange.OMaths;
            int count = (int)omaths.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic omath = omaths.Item(i);
                string flatOpc = (string)omath.Range.WordOpenXML;
                var elements = FlatOpcPackageHelper.ExtractOmmlElements(flatOpc);
                if (elements.Count == 0)
                    continue;

                string svg = _converter.ConvertOmmlToSvg(elements[0]);
                dynamic eqRange = omath.Range;
                eqRange.Delete();
                InsertSvgAtRange(eqRange, svg);
                converted++;
            }
        }

        return converted;
    }

    private dynamic GetScopeRange(ScanScope scope)
    {
        if (scope == ScanScope.WholeDocument)
            return _application.ActiveDocument.Content;

        dynamic selection = _application.Selection;
        return selection.Range;
    }

    private static void ReplaceInlineShapeWithSvg(dynamic shape, string svgContent)
    {
        dynamic range = shape.Range;
        shape.Delete();
        InsertSvgAtRange(range, svgContent);
    }

    private static void InsertSvgAtRange(dynamic range, string svgContent)
    {
        string tempSvg = Path.Combine(Path.GetTempPath(), $"omt_eq_{Guid.NewGuid():N}.svg");
        try
        {
            File.WriteAllText(tempSvg, svgContent);
            range.InlineShapes.AddPicture(tempSvg, false, true);
        }
        finally
        {
            try
            {
                if (File.Exists(tempSvg))
                    File.Delete(tempSvg);
            }
            catch
            {
                // Ignore temp file cleanup errors
            }
        }
    }
}
