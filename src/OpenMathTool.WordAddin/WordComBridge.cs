using System.Xml.Linq;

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
/// Settings for equation numbering and preferences.
/// </summary>
public sealed class EquationNumberingOptions
{
    public int ChapterNumber { get; set; } = 1;
    public int SectionNumber { get; set; } = 1;
    public int NextEquationNumber { get; set; } = 1;
    public bool IncludeChapter { get; set; } = true;
    public bool IncludeSection { get; set; }
    public string DefaultFontFamily { get; set; } = "Cambria Math";
    public double DefaultFontSizePt { get; set; } = 11.0;

    public string FormatNextNumber(bool increment = true)
    {
        int n = NextEquationNumber;
        if (increment)
            NextEquationNumber++;

        if (IncludeChapter && IncludeSection)
            return $"({ChapterNumber}.{SectionNumber}.{n})";
        if (IncludeChapter)
            return $"({ChapterNumber}.{n})";
        return $"({n})";
    }
}

/// <summary>
/// Pure dynamic late-binding bridge to Microsoft Word 2007-365 COM objects (zero PIAs).
/// </summary>
public sealed class WordComBridge
{
    private const int WdInlineShapeEmbeddedOleObject = 1;
    private const int WdInlineShapePicture = 3;
    private const int WdAlignParagraphCenter = 1;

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
    public bool InsertEquationFromApp(
        EquationPlacement placement = EquationPlacement.Inline,
        EquationNumberingOptions? numbering = null)
    {
        if (!HasActiveDocument)
            return false;

        string? omml = AppLauncher.LaunchForNewEquation("omml");
        if (string.IsNullOrWhiteSpace(omml))
            return false;

        dynamic selection = _application.Selection;
        dynamic range = selection.Range;

        if (placement == EquationPlacement.Inline)
        {
            range.InsertXML(FlatOpcPackageHelper.WrapOmmlForInsertXml(omml));
            return true;
        }

        if (placement == EquationPlacement.Display)
        {
            string displayXml = WrapDisplayOmml(omml);
            range.InsertXML(displayXml);
            try { range.ParagraphFormat.Alignment = WdAlignParagraphCenter; } catch { }
            return true;
        }

        // RightNumbered: insert equation + right-aligned number
        string eqNum = (numbering ?? new EquationNumberingOptions()).FormatNextNumber();
        range.InsertXML(WrapDisplayOmml(omml));
        try
        {
            range.Collapse(0); // wdCollapseEnd
            range.InsertAfter($"\t{eqNum}");
        }
        catch
        {
            // Fallback if Collapse/InsertAfter is unavailable on test doubles
        }
        return true;
    }

    /// <summary>
    /// Inserts a Unicode math symbol at the current cursor.
    /// </summary>
    public bool InsertSymbol(string symbol)
    {
        if (!HasActiveDocument || string.IsNullOrEmpty(symbol))
            return false;

        dynamic selection = _application.Selection;
        selection.TypeText(symbol);
        return true;
    }

    /// <summary>
    /// Inserts the next sequential equation number at the current cursor.
    /// </summary>
    public string? InsertEquationNumber(EquationNumberingOptions options)
    {
        if (!HasActiveDocument)
            return null;

        string numberText = options.FormatNextNumber();
        dynamic selection = _application.Selection;
        selection.TypeText(numberText);
        return numberText;
    }

    /// <summary>
    /// Inserts a cross-reference text to an equation number at the current cursor.
    /// </summary>
    public bool InsertEquationReference(string eqNumberText)
    {
        if (!HasActiveDocument || string.IsNullOrWhiteSpace(eqNumberText))
            return false;

        dynamic selection = _application.Selection;
        selection.TypeText(eqNumberText);
        return true;
    }

    /// <summary>
    /// Navigates to the previous or next Word OMML equation relative to the current selection.
    /// </summary>
    public bool NavigateEquation(bool forward)
    {
        if (!HasActiveDocument)
            return false;

        dynamic doc = _application.ActiveDocument;
        dynamic omaths = doc.Content.OMaths;
        int count = (int)omaths.Count;
        if (count == 0)
            return false;

        int cursorStart = (int)_application.Selection.Range.Start;
        dynamic? target = null;

        if (forward)
        {
            for (int i = 1; i <= count; i++)
            {
                dynamic eq = omaths.Item(i);
                if ((int)eq.Range.Start > cursorStart)
                {
                    target = eq;
                    break;
                }
            }
            target ??= omaths.Item(1);
        }
        else
        {
            for (int i = count; i >= 1; i--)
            {
                dynamic eq = omaths.Item(i);
                if ((int)eq.Range.Start < cursorStart)
                {
                    target = eq;
                    break;
                }
            }
            target ??= omaths.Item(count);
        }

        target.Range.Select();
        return true;
    }

    /// <summary>
    /// Toggles the current selection between $...$/$$...$$ LaTeX text and a Word OMML equation.
    /// </summary>
    public bool ToggleTex(out string statusMessage)
    {
        if (!HasActiveDocument)
        {
            statusMessage = "No active Word document.";
            return false;
        }

        dynamic range = _application.Selection.Range;

        // 1. If selection contains an OMML equation, convert it to $...$ TeX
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
                    string latex = _converter.ConvertOmmlToLatex(elements[0]);
                    dynamic eqRange = omath.Range;
                    eqRange.Delete();
                    eqRange.Text = $"${latex}$";
                    statusMessage = "Converted OMML equation to TeX.";
                    return true;
                }
            }
        }
        catch
        {
            // Fall through to TeX -> OMML
        }

        // 2. Otherwise check selected text for $...$ or $$...$$
        string selectedText = ((string?)range.Text ?? string.Empty).Trim();
        if (string.IsNullOrWhiteSpace(selectedText))
        {
            statusMessage = "Select an OMML equation or $...$ / $$...$$ TeX text.";
            return false;
        }

        bool isDisplay = selectedText.StartsWith("$$", StringComparison.Ordinal)
                      && selectedText.EndsWith("$$", StringComparison.Ordinal)
                      && selectedText.Length > 4;

        string innerLatex = selectedText;
        if (isDisplay)
        {
            innerLatex = selectedText[2..^2].Trim();
        }
        else if (selectedText.StartsWith('$') && selectedText.EndsWith('$') && selectedText.Length > 2)
        {
            innerLatex = selectedText[1..^1].Trim();
        }

        string omml = _converter.ConvertLatexToOmml(innerLatex);
        string xml = isDisplay ? WrapDisplayOmml(omml) : FlatOpcPackageHelper.WrapOmmlForInsertXml(omml);
        range.InsertXML(xml);
        statusMessage = "Converted TeX to Word OMML equation.";
        return true;
    }

    /// <summary>
    /// Exports all equations in the active document to the specified directory in svg, mml, tex, or omml format.
    /// </summary>
    public int ExportEquations(string outputDirectory, string format)
    {
        if (!HasActiveDocument)
            return 0;

        Directory.CreateDirectory(outputDirectory);
        string flatOpc = (string)_application.ActiveDocument.Content.WordOpenXML;
        var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc);

        int exported = 0;
        string ext = format.ToLowerInvariant() switch
        {
            "svg" => "svg",
            "mml" or "mathml" => "mml",
            "tex" or "latex" => "tex",
            _ => "omml"
        };

        foreach (var eq in detected)
        {
            string? omml = eq.Kind switch
            {
                EquationKind.WordOmml => eq.OmmlXml,
                EquationKind.MathTypeOle when eq.MtefBytes is not null => _converter.ConvertMtefBytesToOmml(eq.MtefBytes),
                EquationKind.SvgMathType when eq.SvgContent is not null => _converter.ConvertSvgToOmml(eq.SvgContent),
                _ => null
            };

            if (string.IsNullOrWhiteSpace(omml))
                continue;

            string content = ext switch
            {
                "svg" => eq.SvgContent ?? _converter.ConvertOmmlToSvg(omml),
                "mml" => _converter.ConvertOmmlToMathMl(omml),
                "tex" => _converter.ConvertOmmlToLatex(omml),
                _ => omml
            };

            exported++;
            string filePath = Path.Combine(outputDirectory, $"equation_{exported:D3}.{ext}");
            File.WriteAllText(filePath, content);
        }

        return exported;
    }

    /// <summary>
    /// Applies font family and size to all OMML equations in the target scope.
    /// </summary>
    public int FormatEquations(ScanScope scope, string fontFamily, double fontSizePt)
    {
        if (!HasActiveDocument)
            return 0;

        dynamic targetRange = GetScopeRange(scope);
        dynamic omaths = targetRange.OMaths;
        int count = (int)omaths.Count;
        for (int i = 1; i <= count; i++)
        {
            dynamic eq = omaths.Item(i);
            eq.Range.Font.Name = fontFamily;
            eq.Range.Font.Size = (float)fontSizePt;
        }
        return count;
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
    /// Scans either the whole document (across all StoryRanges + NextStoryRange) or the selected section and returns equation counts.
    /// </summary>
    public ScanSummary Scan(ScanScope scope)
    {
        if (!HasActiveDocument)
            return new ScanSummary(0, 0, 0);

        int omml = 0;
        int ole = 0;
        int svg = 0;

        foreach (dynamic targetRange in GetScopeRanges(scope))
        {
            string flatOpc = (string)targetRange.WordOpenXML;
            var detected = FlatOpcPackageHelper.ScanFlatOpc(flatOpc);
            omml += detected.Count(d => d.Kind == EquationKind.WordOmml);
            ole += detected.Count(d => d.Kind == EquationKind.MathTypeOle);
            svg += detected.Count(d => d.Kind == EquationKind.SvgMathType);
        }

        return new ScanSummary(omml, ole, svg);
    }

    /// <summary>
    /// Converts equations in the specified scope in-place using reverse-order per-equation replacement.
    /// WholeDocument traverses all Word StoryRanges (including NextStoryRange chains).
    /// Returns the number of equations converted.
    /// </summary>
    public int ConvertEquations(ScanScope scope, ConversionDirection direction, bool includeOle, bool includeSvg, bool includeOmml)
    {
        if (!HasActiveDocument)
            return 0;

        int converted = 0;
        foreach (dynamic targetRange in GetScopeRanges(scope))
        {
            converted += ConvertRangeInPlace(targetRange, direction, includeOle, includeSvg, includeOmml);
        }

        return converted;
    }

    private int ConvertRangeInPlace(dynamic targetRange, ConversionDirection direction, bool includeOle, bool includeSvg, bool includeOmml)
    {
        int converted = 0;

        if (direction == ConversionDirection.MathTypeToOmml)
        {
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
        else if (direction == ConversionDirection.OmmlToMathTypeOle && includeOmml)
        {
            dynamic omaths = targetRange.OMaths;
            int count = (int)omaths.Count;
            for (int i = count; i >= 1; i--)
            {
                dynamic omath = omaths.Item(i);
                dynamic eqRange = omath.Range;
                string flatOpc = (string)eqRange.WordOpenXML;
                string oleFlatOpc = _converter.ConvertOmmlToMathTypeOleFlatOpc(flatOpc);
                if (!string.IsNullOrWhiteSpace(oleFlatOpc))
                {
                    eqRange.InsertXML(oleFlatOpc);
                    converted++;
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

    private static string WrapDisplayOmml(string ommlXml)
    {
        var inner = XElement.Parse(ommlXml.Trim());
        if (inner.Name.LocalName == "oMathPara")
            return FlatOpcPackageHelper.WrapOmmlForInsertXml(inner.ToString(SaveOptions.DisableFormatting));

        var para = new XElement(FlatOpcPackageHelper.MNs + "oMathPara", inner);
        return FlatOpcPackageHelper.WrapOmmlForInsertXml(para.ToString(SaveOptions.DisableFormatting));
    }

    private IEnumerable<dynamic> GetScopeRanges(ScanScope scope)
    {
        if (scope == ScanScope.SelectedSection)
        {
            yield return _application.Selection.Range;
            yield break;
        }

        dynamic doc = _application.ActiveDocument;
        dynamic? stories = null;
        try
        {
            stories = doc.StoryRanges;
        }
        catch
        {
            // Fallback for minimal mocks without StoryRanges
        }

        if (stories is null)
        {
            yield return doc.Content;
            yield break;
        }

        foreach (dynamic st in stories)
        {
            dynamic? curStory = st;
            while (curStory is not null)
            {
                yield return curStory;
                try
                {
                    curStory = curStory.NextStoryRange;
                }
                catch
                {
                    curStory = null;
                }
            }
        }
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
