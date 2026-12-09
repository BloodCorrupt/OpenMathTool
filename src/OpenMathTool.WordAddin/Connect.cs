using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using Microsoft.Win32;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Main COM Add-in entry point for Microsoft Word 2007-365.
/// Uses pure COM interop and dynamic late-binding with zero VSTO or PIA dependencies.
/// </summary>
[ComVisible(true)]
[Guid("8F4A2E10-7C3B-4D9A-9E51-2B6C4D8E0F12")]
[ProgId("OpenMathTool.WordAddin")]
[ClassInterface(ClassInterfaceType.AutoDispatch)]
public sealed class Connect : IDTExtensibility2, IRibbonExtensibility
{
    private dynamic? _application;
    private dynamic? _ribbon;
    private readonly IEquationConverter _converter = new CoreEquationConverter();
    private readonly EquationNumberingOptions _options = new();
    private readonly List<string> _insertedNumbers = [];

    public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
    {
        try
        {
            _application = application;
        }
        catch
        {
            // Never let unhandled exceptions escape OnConnection
        }
    }

    public void OnDisconnection(ext_DisconnectMode removeMode, ref Array custom)
    {
        _ribbon = null;
        _application = null;
    }

    public void OnAddInsUpdate(ref Array custom)
    {
    }

    public void OnStartupComplete(ref Array custom)
    {
    }

    public void OnBeginShutdown(ref Array custom)
    {
    }

    public string GetCustomUI(string ribbonID)
    {
        try
        {
            using var stream = Assembly.GetExecutingAssembly()
                .GetManifestResourceStream("OpenMathTool.WordAddin.Ribbon.xml");
            if (stream is null)
                return string.Empty;

            using var reader = new StreamReader(stream);
            return reader.ReadToEnd();
        }
        catch
        {
            return string.Empty;
        }
    }

    public void OnRibbonLoad(object ribbonUI)
    {
        _ribbon = ribbonUI;
    }

    public object? GetRibbonImage(IRibbonControl control)
    {
        return RibbonImageProvider.GetPictureDispForControl(control?.Id ?? string.Empty);
    }

    public bool GetPreferOpenMathTool(IRibbonControl control)
    {
        return DoubleClickPreferenceStore.GetPreferOpenMathTool();
    }

    public void OnTogglePreferOpenMathTool(IRibbonControl control, bool pressed)
    {
        DoubleClickPreferenceStore.SetPreferOpenMathTool(pressed);
    }

    public void OnInsertInline(IRibbonControl control) => InsertWithPlacement(EquationPlacement.Inline);
    public void OnInsertDisplay(IRibbonControl control) => InsertWithPlacement(EquationPlacement.Display);
    public void OnInsertRightNumbered(IRibbonControl control) => InsertWithPlacement(EquationPlacement.RightNumbered);

    public void OnInsertEquation(IRibbonControl control) => InsertWithPlacement(EquationPlacement.Inline);

    private void InsertWithPlacement(EquationPlacement placement)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            bridge.InsertEquationFromApp(placement, _options);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to insert equation: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnEditSelected(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            if (!bridge.EditSelectedEquation(out string statusMessage)
                && !string.Equals(statusMessage, "Edit cancelled.", StringComparison.Ordinal))
            {
                MessageBox.Show(statusMessage, "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to edit selected equation: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnInsertSymbol(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            using var picker = new SymbolPickerForm();
            if (picker.ShowDialog() == DialogResult.OK && !string.IsNullOrEmpty(picker.SelectedSymbol))
            {
                bridge.InsertSymbol(picker.SelectedSymbol);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to insert symbol: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnInsertEquationNumber(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            string? num = bridge.InsertEquationNumber(_options);
            if (!string.IsNullOrEmpty(num))
                _insertedNumbers.Add(num);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to insert equation number: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnInsertEquationReference(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            string target = _insertedNumbers.Count > 0 ? _insertedNumbers[^1] : "(1.1)";
            bridge.InsertEquationReference(target);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to insert equation reference: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnChaptersAndSections(IRibbonControl control)
    {
        using var dialog = new ChaptersSectionsForm(_options);
        dialog.ShowDialog();
    }

    public void OnPreviousEquation(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            if (!bridge.NavigateEquation(forward: false))
            {
                MessageBox.Show("No equations found in the active document.",
                    "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Navigation failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnNextEquation(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            if (!bridge.NavigateEquation(forward: true))
            {
                MessageBox.Show("No equations found in the active document.",
                    "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Navigation failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnEquationPreferences(IRibbonControl control)
    {
        using var dialog = new EquationPreferencesForm(_options);
        dialog.ShowDialog();
    }

    public void OnFormatEquations(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            int count = bridge.FormatEquations(ScanScope.WholeDocument, _options.DefaultFontFamily, _options.DefaultFontSizePt);
            MessageBox.Show($"Formatted {count} equation(s) with {_options.DefaultFontFamily} ({_options.DefaultFontSizePt} pt).",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Format Equations failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnScanAndConvert(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            using var dialog = new ScanConvertForm(bridge);
            dialog.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Scan & Convert failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnConvertOmmlToMathTypeSelection(IRibbonControl control) =>
        RunDirectConversion(ScanScope.SelectedSection, ConversionDirection.OmmlToMathTypeOle);

    public void OnConvertOmmlToMathTypeDocument(IRibbonControl control) =>
        RunDirectConversion(ScanScope.WholeDocument, ConversionDirection.OmmlToMathTypeOle);

    public void OnConvertMathTypeToOmmlSelection(IRibbonControl control) =>
        RunDirectConversion(ScanScope.SelectedSection, ConversionDirection.MathTypeToOmml);

    public void OnConvertMathTypeToOmmlDocument(IRibbonControl control) =>
        RunDirectConversion(ScanScope.WholeDocument, ConversionDirection.MathTypeToOmml);

    private void RunDirectConversion(ScanScope scope, ConversionDirection direction)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            int count = bridge.ConvertEquations(
                scope,
                direction,
                includeOle: direction == ConversionDirection.MathTypeToOmml,
                includeSvg: direction == ConversionDirection.MathTypeToOmml,
                includeOmml: direction == ConversionDirection.OmmlToMathTypeOle);

            MessageBox.Show($"Converted {count} equation(s).",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Conversion failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnExportEquations(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            using var folderDialog = new FolderBrowserDialog
            {
                Description = "Select folder to export equations (SVG)"
            };
            if (folderDialog.ShowDialog() != DialogResult.OK)
                return;

            int count = bridge.ExportEquations(folderDialog.SelectedPath, "svg");
            MessageBox.Show($"Exported {count} equation(s) to {folderDialog.SelectedPath}.",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Export Equations failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnToggleTex(IRibbonControl control)
    {
        if (!TryCreateBridge(out var bridge))
            return;

        try
        {
            if (!bridge.ToggleTex(out string statusMessage))
            {
                MessageBox.Show(statusMessage, "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Toggle TeX failed: {ex.Message}",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    private bool TryCreateBridge(out WordComBridge bridge)
    {
        bridge = null!;
        if (_application is null)
            return false;

        bridge = new WordComBridge(_application, _converter);
        if (!bridge.HasActiveDocument)
        {
            MessageBox.Show("Please open a Word document first.",
                "Open Math Tool", MessageBoxButtons.OK, MessageBoxIcon.Information);
            return false;
        }

        return true;
    }
}
