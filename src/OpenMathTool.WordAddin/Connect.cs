using System.Reflection;
using System.Runtime.InteropServices;
using System.Windows.Forms;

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

    public void OnConnection(object application, ext_ConnectMode connectMode, object addInInst, ref Array custom)
    {
        _application = application;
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
        using var stream = Assembly.GetExecutingAssembly()
            .GetManifestResourceStream("OpenMathTool.WordAddin.Ribbon.xml");
        if (stream is null)
            return string.Empty;

        using var reader = new StreamReader(stream);
        return reader.ReadToEnd();
    }

    public void OnRibbonLoad(object ribbonUI)
    {
        _ribbon = ribbonUI;
    }

    public void OnInsertEquation(IRibbonControl control)
    {
        if (_application is null)
            return;

        try
        {
            var bridge = new WordComBridge(_application, _converter);
            if (!bridge.HasActiveDocument)
            {
                MessageBox.Show("Please open a Word document before inserting an equation.",
                    "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            bridge.InsertEquationFromApp();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to insert equation: {ex.Message}",
                "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnEditSelected(IRibbonControl control)
    {
        if (_application is null)
            return;

        try
        {
            var bridge = new WordComBridge(_application, _converter);
            if (!bridge.EditSelectedEquation(out string statusMessage))
            {
                if (!string.Equals(statusMessage, "Edit cancelled.", StringComparison.Ordinal))
                {
                    MessageBox.Show(statusMessage, "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Information);
                }
            }
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Failed to edit selected equation: {ex.Message}",
                "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }

    public void OnScanAndConvert(IRibbonControl control)
    {
        if (_application is null)
            return;

        try
        {
            var bridge = new WordComBridge(_application, _converter);
            if (!bridge.HasActiveDocument)
            {
                MessageBox.Show("Please open a Word document before scanning.",
                    "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using var dialog = new ScanConvertForm(bridge);
            dialog.ShowDialog();
        }
        catch (Exception ex)
        {
            MessageBox.Show($"Scan & Convert failed: {ex.Message}",
                "OpenMathTool", MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
    }
}
