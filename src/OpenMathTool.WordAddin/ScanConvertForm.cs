using System.Drawing;
using System.Windows.Forms;

namespace OpenMathTool.WordAddin;

/// <summary>
/// Dialog for scanning Whole Document or Selected Section, auto-detecting equation types,
/// and converting between MathType (OLE/MTEF/SVG) and Word OMML.
/// </summary>
public sealed class ScanConvertForm : Form
{
    private readonly WordComBridge _bridge;

    private readonly RadioButton _rbWholeDoc;
    private readonly RadioButton _rbSelectedSection;

    private readonly CheckBox _chkOle;
    private readonly CheckBox _chkSvg;
    private readonly CheckBox _chkOmml;

    private readonly RadioButton _rbToOmml;
    private readonly RadioButton _rbToOle;
    private readonly RadioButton _rbToSvg;

    private readonly Label _lblStatus;
    private readonly Button _btnConvert;
    private readonly Button _btnScan;

    public ScanConvertForm(WordComBridge bridge)
    {
        _bridge = bridge ?? throw new ArgumentNullException(nameof(bridge));

        Text = "Open Math Tool — Scan & Convert";
        ClientSize = new Size(460, 392);
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        MinimizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        Font = new Font("Segoe UI", 9.5f);

        var grpScope = new GroupBox
        {
            Text = "Scope",
            Location = new Point(14, 12),
            Size = new Size(432, 62)
        };
        _rbWholeDoc = new RadioButton
        {
            Text = "Whole Document",
            Location = new Point(16, 26),
            AutoSize = true,
            Checked = true
        };
        _rbSelectedSection = new RadioButton
        {
            Text = "Selected Section / Range",
            Location = new Point(200, 26),
            AutoSize = true
        };
        _rbWholeDoc.CheckedChanged += (_, _) => RefreshScan();
        grpScope.Controls.AddRange([_rbWholeDoc, _rbSelectedSection]);

        var grpDetected = new GroupBox
        {
            Text = "Auto-Detected Equations",
            Location = new Point(14, 82),
            Size = new Size(432, 108)
        };
        _chkOle = new CheckBox
        {
            Text = "MathType OLE (Equation.DSMT4 / Equation.3): 0",
            Location = new Point(16, 26),
            AutoSize = true,
            Checked = true
        };
        _chkSvg = new CheckBox
        {
            Text = "Embedded SVG-MathType: 0",
            Location = new Point(16, 52),
            AutoSize = true,
            Checked = true
        };
        _chkOmml = new CheckBox
        {
            Text = "Word OMML Equations: 0",
            Location = new Point(16, 78),
            AutoSize = true,
            Checked = true
        };
        grpDetected.Controls.AddRange([_chkOle, _chkSvg, _chkOmml]);

        var grpConvert = new GroupBox
        {
            Text = "Conversion",
            Location = new Point(14, 198),
            Size = new Size(432, 112)
        };
        _rbToOmml = new RadioButton
        {
            Text = "MathType (OLE / MTEF / SVG)  \u2192  Word OMML Equation",
            Location = new Point(16, 24),
            AutoSize = true,
            Checked = true
        };
        _rbToOle = new RadioButton
        {
            Text = "Word OMML Equation  \u2192  MathType OLE (Equation.DSMT4)",
            Location = new Point(16, 52),
            AutoSize = true
        };
        _rbToSvg = new RadioButton
        {
            Text = "Word OMML Equation  \u2192  MathType-embedded SVG",
            Location = new Point(16, 80),
            AutoSize = true
        };
        grpConvert.Controls.AddRange([_rbToOmml, _rbToOle, _rbToSvg]);

        _lblStatus = new Label
        {
            Text = "Ready.",
            Location = new Point(16, 320),
            Size = new Size(428, 22)
        };

        _btnScan = new Button
        {
            Text = "Re-Scan",
            Location = new Point(14, 348),
            Size = new Size(92, 30)
        };
        _btnScan.Click += (_, _) => RefreshScan();

        _btnConvert = new Button
        {
            Text = "Convert",
            Location = new Point(256, 348),
            Size = new Size(92, 30)
        };
        _btnConvert.Click += OnConvertClick;

        var btnClose = new Button
        {
            Text = "Close",
            Location = new Point(354, 348),
            Size = new Size(92, 30),
            DialogResult = DialogResult.Cancel
        };

        Controls.AddRange([grpScope, grpDetected, grpConvert, _lblStatus, _btnScan, _btnConvert, btnClose]);
        CancelButton = btnClose;

        Load += (_, _) => RefreshScan();
    }

    private ScanScope CurrentScope => _rbWholeDoc.Checked ? ScanScope.WholeDocument : ScanScope.SelectedSection;

    private void RefreshScan()
    {
        try
        {
            var summary = _bridge.Scan(CurrentScope);
            _chkOle.Text = $"MathType OLE (Equation.DSMT4 / Equation.3): {summary.MathTypeOleCount}";
            _chkSvg.Text = $"Embedded SVG-MathType: {summary.SvgMathTypeCount}";
            _chkOmml.Text = $"Word OMML Equations: {summary.WordOmmlCount}";
            _lblStatus.Text = $"Found {summary.Total} equation(s) in {(CurrentScope == ScanScope.WholeDocument ? "document" : "selection")}.";
        }
        catch (Exception ex)
        {
            _lblStatus.Text = $"Scan failed: {ex.Message}";
        }
    }

    private void OnConvertClick(object? sender, EventArgs e)
    {
        _btnConvert.Enabled = false;
        _btnScan.Enabled = false;
        try
        {
            var direction = _rbToOmml.Checked
                ? ConversionDirection.MathTypeToOmml
                : _rbToOle.Checked
                    ? ConversionDirection.OmmlToMathTypeOle
                    : ConversionDirection.OmmlToMathTypeSvg;

            int converted = _bridge.ConvertEquations(
                CurrentScope,
                direction,
                _chkOle.Checked,
                _chkSvg.Checked,
                _chkOmml.Checked);

            RefreshScan();
            _lblStatus.Text = $"Converted {converted} equation(s).";
        }
        catch (Exception ex)
        {
            _lblStatus.Text = $"Conversion error: {ex.Message}";
        }
        finally
        {
            _btnConvert.Enabled = true;
            _btnScan.Enabled = true;
        }
    }
}
