using System.Drawing;
using System.Windows.Forms;

namespace OpenMathTool.Installer;

public sealed class InstallerForm : Form
{
    private readonly InstallerOptions _options;
    private readonly TextBox _installDirBox;
    private readonly Button _browseButton;
    private readonly ProgressBar _progressBar;
    private readonly TextBox _logBox;
    private readonly Button _actionButton;
    private readonly Button _cancelButton;
    private readonly Label _statusLabel;
    private bool _completed;

    public InstallerForm(InstallerOptions options)
    {
        _options = options;

        var isUninstall = _options.Mode == InstallerMode.Uninstall;
        Text = isUninstall ? "Open Math Tool Uninstaller" : "Open Math Tool Setup";
        FormBorderStyle = FormBorderStyle.FixedDialog;
        MaximizeBox = false;
        StartPosition = FormStartPosition.CenterScreen;
        ClientSize = new Size(560, 400);
        Font = new Font("Segoe UI", 9.5f);
        BackColor = Color.FromArgb(248, 250, 252);

        var headerPanel = new Panel
        {
            Dock = DockStyle.Top,
            Height = 72,
            BackColor = isUninstall ? Color.FromArgb(153, 27, 27) : Color.FromArgb(30, 64, 175),
            Padding = new Padding(20, 14, 20, 12)
        };

        var titleLabel = new Label
        {
            Text = isUninstall ? "Uninstall Open Math Tool" : "Install Open Math Tool",
            ForeColor = Color.White,
            Font = new Font("Segoe UI", 14f, FontStyle.Bold),
            AutoSize = true,
            Location = new Point(20, 12)
        };

        var subtitleLabel = new Label
        {
            Text = isUninstall
                ? "Removes Open Math Tool, Word COM Add-in registration, and shortcuts"
                : $"Equation Editor & Word 2007-365 COM Add-in (v{InstallerOptions.AppVersion})",
            ForeColor = Color.FromArgb(226, 232, 240),
            Font = new Font("Segoe UI", 9f),
            AutoSize = true,
            Location = new Point(20, 42)
        };

        headerPanel.Controls.Add(titleLabel);
        headerPanel.Controls.Add(subtitleLabel);

        var dirLabel = new Label
        {
            Text = isUninstall ? "Installation Folder:" : "Install Location:",
            Location = new Point(20, 90),
            AutoSize = true
        };

        _installDirBox = new TextBox
        {
            Text = _options.InstallDirectory,
            Location = new Point(20, 114),
            Width = 428,
            ReadOnly = isUninstall
        };

        _browseButton = new Button
        {
            Text = "Browse...",
            Location = new Point(456, 112),
            Size = new Size(84, 27),
            Enabled = !isUninstall
        };
        _browseButton.Click += OnBrowseClick;

        var componentsLabel = new Label
        {
            Text = isUninstall
                ? "This will remove all installed files, Word Add-in registry keys, and Start Menu shortcut."
                : "Includes: Open Math Tool Desktop Editor, Word COM Add-in (HKCU), and Start Menu shortcut.",
            Location = new Point(20, 148),
            Size = new Size(520, 22),
            ForeColor = Color.FromArgb(71, 85, 105)
        };

        _statusLabel = new Label
        {
            Text = isUninstall ? "Ready to uninstall." : "Ready to install.",
            Location = new Point(20, 178),
            Size = new Size(520, 20),
            Font = new Font("Segoe UI", 9f, FontStyle.Bold)
        };

        _progressBar = new ProgressBar
        {
            Location = new Point(20, 202),
            Size = new Size(520, 20),
            Minimum = 0,
            Maximum = 100
        };

        _logBox = new TextBox
        {
            Location = new Point(20, 232),
            Size = new Size(520, 110),
            Multiline = true,
            ReadOnly = true,
            ScrollBars = ScrollBars.Vertical,
            BackColor = Color.White,
            Font = new Font("Consolas", 8.5f)
        };

        _actionButton = new Button
        {
            Text = isUninstall ? "Uninstall" : "Install",
            Location = new Point(362, 356),
            Size = new Size(88, 30),
            BackColor = isUninstall ? Color.FromArgb(185, 28, 28) : Color.FromArgb(37, 99, 235),
            ForeColor = Color.White,
            FlatStyle = FlatStyle.Flat
        };
        _actionButton.FlatAppearance.BorderSize = 0;
        _actionButton.Click += OnActionClick;

        _cancelButton = new Button
        {
            Text = "Cancel",
            Location = new Point(456, 356),
            Size = new Size(84, 30)
        };
        _cancelButton.Click += (_, _) => Close();

        Controls.AddRange([
            headerPanel,
            dirLabel,
            _installDirBox,
            _browseButton,
            componentsLabel,
            _statusLabel,
            _progressBar,
            _logBox,
            _actionButton,
            _cancelButton
        ]);
    }

    private void OnBrowseClick(object? sender, EventArgs e)
    {
        using var dialog = new FolderBrowserDialog
        {
            Description = "Select Open Math Tool installation folder",
            SelectedPath = _installDirBox.Text
        };

        if (dialog.ShowDialog(this) == DialogResult.OK && !string.IsNullOrWhiteSpace(dialog.SelectedPath))
        {
            _installDirBox.Text = dialog.SelectedPath;
        }
    }

    private async void OnActionClick(object? sender, EventArgs e)
    {
        if (_completed)
        {
            Close();
            return;
        }

        _options.InstallDirectory = _installDirBox.Text.Trim();
        _actionButton.Enabled = false;
        _browseButton.Enabled = false;
        _installDirBox.Enabled = false;
        _cancelButton.Enabled = false;
        _logBox.Clear();

        var progress = new Progress<InstallProgress>(p =>
        {
            _progressBar.Value = Math.Clamp(p.Percentage, 0, 100);
            _statusLabel.Text = p.Message;
            _logBox.AppendText(p.Message + Environment.NewLine);
        });

        var result = await Task.Run(() =>
        {
            var engine = InstallerEngine.CreateDefault(_options.DryRun);
            return _options.Mode == InstallerMode.Uninstall
                ? engine.Uninstall(_options, progress)
                : engine.Install(_options, progress);
        });

        _completed = true;
        _actionButton.Text = "Finish";
        _actionButton.Enabled = true;
        _cancelButton.Visible = false;

        if (!result.Success)
        {
            _statusLabel.ForeColor = Color.FromArgb(185, 28, 28);
            MessageBox.Show(this, result.Summary, Text, MessageBoxButtons.OK, MessageBoxIcon.Error);
        }
        else
        {
            _statusLabel.ForeColor = Color.FromArgb(21, 128, 61);
        }
    }
}
