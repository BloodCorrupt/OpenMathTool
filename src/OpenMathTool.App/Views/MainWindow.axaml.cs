using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using OpenMathTool.App.Models;
using OpenMathTool.App.ViewModels;

namespace OpenMathTool.App.Views;

public partial class MainWindow : Window
{
    public MainWindow()
    {
        InitializeComponent();
        DataContextChanged += OnDataContextChanged;
        Opened += (_, _) =>
        {
            MathCanvas.Focus();
            if (Vm?.CliOptions.ScreenshotPath is { Length: > 0 } shotPath)
            {
                Dispatcher.UIThread.Post(async () =>
                {
                    await Task.Delay(150);
                    CaptureWindowToPng(shotPath);
                    Close();
                }, DispatcherPriority.Background);
            }
        };
        KeyDown += (_, e) =>
        {
            if (e.Key == Avalonia.Input.Key.K && e.KeyModifiers.HasFlag(Avalonia.Input.KeyModifiers.Control))
            {
                SymbolSearchBox?.Focus();
                e.Handled = true;
            }
            else if (e.Key == Avalonia.Input.Key.Escape && Vm is { IsSearchActive: true } vm)
            {
                vm.SearchQuery = string.Empty;
                MathCanvas.Focus();
                e.Handled = true;
            }
        };
    }

    private void CaptureWindowToPng(string path)
    {
        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);

        var w = Math.Max(760, (int)Math.Ceiling(ClientSize.Width));
        var h = Math.Max(480, (int)Math.Ceiling(ClientSize.Height));
        using var rtb = new RenderTargetBitmap(new PixelSize(w, h), new Vector(96, 96));
        rtb.Render(this);
        rtb.Save(path);
    }

    private MainWindowViewModel? Vm => DataContext as MainWindowViewModel;

    private void OnDataContextChanged(object? sender, EventArgs e)
    {
        if (Vm is not { } vm) return;

        vm.CanvasRefreshRequested += (_, _) =>
        {
            MathCanvas.InvalidateMeasure();
            MathCanvas.InvalidateVisual();
            MathCanvas.Focus();
        };

        vm.ClipboardCopyRequested += async (_, text) =>
        {
            var clipboard = GetTopLevel(this)?.Clipboard;
            if (clipboard is not null)
                await clipboard.SetTextAsync(text);
        };

        MathCanvas.EquationEdited += (_, _) => vm.NotifyCanvasEdited();
        MathCanvas.SpecialKeyAction += async (_, action) =>
        {
            switch (action)
            {
                case "undo": vm.Undo(); break;
                case "redo": vm.Redo(); break;
                case "cut": vm.CutSelection(); break;
                case "copy": vm.CopySelection(); break;
                case "paste":
                    var cb = GetTopLevel(this)?.Clipboard;
                    if (cb is not null)
                    {
                        var txt = await cb.GetTextAsync();
                        if (!string.IsNullOrEmpty(txt))
                            vm.PasteText(txt);
                    }
                    break;
                case "style:math": vm.ApplyStyleToSelection(EditorStyleKind.Math); break;
                case "style:text": vm.ApplyStyleToSelection(EditorStyleKind.Text); break;
                case "style:function": vm.ApplyStyleToSelection(EditorStyleKind.Function); break;
                case "style:variable": vm.ApplyStyleToSelection(EditorStyleKind.Variable); break;
                case "style:greek": vm.ApplyStyleToSelection(EditorStyleKind.GreekSymbol); break;
                case "style:matrix": vm.ApplyStyleToSelection(EditorStyleKind.VectorMatrix); break;
                case "style:user1": vm.ApplyStyleToSelection(EditorStyleKind.User1); break;
                case "style:user2": vm.ApplyStyleToSelection(EditorStyleKind.User2); break;
                default: vm.ExecuteInsertAction(action); break;
            }
        };
    }

    private void OnSymbolSubTabClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && sender is Button { Tag: string tag } && int.TryParse(tag, out int idx))
            vm.SelectedSymbolSubTabIndex = idx;
    }

    private void OnStructureSubTabClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && sender is Button { Tag: string tag } && int.TryParse(tag, out int idx))
            vm.SelectedStructureSubTabIndex = idx;
    }

    private void OnCopyFormatClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is string fmt)
            vm.CopyFormat(fmt);
    }

    private async void OnOpenFileClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var files = await StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Open Equation",
            AllowMultiple = false,
            FileTypeFilter =
            [
                new FilePickerFileType("Equation Files") { Patterns = ["*.omtx", "*.mml", "*.svg", "*.omml", "*.tex"] },
                new FilePickerFileType("All Files") { Patterns = ["*.*"] }
            ]
        });

        if (files.Count > 0)
        {
            var path = files[0].TryGetLocalPath();
            if (!string.IsNullOrEmpty(path))
                vm.LoadFromFile(path);
        }
    }

    private async void OnSaveFileClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save Equation",
            DefaultExtension = "omtx",
            FileTypeChoices =
            [
                new FilePickerFileType("Open Math Tool (.omtx)") { Patterns = ["*.omtx"] },
                new FilePickerFileType("MathML (.mml)") { Patterns = ["*.mml"] },
                new FilePickerFileType("SVG (.svg)") { Patterns = ["*.svg"] },
                new FilePickerFileType("Word OMML (.omml)") { Patterns = ["*.omml"] },
                new FilePickerFileType("LaTeX (.tex)") { Patterns = ["*.tex"] }
            ]
        });

        if (file is not null)
        {
            var path = file.TryGetLocalPath();
            if (!string.IsNullOrEmpty(path))
                vm.SaveToFile(path);
        }
    }

    private void OnSaveAndReturnWordClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var outPath = vm.CliOptions.OutFile ?? vm.CliOptions.EditFile;
        if (!string.IsNullOrWhiteSpace(outPath))
            vm.SaveToFile(outPath, vm.CliOptions.Format);
        Close();
    }

    private void OnCancelWordClick(object? sender, RoutedEventArgs e) => Close();

    private void OnExitClick(object? sender, RoutedEventArgs e) => Close();

    private void OnQuickSaveClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        if (!string.IsNullOrEmpty(vm.CurrentFilePath))
            vm.SaveToFile(vm.CurrentFilePath);
        else
            OnSaveFileClick(sender, e);
    }

    private void OnCutClick(object? sender, RoutedEventArgs e) => Vm?.CutSelection();
    private void OnCopyClick(object? sender, RoutedEventArgs e) => Vm?.CopySelection();
    private async void OnPasteClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var cb = GetTopLevel(this)?.Clipboard;
        if (cb is not null)
        {
            var txt = await cb.GetTextAsync();
            if (!string.IsNullOrEmpty(txt))
                vm.PasteText(txt);
        }
    }

    private void OnSelectAllClick(object? sender, RoutedEventArgs e) => Vm?.SelectAllInActiveRow();

    private void OnToggleCodePaneClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
            vm.IsCodePaneVisible = !vm.IsCodePaneVisible;
    }

    private void OnStyleMenuClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var tag = (sender as Control)?.Tag as string;
        if (Enum.TryParse<EditorStyleKind>(tag, out var style))
            vm.ApplyStyleToSelection(style);
    }

    private async void OnOtherFontClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var dlg = new FontPickerDialog(vm.CurrentFontFamily);
        var ok = await dlg.ShowDialog<bool>(this);
        if (ok && !string.IsNullOrWhiteSpace(dlg.SelectedFont))
            vm.ApplyStyleToSelection(vm.CurrentStyle, dlg.SelectedFont, dlg.IsBold, dlg.IsItalic);
    }

    private async void OnDefineStylesClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var dlg = new DefineStylesDialog(vm.Preferences);
        await dlg.ShowDialog<bool>(this);
    }

    private void OnSizeMenuClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var tag = (sender as Control)?.Tag as string;
        if (tag == "Reset")
        {
            vm.ResetSelectionSize();
            return;
        }
        if (Enum.TryParse<EditorSizeKind>(tag, out var size))
            vm.ApplySizeToSelection(size);
    }

    private void OnAdjustSizeClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is string tag && double.TryParse(tag, out double delta))
            vm.AdjustSelectionSize(delta);
    }

    private async void OnOtherSizeClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var dlg = new DefineSizesDialog(vm.Preferences);
        var ok = await dlg.ShowDialog<bool>(this);
        if (ok)
            vm.ApplySizeToSelection(EditorSizeKind.Custom, vm.Preferences.FullSizePt);
    }

    private async void OnDefineSizesClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var dlg = new DefineSizesDialog(vm.Preferences);
        await dlg.ShowDialog<bool>(this);
    }

    private async void OnInsertSymbolClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var dlg = new InsertSymbolDialog();
        var ok = await dlg.ShowDialog<bool>(this);
        if (ok && !string.IsNullOrEmpty(dlg.SelectedSymbol))
            vm.InsertSymbol(dlg.SelectedSymbol);
    }

    private async void OnPreferencesClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var section = (sender as Control)?.Tag as string ?? "Preferences";
        var dlg = new PreferencesDialog(vm.Preferences, section);
        var ok = await dlg.ShowDialog<bool>(this);
        if (ok)
            MathCanvas.ShowPlaceholders = vm.Preferences.ShowPlaceholders;
    }

    private void OnStudioTabClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is string tabId)
            vm.SelectStudioTab(tabId);
    }

    private void OnExampleClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is ExampleEquation example)
            vm.LoadExample(example);
    }

    private void OnSearchResultClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
        {
            vm.SearchQuery = string.Empty;
            MathCanvas.Focus();
        }
    }

    private void OnClearSearchClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
        {
            vm.SearchQuery = string.Empty;
            MathCanvas.Focus();
        }
    }

    private void OnSetPreviewModeClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is string mode)
            vm.IsDisplayPreview = string.Equals(mode, "display", StringComparison.OrdinalIgnoreCase);
    }

    private void OnSetPreviewSizeClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm && (sender as Control)?.Tag is string tag &&
            double.TryParse(tag, System.Globalization.CultureInfo.InvariantCulture, out double pt))
        {
            vm.PreviewFontSizePt = pt;
            vm.StatusMessage = $"Word output size set to {pt:0} pt";
        }
    }

    private void OnTogglePreviewPanelClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
            vm.IsPreviewPanelVisible = !vm.IsPreviewPanelVisible;
    }

    private void OnToggleBaselineClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
            vm.ShowBaselineGuides = !vm.ShowBaselineGuides;
    }

    private void OnResetZoomClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
            vm.CanvasFontSize = 30.0;
    }

    private void OnPrimaryWordActionClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        if (vm.IsIpcEditMode)
        {
            OnSaveAndReturnWordClick(sender, e);
        }
        else
        {
            OnCopyForWordClick(sender, e);
        }
    }

    private void OnCopyForWordClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is { } vm)
            vm.CopyFormat("omml");
    }

    private async void OnExportSvgClick(object? sender, RoutedEventArgs e)
    {
        if (Vm is not { } vm) return;
        var file = await StorageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Export SVG",
            SuggestedFileName = "equation.svg",
            DefaultExtension = "svg"
        });
        if (file is not null)
        {
            vm.SaveToFile(file.Path.LocalPath, "svg");
        }
    }

    private async void OnHelpShortcutsClick(object? sender, RoutedEventArgs e)
    {
        await ShowInfoDialogAsync("Keyboard Shortcuts",
            "Ctrl+Z / Ctrl+Y — Undo / Redo\n" +
            "Ctrl+K — Search symbols & templates\n" +
            "Ctrl+Shift+E — Convert selection to Text (preserves spaces for Bangla)\n" +
            "Ctrl+Shift+F / V / G / B — Function / Variable / Greek / Vector-Matrix\n" +
            "Ctrl+Shift+C — Copy for Word\n" +
            "Tab / Shift+Tab — Navigate between formula slots");
    }

    private async void OnHelpWordClick(object? sender, RoutedEventArgs e)
    {
        await ShowInfoDialogAsync("Using with Microsoft Word",
            "1. From Word's Open Math Tool tab, click Inline, Display, or Right-numbered to insert native MathType OLE (Equation.DSMT4) equations.\n" +
            "2. Select any MathType or Word OMML equation in Word and click Edit Selected to open it in Open Math Tool.\n" +
            "3. Or click Copy for Word to copy OMML/MathML directly to your clipboard.");
    }

    private async void OnHelpAboutClick(object? sender, RoutedEventArgs e)
    {
        await ShowInfoDialogAsync("About Open Math Tool",
            "Open Math Tool — Equation Studio v1.0.0\n" +
            "Fast Avalonia UI MathType-compatible editor with native Equation.DSMT4 OLE, OMML, MathML, LaTeX, SVG, and Bangla Unicode support.");
    }

    private async Task ShowInfoDialogAsync(string title, string message)
    {
        var win = new Window
        {
            Title = title,
            Width = 460,
            Height = 240,
            WindowStartupLocation = WindowStartupLocation.CenterOwner,
            CanResize = false,
            Content = new StackPanel
            {
                Margin = new Thickness(18),
                Spacing = 14,
                Children =
                {
                    new TextBlock { Text = message, TextWrapping = Avalonia.Media.TextWrapping.Wrap, FontSize = 13 },
                    new Button
                    {
                        Content = "OK",
                        HorizontalAlignment = Avalonia.Layout.HorizontalAlignment.Right,
                        Padding = new Thickness(18, 6)
                    }
                }
            }
        };
        if (win.Content is StackPanel sp && sp.Children[1] is Button okBtn)
            okBtn.Click += (_, _) => win.Close();
        await win.ShowDialog(this);
    }
}
