using Avalonia;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Media.Imaging;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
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
    }

    private void CaptureWindowToPng(string path)
    {
        var dir = Path.GetDirectoryName(path);
        if (!string.IsNullOrEmpty(dir))
            Directory.CreateDirectory(dir);

        var w = Math.Max(1120, (int)Math.Ceiling(ClientSize.Width));
        var h = Math.Max(740, (int)Math.Ceiling(ClientSize.Height));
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
        MathCanvas.SpecialKeyAction += (_, action) =>
        {
            switch (action)
            {
                case "undo": vm.Undo(); break;
                case "redo": vm.Redo(); break;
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
        if (Vm is { } vm && sender is Button { Tag: string fmt })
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
                new FilePickerFileType("OpenMathTool (.omtx)") { Patterns = ["*.omtx"] },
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
}
