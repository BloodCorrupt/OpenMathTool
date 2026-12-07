using Avalonia;
using Avalonia.Controls.ApplicationLifetimes;
using Avalonia.Markup.Xaml;
using OpenMathTool.App.Models;
using OpenMathTool.App.Services;
using OpenMathTool.App.ViewModels;
using OpenMathTool.App.Views;

namespace OpenMathTool.App;

public partial class App : Application
{
    public override void Initialize()
    {
        AvaloniaXamlLoader.Load(this);
    }

    public override void OnFrameworkInitializationCompleted()
    {
        if (ApplicationLifetime is IClassicDesktopStyleApplicationLifetime desktop)
        {
            var cli = CliOptions.Parse(desktop.Args ?? []);
            var engine = new MathEngineService();
            var vm = new MainWindowViewModel(engine, cli);
            desktop.MainWindow = new MainWindow
            {
                DataContext = vm
            };
        }

        base.OnFrameworkInitializationCompleted();
    }
}
