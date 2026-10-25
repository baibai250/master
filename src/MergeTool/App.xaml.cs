using System;
using System.Windows;
using Microsoft.Extensions.DependencyInjection;
using DataTools.Shared.Infrastructure;
using DataTools.Shared.Services;
using MergeTool.ViewModels;
using MergeTool.Views;

namespace MergeTool
{
    public partial class App : Application
    {
        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            var services = new ServiceCollection();
            services.AddSingleton<IDialogService, DialogService>();
            services.AddSingleton<MainViewModel>();
            services.AddSingleton<MainWindow>();
            ViewModelLocator.Services = services.BuildServiceProvider();

            MainWindow window = ViewModelLocator.Services.GetRequiredService<MainWindow>();
            window.Show();
        }

        protected override void OnExit(ExitEventArgs e)
        {
            (ViewModelLocator.Services as IDisposable)?.Dispose();
            ViewModelLocator.Services = null;
            base.OnExit(e);
        }
    }
}
