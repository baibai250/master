using System.Windows;
using Microsoft.Extensions.DependencyInjection;
using master.Services;
using master.ViewModels;
using master.Views;

namespace master
{
    public partial class App : Application
    {
        public static IServiceProvider Services { get; private set; } = null!;

        protected override void OnStartup(StartupEventArgs e)
        {
            base.OnStartup(e);

            var services = new ServiceCollection();
            services.AddSingleton<IDialogService, DialogService>();
            services.AddSingleton<MainViewModel>();
            services.AddSingleton<MergeViewModel>();
            services.AddSingleton<MainWindow>();
            Services = services.BuildServiceProvider();

            MainWindow window = Services.GetRequiredService<MainWindow>();
            window.Show();
        }

        protected override void OnExit(ExitEventArgs e)
        {
            (Services as IDisposable)?.Dispose();
            base.OnExit(e);
        }
    }
}