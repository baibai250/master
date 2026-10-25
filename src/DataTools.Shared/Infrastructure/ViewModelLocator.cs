using System;
using System.Windows;
using Microsoft.Extensions.DependencyInjection;

namespace DataTools.Shared.Infrastructure
{
    /// <summary>
    /// 附加属性：把 View（Window / Page / UserControl）自动绑定到同名 ViewModel。
    /// 与具体软件无关——命名空间中的 .Views. 段会被替换为 .ViewModels.，
    /// 例如 OutlierTool.Views.MainWindow → OutlierTool.ViewModels.MainViewModel。
    /// </summary>
    public static class ViewModelLocator
    {
        /// <summary>
        /// 全局 DI 容器，由各软件在自己的 App.OnStartup 中赋值。
        /// 设计器模式下为 null（定位器已做空值防护，不会抛异常）。
        /// </summary>
        public static IServiceProvider? Services { get; set; }

        public static readonly DependencyProperty AutoWireViewModelProperty =
            DependencyProperty.RegisterAttached(
                "AutoWireViewModel",
                typeof(bool),
                typeof(ViewModelLocator),
                new PropertyMetadata(false, OnAutoWireViewModelChanged));

        public static bool GetAutoWireViewModel(DependencyObject element) =>
            (bool)element.GetValue(AutoWireViewModelProperty);

        public static void SetAutoWireViewModel(DependencyObject element, bool value) =>
            element.SetValue(AutoWireViewModelProperty, value);

        private static void OnAutoWireViewModelChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is not FrameworkElement view || (bool)e.NewValue == false)
                return;

            // 设计器模式下 App.OnStartup 不会执行，Services 为 null；
            // 这层空值防护必须保留，否则 XAML 设计器会报“对象引用未设置”（运行时不受影响）。
            Type? viewModelType = ResolveViewModelType(view.GetType());
            if (viewModelType != null && Services != null)
                view.DataContext = Services.GetService(viewModelType);
        }

        private static Type? ResolveViewModelType(Type viewType)
        {
            string? name = viewType.FullName;
            if (string.IsNullOrEmpty(name))
                return null;

            string vmName;
            if (name.EndsWith("Window", StringComparison.Ordinal))
                vmName = name[..^"Window".Length] + "ViewModel";
            else if (name.EndsWith("Page", StringComparison.Ordinal))
                vmName = name[..^"Page".Length] + "ViewModel";
            else if (name.EndsWith("View", StringComparison.Ordinal))
                vmName = name[..^"View".Length] + "ViewModel";
            else
                return null;

            const string viewsSegment = ".Views.";
            int idx = vmName.LastIndexOf(viewsSegment, StringComparison.Ordinal);
            if (idx >= 0)
                vmName = vmName[..idx] + ".ViewModels." + vmName[(idx + viewsSegment.Length)..];

            return viewType.Assembly.GetType(vmName);
        }
    }
}
