using System;
using System.Windows;
using Microsoft.Extensions.DependencyInjection;
using master.ViewModels;

namespace master.Infrastructure
{
    public static class ViewModelLocator
    {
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

            // 设计器模式下 App.OnStartup 不会执行，App.Services 为 null；
            // 这里同时做了空值防护，避免 XAML 设计器抛“对象引用未设置”异常（运行时不受影响）。
            Type? viewModelType = ResolveViewModelType(view.GetType());
            if (viewModelType != null && App.Services != null)
                view.DataContext = App.Services.GetService(viewModelType);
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

            vmName = vmName.Replace("master.Views.", "master.ViewModels.");
            return viewType.Assembly.GetType(vmName);
        }
    }
}