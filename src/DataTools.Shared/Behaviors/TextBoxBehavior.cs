using System.Windows;
using System.Windows.Controls;

namespace DataTools.Shared.Behaviors
{
    public static class TextBoxBehavior
    {
        public static readonly DependencyProperty AutoScrollToEndProperty =
            DependencyProperty.RegisterAttached(
                "AutoScrollToEnd",
                typeof(bool),
                typeof(TextBoxBehavior),
                new PropertyMetadata(false, OnAutoScrollToEndChanged));

        public static bool GetAutoScrollToEnd(DependencyObject element) =>
            (bool)element.GetValue(AutoScrollToEndProperty);

        public static void SetAutoScrollToEnd(DependencyObject element, bool value) =>
            element.SetValue(AutoScrollToEndProperty, value);

        private static void OnAutoScrollToEndChanged(DependencyObject d, DependencyPropertyChangedEventArgs e)
        {
            if (d is not TextBox box)
                return;

            box.TextChanged -= OnTextChanged;
            if ((bool)e.NewValue)
                box.TextChanged += OnTextChanged;
        }

        private static void OnTextChanged(object sender, TextChangedEventArgs e)
        {
            if (sender is TextBox box)
                box.ScrollToEnd();
        }
    }
}
