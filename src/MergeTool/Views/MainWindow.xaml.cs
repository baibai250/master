using System;
using System.Collections.Generic;
using System.Data;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Controls.Primitives;
using System.Windows.Data;
using System.Windows.Media;
using MergeTool.Services;
using MergeTool.ViewModels;
using DataTools.Shared.Infrastructure;

namespace MergeTool.Views
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();

            // 标题栏带版本号：拿到一个 exe 就能看出是哪个版本，报问题时不用猜
            Title = $"文件合并工具 v{AppInfo.VersionOf(typeof(MainWindow).Assembly)}";
        }

        /// <summary>
        /// 对比表的列名形如「数量[a.csv]」「测厚点Z[1.xlsx]」，含 [ ] . 等字符。
        /// WPF DataGrid 按列名自动生成绑定路径时，这些字符会被当作索引器/子属性，导致绑定失败、
        /// 内容空白或抛 PropertyPath 语法错误。这里改为按 DataRowView 的「序数下标」绑定
        /// （[0]、[4]…，纯数字、无任何特殊字符），彻底避开列名字问题，并保留原列名作表头。
        ///
        /// 列序数优先从 DataContext 的 MainViewModel.DisplayTable 获取（DataContext 始终可用，
        /// 不依赖 ItemsSource 在列生成瞬间是否已赋值），避免合并后一开始预览空白的问题。
        /// </summary>
        private void PreviewDataGrid_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            int index = -1;

            // 1) 优先从 DataContext 的 DisplayTable 取列序数（稳定、随时可得）
            if (sender is FrameworkElement fe && fe.DataContext is MainViewModel vm && vm.DisplayTable != null)
                index = vm.DisplayTable.Columns.IndexOf(e.PropertyName);

            // 2) 退回从当前 ItemsSource 的 DataView 取列序数
            if (index < 0 && sender is DataGrid dg && dg.ItemsSource is DataView dv && dv.Table != null)
                index = dv.Table.Columns.IndexOf(e.PropertyName);

            // 3) 确能定位到列时才替换为序数绑定列；否则保留系统默认列（避免绑错列导致空/错值）
            if (index < 0)
                return;

            var grid = sender as DataGrid;
            var column = new DataGridTextColumn
            {
                Header = e.PropertyName,
                Binding = new Binding($"[{index}]")
            };

            // 4) 统计列（最大值 / 最小值 / 极差）按统一配色上字色与底色，与导出的 Excel 保持一致
            if (CompareStatColumns.TryMatch(e.PropertyName, out string fontColor, out string fillColor))
            {
                column.CellStyle = BuildCellStyle(grid, fontColor, fillColor);
                column.HeaderStyle = BuildHeaderStyle(grid, fontColor, fillColor);
            }

            e.Column = column;
        }

        /// <summary>统计列单元格样式：基于现有单元格样式（保留内边距/居中），叠加字色与浅底色。</summary>
        private static Style BuildCellStyle(DataGrid? grid, string fontColor, string fillColor)
        {
            Style? baseStyle = grid?.CellStyle;
            var style = new Style(typeof(DataGridCell), baseStyle);

            // 极端情况下取不到基础样式，就自己补上内边距等基本设置，避免统计列显得局促
            if (baseStyle == null)
            {
                style.Setters.Add(new Setter(Control.PaddingProperty, new Thickness(10, 0, 10, 0)));
                style.Setters.Add(new Setter(Control.VerticalContentAlignmentProperty, VerticalAlignment.Center));
                style.Setters.Add(new Setter(Control.BorderThicknessProperty, new Thickness(0)));
            }

            style.Setters.Add(new Setter(Control.ForegroundProperty, BrushFrom(fontColor)));
            style.Setters.Add(new Setter(Control.BackgroundProperty, BrushFrom(fillColor)));
            style.Seal();
            return style;
        }

        /// <summary>统计列表头样式：同样的浅底色 + 深色字，方便在横向滚动时辨认三列。</summary>
        private static Style BuildHeaderStyle(DataGrid? grid, string fontColor, string fillColor)
        {
            var style = new Style(typeof(DataGridColumnHeader), grid?.ColumnHeaderStyle);
            style.Setters.Add(new Setter(Control.ForegroundProperty, BrushFrom(fontColor)));
            style.Setters.Add(new Setter(Control.BackgroundProperty, BrushFrom(fillColor)));
            style.Seal();
            return style;
        }

        private static readonly Dictionary<string, Brush> BrushCache = new(StringComparer.OrdinalIgnoreCase);

        /// <summary>把十六进制颜色字符串转成冻结的 SolidColorBrush（缓存复用，列反复重建时不产生垃圾）。</summary>
        private static Brush BrushFrom(string hex)
        {
            lock (BrushCache)
            {
                if (BrushCache.TryGetValue(hex, out Brush? cached))
                    return cached;

                var color = (Color)ColorConverter.ConvertFromString(hex);
                var brush = new SolidColorBrush(color);
                brush.Freeze();
                BrushCache[hex] = brush;
                return brush;
            }
        }
    }
}
