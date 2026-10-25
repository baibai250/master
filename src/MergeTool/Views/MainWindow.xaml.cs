using System.Data;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using MergeTool.ViewModels;

namespace MergeTool.Views
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();
        }

        /// <summary>
        /// 对比表的列名形如「数量[a.csv]」「测厚点Z[1.xlsx]」，含 [ ] . 等字符。
        /// WPF DataGrid 按列名自动生成绑定路径时，这些字符会被当作索引器/子属性，导致绑定失败、
        /// 内容空白或抛 PropertyPath 语法错误。这里改为按 DataRowView 的「序数下标」绑定
        /// （[0]、[4]…，纯数字、无任何特殊字符），彻底避开列名字符问题，并保留原列名作表头。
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

            e.Column = new DataGridTextColumn
            {
                Header = e.PropertyName,
                Binding = new Binding($"[{index}]")
            };
        }
    }
}
