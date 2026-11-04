using System.Data;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Data;
using OutlierTool.ViewModels;
using DataTools.Shared.Infrastructure;

namespace OutlierTool.Views
{
    public partial class MainWindow : Window
    {
        public MainWindow()
        {
            InitializeComponent();

            // 标题栏带版本号：拿到一个 exe 就能看出是哪个版本，报问题时不用猜
            Title = $"离群值处理工具 v{AppInfo.VersionOf(typeof(MainWindow).Assembly)}";
        }

        /// <summary>
        /// 数据预览表头可能含 [ ] . 空格 等字符；WPF DataGrid 默认按列名生成绑定路径时会把这些
        /// 字符当作索引器/子属性，导致绑定失败、单元格空白（数据行数其实正确）。
        /// 这里改为按 DataRowView 的「序数下标」绑定（[0]、[4]…），避开列名字符问题，并保留原列名作表头。
        /// </summary>
        private void OutlierGrid_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            int index = -1;

            // 优先从 DataContext 的 Table 取列序数（稳定，不依赖 ItemsSource 时序）
            if (sender is FrameworkElement fe && fe.DataContext is MainViewModel vm && vm.Table != null)
                index = vm.Table.Columns.IndexOf(e.PropertyName);

            // 退回从当前 ItemsSource 的 DataView 取列序数
            if (index < 0 && sender is DataGrid dg && dg.ItemsSource is DataView dv && dv.Table != null)
                index = dv.Table.Columns.IndexOf(e.PropertyName);

            // 确实能定位到列才替换为序数绑定列；否则保留系统默认列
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
