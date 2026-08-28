# 数据处理工具箱

一个基于 WPF/.NET 8 的 Windows 桌面小工具，包含两个功能页：「离群值处理」与「文件合并」。
原名「离群值处理工具」，用于日常检测、测量数据的异常点识别与多文件整理。

## 功能特性

### 离群值处理
- 一键导入 **CSV**（自动识别编码与分隔符：逗号/分号/Tab）或 **Excel**（.xlsx / .xlsm，读取第一个工作表）
- 按「组数 × 每组行数」垂直分组，用**组中位数 / MAD** 自动识别并替换异常大、异常小的离群值
- 支持中位数替换（固定阈值）与 MAD 替换（自适应数据波动）两种判定方法
- 替换值 = 组中位数 ± 随机抖动，看起来自然且不撑大极差
- 实时展示各样本组的 最小/最大/极差 统计，超范围自动标记
- 支持从旧 Excel 极差公式一键识别并回填参数
- 完整的修改日志、处理前自动备份可一键还原
- 一键导出 CSV / Excel（可选是否含表头）

### 文件合并
- 多文件夹递归扫描，按扩展名过滤 .xlsx / .xlsm / .xls / .csv
- CSV 自动识别编码（UTF-8 / UTF-16 / GBK）与分隔符（逗号/分号/Tab）
- 兼容老版 .xls（Excel 97-2003，ExcelDataReader 类型化读取）
- 按**列名对齐**合并：列顺序不一致也能正确归位，缺列留空、多列忽略
- 每行自动追加「来源文件夹 / 来源文件」两列，方便追溯
- 大文件流式合并（实测约 15 万行 ≈ 1 秒）
- 预览可删行/撤销（上限 500 条），不影响磁盘原文件
- 导出带格式的 Excel：表头加粗、冻结首行、按内容列宽

## 环境要求

- Windows 10 / 11
- .NET SDK 8.0+（项目在 SDK 10.0.301 下验证通过）
- Visual Studio 2022+（建议）或 VS Code + C# Dev Kit

## 快速开始

```bash
# 构建
dotnet build master.csproj -c Release

# 运行
dotnet run --project master.csproj

# 发布（单个 exe，框架依赖，体积小；目标机需安装 .NET 8 Desktop Runtime）
dotnet publish master.csproj -c Release -r win-x64 --self-contained false
```

发布产物在 `bin\Release\net8.0-windows\win-x64\publish\`，**只有一个 `master.exe`**：
内置的原生库会在首次启动时自动解压到临时目录；目标电脑需先安装
[.NET 8 Desktop Runtime](https://dotnet.microsoft.com/zh-cn/download/dotnet/8.0)。
窗口顶部两个标签页分别对应「离群值处理」与「文件合并」两个功能。

## 项目结构

```
master.slnx / master.csproj    解决方案与工程文件
App.xaml / App.xaml.cs         应用入口：全局样式 + DI 注册
Views/MainWindow.xaml(.cs)     主窗口（TabControl 承载两个功能页）
ViewModels/
  MainViewModel.cs             离群值处理页 VM
  MergeViewModel.cs            文件合并页 VM
Services/
  FileService.cs               离群值页 CSV/Excel 读写
  OutlierProcessor.cs          离群值处理算法
  MergeService.cs              文件合并引擎
  DialogService.cs             文件/消息对话框
Infrastructure/
  ViewModelLocator.cs          View → ViewModel 自动绑定
Behaviors/
  TextBoxBehavior.cs           日志框自动滚动
```

## 技术栈

| 依赖 | 版本 | 用途 |
|---|---|---|
| .NET | 8.0 (WPF) | 运行时/界面框架 |
| CommunityToolkit.Mvvm | 8.4.2 | MVVM（ObservableObject / RelayCommand） |
| ClosedXML | 0.105.1 | Excel 导出（.xlsx，表头加粗 / 冻结 / 列宽） |
| ExcelDataReader | 3.7.0 | 老版 .xls/.xlsx/.xlsm 类型化读取（无原生依赖） |
| Microsoft.Extensions.DependencyInjection | 8.0.1 | 依赖注入 |

## 文档

- [用户使用手册](docs/用户使用手册.md) —— 面向最终用户的操作说明
- [开发手册](docs/开发手册.md) —— 面向开发者的架构、扩展指南与常见坑