# 文件合并工具

多文件夹递归扫描 Excel / CSV，自动识别编码与分隔符，按列名对齐合并并标注来源，支持按行序并排对比与统计导出。

## 目录结构

```
DataTools.slnx                        解决方案（2 个工程）
src/
  DataTools.Shared/                   共享基础库（类库，非 exe）
    Services/IDialogService.cs          文件 / 文件夹 / 消息对话框服务
    Services/DialogService.cs
    Services/XlsxWriter.cs              xlsx 写出器（zip + 手写 OOXML，无第三方依赖）
    Infrastructure/ViewModelLocator.cs  View → ViewModel 自动绑定（与具体软件无关）
    Behaviors/TextBoxBehavior.cs        日志框自动滚动到底部
    Themes/AppStyles.xaml               全局界面样式（按钮 / 表单控件 / 日志框 / DataGrid）
  MergeTool/                          文件合并工具（exe：文件合并工具.exe）
    App.xaml(.cs)
    Views/MainWindow.xaml(.cs)          主窗口
    ViewModels/MainViewModel.cs
    Services/MergeService.cs            扫描 / 读取 / 合并 / 导出
    app.ico  Properties/PublishProfiles/FolderProfile.pubxml
docs/
  文件合并工具-用户使用手册.md
  开发手册.md
testdata/
  同名文件测试/                       不同文件夹同名表格的测试数据与预期结果（见其 README）
```

## 功能特性

- 多文件夹递归扫描，按扩展名过滤 .xlsx / .xlsm / .xls / .csv
- CSV 自动识别编码（UTF-8 / UTF-16 / GBK）与分隔符（逗号/分号/Tab）
- 兼容老版 .xls（Excel 97-2003，ExcelDataReader 类型化读取）
- 按**列名对齐**合并：列顺序不一致也能正确归位，缺列留空、多列忽略
- 每行自动追加「来源文件夹 / 来源文件」两列，方便追溯
- 大文件流式合并（实测约 15 万行 ≈ 1 秒）
- 预览可删行/删列并撤销（上限 500 条），不影响磁盘原文件
- 可按行序生成「多文件并排对比」视图（适合同一组测点采集的多份数据）
- 对比视图可附带「最大值 / 最小值 / 极差」三列（勾选框控制，默认开启；绿/红/橙配色，导出 Excel 同步）
- 导出带格式的 Excel：表头加粗、冻结首行、按内容列宽；三列统计写成 `MAX/MIN` 公式而非死值

## 环境要求

- Windows 10 / 11
- .NET SDK 8.0+（本机在 SDK 10.0.401 下验证通过）
- Visual Studio 2022+（建议）或 VS Code + C# Dev Kit
- 运行发布版的目标机需安装 [.NET 8 Desktop Runtime](https://dotnet.microsoft.com/zh-cn/download/dotnet/8.0)

## 快速开始

```bash
# 构建
dotnet build DataTools.slnx -c Release

# 运行
dotnet run --project src\MergeTool\MergeTool.csproj

# 发布（单个 exe，框架依赖，体积小；目标机需安装 .NET 8 Desktop Runtime）
dotnet publish src\MergeTool\MergeTool.csproj -c Release -r win-x64 --self-contained false
```

发布产物在 `src\MergeTool\bin\Release\net8.0-windows\win-x64\publish\` 下，**只有一个 exe**：`文件合并工具.exe`（约 0.8 MB）。

内置的原生库会在首次启动时自动解压到临时目录。也可以在 Visual Studio 里使用工程的发布配置
`Properties\PublishProfiles\FolderProfile.pubxml`，一键输出到桌面「妙妙小工具」下的同名子文件夹。

### 版本与发布脚本

版本号（`主.次.修订`）写在 `src/MergeTool/MergeTool.csproj` 的 `<Version>` 里，界面上显示在**窗口标题栏**
（如 `文件合并工具 v1.1.0`），exe 属性里也能看到。

```bash
pwsh ./publish.ps1
```

脚本按 csproj 里的版本号发布，产物在 `dist\文件合并工具-1.1.0\`。发版时记得在 [CHANGELOG.md](CHANGELOG.md)
记一条，并打 tag：`git tag -a mergetool-v1.1.0 -m "文件合并工具 1.1.0"`。

## 技术栈

| 依赖 | 版本 | 用途 |
|---|---|---|
| .NET | 8.0 (WPF) | 运行时/界面框架 |
| CommunityToolkit.Mvvm | 8.4.2 | MVVM（ObservableObject / RelayCommand） |
| ExcelDataReader | 3.7.0 | 读取 .xls/.xlsx/.xlsm（纯托管、无原生依赖） |
| XlsxWriter（自带） | — | 写 .xlsx：`DataTools.Shared/Services/XlsxWriter.cs`，zip + 手写 OOXML，无第三方依赖 |
| Microsoft.Extensions.DependencyInjection | 8.0.1 | 依赖注入 |

> 早期版本用 ClosedXML 读写 Excel，但它依赖 DocumentFormat.OpenXml 等约 9.6 MB，把单文件 exe 撑到 10 MB。
> 现在只用 ExcelDataReader 读、自带的 `XlsxWriter` 写，exe 压到约 0.8 MB。

## 文档

- [文件合并工具 用户使用手册](docs/文件合并工具-用户使用手册.md)
- [开发手册](docs/开发手册.md) —— 面向开发者的架构、扩展指南与常见坑
