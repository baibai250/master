# 文件合并工具

面向 Windows 的轻量级表格合并桌面工具（WPF / .NET 8）：多文件夹递归扫描 Excel 与 CSV，自动识别编码与分隔符，按列名对齐合并并保留来源追踪，支持多文件按行序并排对比、统计配色与带公式的 Excel 导出。

单文件发布产物 `文件合并工具.exe` 仅约 **0.8 MB**，无需安装，解压即用。

## 核心功能

### 扫描与兼容读取
- **多文件夹递归扫描**：一次添加多个目录，支持开关子文件夹递归，按 `.xlsx` / `.xlsm` / `.xls` / `.csv` 自由过滤，并可在扫描结果中剔除不需要的文件（不影响磁盘原文件）。
- **CSV 自动识别**：自动检测编码（UTF-8 / UTF-16 LE·BE / UTF-32 LE / GBK）与分隔符（逗号 / 分号 / Tab）；纯数字自动转数值，带前导零编号（如 `007`）保持文本。
- **老版 Excel 兼容**：基于 ExcelDataReader 类型化读取 `.xls` / `.xlsx` / `.xlsm`，老版 `.xls` 未声明代码页时自动按 GBK 兜底。

### 对齐合并与预览编辑
- **按列名对齐合并**：以首个有效文件表头为基准（忽略大小写与首尾空格），列顺序不同自动归位，缺列留空、多列忽略，重名列自动追加 `_2` / `_3` 区分。
- **来源可追溯**：每行末尾自动追加「来源文件夹」「来源文件」两列。
- **高性能流式处理**：逐文件流式读取与写出，实测约 15 万行数据合并耗时约 1 秒。
- **预览编辑与撤销**：支持在合并预览中删行、删列，行列共用撤销栈（上限 500 条），不影响磁盘原文件；关闭表头排序防止逐行核对错位。
- **全局异常兜底**：UI 线程异常弹窗提示而不直接闪退，错误日志写入 `%LOCALAPPDATA%\DataTools\crash.log`。

### 并排对比与格式化导出
- **按行序并排对比**：适合同一组测点采集的多份数据横向核对；不同目录的同名文件自动附加文件夹名后缀区分。
- **统计列与配色**：可选附带「最大值 / 最小值 / 极差」三列（默认开启，绿 / 红 / 橙配色，采用 `decimal` 精确计算；仅单个来源有值时自动留空）。
- **带格式导出 `.xlsx`**：表头加粗、冻结首行、按内容计算列宽、同步统计列配色；三列统计写成动态 Excel 公式（`=MAX(...)`、`=MIN(...)`、`=MAX(...)-MIN(...)`），修改原始数据后自动重算。

## 快速使用

1. 目标机安装 [.NET 8 Desktop Runtime](https://dotnet.microsoft.com/zh-cn/download/dotnet/8.0)（Windows 10 / 11）。
2. 双击运行发布产物 `文件合并工具.exe`（窗口标题栏显示当前版本号，如 `文件合并工具 v1.1.0`）。
3. 依次点击 **添加文件夹 → 扫描文件 → 开始合并**，在右侧预览核对，按需切换「按行序对比」视图。
4. 点击 **导出 Excel** 保存结果。

详细界面操作与合并规则见 [用户使用手册](docs/文件合并工具-用户使用手册.md)。

## 开发与构建

### 环境要求
- Windows 10 / 11
- .NET SDK 8.0+（本机在 SDK 10.0.401 下验证通过）
- Visual Studio 2022+ 或 VS Code + C# Dev Kit

### 常用命令

```powershell
# 构建整个解决方案
dotnet build DataTools.slnx -c Release

# 运行主程序
dotnet run --project src\MergeTool\MergeTool.csproj

# 运行单元测试（xUnit v3 独立可执行测试器）
dotnet run --project tests\MergeTool.Tests\MergeTool.Tests.csproj

# 使用发布脚本打包（推荐，输出到 dist\文件合并工具-<版本>\）
pwsh ./publish.ps1

# 或手动发布单文件（框架依赖，目标机需安装 .NET 8 Desktop Runtime）
dotnet publish src\MergeTool\MergeTool.csproj -c Release -r win-x64 --self-contained false
```

手动发布产物位于 `src\MergeTool\bin\Release\net8.0-windows\win-x64\publish\文件合并工具.exe`（自动清理 `.pdb`，仅保留单个 exe）。也可在 Visual Studio 中通过 `src\MergeTool\Properties\PublishProfiles\FolderProfile.pubxml` 发布到自定义目录。

### 版本管理与发版
版本号（`主.次.修订`）统一维护在 `src/MergeTool/MergeTool.csproj` 的 `<Version>` 中，同时反映在窗口标题栏与 exe 文件属性里。发版步骤：

1. 更新 `src/MergeTool/MergeTool.csproj` 中的 `<Version>`；
2. 在 [CHANGELOG.md](CHANGELOG.md) 中补充本次变更记录；
3. 执行 `pwsh ./publish.ps1`，产物生成在 `dist\文件合并工具-<版本>\`；
4. 提交并打标签：`git tag -a mergetool-v1.1.0 -m "文件合并工具 1.1.0"`。

## 目录结构

```text
DataTools.slnx                                解决方案（3 个工程）
publish.ps1                                   按 csproj 版本号一键发布脚本
CHANGELOG.md                                  版本变更记录
src/
  DataTools.Shared/                           共享基础库（类库）
    Services/
      IDialogService.cs                       文件 / 文件夹 / 消息对话框接口
      DialogService.cs                        对话框实现
      XlsxWriter.cs                           流式 xlsx 写出器（ZipArchive + 手写 OOXML）
    Infrastructure/
      ViewModelLocator.cs                     View → ViewModel 自动绑定
      AppExceptionGuard.cs                    全局异常兜底与崩溃日志
      AppInfo.cs                              程序集版本号读取
    Behaviors/
      TextBoxBehavior.cs                      日志框自动滚动到底部
    Themes/
      AppStyles.xaml                          全局界面样式
  MergeTool/                                  文件合并工具主程序（输出：文件合并工具.exe）
    App.xaml(.cs)                             应用入口与依赖注入配置
    Views/MainWindow.xaml(.cs)                主窗口界面
    ViewModels/MainViewModel.cs               主界面交互逻辑与状态管理
    Services/MergeService.cs                  扫描 / 解析 / 合并 / 对比 / 导出
    Properties/PublishProfiles/               Visual Studio 发布配置
    app.ico                                   应用图标
tests/
  MergeTool.Tests/                            单元测试工程（xUnit v3）
    MergeServiceTests.cs                      CSV 编码、列对齐、并排对比与公式导出测试
    XlsxWriterTests.cs                        列名映射、类型往返、样式去重与覆盖写测试
docs/
  文件合并工具-用户使用手册.md                  面向最终用户的操作指南
  开发手册.md                                  面向开发者的架构说明与维护指南
testdata/
  同名文件测试/                                不同目录同名表格的手工回归测试数据与预期结果
```

## 技术栈

| 组件 / 依赖 | 版本 | 用途 |
|---|---|---|
| .NET (WPF) | 8.0 (`net8.0-windows`) | 运行时与桌面 UI 框架 |
| CommunityToolkit.Mvvm | 8.4.2 | MVVM（`ObservableObject` / `RelayCommand`） |
| Microsoft.Extensions.DependencyInjection | 8.0.1 | 依赖注入容器 |
| ExcelDataReader | 3.7.0 | 读取 `.xls` / `.xlsx` / `.xlsm`（纯托管、无原生依赖） |
| `XlsxWriter`（自研） | — | 写出 `.xlsx`（`DataTools.Shared/Services/XlsxWriter.cs`，无第三方依赖） |
| xUnit v3 (`xunit.v3`) | 1.1.0 | 单元测试框架 |

> 早期版本使用 ClosedXML 读写 Excel，其传递依赖（如 `DocumentFormat.OpenXml` 等约 9.6 MB）会将单文件 exe 撑大至 10 MB 左右。现已改为 `ExcelDataReader` 读取 + 自带流式 `XlsxWriter` 写出，单文件体积降至约 **0.8 MB**。

## 相关文档

- [用户使用手册](docs/文件合并工具-用户使用手册.md) —— 安装启动、完整操作步骤与合并规则说明
- [开发手册](docs/开发手册.md) —— 架构设计、模块职责、扩展指南与常见问题
- [变更记录](CHANGELOG.md) —— 版本历史与发版规范
- [同名文件测试说明](testdata/同名文件测试/README.md) —— 多目录同名表格回归测试场景与预期结果
