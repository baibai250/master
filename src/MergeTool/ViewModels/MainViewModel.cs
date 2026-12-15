using System;
using System.Collections.ObjectModel;
using System.Collections.Specialized;
using System.ComponentModel;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using DataTools.Shared.Services;
using MergeTool.Services;

namespace MergeTool.ViewModels
{
    /// <summary>扫描结果列表中的一行。</summary>
    public sealed record ScannedFileItem(string Folder, string FileName, string Type, string FullPath);

    /// <summary>对比视图的主键候选列（带勾选状态，可多选）。</summary>
    public sealed partial class ColumnCheckItem : ObservableObject
    {
        public string Name { get; }
        [ObservableProperty] private bool _isSelected;
        public ColumnCheckItem(string name) => Name = name;
    }

    public partial class MainViewModel : ObservableObject
    {
        private readonly IDialogService _dialogs;
        private DataTable? _merged;
        private int _mergedFileCount;

        /// <summary>最近一次扫描到的文件（合并以这份列表为准，可从中移除文件）。</summary>
        private List<MergeFileInfo> _scannedFiles = new();
        private bool _hasScanned;
        private bool _scanStale;

        /// <summary>统一撤销栈：记录被删除的行或列，撤销时按“最近优先”恢复；超过上限丢弃最早记录。</summary>
        private readonly List<UndoEntry> _undoStack = new();
        private const int MaxUndo = 500;
        private bool _undoTruncated;

        /// <summary>撤销条目：统一表示一次被删除的行或列。</summary>
        private abstract record UndoEntry(int Index);
        private sealed record UndoRow(int Index, object?[] Values) : UndoEntry(Index);
        private sealed record UndoCol(int Index, string Name, Type Type, List<object?> Values) : UndoEntry(Index);

        public ObservableCollection<string> Folders { get; } = new();
        public ObservableCollection<ScannedFileItem> ScannedFiles { get; } = new();
        public ObservableCollection<string> Columns { get; } = new();
        public ObservableCollection<ColumnCheckItem> CompareKeys { get; } = new();

        [ObservableProperty] private string? _selectedFolder;
        [ObservableProperty] private bool _includeSubfolders = true;
        [ObservableProperty] private bool _includeXlsx = true;
        [ObservableProperty] private bool _includeXls = true;
        [ObservableProperty] private bool _includeCsv = true;
        /// <summary>对比视图是否附带 最大值 / 最小值 / 极差 三列（默认开启）。</summary>
        [ObservableProperty] private bool _includeStats = true;
        [ObservableProperty] private string _statusText = "请添加文件夹，然后开始合并。";
        [ObservableProperty] private bool _isBusy;
        [ObservableProperty] private string _logText = "";
        [ObservableProperty] private string _summary = "尚未扫描";
        [ObservableProperty] private DataTable? _result;
        [ObservableProperty] private DataRowView? _selectedRow;
        [ObservableProperty] private ScannedFileItem? _selectedScannedFile;
        [ObservableProperty] private string? _selectedColumn;
        [ObservableProperty] private bool _isCompareView;
        [ObservableProperty] private DataTable? _displayTable;

        public MainViewModel(IDialogService dialogs)
        {
            _dialogs = dialogs;
            Folders.CollectionChanged += (_, _) =>
            {
                MarkScanStale();
                RefreshCanExecute();
            };
            CompareKeys.CollectionChanged += OnCompareKeysChanged;
        }

        private bool CanEditInputs() => !IsBusy;
        private bool CanMerge() => !IsBusy && Folders.Count > 0 && (IncludeXlsx || IncludeXls || IncludeCsv);
        private bool CanExport() => !IsBusy && DisplayTable != null && DisplayTable.Columns.Count > 0 && DisplayTable.Rows.Count > 0;

        // ---------- 文件夹管理 ----------

        [RelayCommand(CanExecute = nameof(CanEditInputs))]
        private void AddFolders()
        {
            string[] paths = _dialogs.OpenFolders("选择要合并的文件夹（可多选）");
            if (paths.Length == 0)
                return;

            int added = 0;
            foreach (string p in paths)
            {
                if (!Folders.Contains(p, StringComparer.OrdinalIgnoreCase))
                {
                    Folders.Add(p);
                    added++;
                }
            }
            StatusText = added > 0 ? $"已添加 {added} 个文件夹，当前共 {Folders.Count} 个。" : "没有新增文件夹。";
            Log($"添加文件夹 {added} 个（当前共 {Folders.Count} 个）。");
        }

        [RelayCommand(CanExecute = nameof(CanEditInputs))]
        private void RemoveFolder()
        {
            if (SelectedFolder == null)
                return;
            Folders.Remove(SelectedFolder);
            SelectedFolder = null;
            StatusText = $"当前共 {Folders.Count} 个文件夹。";
        }

        [RelayCommand(CanExecute = nameof(CanEditInputs))]
        private void Clear()
        {
            Folders.Clear();
            ScannedFiles.Clear();
            SelectedFolder = null;
            _merged = null;
            _undoStack.Clear();
            _undoTruncated = false;
            SelectedColumn = null;
            DisplayTable = null;
            IsCompareView = false;
            _scannedFiles = new List<MergeFileInfo>();
            _hasScanned = false;
            _scanStale = false;
            Result = null;
            Summary = "尚未扫描";
            LogText = "";
            StatusText = "已清空，请重新添加文件夹。";
            RefreshCanExecute();
        }

        // ---------- 扫描 / 合并 ----------

        [RelayCommand(CanExecute = nameof(CanMerge))]
        private async Task Scan()
        {
            if (IsBusy)
                return;

            IsBusy = true;
            try
            {
                StatusText = "正在扫描文件…";
                var files = await ScanFilesAsync();
                _scannedFiles = files;
                FillScannedFiles(files);
                _hasScanned = true;
                _scanStale = false;
                Summary = files.Count == 0 ? "未找到符合条件的文件" : $"已扫描 {files.Count} 个文件";
                StatusText = files.Count > 0
                    ? Summary + "，可点击「开始合并」；如需排除某些文件，可在左侧列表中选中并移除。"
                    : "未找到符合条件的文件，请检查文件夹或勾选的文件类型。";
                Log(StatusText);
            }
            catch (Exception ex)
            {
                StatusText = "扫描失败：" + ex.Message;
                Log("扫描失败：" + ex);
                _dialogs.Error("扫描文件时出错：" + ex.Message, "扫描失败");
            }
            finally
            {
                IsBusy = false;
            }
        }

        [RelayCommand(CanExecute = nameof(CanMerge))]
        private async Task Merge()
        {
            if (IsBusy)
                return;

            IsBusy = true;
            try
            {
                List<MergeFileInfo> files;
                if (!_hasScanned || _scanStale)
                {
                    StatusText = "正在扫描文件…";
                    files = await ScanFilesAsync();
                    _scannedFiles = files;
                    FillScannedFiles(files);
                    _hasScanned = true;
                    _scanStale = false;
                }
                else
                {
                    files = _scannedFiles;
                }

                if (files.Count == 0)
                {
                    Summary = "没有可合并的文件";
                    StatusText = "扫描结果为空：可能已在左侧把文件全部移除，请重新扫描。";
                    _dialogs.Warn("没有可合并的文件。请重新扫描，或检查是否把文件都移除了。", "提示");
                    return;
                }

                StatusText = $"正在合并 {files.Count} 个文件…";
                Log($"========== 开始合并（共 {files.Count} 个文件） ==========");
                var merged = await Task.Run(() => MergeService.Merge(files));
                _merged = merged.Table;
                _mergedFileCount = merged.FileCount;
                _undoStack.Clear();
                _undoTruncated = false;
                Result = _merged;

                foreach (string n in merged.Notes)
                    Log(n);
                foreach (string s in merged.Skipped)
                    Log("跳过：" + s);

                Summary = $"合并 {merged.FileCount} 个文件，共 {merged.TotalRows} 行 × {merged.Table.Columns.Count} 列";
                StatusText = Summary + "。列名以第一个文件为准，末尾已追加「来源文件夹」「来源文件」两列。";
                Log($"========== 合并完成：{merged.TotalRows} 行 × {merged.Table.Columns.Count} 列 ==========");
                ExportExcelCommand.NotifyCanExecuteChanged();
                _dialogs.Info(Summary + "。", "合并完成");
            }
            catch (Exception ex)
            {
                // 单个文件损坏已由 MergeService 记入「跳过」，走到这里说明是整体性失败
                StatusText = "合并失败：" + ex.Message;
                Log("合并失败：" + ex);
                _dialogs.Error("合并时出错：" + ex.Message, "合并失败");
            }
            finally
            {
                IsBusy = false;
            }
        }

        private Task<List<MergeFileInfo>> ScanFilesAsync()
        {
            var folders = Folders.ToList();
            bool sub = IncludeSubfolders, xlsx = IncludeXlsx, xls = IncludeXls, csv = IncludeCsv;
            return Task.Run(() => MergeService.ScanFiles(folders, sub, xlsx, xls, csv));
        }

        private void FillScannedFiles(List<MergeFileInfo> files)
        {
            ScannedFiles.Clear();
            foreach (var f in files)
                ScannedFiles.Add(new ScannedFileItem(f.DirectoryPath, f.FileName, f.Extension.TrimStart('.').ToUpperInvariant(), f.FullPath));
        }

        // ---------- 扫描结果：单独移除文件 ----------

        [RelayCommand(CanExecute = nameof(CanRemoveScannedFile))]
        private void RemoveScannedFile()
        {
            if (SelectedScannedFile == null)
                return;

            var item = SelectedScannedFile;
            int before = _scannedFiles.Count;
            _scannedFiles.RemoveAll(f => string.Equals(f.FullPath, item.FullPath, StringComparison.OrdinalIgnoreCase));
            if (_scannedFiles.Count == before)
                return;

            ScannedFiles.Remove(item);
            SelectedScannedFile = null;

            Summary = _scannedFiles.Count == 0 ? "已移除，合并列表为空" : $"已从合并列表移除 1 个文件，剩余 {_scannedFiles.Count} 个";
            StatusText = Summary + "（不影响磁盘上的原文件，重新扫描可恢复）。";
            Log($"从合并列表移除 {item.FileName}（剩余 {_scannedFiles.Count} 个文件）。");
            RemoveScannedFileCommand.NotifyCanExecuteChanged();
        }

        private bool CanRemoveScannedFile() => !IsBusy && SelectedScannedFile != null;

        partial void OnSelectedScannedFileChanged(ScannedFileItem? value) => RemoveScannedFileCommand.NotifyCanExecuteChanged();

        /// <summary>文件夹或文件类型设置变化后，扫描结果视为过期，需重新扫描。</summary>
        private void MarkScanStale()
        {
            _scanStale = true;
            _scannedFiles = new List<MergeFileInfo>();
            ScannedFiles.Clear();
            SelectedScannedFile = null;
            Summary = "设置已变更，请重新扫描";
            StatusText = "文件夹或文件类型设置已变更，请重新扫描后再合并。";
        }

        // ---------- 预览行操作 ----------

        [RelayCommand(CanExecute = nameof(CanDeleteRow))]
        private void DeleteRow()
        {
            if (SelectedRow == null || Result == null)
                return;

            DataRow row = SelectedRow.Row;
            if (row.RowState == DataRowState.Detached)
            {
                SelectedRow = null;
                return;
            }

            string? source = row["来源文件"] as string;
            _undoStack.Add(new UndoRow(Result.Rows.IndexOf(row), row.ItemArray));
            TrimUndo();
            Result.Rows.Remove(row);
            SelectedRow = null;

            Summary = $"合并 {_mergedFileCount} 个文件，共 {Result.Rows.Count} 行 × {Result.Columns.Count} 列";
            StatusText = $"已删除 1 行（来源 {source ?? "未知"}），剩余 {Result.Rows.Count} 行，可点击「撤销删除」恢复。";
            Log($"删除 1 行（来源 {source ?? "未知"}），剩余 {Result.Rows.Count} 行（可撤销）。");
            ExportExcelCommand.NotifyCanExecuteChanged();
            UndoDeleteCommand.NotifyCanExecuteChanged();
        }

        private bool CanDeleteRow() => !IsCompareView && SelectedRow != null && Result != null;

        [RelayCommand(CanExecute = nameof(CanUndoDelete))]
        private void UndoDelete()
        {
            if (_undoStack.Count == 0 || Result == null)
                return;

            UndoEntry entry = _undoStack[^1];
            _undoStack.RemoveAt(_undoStack.Count - 1);

            if (entry is UndoRow r)
                RestoreRow(r);
            else if (entry is UndoCol c)
                RestoreColumn(c);

            UndoDeleteCommand.NotifyCanExecuteChanged();
            ExportExcelCommand.NotifyCanExecuteChanged();
        }

        private bool CanUndoDelete() => !IsCompareView && _undoStack.Count > 0 && Result != null;

        private void RestoreRow(UndoRow u)
        {
            var row = Result!.NewRow();
            int n = Math.Min(u.Values.Length, Result.Columns.Count);
            for (int i = 0; i < n; i++)
                row[i] = u.Values[i] ?? DBNull.Value;
            int insertAt = Math.Clamp(u.Index, 0, Result.Rows.Count);
            Result.Rows.InsertAt(row, insertAt);

            string? source = u.Values.Length > 0 ? u.Values[^1] as string : null;
            StatusText = $"已恢复 1 行（来源 {source ?? "未知"}），当前 {Result.Rows.Count} 行（还剩 {_undoStack.Count} 条可撤销）。";
            Log($"恢复 1 行（来源 {source ?? "未知"}），当前 {Result.Rows.Count} 行。");
        }

        private void RestoreColumn(UndoCol u)
        {
            DataColumn col = Result!.Columns.Add(u.Name, u.Type);
            col.SetOrdinal(Math.Clamp(u.Index, 0, Result.Columns.Count - 1));
            for (int r = 0; r < u.Values.Count && r < Result.Rows.Count; r++)
                Result.Rows[r][col] = u.Values[r] ?? DBNull.Value;
            RefreshColumns();
            StatusText = $"已恢复列 {u.Name}（还剩 {_undoStack.Count} 条可撤销）。";
            Log($"恢复列 {u.Name}。");
        }

        /// <summary>限制撤销栈长度，超出时丢弃最早记录。</summary>
        private void TrimUndo()
        {
            if (_undoStack.Count <= MaxUndo)
                return;
            _undoStack.RemoveAt(0);
            if (!_undoTruncated)
            {
                _undoTruncated = true;
                Log($"撤销记录已达上限（{MaxUndo} 条），更早的删除记录已丢弃。");
            }
        }

        partial void OnSelectedRowChanged(DataRowView? value) => DeleteRowCommand.NotifyCanExecuteChanged();

        partial void OnResultChanged(DataTable? value)
        {
            SelectedRow = null;
            IsCompareView = false;
            DisplayTable = value;
            RefreshColumns();
        }

        // ---------- 预览列操作 ----------

        [RelayCommand(CanExecute = nameof(CanDeleteColumn))]
        private void DeleteColumn()
        {
            if (Result == null || SelectedColumn == null)
                return;
            if (!Result.Columns.Contains(SelectedColumn))
            {
                RefreshColumns();
                return;
            }

            DataColumn col = Result.Columns[SelectedColumn]!;
            int index = Result.Columns.IndexOf(col);
            var values = new List<object?>(Result.Rows.Count);
            foreach (DataRow r in Result.Rows)
                values.Add(r[col]);

            Result.Columns.Remove(SelectedColumn);
            _undoStack.Add(new UndoCol(index, col.ColumnName, col.DataType, values));
            TrimUndo();

            RefreshColumns();
            StatusText = $"已删除列 {col.ColumnName}，剩余 {Result.Columns.Count} 列（可点击「撤销删除」恢复）。";
            Log($"删除列 {col.ColumnName}（剩余 {Result.Columns.Count} 列，可撤销）。");
            ExportExcelCommand.NotifyCanExecuteChanged();
            UndoDeleteCommand.NotifyCanExecuteChanged();
        }

        private bool CanDeleteColumn() => !IsCompareView && Result != null && SelectedColumn != null && Result.Columns.Contains(SelectedColumn);

        partial void OnSelectedColumnChanged(string? value) => DeleteColumnCommand.NotifyCanExecuteChanged();

        /// <summary>按当前结果表刷新「可用列」列表，并校正选中列。</summary>
        private void RefreshColumns()
        {
            bool hadKeys = CompareKeys.Count > 0;
            Columns.Clear();
            CompareKeys.Clear();
            if (Result != null)
                foreach (DataColumn c in Result.Columns)
                {
                    Columns.Add(c.ColumnName);
                    if (c.ColumnName != "来源文件夹" && c.ColumnName != "来源文件")
                        CompareKeys.Add(new ColumnCheckItem(c.ColumnName));
                }

            if (SelectedColumn == null || (Result != null && !Result.Columns.Contains(SelectedColumn)))
                SelectedColumn = Columns.Count > 0 ? Columns[0] : null;

            // 新结果默认勾选第一个候选列；已有勾选状态则保留（避免删列时重置用户选择）
            if (!hadKeys && CompareKeys.Count > 0)
                CompareKeys[0].IsSelected = true;

            DeleteColumnCommand.NotifyCanExecuteChanged();
            UndoDeleteCommand.NotifyCanExecuteChanged();
            BuildCompareByRowOrderCommand.NotifyCanExecuteChanged();
        }

        // ---------- 对比视图 ----------

        /// <summary>勾选项增删时，挂接/解绑属性变化监听，勾选状态变化即刷新「生成对比」按钮。</summary>
        private void OnCompareKeysChanged(object? sender, NotifyCollectionChangedEventArgs e)
        {
            if (e.NewItems != null)
                foreach (ColumnCheckItem item in e.NewItems)
                    item.PropertyChanged += OnCompareKeyItemChanged;
            if (e.OldItems != null)
                foreach (ColumnCheckItem item in e.OldItems)
                    item.PropertyChanged -= OnCompareKeyItemChanged;
        }

        private void OnCompareKeyItemChanged(object? sender, PropertyChangedEventArgs e)
        {
            if (e.PropertyName == nameof(ColumnCheckItem.IsSelected))
                BuildCompareByRowOrderCommand.NotifyCanExecuteChanged();
        }

        /// <summary>按行序（测点/位置序号）逐行对齐各文件的对比视图：适合同一组测点、按同一套顺序采集的多份文件。</summary>
        [RelayCommand(CanExecute = nameof(CanBuildCompareByRowOrder))]
        private void BuildCompareByRowOrder() => BuildCompareView(interactive: true);

        /// <summary>
        /// 生成「按行序对比」视图。<paramref name="interactive"/> 为 false 时（切换统计列勾选后的即时重建）不弹提示框。
        /// </summary>
        private void BuildCompareView(bool interactive)
        {
            if (Result == null)
                return;

            // 勾选的列（按结果表列顺序排列）
            var keys = CompareKeys.Where(i => i.IsSelected).Select(i => i.Name).ToList();
            keys = Result.Columns.Cast<DataColumn>().Select(c => c.ColumnName).Where(keys.Contains).ToList();
            if (keys.Count == 0)
            {
                if (interactive)
                    _dialogs.Warn("请至少勾选一个要对比的列。", "提示");
                return;
            }

            // 按行序（测点序号）把各文件逐行并排
            DataTable? ct = MergeService.BuildCompareByRowOrder(Result, keys, IncludeStats, out string? error);
            if (ct == null)
            {
                if (interactive)
                    _dialogs.Warn(error ?? "无法生成按行序对比视图。", "提示");
                else
                    Log("重建对比视图失败：" + (error ?? "未知原因"));
                return;
            }

            DisplayTable = ct;
            IsCompareView = true;
            Log($"生成按行序对比视图：列 {keys.Count} 个（{string.Join(" / ", keys)}）× {ct.Rows.Count} 个测点，共 {ct.Columns.Count} 列。");
            LogStatColumns(ct);
            RefreshCanExecute();
        }

        /// <summary>在日志里说明统计列：追加了哪些列、多少行因有效数值不足 2 个留空。</summary>
        private void LogStatColumns(DataTable table)
        {
            if (!IncludeStats)
                return;

            var statColumns = table.Columns.Cast<DataColumn>()
                .Where(c => CompareStatColumns.TryMatch(c.ColumnName, out _, out _))
                .ToList();
            if (statColumns.Count == 0)
                return;

            int blank = 0;
            foreach (DataRow r in table.Rows)
                if (statColumns.Any(c => r[c] is DBNull))
                    blank++;

            string names = string.Join(" / ", statColumns.Select(c => c.ColumnName));
            Log($"已追加统计列：{names}。"
                + (blank > 0 ? $"其中 {blank} 行因有效数值不足 2 个留空。" : ""));
        }

        /// <summary>切换「附带最大值/最小值/极差」时，若正在看对比视图则即时重建，无需重新点按钮。</summary>
        partial void OnIncludeStatsChanged(bool value)
        {
            Log(value
                ? "对比视图将附带 最大值 / 最小值 / 极差 三列。"
                : "对比视图只做并排，不附带统计列。");
            if (IsCompareView && Result != null)
                BuildCompareView(interactive: false);
        }

        private bool CanBuildCompareByRowOrder() => !IsBusy && Result != null && CompareKeys.Any(i => i.IsSelected);

        [RelayCommand(CanExecute = nameof(CanReturnToList))]
        private void ReturnToList()
        {
            DisplayTable = Result;
            IsCompareView = false;
            RefreshCanExecute();
        }

        private bool CanReturnToList() => IsCompareView;

        partial void OnIsCompareViewChanged(bool value) => RefreshCanExecute();

        // ---------- 导出 ----------

        [RelayCommand(CanExecute = nameof(CanExport))]
        private async Task ExportExcel()
        {
            if (IsBusy || DisplayTable == null)
                return;
            string? path = _dialogs.SaveFile("导出合并结果", "Excel 工作簿 (*.xlsx)|*.xlsx", IsCompareView ? "对比视图.xlsx" : "合并结果.xlsx");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                await Task.Run(() => MergeService.WriteMergedExcel(DisplayTable, path));
                StatusText = $"已导出到 {path}";
                Log("已导出：" + path);
                _dialogs.Info("导出完成：表头已加粗、首行已冻结、列宽已按内容调整。", "完成");
            }
            catch (Exception ex)
            {
                _dialogs.Error("导出 Excel 失败：" + ex.Message, "错误");
            }
            finally
            {
                IsBusy = false;
            }
        }

        partial void OnIsBusyChanged(bool value) => RefreshCanExecute();

        partial void OnIncludeXlsxChanged(bool value) { MarkScanStale(); RefreshCanExecute(); }
        partial void OnIncludeXlsChanged(bool value) { MarkScanStale(); RefreshCanExecute(); }
        partial void OnIncludeCsvChanged(bool value) { MarkScanStale(); RefreshCanExecute(); }

        private void RefreshCanExecute()
        {
            AddFoldersCommand.NotifyCanExecuteChanged();
            RemoveFolderCommand.NotifyCanExecuteChanged();
            ClearCommand.NotifyCanExecuteChanged();
            RemoveScannedFileCommand.NotifyCanExecuteChanged();
            ScanCommand.NotifyCanExecuteChanged();
            MergeCommand.NotifyCanExecuteChanged();
            ExportExcelCommand.NotifyCanExecuteChanged();
            DeleteColumnCommand.NotifyCanExecuteChanged();
            UndoDeleteCommand.NotifyCanExecuteChanged();
            BuildCompareByRowOrderCommand.NotifyCanExecuteChanged();
            ReturnToListCommand.NotifyCanExecuteChanged();
        }

        private void Log(string line)
        {
            LogText += DateTime.Now.ToString("HH:mm:ss") + "  " + line + Environment.NewLine;
            if (LogText.Length > 20000)
                LogText = "……（日志过长，已截断之前的记录）……" + Environment.NewLine + LogText[^15000..];
        }
    }
}