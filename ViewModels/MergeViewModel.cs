using System;
using System.Collections.ObjectModel;
using System.Data;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using master.Services;

namespace master.ViewModels
{
    /// <summary>扫描结果列表中的一行。</summary>
    public sealed record ScannedFileItem(string Folder, string FileName, string Type, string FullPath);

    public partial class MergeViewModel : ObservableObject
    {
        private readonly IDialogService _dialogs;
        private DataTable? _merged;
        private int _mergedFileCount;

        /// <summary>最近一次扫描到的文件（合并以这份列表为准，可从中移除文件）。</summary>
        private List<MergeFileInfo> _scannedFiles = new();
        private bool _hasScanned;
        private bool _scanStale;

        /// <summary>已删除行的暂存栈（含原行号与整行数据），用于撤销删除；超过上限丢弃最早记录，防止内存无限增长。</summary>
        private readonly List<(int Index, object?[] Values)> _deletedRows = new();
        private const int MaxDeletedRows = 500;
        private bool _undoTruncated;

        /// <summary>已删除列的暂存（含原列序、列名、类型与整列数据），用于撤销删列。</summary>
        private readonly List<(int Index, string Name, Type Type, List<object?> Values)> _deletedColumns = new();
        private const int MaxDeletedColumns = 50;

        public ObservableCollection<string> Folders { get; } = new();
        public ObservableCollection<ScannedFileItem> ScannedFiles { get; } = new();
        public ObservableCollection<string> Columns { get; } = new();

        [ObservableProperty] private string? _selectedFolder;
        [ObservableProperty] private bool _includeSubfolders = true;
        [ObservableProperty] private bool _includeXlsx = true;
        [ObservableProperty] private bool _includeXls = true;
        [ObservableProperty] private bool _includeCsv = true;
        [ObservableProperty] private string _statusText = "请添加文件夹，然后开始合并。";
        [ObservableProperty] private bool _isBusy;
        [ObservableProperty] private string _logText = "";
        [ObservableProperty] private string _summary = "尚未扫描";
        [ObservableProperty] private DataTable? _result;
        [ObservableProperty] private DataRowView? _selectedRow;
        [ObservableProperty] private ScannedFileItem? _selectedScannedFile;
        [ObservableProperty] private string? _selectedColumn;

        public MergeViewModel(IDialogService dialogs)
        {
            _dialogs = dialogs;
            Folders.CollectionChanged += (_, _) =>
            {
                MarkScanStale();
                RefreshCanExecute();
            };
        }

        private bool CanMerge() => !IsBusy && Folders.Count > 0 && (IncludeXlsx || IncludeXls || IncludeCsv);
        private bool CanExport() => !IsBusy && _merged != null && _merged.Columns.Count > 0 && _merged.Rows.Count > 0;

        // ---------- 文件夹管理 ----------

        [RelayCommand]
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

        [RelayCommand]
        private void RemoveFolder()
        {
            if (SelectedFolder == null)
                return;
            Folders.Remove(SelectedFolder);
            SelectedFolder = null;
            StatusText = $"当前共 {Folders.Count} 个文件夹。";
        }

        [RelayCommand]
        private void Clear()
        {
            Folders.Clear();
            ScannedFiles.Clear();
            SelectedFolder = null;
            _merged = null;
            _deletedRows.Clear();
            _undoTruncated = false;
            _deletedColumns.Clear();
            SelectedColumn = null;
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
            IsBusy = true;
            try
            {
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
            finally
            {
                IsBusy = false;
            }
        }

        [RelayCommand(CanExecute = nameof(CanMerge))]
        private async Task Merge()
        {
            List<MergeFileInfo> files;
            if (!_hasScanned || _scanStale)
            {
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

            IsBusy = true;
            try
            {
                StatusText = $"正在合并 {files.Count} 个文件…";
            Log($"========== 开始合并（共 {files.Count} 个文件） ==========");
            var merged = await Task.Run(() => MergeService.Merge(files));
            _merged = merged.Table;
            _mergedFileCount = merged.FileCount;
            _deletedRows.Clear();
            _undoTruncated = false;
            _deletedColumns.Clear();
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

        private bool CanRemoveScannedFile() => SelectedScannedFile != null;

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
            _deletedRows.Add((Result.Rows.IndexOf(row), row.ItemArray));
            if (_deletedRows.Count > MaxDeletedRows)
            {
                _deletedRows.RemoveAt(0);
                if (!_undoTruncated)
                {
                    _undoTruncated = true;
                    Log($"撤销记录已达上限（{MaxDeletedRows} 条），更早的删除记录已丢弃。");
                }
            }
            Result.Rows.Remove(row);
            SelectedRow = null;

            Summary = $"合并 {_mergedFileCount} 个文件，共 {Result.Rows.Count} 行 × {Result.Columns.Count} 列";
            StatusText = $"已删除 1 行（来源 {source ?? "未知"}），剩余 {Result.Rows.Count} 行，可点击「撤销删除」恢复。";
            Log($"删除 1 行（来源 {source ?? "未知"}），剩余 {Result.Rows.Count} 行（可撤销）。");
            ExportExcelCommand.NotifyCanExecuteChanged();
            UndoDeleteCommand.NotifyCanExecuteChanged();
        }

        private bool CanDeleteRow() => SelectedRow != null && Result != null;

        [RelayCommand(CanExecute = nameof(CanUndoDelete))]
        private void UndoDelete()
        {
            if (_deletedRows.Count == 0 || Result == null)
                return;

            int lastIdx = _deletedRows.Count - 1;
            var item = _deletedRows[lastIdx];
            _deletedRows.RemoveAt(lastIdx);
            var (index, values) = item;
            var row = Result.NewRow();
            int n = Math.Min(values.Length, Result.Columns.Count);
            for (int i = 0; i < n; i++)
                row[i] = values[i] ?? DBNull.Value;

            int insertAt = Math.Clamp(index, 0, Result.Rows.Count);
            Result.Rows.InsertAt(row, insertAt);

            string? source = values.Length > 0 ? values[^1] as string : null;
            Summary = $"合并 {_mergedFileCount} 个文件，共 {Result.Rows.Count} 行 × {Result.Columns.Count} 列";
            StatusText = $"已恢复 1 行（来源 {source ?? "未知"}），当前 {Result.Rows.Count} 行，还可撤销 {_deletedRows.Count} 行。";
            Log($"恢复 1 行（来源 {source ?? "未知"}），当前 {Result.Rows.Count} 行。");
            UndoDeleteCommand.NotifyCanExecuteChanged();
            ExportExcelCommand.NotifyCanExecuteChanged();
        }

        private bool CanUndoDelete() => _deletedRows.Count > 0 && Result != null;

        partial void OnSelectedRowChanged(DataRowView? value) => DeleteRowCommand.NotifyCanExecuteChanged();

        partial void OnResultChanged(DataTable? value)
        {
            SelectedRow = null;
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
            _deletedColumns.Add((index, col.ColumnName, col.DataType, values));
            if (_deletedColumns.Count > MaxDeletedColumns)
                _deletedColumns.RemoveAt(0);

            RefreshColumns();
            StatusText = $"已删除列 {col.ColumnName}，剩余 {Result.Columns.Count} 列（可点击「撤销删列」恢复）。";
            Log($"删除列 {col.ColumnName}（剩余 {Result.Columns.Count} 列，可撤销）。");
            ExportExcelCommand.NotifyCanExecuteChanged();
            UndoColumnCommand.NotifyCanExecuteChanged();
        }

        private bool CanDeleteColumn() => Result != null && SelectedColumn != null && Result.Columns.Contains(SelectedColumn);

        [RelayCommand(CanExecute = nameof(CanUndoColumn))]
        private void UndoColumn()
        {
            if (_deletedColumns.Count == 0 || Result == null)
                return;

            int lastIdx = _deletedColumns.Count - 1;
            var item = _deletedColumns[lastIdx];
            _deletedColumns.RemoveAt(lastIdx);

            DataColumn col = Result.Columns.Add(item.Name, item.Type);
            col.SetOrdinal(Math.Clamp(item.Index, 0, Result.Columns.Count - 1));
            for (int r = 0; r < item.Values.Count && r < Result.Rows.Count; r++)
                Result.Rows[r][col] = item.Values[r] ?? DBNull.Value;

            RefreshColumns();
            StatusText = $"已恢复列 {item.Name}（还可撤销删列 {_deletedColumns.Count} 列）。";
            Log($"恢复列 {item.Name}。");
            ExportExcelCommand.NotifyCanExecuteChanged();
            UndoColumnCommand.NotifyCanExecuteChanged();
        }

        private bool CanUndoColumn() => _deletedColumns.Count > 0 && Result != null;

        partial void OnSelectedColumnChanged(string? value) => DeleteColumnCommand.NotifyCanExecuteChanged();

        /// <summary>按当前结果表刷新「可用列」列表，并校正选中列。</summary>
        private void RefreshColumns()
        {
            Columns.Clear();
            if (Result != null)
                foreach (DataColumn c in Result.Columns)
                    Columns.Add(c.ColumnName);

            if (SelectedColumn == null || (Result != null && !Result.Columns.Contains(SelectedColumn)))
                SelectedColumn = Columns.Count > 0 ? Columns[0] : null;

            DeleteColumnCommand.NotifyCanExecuteChanged();
            UndoColumnCommand.NotifyCanExecuteChanged();
        }

        // ---------- 导出 ----------

        [RelayCommand(CanExecute = nameof(CanExport))]
        private async Task ExportExcel()
        {
            if (_merged == null)
                return;
            string? path = _dialogs.SaveFile("导出合并结果", "Excel 工作簿 (*.xlsx)|*.xlsx", "合并结果.xlsx");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                await Task.Run(() => MergeService.WriteMergedExcel(_merged, path));
                StatusText = $"已导出到 {path}";
                Log("已导出：" + path);
                _dialogs.Info("导出完成：表头已加粗、首行已冻结、列宽已按内容调整，并已创建可直接排序/筛选的表格。", "完成");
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
            ScanCommand.NotifyCanExecuteChanged();
            MergeCommand.NotifyCanExecuteChanged();
            ExportExcelCommand.NotifyCanExecuteChanged();
            DeleteColumnCommand.NotifyCanExecuteChanged();
            UndoColumnCommand.NotifyCanExecuteChanged();
        }

        private void Log(string line)
        {
            LogText += DateTime.Now.ToString("HH:mm:ss") + "  " + line + Environment.NewLine;
            if (LogText.Length > 20000)
                LogText = "……（日志过长，已截断之前的记录）……" + Environment.NewLine + LogText[^15000..];
        }
    }
}