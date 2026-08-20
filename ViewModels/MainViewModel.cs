using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Collections.ObjectModel;
using System.Text;
using System.Text.RegularExpressions;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using master.Services;

namespace master.ViewModels
{
    public sealed record MethodOption(OutlierMethod Value, string Name);

    /// <summary>分组极差统计表的一行。</summary>
    public sealed record SampleGroupStat
    {
        public string Column { get; init; } = "";
        public string Group { get; init; } = "";
        public string Rows { get; init; } = "";
        public int Count { get; init; }
        public string Min { get; init; } = "";
        public string Max { get; init; } = "";
        public string Range { get; init; } = "";
        public bool Over { get; init; }
    }

    public partial class MainViewModel : ObservableObject
    {
        private readonly IDialogService _dialogs;

        public IReadOnlyList<MethodOption> MethodOptions { get; } = new[]
        {
            new MethodOption(OutlierMethod.MedianReplacement, "中位数替换"),
            new MethodOption(OutlierMethod.MadReplacement, "MAD 替换")
        };

        /// <summary>按当前分组参数实时计算的各样本组 最小值/最大值/极差。</summary>
        public ObservableCollection<SampleGroupStat> GroupStats { get; } = new();

        /// <summary>统计表最多显示的样本组行数，防止病态参数下 UI 卡死。</summary>
        private const int MaxStatsRows = 5000;
        [ObservableProperty] private string _statsNote = "";

        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(GroupHint))]
        private string _numGroups = "10";
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(GroupHint))]
        private string _groupSize = "100";
        [ObservableProperty] private string _threshold = "0.25";
        [ObservableProperty] private string _madFactor = "3.5";
        [ObservableProperty] private string _rangeThreshold = "0.5";
        [ObservableProperty] private string _jitterDigits = "2";
        [ObservableProperty] private string _columns = "1-3";
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(GroupHint))]
        private string _startRow = "0";
        [ObservableProperty] private bool _hasHeader = true;
        [ObservableProperty] private bool _includeHeader = true;
        [ObservableProperty] private bool _transposeOnImport = false;
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(IsMedian))]
        [NotifyPropertyChangedFor(nameof(IsMad))]
        private MethodOption _method;
        [ObservableProperty] private string _formula = "";
        [ObservableProperty] private string _logText = "";
        [ObservableProperty] private string _statusText = "就绪，请导入 CSV 或 Excel 文件。";
        [ObservableProperty] private bool _isBusy;
        [ObservableProperty]
        [NotifyPropertyChangedFor(nameof(GroupHint))]
        private DataTable? _table;

        private DataTable? _backup;

        /// <summary>数值解析缓存：导入/处理后一次性解析，统计与处理复用，避免反复解析字符串。</summary>
        private double?[,]? _parsed;
        private int _parsedRowCount;
        private int _parsedColCount;

        public MainViewModel(IDialogService dialogs)
        {
            _dialogs = dialogs;
            _method = MethodOptions[0];
        }

        /// <summary>
        /// 参数直观说明：根据当前 组数×每组行数 与实际数据行数，
        /// 实时提示分组是否匹配、样本组如何组成、以及建议参数。
        /// </summary>
        public string GroupHint
        {
            get
            {
                int g = ParseInt(NumGroups, 10, 1, int.MaxValue);
                int s = ParseInt(GroupSize, 100, 1, int.MaxValue);
                int start = ParseInt(StartRow, 0, 0, int.MaxValue);
                int n = Table?.Rows.Count ?? 0;
                long needed = (long)g * s;

                string head = $"按“组数 {g} × 每组 {s} 行”垂直堆叠：每列取各块同一偏移（第 i 行）的值组成一个样本组。";

                if (n == 0)
                {
                    if (needed == 100)
                        return head + $" 示例（100 行）：每列 {s} 个样本组、每组 {g} 个值，第 1 个样本组 = 第 {start + 1},{start + 1 + s},…,{start + 1 + (g - 1) * s} 行。导入数据后此处会显示匹配情况。";
                    return head + $" 当前参数共需 {needed} 行。导入数据后此处会显示分组是否匹配。";
                }

                if (g <= 1)
                    return head + $" ⚠ 组数 = 1：每个样本组只有 1 个值，无法比较，不会替换任何数据。建议组数 ≥ 2（如 10）。";

                if (needed > n)
                {
                    string why = s >= n
                        ? $"每组行数 {s} ≥ 数据行数 {n}，每个样本组只有 1 个值，无法比较"
                        : $"参数共需 {needed} 行，数据只有 {n} 行，后 {needed - n} 行缺失";
                    int g2 = Math.Min(g, Math.Max(2, n));
                    int s2 = Math.Max(1, (n + g2 - 1) / g2);
                    return head + $" ⚠ {why}，结果会失真。建议改为：组数 {g2} × 每组行数 {s2}（共 {(long)g2 * s2} 行）。";
                }

                string ok = head + $" ✓ 每列 {s} 个样本组、每组 {g} 个值；第 1 个样本组 = 第 {start + 1},{start + 1 + s},…,{start + 1 + (g - 1) * s} 行";
                long extra = n - needed;
                if (extra > 0) ok += $"（多余 {extra} 行不参与处理）";
                return ok + "。";
            }
        }

        /// <summary>按当前 分组数×每组行数 重建各样本组的 最小值/最大值/极差 统计。</summary>
        /// <summary>把当前表格数值一次性解析为 double?[,] 缓存。</summary>
        private void RebuildParsed()
        {
            _parsed = null;
            if (Table == null)
                return;

            int rowCount = Table.Rows.Count;
            int colCount = Table.Columns.Count;
            var p = new double?[rowCount, colCount];
            Parallel.For(0, rowCount, r =>
            {
                for (int c = 0; c < colCount; c++)
                {
                    string? s = Table.Rows[r][c] as string;
                    if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ||
                        double.TryParse(s, NumberStyles.Float, CultureInfo.CurrentCulture, out v))
                        p[r, c] = v;
                }
            });
            _parsed = p;
            _parsedRowCount = rowCount;
            _parsedColCount = colCount;
        }

        private void RefreshGroupStats()
        {
            GroupStats.Clear();
            StatsNote = "";
            var p = _parsed;
            if (p == null)
                return;

            int g = ParseInt(NumGroups, 10, 1, int.MaxValue);
            int s = ParseInt(GroupSize, 100, 1, int.MaxValue);
            int start = ParseInt(StartRow, 0, 0, int.MaxValue);
            double rangeThreshold = ParseDouble(RangeThreshold, 0.5);
            int rowCount = _parsedRowCount;
            int colCount = _parsedColCount;
            int[] columns = ParseColumns(Columns, colCount);
            if (columns.Length == 0)
                return;

            // 短路：组数 ≤ 1 或 每组行数 ≥ 数据行数 时，任何样本组都凑不齐 2 个值，无需计算
            if (g <= 1 || s >= rowCount)
                return;

            int offsetCount = Math.Min(s, rowCount); // 超出数据行数的偏移不可能有值
            bool truncated = false;
            foreach (int col in columns)
            {
                string colName = ColumnName(col);
                for (int i = 0; i < offsetCount; i++)
                {
                    double? mn = null, mx = null;
                    int cnt = 0;
                    var rows = new List<int>(g);
                    for (int j = 0; j < g; j++)
                    {
                        long rr = (long)start + i + (long)j * s; // long 防 int 溢出
                        if (rr >= rowCount || rr < 0)
                            break;
                        int r = (int)rr;
                        rows.Add(r + 1);
                        double? v = p[r, col];
                        if (v.HasValue)
                        {
                            cnt++;
                            if (!mn.HasValue || v.Value < mn) mn = v.Value;
                            if (!mx.HasValue || v.Value > mx) mx = v.Value;
                        }
                    }
                    if (cnt < 2)
                        continue;

                    if (GroupStats.Count >= MaxStatsRows)
                    {
                        truncated = true;
                        break;
                    }

                    double range = mx!.Value - mn!.Value;
                    GroupStats.Add(new SampleGroupStat
                    {
                        Column = colName,
                        Group = $"组 {i + 1}",
                        Rows = FormatRows(rows),
                        Count = cnt,
                        Min = Fmt(mn.Value),
                        Max = Fmt(mx.Value),
                        Range = Fmt(range),
                        Over = range > rangeThreshold
                    });
                }
                if (truncated)
                    break;
            }
            if (truncated)
                StatsNote = $"样本组过多，仅显示前 {MaxStatsRows} 个";
        }

        private static string FormatRows(IReadOnlyList<int> rows)
        {
            if (rows.Count <= 8)
                return string.Join(",", rows);
            return string.Join(",", rows.Take(3)) + ",…," + string.Join(",", rows.Skip(rows.Count - 3));
        }

        private static string Fmt(double v) => v.ToString("0.######", CultureInfo.InvariantCulture);

        partial void OnNumGroupsChanged(string value) => RefreshGroupStats();
        partial void OnGroupSizeChanged(string value) => RefreshGroupStats();
        partial void OnStartRowChanged(string value) => RefreshGroupStats();
        partial void OnRangeThresholdChanged(string value) => RefreshGroupStats();
        partial void OnColumnsChanged(string value) => RefreshGroupStats();
        partial void OnTableChanged(DataTable? value)
        {
            RebuildParsed();
            RefreshGroupStats();
        }

        private bool HasData() => !IsBusy && Table != null;
        private bool CanImport() => !IsBusy;

        private bool IsMedian => Method?.Value == OutlierMethod.MedianReplacement;
        private bool IsMad => Method?.Value == OutlierMethod.MadReplacement;

        // ---------- 导入 ----------

        [RelayCommand(CanExecute = nameof(CanImport))]
        private async Task ImportCsv()
        {
            string? path = _dialogs.OpenFile("导入 CSV 文件", "CSV 文件 (*.csv)|*.csv|所有文件 (*.*)|*.*");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                var rows = await Task.Run(() => FileService.ReadCsv(path));
                LoadData(PrepareRows(rows), Path.GetFileName(path));
            }
            catch (Exception ex)
            {
                _dialogs.Error("导入 CSV 失败：" + ex.Message, "错误");
            }
            finally
            {
                IsBusy = false;
            }
        }

        [RelayCommand(CanExecute = nameof(CanImport))]
        private async Task ImportExcel()
        {
            string? path = _dialogs.OpenFile("导入 Excel 文件（读取第一个工作表）",
                "Excel 工作簿 (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|所有文件 (*.*)|*.*");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                var rows = await Task.Run(() => FileService.ReadExcel(path));
                LoadData(PrepareRows(rows), Path.GetFileName(path));
            }
            catch (Exception ex)
            {
                _dialogs.Error("导入 Excel 失败：" + ex.Message, "错误");
            }
            finally
            {
                IsBusy = false;
            }
        }

        private List<string?[]> PrepareRows(List<string?[]> rows)
        {
            if (!TransposeOnImport)
                return rows;
            Log("已按「导入时转置」处理（行列互换）。");
            return TransposeRows(rows);
        }

        private static List<string?[]> TransposeRows(List<string?[]> rows)
        {
            if (rows.Count == 0)
                return rows;

            int rowCount = rows.Count;
            int colCount = rows.Max(r => r.Length);
            var result = new List<string?[]>(colCount);
            for (int c = 0; c < colCount; c++)
            {
                var col = new string?[rowCount];
                for (int r = 0; r < rowCount; r++)
                    col[r] = c < rows[r].Length ? rows[r][c] : null;
                result.Add(col);
            }
            return result;
        }

        private void LoadData(List<string?[]> rows, string sourceName)
        {
            if (rows.Count == 0)
            {
                _dialogs.Warn("文件中没有数据。", "提示");
                return;
            }

            int colCount = rows.Max(r => r.Length);
            var dt = BuildTable(rows, colCount);
            if (dt.Rows.Count == 0)
            {
                _dialogs.Warn("除表头外没有数据行。", "提示");
                return;
            }

            _backup = null;
            RestoreCommand.NotifyCanExecuteChanged();

            Table = dt;
            int decimals = DetectDecimalDigits(rows.Skip(HasHeader ? 1 : 0).SelectMany(r => r));
            JitterDigits = decimals.ToString(CultureInfo.InvariantCulture);
            StatusText = $"{sourceName}：{dt.Rows.Count} 行 × {colCount} 列（数据小数位 {decimals} 位）";
            Log($"已导入 {sourceName}（{dt.Rows.Count} 行 × {colCount} 列），识别数据小数位 {decimals} 位，随机小数位数已同步。");
            RefreshCanExecute();
        }

        private DataTable BuildTable(List<string?[]> rows, int colCount)
        {
            var dt = new DataTable();
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int c = 0; c < colCount; c++)
            {
                string name = HasHeader && c < rows[0].Length && !string.IsNullOrWhiteSpace(rows[0][c])
                    ? rows[0][c]!
                    : ColumnName(c);
                string unique = name;
                int k = 2;
                while (!used.Add(unique))
                    unique = name + (k++);
                dt.Columns.Add(unique, typeof(string));
            }

            int start = HasHeader ? 1 : 0;
            for (int r = start; r < rows.Count; r++)
            {
                var vals = new object?[colCount];
                for (int c = 0; c < colCount; c++)
                    vals[c] = c < rows[r].Length ? rows[r][c] : null;
                dt.Rows.Add(vals);
            }
            return dt;
        }

        /// <summary>识别数据中最常见的小数位数（众数，平局取较大者）。</summary>
        private static int DetectDecimalDigits(IEnumerable<string?> cells)
        {
            var counts = new Dictionary<int, int>();
            foreach (string? s in cells)
            {
                if (string.IsNullOrWhiteSpace(s))
                    continue;
                if (!double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out _) &&
                    !double.TryParse(s, NumberStyles.Float, CultureInfo.CurrentCulture, out _))
                    continue;
                int d = CountDecimals(s);
                counts[d] = counts.TryGetValue(d, out int c) ? c + 1 : 1;
            }
            if (counts.Count == 0)
                return 2; // 无数值可识别，保持默认

            int best = -1, bestCount = -1;
            foreach (var kv in counts)
            {
                if (kv.Value > bestCount || (kv.Value == bestCount && kv.Key > best))
                {
                    best = kv.Key;
                    bestCount = kv.Value;
                }
            }
            return Math.Min(best, 9);
        }

        private static int CountDecimals(string s)
        {
            string t = s.Trim();
            int dot = t.IndexOf('.');
            if (dot < 0)
                return 0;
            return t.Substring(dot + 1).TrimEnd('0').Length;
        }

        // ---------- 处理 ----------

        [RelayCommand(CanExecute = nameof(HasData))]
        private async Task Process()
        {
            int groupSize = ParseInt(GroupSize, 100, 1, int.MaxValue);
            int numGroups = ParseInt(NumGroups, 10, 1, int.MaxValue);
            int startRow = ParseInt(StartRow, 0, 0, int.MaxValue);
            double threshold = ParseDouble(Threshold, 0.25);
            double madFactor = ParseDouble(MadFactor, 3.5);
            double rangeThreshold = ParseDouble(RangeThreshold, 0.5);
            int jitterDigits = ParseInt(JitterDigits, 2, 0, 9);
            OutlierMethod method = Method?.Value ?? OutlierMethod.MedianReplacement;
            string methodName = Method?.Name ?? "中位数替换";

            var table = Table!;
            int rowCount = table.Rows.Count;
            int colCount = table.Columns.Count;

            int[] columns = ParseColumns(Columns, colCount);
            if (columns.Length == 0)
            {
                _dialogs.Warn("处理列设置无效。", "提示");
                return;
            }

            var data = _parsed;
            if (data == null || _parsedRowCount != rowCount || _parsedColCount != colCount)
            {
                data = new double?[rowCount, colCount];
                for (int r = 0; r < rowCount; r++)
                {
                    for (int c = 0; c < colCount; c++)
                    {
                        string? s = table.Rows[r][c] as string;
                        if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ||
                            double.TryParse(s, NumberStyles.Float, CultureInfo.CurrentCulture, out v))
                        {
                            data[r, c] = v;
                        }
                    }
                }
            }

            IsBusy = true;
            try
            {
                StatusText = "正在处理…";
                var replacements = await Task.Run(() =>
                    OutlierProcessor.Process(data, rowCount, colCount, startRow, groupSize, numGroups,
                        columns, threshold, rangeThreshold, method, madFactor, jitterDigits));

                _backup = table.Copy();
                RestoreCommand.NotifyCanExecuteChanged();

                Log($"========== 开始记录修改日志（处理方法：{methodName}） ==========");
                foreach (var r in replacements)
                {
                    table.Rows[r.Row][r.Column] = r.NewValue.ToString(CultureInfo.InvariantCulture);
                    Log($"修改: {ColumnName(r.Column)}{r.Row + 1} , 原值={r.OldValue.ToString(CultureInfo.InvariantCulture)}" +
                        $" , 新值={r.NewValue.ToString(CultureInfo.InvariantCulture)}" +
                        $" , 该组中位数={r.Median.ToString(CultureInfo.InvariantCulture)}" +
                        $" , 随机增量={r.Jitter.ToString(CultureInfo.InvariantCulture)}");
                }
                Log($"========== 记录完毕（共替换 {replacements.Count} 个离群值） ==========");
                RebuildParsed();
                RefreshGroupStats();

                StatusText = $"处理完成（{methodName}）：共替换 {replacements.Count} 个离群值。";
                _dialogs.Info(replacements.Count > 0
                    ? $"处理完成！共替换 {replacements.Count} 个离群值，详见下方修改日志。"
                    : "处理完成，未发现需要替换的离群值。", "完成");
            }
            finally
            {
                IsBusy = false;
            }
        }

        // ---------- 导出 ----------

        [RelayCommand(CanExecute = nameof(HasData))]
        private async Task ExportCsv()
        {
            string? path = _dialogs.SaveFile("导出 CSV 文件", "CSV 文件 (*.csv)|*.csv", "processed.csv");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                await Task.Run(() => FileService.WriteCsv(Table!, path, IncludeHeader));
                StatusText = $"已导出到 {path}";
                _dialogs.Info("导出完成。", "完成");
            }
            catch (Exception ex)
            {
                _dialogs.Error("导出 CSV 失败：" + ex.Message, "错误");
            }
            finally
            {
                IsBusy = false;
            }
        }

        [RelayCommand(CanExecute = nameof(HasData))]
        private async Task ExportExcel()
        {
            string? path = _dialogs.SaveFile("导出 Excel 文件", "Excel 工作簿 (*.xlsx)|*.xlsx", "processed.xlsx");
            if (path == null)
                return;
            IsBusy = true;
            try
            {
                await Task.Run(() => FileService.WriteExcel(Table!, path, IncludeHeader));
                StatusText = $"已导出到 {path}";
                _dialogs.Info("导出完成。", "完成");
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

        // ---------- 公式识别 ----------

        [RelayCommand]
        private void ParseFormula()
        {
            if (!TryParseFormula(Formula, out int[] columns, out int minRow,
                    out int groupSize, out int numGroups, out string error))
            {
                _dialogs.Warn("无法识别的公式：" + error, "提示");
                return;
            }

            int headerOffset = HasHeader ? 2 : 1;
            int startRow = Math.Max(0, minRow - headerOffset);

            Columns = string.Join(",", columns);
            GroupSize = groupSize.ToString();
            NumGroups = numGroups.ToString();
            StartRow = startRow.ToString();

            string colLabel = string.Join(",", columns);
            int excelRow = startRow + headerOffset;
            StatusText = $"已从公式识别：列 {colLabel}，Excel 第 {excelRow} 行起（数据行 {startRow}），每组 {groupSize} 行，共 {numGroups} 组";
            Log($"已从公式识别参数：列={colLabel}，起始行={startRow}(0基, Excel 第 {excelRow} 行)，每组 {groupSize} 行，共 {numGroups} 组。");
        }

        // ---------- 其他 ----------

        [RelayCommand(CanExecute = nameof(CanRestore))]
        private void Restore()
        {
            if (_backup == null)
                return;

            Table = _backup;
            _backup = null;
            StatusText = "已还原为处理前的数据。";
            Log("已还原为处理前的数据。");
            RestoreCommand.NotifyCanExecuteChanged();
        }

        private bool CanRestore() => !IsBusy && _backup != null;
        private bool CanClear() => !IsBusy;

        [RelayCommand(CanExecute = nameof(CanClear))]
        private void Clear()
        {
            _backup = null;
            RestoreCommand.NotifyCanExecuteChanged();

            Table = null;
            LogText = "";
            StatusText = "";
            Log("已清空。");
            RefreshCanExecute();
        }

        private void Log(string line)
        {
            LogText += DateTime.Now.ToString("HH:mm:ss") + "  " + line + Environment.NewLine;
            if (LogText.Length > 20000)
                LogText = "……（日志过长，已截断之前的记录）……" + Environment.NewLine + LogText[^15000..];
        }

        private void RefreshCanExecute()
        {
            ImportCsvCommand.NotifyCanExecuteChanged();
            ImportExcelCommand.NotifyCanExecuteChanged();
            ProcessCommand.NotifyCanExecuteChanged();
            ExportCsvCommand.NotifyCanExecuteChanged();
            ExportExcelCommand.NotifyCanExecuteChanged();
            RestoreCommand.NotifyCanExecuteChanged();
            ClearCommand.NotifyCanExecuteChanged();
        }

        partial void OnIsBusyChanged(bool value) => RefreshCanExecute();

        // ---------- 静态解析辅助 ----------

        private static string ColumnName(int index)
        {
            var sb = new StringBuilder();
            int n = index + 1;
            while (n > 0)
            {
                n--;
                sb.Insert(0, (char)('A' + n % 26));
                n /= 26;
            }
            return sb.ToString();
        }

        private static int[] ParseColumns(string text, int colCount)
        {
            text = text?.Trim() ?? "";
            if (text.Length == 0 || text.Equals("all", StringComparison.OrdinalIgnoreCase) || text == "*")
                return Enumerable.Range(0, colCount).ToArray();

            var set = new SortedSet<int>();
            foreach (var part in text.Split(',', ';', ' ', '\t'))
            {
                if (string.IsNullOrWhiteSpace(part))
                    continue;
                if (part.Contains('-'))
                {
                    var p = part.Split('-');
                    if (p.Length == 2 &&
                        int.TryParse(p[0], out int a) && int.TryParse(p[1], out int b))
                    {
                        for (int k = a; k <= b; k++)
                            set.Add(k - 1);
                    }
                }
                else if (int.TryParse(part, out int single))
                {
                    set.Add(single - 1);
                }
            }
            return set.Where(i => i >= 0 && i < colCount).ToArray();
        }

        private static bool TryParseFormula(string formula, out int[] columns,
            out int minRow, out int groupSize, out int numGroups, out string error)
        {
            columns = Array.Empty<int>();
            minRow = 0;
            groupSize = 100;
            numGroups = 10;
            error = "";

            if (string.IsNullOrWhiteSpace(formula))
            {
                error = "公式为空";
                return false;
            }

            var matches = Regex.Matches(formula, @"\$?([A-Za-z]{1,3})\$?(\d+)");
            if (matches.Count == 0)
            {
                error = "未找到单元格引用";
                return false;
            }

            var colLetters = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var rows = new SortedSet<int>();
            foreach (Match m in matches)
            {
                colLetters.Add(m.Groups[1].Value.ToUpperInvariant());
                if (int.TryParse(m.Groups[2].Value, out int row))
                    rows.Add(row);
            }

            if (rows.Count == 0)
            {
                error = "未找到行号";
                return false;
            }

            var colList = colLetters.Select(ColumnNumber)
                                    .Where(n => n > 0)
                                    .Distinct()
                                    .OrderBy(n => n)
                                    .ToArray();
            if (colList.Length == 0)
            {
                error = "列字母无效";
                return false;
            }

            columns = colList;
            minRow = rows.Min();
            numGroups = rows.Count;

            var diffs = new List<int>();
            int prev = 0;
            foreach (int row in rows)
            {
                if (prev != 0)
                    diffs.Add(row - prev);
                prev = row;
            }
            groupSize = diffs.Count == 0
                ? 100
                : diffs.GroupBy(d => d)
                       .OrderByDescending(g => g.Count())
                       .ThenByDescending(g => g.Key)
                       .First().Key;

            return true;
        }

        private static int ColumnNumber(string letters)
        {
            int n = 0;
            foreach (char ch in letters.ToUpperInvariant())
            {
                if (ch < 'A' || ch > 'Z')
                    return 0;
                n = n * 26 + (ch - 'A' + 1);
            }
            return n;
        }

        private static int ParseInt(string? text, int def, int min, int max)
        {
            if (!int.TryParse(text, out int v))
                v = def;
            return Math.Clamp(v, min, max);
        }

        private static double ParseDouble(string? text, double def)
        {
            if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ||
                double.TryParse(text, NumberStyles.Float, CultureInfo.CurrentCulture, out v))
            {
                return v;
            }
            return def;
        }
    }
}