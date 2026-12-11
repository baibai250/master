using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using DataTools.Shared.Services;
using ExcelDataReader;
using Microsoft.VisualBasic.FileIO;

namespace MergeTool.Services
{
    /// <summary>一个待合并文件的最小描述。</summary>
    public sealed class MergeFileInfo
    {
        public MergeFileInfo(string fullPath)
        {
            FullPath = fullPath;
        }

        public string FullPath { get; }
        public string DirectoryPath => Path.GetDirectoryName(FullPath) ?? "";
        public string FileName => Path.GetFileName(FullPath);
        public string Extension => Path.GetExtension(FullPath).ToLowerInvariant();
    }

    /// <summary>合并结果：类型化的 DataTable + 元信息。</summary>
    public sealed class MergedResult
    {
        public DataTable Table { get; init; } = new();
        public int FileCount { get; init; }
        public int TotalRows { get; init; }
        public IReadOnlyList<string> Notes { get; init; } = Array.Empty<string>();
        public IReadOnlyList<string> Skipped { get; init; } = Array.Empty<string>();
    }

    /// <summary>
    /// 对比视图统计列（最大值 / 最小值 / 极差）的列名后缀与配色。
    /// 预览（DataGrid）与导出 Excel 共用这里的常量，避免两处配色/列名不一致。
    /// </summary>
    public static class CompareStatColumns
    {
        public const string MaxSuffix = "[最大值]";
        public const string MinSuffix = "[最小值]";
        public const string RangeSuffix = "[极差]";

        public const string MaxFontColor = "#047857";   // 深绿
        public const string MaxFillColor = "#ECFDF5";   // 浅绿
        public const string MinFontColor = "#B91C1C";   // 深红
        public const string MinFillColor = "#FEF2F2";   // 浅红
        public const string RangeFontColor = "#B45309"; // 深橙
        public const string RangeFillColor = "#FFFBEB"; // 浅橙

        /// <summary>追加顺序即列顺序：最大值 → 最小值 → 极差。</summary>
        public static readonly string[] AllSuffixes = { MaxSuffix, MinSuffix, RangeSuffix };

        /// <summary>判断列名是否为统计列，并返回对应的字色与底色（十六进制）。</summary>
        public static bool TryMatch(string? columnName, out string fontColor, out string fillColor)
        {
            if (!string.IsNullOrEmpty(columnName))
            {
                if (columnName.EndsWith(MaxSuffix, StringComparison.Ordinal))
                { fontColor = MaxFontColor; fillColor = MaxFillColor; return true; }
                if (columnName.EndsWith(MinSuffix, StringComparison.Ordinal))
                { fontColor = MinFontColor; fillColor = MinFillColor; return true; }
                if (columnName.EndsWith(RangeSuffix, StringComparison.Ordinal))
                { fontColor = RangeFontColor; fillColor = RangeFillColor; return true; }
            }
            fontColor = "";
            fillColor = "";
            return false;
        }
    }

    /// <summary>文件解析结果：表头 + 类型化数据行。</summary>
    internal sealed class FileTable
    {
        public List<string> Headers { get; } = new();
        public List<object?[]> Rows { get; } = new();
    }

    /// <summary>
    /// 多文件夹 Excel/CSV 合并服务：
    /// 递归扫描、CSV 编码/分隔符自动识别、.xls/.xlsx 兼容读取、
    /// 按列名对齐、自动追加来源列、保留数据类型、导出带格式的 .xlsx。
    /// </summary>
    public static class MergeService
    {
        static MergeService()
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        // ---------- 扫描 ----------

        public static List<MergeFileInfo> ScanFiles(
            IReadOnlyList<string> folders,
            bool includeSubfolders,
            bool includeXlsx,
            bool includeXls,
            bool includeCsv)
        {
            var found = new List<(int Index, MergeFileInfo Info)>();
            int folderIndex = 0;

            foreach (string folder in folders.Distinct(StringComparer.OrdinalIgnoreCase))
            {
                if (string.IsNullOrWhiteSpace(folder) || !Directory.Exists(folder))
                    continue;

                IEnumerable<string> files = EnumerateFilesTolerant(folder, includeSubfolders);

                foreach (string file in files)
                {
                    string ext = Path.GetExtension(file).ToLowerInvariant();
                    bool match = (includeXlsx && (ext == ".xlsx" || ext == ".xlsm"))
                              || (includeXls && ext == ".xls")
                              || (includeCsv && ext == ".csv");
                    if (match)
                        found.Add((folderIndex, new MergeFileInfo(file)));
                }
                folderIndex++;
            }

            // 按“用户添加顺序 → 文件名”排序，保证结果与“第一个文件”稳定；
            // 不同文件夹重叠扫描到同一文件时去重，避免同一物理文件被重复合并。
            return found
                .OrderBy(t => t.Index)
                .ThenBy(t => t.Info.FullPath, StringComparer.OrdinalIgnoreCase)
                .Select(t => t.Info)
                .DistinctBy(f => f.FullPath, StringComparer.OrdinalIgnoreCase)
                .ToList();
        }

        /// <summary>
        /// 递归枚举文件。遇到无权限等无法访问的子目录（如 E:System Volume Information）时跳过该目录继续扫描，
        /// 避免 Directory.EnumerateFiles(AllDirectories) 的惰性枚举在迭代时抛出 UnauthorizedAccessException 导致合并崩溃。
        /// 使用非惰性的 GetFiles/GetDirectories，以便在 try/catch 内单独保护每个目录的访问。
        /// </summary>
        private static IEnumerable<string> EnumerateFilesTolerant(string root, bool includeSubfolders)
        {
            var stack = new Stack<string>();
            stack.Push(root);
            while (stack.Count > 0)
            {
                string dir = stack.Pop();

                string[] files;
                string[] subdirs;
                try
                {
                    files = Directory.GetFiles(dir);
                    subdirs = includeSubfolders ? Directory.GetDirectories(dir) : Array.Empty<string>();
                }
                catch (UnauthorizedAccessException)
                {
                    continue;
                }
                catch (IOException)
                {
                    continue;
                }

                for (int i = 0; i < files.Length; i++)
                    yield return files[i];
                for (int i = 0; i < subdirs.Length; i++)
                    stack.Push(subdirs[i]);
            }
        }

        // ---------- 合并 ----------

        public static MergedResult Merge(IReadOnlyList<MergeFileInfo> files)
        {
            var skipped = new List<string>();
            var notes = new List<string>();

            // 先读第一个“有效”文件，以其表头为合并基准（前几个文件损坏/为空时自动顺延）
            MergeFileInfo? firstInfo = null;
            FileTable? firstTable = null;
            foreach (var file in files)
            {
                try
                {
                    FileTable table = ReadFile(file, out string note);
                    if (table.Headers.Count == 0 && table.Rows.Count == 0)
                    {
                        skipped.Add($"{file.FileName}：文件为空");
                        continue;
                    }
                    firstInfo = file;
                    firstTable = table;
                    notes.Add(note);
                    break;
                }
                catch (Exception ex)
                {
                    skipped.Add($"{file.FileName}：{ex.Message}");
                }
            }

            if (firstInfo == null || firstTable == null)
            {
                return new MergedResult
                {
                    Table = new DataTable(),
                    FileCount = 0,
                    TotalRows = 0,
                    Skipped = skipped
                };
            }

            List<string> headers = NormalizeHeaders(firstTable.Headers);

            var dt = new DataTable();
            foreach (string h in headers)
                dt.Columns.Add(h, typeof(object));

            // 若被合并文件本身已含「来源文件夹/来源文件」列（如再次合并上次导出的工作簿），
            // 直接复用已有列，避免 DuplicateNameException；AppendRows 会以新来源信息覆盖原值。
            if (!HasColumn(dt, "来源文件夹"))
                dt.Columns.Add("来源文件夹", typeof(string));
            if (!HasColumn(dt, "来源文件"))
                dt.Columns.Add("来源文件", typeof(string));

            // 流式合并：一次只保留一个文件在内存；BeginLoadData 跳过约束/索引维护，显著加快大表装载
            int fileCount = 0;
            dt.BeginLoadData();
            try
            {
                AppendRows(dt, firstInfo, firstTable, headers);
                fileCount++;

                foreach (var file in files)
                {
                    if (ReferenceEquals(file, firstInfo))
                        continue;

                    try
                    {
                        FileTable table = ReadFile(file, out string note);
                        if (table.Headers.Count == 0 && table.Rows.Count == 0)
                        {
                            skipped.Add($"{file.FileName}：文件为空");
                            continue;
                        }
                        notes.Add(note);
                        AppendRows(dt, file, table, headers);
                        fileCount++;
                    }
                    catch (Exception ex)
                    {
                        skipped.Add($"{file.FileName}：{ex.Message}");
                    }
                }
            }
            finally
            {
                dt.EndLoadData();
            }

            return new MergedResult
            {
                Table = dt,
                FileCount = fileCount,
                TotalRows = dt.Rows.Count,
                Notes = notes,
                Skipped = skipped
            };
        }

        /// <summary>把一个文件的行按列名映射后追加到结果表（一次只保留一个文件在内存）。</summary>
        private static void AppendRows(DataTable dt, MergeFileInfo info, FileTable table, IReadOnlyList<string> headers)
        {
            int[] map = BuildColumnMap(table.Headers, headers);
            string dir = info.DirectoryPath;
            string name = info.FileName;
            int dirIdx = FindColumn(dt, "来源文件夹");
            int fileIdx = FindColumn(dt, "来源文件");
            int colCount = dt.Columns.Count;
            foreach (var row in table.Rows)
            {
                var vals = new object?[colCount];
                for (int i = 0; i < headers.Count; i++)
                {
                    int src = map[i];
                    vals[i] = src >= 0 && src < row.Length ? row[src] : null;
                }
                vals[dirIdx] = dir;
                vals[fileIdx] = name;
                dt.Rows.Add(vals);
            }
        }

        /// <summary>按名称（忽略大小写）查找列索引，找不到返回 -1。</summary>
        private static int FindColumn(DataTable dt, string name)
        {
            for (int i = 0; i < dt.Columns.Count; i++)
                if (string.Equals(dt.Columns[i].ColumnName, name, StringComparison.OrdinalIgnoreCase))
                    return i;
            return -1;
        }

        private static bool HasColumn(DataTable dt, string name) => FindColumn(dt, name) >= 0;

        // ---------- 读取 ----------

        private static FileTable ReadFile(MergeFileInfo file, out string note)
        {
            if (file.Extension == ".csv")
            {
                FileTable t = ReadCsvTyped(file.FullPath, out string encoding, out char delimiter);
                note = $"CSV  {file.FileName}：{encoding}，分隔符 [{DelimiterName(delimiter)}]";
                PadHeaders(t);
                return t;
            }
            if (file.Extension == ".xls" || file.Extension == ".xlsx" || file.Extension == ".xlsm")
            {
                FileTable t = ReadExcelTyped(file.FullPath);
                note = $"Excel  {file.FileName}：读取第一个工作表";
                PadHeaders(t);
                return t;
            }
            throw new NotSupportedException("不支持的文件类型：" + file.Extension);
        }

        private static void PadHeaders(FileTable table)
        {
            if (table.Rows.Count == 0)
                return;
            int maxWidth = table.Rows.Max(r => r.Length);
            while (table.Headers.Count < maxWidth)
                table.Headers.Add("列" + (table.Headers.Count + 1));
        }

        // ---------- CSV：编码 / 分隔符自动识别 + 类型转换 ----------

        private static FileTable ReadCsvTyped(string path, out string encodingName, out char delimiter)
        {
            // 只读取文件头部（64KB）做编码/分隔符识别，正文用流式解析，避免大文件整体驻留内存
            byte[] head = ReadHead(path, 64 * 1024);
            Encoding encoding = DetectEncoding(head, out encodingName);
            string headText = Decode(encoding, head);
            delimiter = DetectDelimiter(headText);

            var result = new FileTable();
            using var fs = File.OpenRead(path);
            using var reader = new StreamReader(fs, encoding, true, 64 * 1024);
            using var parser = new TextFieldParser(reader)
            {
                TextFieldType = FieldType.Delimited,
                Delimiters = new[] { delimiter.ToString() },
                HasFieldsEnclosedInQuotes = true,
                TrimWhiteSpace = false
            };

            bool first = true;
            while (!parser.EndOfData)
            {
                string[]? fields = parser.ReadFields();
                if (fields == null)
                    continue;
                if (first)
                {
                    result.Headers.Clear();
                    result.Headers.AddRange(fields.Select(f => (f ?? "").Trim()));
                    first = false;
                }
                else
                {
                    var vals = new object?[fields.Length];
                    for (int i = 0; i < fields.Length; i++)
                        vals[i] = ParseCsvCell(fields[i]);
                    result.Rows.Add(vals);
                }
            }
            return result;
        }

        /// <summary>读取文件开头最多 maxBytes 字节（用于编码/分隔符识别）。</summary>
        private static byte[] ReadHead(string path, int maxBytes)
        {
            using var fs = File.OpenRead(path);
            if (fs.Length <= maxBytes)
            {
                var all = new byte[fs.Length];
                fs.ReadExactly(all);
                return all;
            }
            var head = new byte[maxBytes];
            fs.ReadExactly(head);
            return head;
        }

        private static string Decode(Encoding encoding, byte[] bytes)
        {
            string content = encoding.GetString(bytes);
            if (content.Length > 0 && content[0] == '﻿')
                content = content.Substring(1);
            return content;
        }

        private static Encoding DetectEncoding(byte[] bytes, out string name)
        {
            if (bytes.Length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xFE && bytes[2] == 0x00 && bytes[3] == 0x00)
            { name = "UTF-32 LE"; return Encoding.UTF32; }
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            { name = "UTF-8 (BOM)"; return new UTF8Encoding(true); }
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            { name = "UTF-16 LE"; return Encoding.Unicode; }
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            { name = "UTF-16 BE"; return Encoding.BigEndianUnicode; }

            if (LooksLikeUtf16(bytes, littleEndian: true))
            { name = "UTF-16 LE"; return Encoding.Unicode; }
            if (LooksLikeUtf16(bytes, littleEndian: false))
            { name = "UTF-16 BE"; return Encoding.BigEndianUnicode; }

            try
            {
                var utf8 = new UTF8Encoding(false, true);
                utf8.GetString(bytes);
                name = "UTF-8";
                return new UTF8Encoding(false);
            }
            catch (DecoderFallbackException)
            {
                name = "GBK（中文/ANSI）";
                return Encoding.GetEncoding(936);
            }
        }

        /// <summary>无 BOM 的 UTF-16 启发式检测：ASCII 字符的偶数/奇数位应出现大量 0x00。</summary>
        private static bool LooksLikeUtf16(byte[] bytes, bool littleEndian)
        {
            int n = Math.Min(bytes.Length, 4096);
            if (n < 8)
                return false;
            int zeros = 0, nonZeros = 0, pairs = 0;
            for (int i = 0; i + 1 < n; i += 2)
            {
                pairs++;
                byte a = bytes[i];
                byte b = bytes[i + 1];
                byte lo = littleEndian ? a : b;
                byte hi = littleEndian ? b : a;
                if (hi == 0) zeros++;
                if (lo != 0) nonZeros++;
            }
            return zeros / (double)pairs > 0.3 && nonZeros / (double)pairs > 0.3;
        }

        private static char DetectDelimiter(string content)
        {
            var lines = new List<string>();
            using var sr = new StringReader(content);
            string? line;
            int guard = 0;
            while ((line = sr.ReadLine()) != null && guard++ < 30)
            {
                if (!string.IsNullOrWhiteSpace(line))
                    lines.Add(line);
            }

            char best = ',';
            double bestScore = -1;
            foreach (char d in new[] { ',', ';', '	' })
            {
                double score = ScoreDelimiter(lines, d);
                if (score > bestScore)
                {
                    bestScore = score;
                    best = d;
                }
            }
            return best;
        }

        private static double ScoreDelimiter(IReadOnlyList<string> lines, char delimiter)
        {
            var counts = lines.Select(l => CountFields(l, delimiter)).Where(c => c > 1).ToList();
            if (counts.Count == 0)
                return 0;

            int mode = counts.GroupBy(c => c).OrderByDescending(g => g.Count()).First().Key;
            double consistency = counts.Count(c => c == mode) / (double)lines.Count;
            return mode * 10 + consistency * 100;
        }

        /// <summary>引号感知的字段计数（用于分隔符识别采样）。</summary>
        private static int CountFields(string line, char delimiter)
        {
            int count = 1;
            bool inQuotes = false;
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (c == '"')
                    inQuotes = !inQuotes;
                else if (c == delimiter && !inQuotes)
                    count++;
            }
            return count;
        }

        /// <summary>
        /// CSV 单元格类型转换：
        /// 纯数字 → double（便于统计求和）；带前导零的编号（007、0001）→ 保持文本；
        /// 其余保持文本。
        /// </summary>
        private static object? ParseCsvCell(string? raw)
        {
            if (string.IsNullOrEmpty(raw))
                return null;
            string t = raw.Trim();
            if (t.Length == 0)
                return null;

            if (IsLeadingZeroNumber(t))
                return t;

            if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ||
                double.TryParse(t, NumberStyles.Float, CultureInfo.CurrentCulture, out v))
                return v;

            return t;
        }

        /// <summary>判断是否带前导零的数字编号（如 007、-001），避免转成数值后丢失前导零。</summary>
        private static bool IsLeadingZeroNumber(string s)
        {
            int start = s.Length > 0 && s[0] == '-' ? 1 : 0;
            if (s.Length - start < 2 || s[start] != '0')
                return false;
            for (int i = start + 1; i < s.Length; i++)
            {
                if ((uint)(s[i] - '0') > 9)
                    return false;
            }
            return true;
        }

        private static string DelimiterName(char d) => d switch
        {
            ',' => "逗号",
            ';' => "分号",
            '	' => "Tab",
            _ => d.ToString()
        };

        // ---------- Excel（.xls / .xlsx / .xlsm） ----------

        /// <summary>
        /// 用 ExcelDataReader 读取第一个工作表（自动识别 .xls / .xlsx / .xlsm），
        /// 单元格保持原生类型（数字 / 日期 / 布尔 / 文本），错误值转 "#ERROR!"。
        /// </summary>
        private static FileTable ReadExcelTyped(string path)
        {
            var result = new FileTable();
            using var fs = File.OpenRead(path);
            using var reader = ExcelReaderFactory.CreateReader(fs, new ExcelReaderConfiguration
            {
                FallbackEncoding = Encoding.GetEncoding(936) // 老 .xls 未声明代码页时按 GBK 兜底
            });

            bool first = true;
            while (reader.Read())
            {
                int width = reader.FieldCount;
                var vals = new object?[width];
                for (int c = 0; c < width; c++)
                    vals[c] = CellToObject(reader, c);

                if (first)
                {
                    result.Headers.Clear();
                    result.Headers.AddRange(vals.Select(v => (v?.ToString() ?? "").Trim()));
                    first = false;
                }
                else
                    result.Rows.Add(vals);
            }
            return result;
        }

        /// <summary>ExcelDataReader 单元格转对象：类型已由读取器解析，错误值统一转 "#ERROR!"。</summary>
        private static object? CellToObject(IExcelDataReader reader, int column)
        {
            try
            {
                if (reader.GetCellError(column) != null)
                    return "#ERROR!";
                object? v = reader.GetValue(column);
                if (v == null)
                    return null;
                return v is string s ? s : v;
            }
            catch
            {
                return "#ERROR!";
            }
        }

        // ---------- 按列名对齐 ----------

        private static List<string> NormalizeHeaders(IReadOnlyList<string> rawHeaders)
        {
            var result = new List<string>();
            var used = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < rawHeaders.Count; i++)
            {
                string h = (rawHeaders[i] ?? "").Trim();
                if (h.Length == 0)
                    h = "列" + (i + 1);
                string unique = h;
                int k = 2;
                while (!used.Add(unique))
                    unique = h + "_" + k++;
                result.Add(unique);
            }
            return result;
        }

        /// <summary>把“源表头”映射到“目标表头”的列索引，未找到的列映射为 -1。</summary>
        private static int[] BuildColumnMap(IReadOnlyList<string> sourceHeaders, IReadOnlyList<string> targetHeaders)
        {
            var indexByName = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase);
            for (int i = 0; i < sourceHeaders.Count; i++)
            {
                string key = (sourceHeaders[i] ?? "").Trim();
                if (key.Length == 0)
                    key = "列" + (i + 1);
                if (!indexByName.ContainsKey(key))
                    indexByName[key] = i;
            }

            var map = new int[targetHeaders.Count];
            for (int i = 0; i < targetHeaders.Count; i++)
                map[i] = indexByName.TryGetValue(targetHeaders[i], out int idx) ? idx : -1;
            return map;
        }

        /// <summary>
        /// 按行序（测点/位置序号）对齐各文件的对比视图：适合同一组测点、按同一套顺序采集的多份文件
        /// （各文件的时间戳/数值都不同，但逐行对应同一个测点位置）。
        /// 输出为「测点序号」+ 每个所选列 × 每个文件并排；第 i 行 = 各文件各自的第 i 行，
        /// 某文件行数不足时对应格留空。这样 6 份 1000 行的扫描可完整逐行并排对比。
        /// 不同文件夹下的同名文件按「来源文件夹 + 来源文件」区分，列头自动加文件夹后缀，
        /// 避免多份同名文件被当成同一份而直接首尾拼接。
        /// </summary>
        public static DataTable? BuildCompareByRowOrder(DataTable source, IReadOnlyList<string> columns, out string? error)
            => BuildCompareByRowOrder(source, columns, includeStats: true, out error);

        /// <summary>
        /// 同上；<paramref name="includeStats"/> 为 true 时，在每个对比列的文件值之后
        /// 追加「最大值 / 最小值 / 极差」三列（每行对该列各文件的取值求值）。
        /// </summary>
        public static DataTable? BuildCompareByRowOrder(
            DataTable source,
            IReadOnlyList<string> columns,
            bool includeStats,
            out string? error)
        {
            error = null;
            if (source == null || columns == null || columns.Count == 0)
            {
                error = "请至少选择一个要对比的列。";
                return null;
            }
            foreach (string k in columns)
            {
                if (!source.Columns.Contains(k))
                {
                    error = $"找不到列 {k}。";
                    return null;
                }
            }

            bool hasFolderCol = source.Columns.Contains("来源文件夹");
            bool hasFileCol = source.Columns.Contains("来源文件");
            if (!hasFolderCol && !hasFileCol)
            {
                error = "缺少来源列，无法按文件对比。";
                return null;
            }

            // 按来源完整路径分组（文件夹 + 文件名），仅剩单个来源列时退回原逻辑；
            // 不同文件夹下的同名文件因此不会被拼成同一份。
            var groups = new List<CompareSourceGroup>();
            var groupByKey = new Dictionary<string, CompareSourceGroup>(StringComparer.OrdinalIgnoreCase);
            foreach (DataRow r in source.Rows)
            {
                string folder = hasFolderCol ? (r["来源文件夹"] as string) ?? "" : "";
                string file = hasFileCol ? (r["来源文件"] as string) ?? "" : "";

                string key;
                if (hasFolderCol && hasFileCol)
                    key = string.IsNullOrWhiteSpace(folder) ? file : Path.Combine(folder, file);
                else if (hasFileCol)
                    key = file;
                else
                    key = folder;
                if (string.IsNullOrWhiteSpace(key))
                    key = "(无来源)";

                if (!groupByKey.TryGetValue(key, out CompareSourceGroup? group))
                {
                    group = new CompareSourceGroup(key, folder, file);
                    groupByKey[key] = group;
                    groups.Add(group);
                }
                group.Rows.Add(r);
            }
            if (groups.Count == 0)
            {
                error = "没有可对比的数据。";
                return null;
            }

            // 列头默认用文件名；若不同文件夹下存在同名文件，则加“去除公共目录后的文件夹后缀”区分
            var labels = new Dictionary<string, string>(StringComparer.Ordinal);
            var usedLabels = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var baseLabel = groups.ToDictionary(
                g => g.Key,
                g => hasFileCol && !string.IsNullOrWhiteSpace(g.FileName) ? g.FileName : g.Key,
                StringComparer.OrdinalIgnoreCase);
            var baseLabelCounts = baseLabel.Values
                .GroupBy(n => n, StringComparer.OrdinalIgnoreCase)
                .ToDictionary(g => g.Key, g => g.Count(), StringComparer.OrdinalIgnoreCase);

            foreach (var g in groups)
            {
                string label = baseLabel[g.Key];
                if (baseLabelCounts.TryGetValue(label, out int count) && count > 1
                    && hasFolderCol && !string.IsNullOrWhiteSpace(g.Folder))
                {
                    var peers = groups
                        .Where(o => string.Equals(baseLabel[o.Key], label, StringComparison.OrdinalIgnoreCase))
                        .Select(o => o.Folder)
                        .ToList();
                    string suffix = FolderSuffixForLabel(g.Folder, peers);
                    if (suffix.Length > 0)
                        label = $"{label} ({suffix})";
                }

                int n = 2;
                string candidate = label;
                while (!usedLabels.Add(candidate))
                    candidate = $"{label} ({n++})";
                label = candidate;
                labels[g.Key] = label;
            }

            // 输出：首列为「测点序号」，其后每个所选列 × 每个文件并排；
            // 若需要统计列，则紧跟在该列的文件值之后追加 最大值 / 最小值 / 极差
            var outTable = new DataTable();
            outTable.Columns.Add("测点序号", typeof(int));

            var srcColIdx = new int[columns.Count];
            var outColIdx = new int[columns.Count, groups.Count];
            var statColIdx = new int[columns.Count, 3];
            for (int c = 0; c < columns.Count; c++)
            {
                string k = columns[c];
                srcColIdx[c] = source.Columns[k]!.Ordinal;
                for (int gi = 0; gi < groups.Count; gi++)
                {
                    outColIdx[c, gi] = outTable.Columns.Count;
                    outTable.Columns.Add($"{k}[{labels[groups[gi].Key]}]", typeof(object));
                }
                if (includeStats)
                {
                    for (int s = 0; s < CompareStatColumns.AllSuffixes.Length; s++)
                    {
                        statColIdx[c, s] = outTable.Columns.Count;
                        outTable.Columns.Add(k + CompareStatColumns.AllSuffixes[s], typeof(object));
                    }
                }
            }

            int maxRows = 0;
            foreach (var g in groups)
                maxRows = Math.Max(maxRows, g.Rows.Count);

            // 第 i 行 = 各文件各自的第 i 行（行序即测点序号），文件行数不足留空
            outTable.BeginLoadData();
            try
            {
                for (int i = 0; i < maxRows; i++)
                {
                    DataRow outRow = outTable.NewRow();
                    outRow[0] = i + 1;
                    for (int gi = 0; gi < groups.Count; gi++)
                    {
                        var g = groups[gi];
                        if (i >= g.Rows.Count)
                            continue;
                        DataRow srcRow = g.Rows[i];
                        for (int c = 0; c < columns.Count; c++)
                        {
                            object val = srcRow[srcColIdx[c]];
                            if (val is not DBNull)
                                outRow[outColIdx[c, gi]] = val;
                        }
                    }

                    if (includeStats)
                    {
                        for (int c = 0; c < columns.Count; c++)
                            FillStatCells(outRow, srcColIdx[c], statColIdx[c, 0], statColIdx[c, 1], statColIdx[c, 2], groups, i);
                    }

                    outTable.Rows.Add(outRow);
                }
            }
            finally
            {
                outTable.EndLoadData();
            }

            return outTable;
        }

        /// <summary>
        /// 为一行中的某个对比列写入 最大值 / 最小值 / 极差。
        /// 空值与非数字文本跳过；有效数值少于 2 个时三列保持空白（否则极差 0 会被误读成“完全一致”）。
        /// 用 decimal 计算，避免 0.3 − 0.1 这类二进制浮点噪声，同时保留原始精度。
        /// </summary>
        private static void FillStatCells(
            DataRow outRow,
            int srcColumnIndex,
            int maxColIndex,
            int minColIndex,
            int rangeColIndex,
            IReadOnlyList<CompareSourceGroup> groups,
            int rowIndex)
        {
            var values = new List<decimal>(groups.Count);
            foreach (var g in groups)
            {
                if (rowIndex >= g.Rows.Count)
                    continue;
                if (TryToNumber(g.Rows[rowIndex][srcColumnIndex], out decimal value))
                    values.Add(value);
            }

            if (values.Count < 2)
                return;

            decimal max = values[0];
            decimal min = values[0];
            for (int i = 1; i < values.Count; i++)
            {
                if (values[i] > max) max = values[i];
                if (values[i] < min) min = values[i];
            }

            outRow[maxColIndex] = max;
            outRow[minColIndex] = min;
            outRow[rangeColIndex] = max - min;
        }

        private static readonly NumberStyles NumberTextStyles = NumberStyles.Float | NumberStyles.AllowThousands;

        /// <summary>
        /// 把单元格值当作数字读取：数值型直接转换；文本能解析成数字（如 "12.5"、"1,024"）也参与；
        /// 空值、日期、纯文本（如 "未测"、"#ERROR!"）返回 false。
        /// </summary>
        private static bool TryToNumber(object? value, out decimal number)
        {
            number = 0m;
            switch (value)
            {
                case null:
                case DBNull:
                    return false;
                case decimal d:
                    number = d;
                    return true;
                case int i:
                    number = i;
                    return true;
                case long l:
                    number = l;
                    return true;
                case short s:
                    number = s;
                    return true;
                case byte b:
                    number = b;
                    return true;
                case sbyte sb:
                    number = sb;
                    return true;
                case ushort us:
                    number = us;
                    return true;
                case uint ui:
                    number = ui;
                    return true;
                case ulong ul:
                    number = ul;
                    return true;
                case double db:
                    if (double.IsNaN(db) || double.IsInfinity(db)
                        || db < (double)decimal.MinValue || db > (double)decimal.MaxValue)
                        return false;
                    number = Convert.ToDecimal(db);
                    return true;
                case float f:
                    if (float.IsNaN(f) || float.IsInfinity(f))
                        return false;
                    number = Convert.ToDecimal(f);
                    return true;
                case string str:
                    return TryParseNumberText(str, out number);
                default:
                    return false;
            }
        }

        private static bool TryParseNumberText(string text, out decimal number)
        {
            number = 0m;
            string t = text.Trim();
            if (t.Length == 0)
                return false;
            return decimal.TryParse(t, NumberTextStyles, CultureInfo.InvariantCulture, out number)
                || decimal.TryParse(t, NumberTextStyles, CultureInfo.CurrentCulture, out number);
        }

        /// <summary>按来源完整路径分组的行集合（用于按行序对比）。</summary>
        private sealed record CompareSourceGroup(string Key, string Folder, string FileName)
        {
            public List<DataRow> Rows { get; } = new();
        }

        /// <summary>
        /// 生成用于列头的文件夹后缀：先求同名文件各文件夹的公共目录前缀，
        /// 再取本文件夹在公共前缀之后的部分，如 C:\a\2026-01 与 C:\a\2026-02 分别得到 2026-01 / 2026-02。
        /// </summary>
        private static string FolderSuffixForLabel(string folder, IReadOnlyList<string> peerFolders)
        {
            string common = folder;
            foreach (string peer in peerFolders)
                common = CommonDirectoryPrefix(common, peer);

            if (common.Length == 0)
                return folder.TrimStart('\\', '/');

            string prefix = common.EndsWith("\\", StringComparison.Ordinal) ? common : common + "\\";
            string suffix = folder.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)
                ? folder.Substring(prefix.Length).TrimStart('\\', '/')
                : folder.TrimStart('\\', '/');
            return suffix.Length == 0 ? folder.Trim('\\', '/') : suffix;
        }

        /// <summary>求两个目录路径的公共目录前缀（按目录分段，忽略大小写）。</summary>
        private static string CommonDirectoryPrefix(string a, string b)
        {
            string[] av = a.Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            string[] bv = b.Split(new[] { '\\', '/' }, StringSplitOptions.RemoveEmptyEntries);
            int n = Math.Min(av.Length, bv.Length);
            int i = 0;
            while (i < n && string.Equals(av[i], bv[i], StringComparison.OrdinalIgnoreCase))
                i++;
            return i == 0 ? "" : string.Join("\\", av.Take(i));
        }

                // ---------- 导出（表头加粗 / 冻结首行 / 按内容列宽 / 表格可筛选排序） ----------

        public static void WriteMergedExcel(DataTable table, string path)
        {
            int colCount = table.Columns.Count;

            // 统计列（最大值 / 最小值 / 极差）的配色，预览与 Excel 保持一致
            var statFont = new string?[colCount];
            var statFill = new string?[colCount];
            for (int c = 0; c < colCount; c++)
            {
                if (CompareStatColumns.TryMatch(table.Columns[c].ColumnName, out string f, out string b))
                {
                    statFont[c] = f;
                    statFill[c] = b;
                }
            }

            // 统计列对应的「文件值列」区间（1 基列号）：最大值/最小值/极差 共用同一段区间来写公式
            var statFirst = new int[colCount];
            var statLast = new int[colCount];
            for (int c = 0; c + 2 < colCount; c++)
            {
                string name = table.Columns[c].ColumnName;
                if (!name.EndsWith(CompareStatColumns.MaxSuffix, StringComparison.Ordinal))
                    continue;

                string key = name[..^CompareStatColumns.MaxSuffix.Length];
                if (table.Columns[c + 1].ColumnName != key + CompareStatColumns.MinSuffix
                    || table.Columns[c + 2].ColumnName != key + CompareStatColumns.RangeSuffix)
                    continue;

                // 从「最大值」往左扫，连续属于同一对比列的、形如 `列名[文件名]` 的列就是文件值列
                int first = c;
                while (first > 0 && table.Columns[first - 1].ColumnName.StartsWith(key + "[", StringComparison.Ordinal))
                    first--;
                if (first == c)
                    continue; // 前面没有文件列（理论上不会发生），不写公式

                for (int i = 0; i < 3; i++)
                {
                    statFirst[c + i] = first + 1;
                    statLast[c + i] = c;
                }
            }

            using var writer = new XlsxWriter(path, "合并结果", freezeTopRow: true);

            // 列宽：按列名 + 抽样内容算
            for (int c = 0; c < colCount; c++)
                writer.SetColumnWidth(c + 1, ComputeColumnWidth(table, c));

            // 表头：加粗 + 居中（统计列另加底色 + 字色）
            for (int c = 0; c < colCount; c++)
            {
                writer.WriteText(
                    table.Columns[c].ColumnName,
                    new XlsxStyle(Bold: true, Center: true, FontColor: statFont[c], FillColor: statFill[c]));
            }
            writer.NextRow();

            // 数据行按原类型写入（数字 / 日期 / 文本 保持类型）
            // 统计列写成公式（最大值 = MAX(文件列)、最小值 = MIN(文件列)、极差 = MAX − MIN），
            // 这样在 Excel 里改了文件列的值，三列会自动重算，也能一眼看出取值来自哪几列
            for (int r = 0; r < table.Rows.Count; r++)
            {
                int excelRow = r + 2;
                for (int c = 0; c < colCount; c++)
                {
                    object? value = table.Rows[r][c];
                    var style = new XlsxStyle(FontColor: statFont[c], FillColor: statFill[c]);
                    bool hasValue = value is not null and not DBNull;

                    if (statFirst[c] > 0)
                    {
                        // 与预览保持一致：有效数值不足 2 个的行留空，不写公式
                        if (hasValue)
                            writer.WriteFormula(BuildStatFormula(table.Columns[c].ColumnName, statFirst[c], statLast[c], excelRow), style);
                        else
                            writer.WriteBlank(style);
                    }
                    else if (hasValue)
                    {
                        WriteCellValue(writer, value!, style);
                    }
                    else
                    {
                        // 空单元格也要占位，否则后面的列会整体左移
                        writer.WriteBlank(style);
                    }
                }
                writer.NextRow();
            }
        }

        /// <summary>
        /// 统计列公式：最大值 = MAX(文件列区间)，最小值 = MIN(文件列区间)，极差 = MAX − MIN。
        /// 用区域而不是引用另外两列，插入/删除文件列时 Excel 会自动调整范围。
        /// </summary>
        private static string BuildStatFormula(string columnName, int firstColumn, int lastColumn, int excelRow)
        {
            string first = XlsxWriter.ColumnName(firstColumn);
            string last = XlsxWriter.ColumnName(lastColumn);
            string range = $"{first}{excelRow}:{last}{excelRow}";

            return columnName.EndsWith(CompareStatColumns.MaxSuffix, StringComparison.Ordinal)
                ? $"MAX({range})"
                : columnName.EndsWith(CompareStatColumns.MinSuffix, StringComparison.Ordinal)
                    ? $"MIN({range})"
                    : $"MAX({range})-MIN({range})";
        }

        private static void WriteCellValue(XlsxWriter writer, object value, XlsxStyle style)
        {
            switch (value)
            {
                case double d: writer.WriteNumber(d, style); break;
                case float f: writer.WriteNumber(f, style); break;
                case decimal m: writer.WriteNumber((double)m, style); break;
                case int i: writer.WriteNumber(i, style); break;
                case long l: writer.WriteNumber(l, style); break;
                case short s: writer.WriteNumber(s, style); break;
                case byte b: writer.WriteNumber(b, style); break;
                case DateTime dt: writer.WriteDateTime(dt, style); break;
                case bool bo: writer.WriteBool(bo, style); break;
                case string str: writer.WriteText(str, style); break;
                default: writer.WriteText(value.ToString() ?? "", style); break;
            }
        }

        private static double ComputeColumnWidth(DataTable table, int columnIndex)
        {
            double max = DisplayWidth(table.Columns[columnIndex].ColumnName);
            int sample = Math.Min(table.Rows.Count, 200);
            for (int r = 0; r < sample; r++)
            {
                object? v = table.Rows[r][columnIndex];
                if (v == null || v is DBNull)
                    continue;
                string s = v is DateTime dt ? dt.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture) : v.ToString() ?? "";
                max = Math.Max(max, DisplayWidth(s));
            }
            return Math.Clamp(max + 2, 8, 40);
        }

        private static double DisplayWidth(string s)
        {
            double w = 0;
            foreach (char c in s)
                w += c > 0x2E80 ? 2 : 1; // 中日韩等全角字符按 2 列计
            return w;
        }
    }
}
