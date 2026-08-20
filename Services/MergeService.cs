using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using ClosedXML.Excel;
using Microsoft.VisualBasic.FileIO;
using NPOI.SS.UserModel;

namespace master.Services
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

                System.IO.SearchOption option = includeSubfolders ? System.IO.SearchOption.AllDirectories : System.IO.SearchOption.TopDirectoryOnly;
                IEnumerable<string> files;
                try
                {
                    files = Directory.EnumerateFiles(folder, "*", option);
                }
                catch (Exception)
                {
                    continue; // 无权限等，跳过该文件夹
                }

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

            // 按“用户添加顺序 → 文件名”排序，保证结果与“第一个文件”稳定
            return found
                .OrderBy(t => t.Index)
                .ThenBy(t => t.Info.FullPath, StringComparer.OrdinalIgnoreCase)
                .Select(t => t.Info)
                .ToList();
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
            dt.Columns.Add("来源文件夹", typeof(string));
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
            foreach (var row in table.Rows)
            {
                var vals = new object?[headers.Count + 2];
                for (int i = 0; i < headers.Count; i++)
                {
                    int src = map[i];
                    vals[i] = src >= 0 && src < row.Length ? row[src] : null;
                }
                vals[headers.Count] = dir;
                vals[headers.Count + 1] = name;
                dt.Rows.Add(vals);
            }
        }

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
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
            { name = "UTF-8 (BOM)"; return new UTF8Encoding(true); }
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
            { name = "UTF-16 LE"; return Encoding.Unicode; }
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
            { name = "UTF-16 BE"; return Encoding.BigEndianUnicode; }
            if (bytes.Length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xFE && bytes[2] == 0x00 && bytes[3] == 0x00)
            { name = "UTF-32 LE"; return Encoding.UTF32; }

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

            if (Regex.IsMatch(t, @"^-?0\d+$"))
                return t;

            if (double.TryParse(t, NumberStyles.Float, CultureInfo.InvariantCulture, out double v) ||
                double.TryParse(t, NumberStyles.Float, CultureInfo.CurrentCulture, out v))
                return v;

            return t;
        }

        private static string DelimiterName(char d) => d switch
        {
            ',' => "逗号",
            ';' => "分号",
            '	' => "Tab",
            _ => d.ToString()
        };

        // ---------- Excel（.xls / .xlsx） ----------

        private static FileTable ReadExcelTyped(string path)
        {
            var result = new FileTable();
            using var fs = File.OpenRead(path);
            IWorkbook workbook = WorkbookFactory.Create(fs, null);
            try
            {
                ISheet? sheet = workbook.GetSheetAt(0);
                if (sheet == null)
                    return result;

                for (int r = 0; r <= sheet.LastRowNum; r++)
                {
                    IRow? row = sheet.GetRow(r);
                    if (row == null)
                    {
                        if (r == 0)
                            continue;
                        result.Rows.Add(Array.Empty<object?>());
                        continue;
                    }

                    int width = row.LastCellNum;
                    var vals = new object?[width];
                    for (int c = 0; c < width; c++)
                        vals[c] = CellToObject(row.GetCell(c));

                    if (r == 0)
                    {
                        result.Headers.Clear();
                        result.Headers.AddRange(vals.Select(v => (v?.ToString() ?? "").Trim()));
                    }
                    else
                        result.Rows.Add(vals);
                }
            }
            finally
            {
                if (workbook is IDisposable disposable)
                    disposable.Dispose();
            }
            return result;
        }

        private static object? CellToObject(ICell? cell)
        {
            if (cell == null)
                return null;

            CellType type = cell.CellType;
            if (type == CellType.Formula)
                type = cell.CachedFormulaResultType;

            switch (type)
            {
                case CellType.Numeric:
                    if (DateUtil.IsCellDateFormatted(cell))
                        return cell.DateCellValue;
                    return cell.NumericCellValue;
                case CellType.String:
                    return cell.StringCellValue;
                case CellType.Boolean:
                    return cell.BooleanCellValue;
                case CellType.Error:
                    return "#ERROR!";
                default:
                    return null;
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

        // ---------- 导出（表头加粗 / 冻结首行 / 按内容列宽 / 表格可筛选排序） ----------

        public static void WriteMergedExcel(DataTable table, string path)
        {
            using var wb = new XLWorkbook();
            IXLWorksheet ws = wb.Worksheets.Add("合并结果");

            int colCount = table.Columns.Count;
            int rowCount = table.Rows.Count;

            // 表头：加粗 + 居中 + 浅色底纹
            for (int c = 0; c < colCount; c++)
            {
                IXLCell cell = ws.Cell(1, c + 1);
                cell.Value = table.Columns[c].ColumnName;
                cell.Style.Font.Bold = true;
                cell.Style.Alignment.Horizontal = XLAlignmentHorizontalValues.Center;
                cell.Style.Fill.BackgroundColor = XLColor.FromHtml("#E8EEF7");
            }

            // 数据行按原类型写入（数字 / 日期 / 文本 保持类型）
            for (int r = 0; r < rowCount; r++)
            {
                for (int c = 0; c < colCount; c++)
                {
                    object? v = table.Rows[r][c];
                    if (v == null || v is DBNull)
                        continue;
                    SetCellValue(ws.Cell(r + 2, c + 1), v);
                }
            }

            // 冻结首行
            ws.SheetView.FreezeRows(1);

            // 按列名 + 抽样内容设置列宽
            for (int c = 0; c < colCount; c++)
                ws.Column(c + 1).Width = ComputeColumnWidth(table, c);

            // 生成表格对象：Excel 中可直接排序 / 筛选 / 求和
            if (rowCount > 0 && colCount > 0)
                ws.Range(1, 1, rowCount + 1, colCount).CreateTable();

            wb.SaveAs(path);
        }

        private static void SetCellValue(IXLCell cell, object value)
        {
            switch (value)
            {
                case double d: cell.Value = d; break;
                case float f: cell.Value = (double)f; break;
                case decimal m: cell.Value = (double)m; break;
                case int i: cell.Value = i; break;
                case long l: cell.Value = l; break;
                case short s: cell.Value = (int)s; break;
                case DateTime dt: cell.Value = dt; break;
                case bool b: cell.Value = b; break;
                case string str: cell.Value = str; break;
                default: cell.Value = value.ToString() ?? ""; break;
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