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

namespace OutlierTool.Services
{
    public static class FileService
    {
        static FileService()
        {
            Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
        }

        public static List<string?[]> ReadCsv(string path)
        {
            byte[] bytes = File.ReadAllBytes(path);
            string content = DetectEncoding(bytes).GetString(bytes);
            if (content.Length > 0 && content[0] == '\uFEFF')
                content = content.Substring(1);

            char delimiter = DetectDelimiter(content);

            using var parser = new TextFieldParser(new StringReader(content))
            {
                TextFieldType = FieldType.Delimited,
                Delimiters = new[] { delimiter.ToString() },
                HasFieldsEnclosedInQuotes = true,
                TrimWhiteSpace = false
            };

            var rows = new List<string?[]>();
            while (!parser.EndOfData)
            {
                var fields = parser.ReadFields();
                if (fields != null)
                    rows.Add(fields);
            }
            return rows;
        }

        /// <summary>采样文件头部，从逗号/分号/Tab 中选出最可靠的分隔符。</summary>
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
            foreach (char d in new[] { ',', ';', '\t' })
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
        /// 读取第一个工作表为文本行。用 ExcelDataReader（与文件合并工具同一套读取器），
        /// 不再依赖 ClosedXML；顺带也能读老版 .xls。
        /// 按工作表绝对坐标读取，去掉首尾整行/整列为空的区域，行为与原来的 RangeUsed 版本一致。
        /// </summary>
        public static List<string?[]> ReadExcel(string path)
        {
            var raw = new List<object?[]>();
            using (var fs = File.OpenRead(path))
            using (var reader = ExcelReaderFactory.CreateReader(fs, new ExcelReaderConfiguration
            {
                FallbackEncoding = Encoding.GetEncoding(936) // 老 .xls 未声明代码页时按 GBK 兜底
            }))
            {
                while (reader.Read())
                {
                    int width = reader.FieldCount;
                    var values = new object?[width];
                    for (int c = 0; c < width; c++)
                        values[c] = CellValue(reader, c);
                    raw.Add(values);
                }
            }

            var rows = new List<string?[]>();
            if (raw.Count == 0)
                return rows;

            // 去掉首尾整行为空的区域
            int first = 0;
            int last = raw.Count - 1;
            while (first <= last && IsEmptyRow(raw[first])) first++;
            while (last >= first && IsEmptyRow(raw[last])) last--;
            if (first > last)
                return rows;

            // 最右侧有值的列
            int lastColumn = 0;
            for (int r = first; r <= last; r++)
                for (int c = raw[r].Length - 1; c >= lastColumn; c--)
                    if (raw[r][c] is not null)
                    {
                        lastColumn = c + 1;
                        break;
                    }

            for (int r = first; r <= last; r++)
            {
                var line = new string?[lastColumn];
                for (int c = 0; c < lastColumn; c++)
                    line[c] = c < raw[r].Length ? CellText(raw[r][c]) : null;
                rows.Add(line);
            }
            return rows;
        }

        private static bool IsEmptyRow(object?[] row) => row.All(v => v is null);

        private static object? CellValue(IExcelDataReader reader, int column)
        {
            try
            {
                if (reader.GetCellError(column) != null)
                    return "#ERROR!";
                object? value = reader.GetValue(column);
                return value is string s && s.Length == 0 ? null : value;
            }
            catch
            {
                return null;
            }
        }

        /// <summary>把单元格值转成文本：数字用不变文化、日期统一 yyyy-MM-dd HH:mm:ss、布尔 TRUE/FALSE。</summary>
        private static string? CellText(object? value) => value switch
        {
            null => null,
            double d => d.ToString(CultureInfo.InvariantCulture),
            float f => f.ToString(CultureInfo.InvariantCulture),
            DateTime dt => dt.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
            bool b => b ? "TRUE" : "FALSE",
            _ => value.ToString()
        };

        public static void WriteCsv(DataTable table, string path, bool includeHeader)
        {
            using var sw = new StreamWriter(path, false, new UTF8Encoding(true));
            if (includeHeader)
            {
                var names = new string[table.Columns.Count];
                for (int c = 0; c < names.Length; c++)
                    names[c] = CsvEscape(table.Columns[c].ColumnName);
                sw.WriteLine(string.Join(",", names));
            }

            foreach (DataRow row in table.Rows)
            {
                var fields = new string[table.Columns.Count];
                for (int c = 0; c < fields.Length; c++)
                    fields[c] = CsvEscape(Convert.ToString(row[c]));
                sw.WriteLine(string.Join(",", fields));
            }
        }

        public static void WriteExcel(DataTable table, string path, bool includeHeader)
        {
            using var writer = new XlsxWriter(path, "Sheet1");

            if (includeHeader)
            {
                foreach (DataColumn column in table.Columns)
                    writer.WriteText(column.ColumnName);
                writer.NextRow();
            }

            foreach (DataRow row in table.Rows)
            {
                foreach (object? value in row.ItemArray)
                {
                    if (value is null or DBNull)
                    {
                        writer.WriteBlank();
                        continue;
                    }

                    string? text = value as string;
                    if (double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double number))
                        writer.WriteNumber(number);
                    else if (!string.IsNullOrEmpty(text))
                        writer.WriteText(text);
                    else if (text is null)
                        writer.WriteText(value.ToString() ?? "");
                    else
                        writer.WriteBlank();
                }
                writer.NextRow();
            }
        }

        private static Encoding DetectEncoding(byte[] bytes)
        {
            if (bytes.Length >= 4 && bytes[0] == 0xFF && bytes[1] == 0xFE && bytes[2] == 0x00 && bytes[3] == 0x00)
                return Encoding.UTF32;
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return new UTF8Encoding(true);
            if (bytes.Length >= 2 && bytes[0] == 0xFF && bytes[1] == 0xFE)
                return Encoding.Unicode;
            if (bytes.Length >= 2 && bytes[0] == 0xFE && bytes[1] == 0xFF)
                return Encoding.BigEndianUnicode;

            if (LooksLikeUtf16(bytes, littleEndian: true))
                return Encoding.Unicode;
            if (LooksLikeUtf16(bytes, littleEndian: false))
                return Encoding.BigEndianUnicode;

            try
            {
                var utf8 = new UTF8Encoding(false, true);
                utf8.GetString(bytes);
                return new UTF8Encoding(false);
            }
            catch (DecoderFallbackException)
            {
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

        private static string CsvEscape(string? s)
        {
            if (string.IsNullOrEmpty(s))
                return string.Empty;
            if (s.Contains(',') || s.Contains('"') || s.Contains('\r') || s.Contains('\n'))
                return "\"" + s.Replace("\"", "\"\"") + "\"";
            return s;
        }
    }
}
