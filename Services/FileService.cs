using System;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using Microsoft.VisualBasic.FileIO;

namespace master.Services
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

            using var parser = new TextFieldParser(new StringReader(content))
            {
                TextFieldType = FieldType.Delimited,
                Delimiters = new[] { "," },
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

        public static List<string?[]> ReadExcel(string path)
        {
            var rows = new List<string?[]>();
            using var wb = new XLWorkbook(path);
            var ws = wb.Worksheets.First();
            var range = ws.RangeUsed();
            if (range == null)
                return rows;

            // 按工作表绝对坐标读取（列从 1 开始），避免 RangeUsed 的左上角不是 A1 时
            // 首列被丢弃、后续列整体左移，导致“第二列消失/错位”。
            int firstRow = range.RangeAddress.FirstAddress.RowNumber;
            int lastRow = range.RangeAddress.LastAddress.RowNumber;
            int lastCol = range.RangeAddress.LastAddress.ColumnNumber;
            for (int r = firstRow; r <= lastRow; r++)
            {
                var line = new string?[lastCol];
                for (int c = 1; c <= lastCol; c++)
                    line[c - 1] = CellToString(ws.Cell(r, c));
                rows.Add(line);
            }
            return rows;
        }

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
            using var wb = new XLWorkbook();
            var ws = wb.Worksheets.Add("Sheet1");

            int rowOffset = includeHeader ? 1 : 0;
            if (includeHeader)
            {
                for (int c = 0; c < table.Columns.Count; c++)
                    ws.Cell(1, c + 1).Value = table.Columns[c].ColumnName;
            }

            for (int r = 0; r < table.Rows.Count; r++)
            {
                for (int c = 0; c < table.Columns.Count; c++)
                {
                    string? s = table.Rows[r][c] as string;
                    var cell = ws.Cell(r + 1 + rowOffset, c + 1);
                    if (double.TryParse(s, NumberStyles.Float, CultureInfo.InvariantCulture, out double v))
                        cell.Value = v;
                    else if (!string.IsNullOrEmpty(s))
                        cell.Value = s;
                }
            }
            wb.SaveAs(path);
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

        private static string? CellToString(IXLCell cell)
        {
            if (cell.IsEmpty())
                return null;
            return cell.DataType switch
            {
                XLDataType.Number => cell.GetDouble().ToString(CultureInfo.InvariantCulture),
                XLDataType.DateTime => cell.GetDateTime().ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture),
                XLDataType.Boolean => cell.GetBoolean() ? "TRUE" : "FALSE",
                _ => cell.GetString()
            };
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
