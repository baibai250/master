using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Text;

namespace DataTools.Shared.Services
{
    /// <summary>单元格样式：加粗、居中、字体颜色、背景填充色。</summary>
    public readonly record struct XlsxStyle(
        bool Bold = false,
        bool Center = false,
        string? FontColor = null,
        string? FillColor = null);

    /// <summary>
    /// 极简 xlsx 写出器：只用 <see cref="ZipArchive"/> + 手写 OOXML，不依赖任何 Excel 库
    /// （项目原先用 ClosedXML，其依赖的 DocumentFormat.OpenXml 等约 9.6 MB，占单文件体积的 92%）。
    /// <para>
    /// 支持的能力正好覆盖本项目的导出需求：单工作表、表头加粗/居中、字体颜色、背景填充、
    /// 按列设置列宽、冻结首行、公式、数字/日期/布尔/文本。数据行是**流式**写出的，不会把整张表驻留内存。
    /// </para>
    /// <para>用法：<c>using var w = new XlsxWriter(path, "合并结果", freezeTopRow: true);</c>，
    /// 先 <see cref="SetColumnWidth"/>，再逐行 <c>WriteXxx()</c> + <see cref="NextRow"/>；Dispose 时落盘。</para>
    /// </summary>
    public sealed class XlsxWriter : IDisposable
    {
        private const int MaxCellTextLength = 32767; // Excel 单元格文本上限
        private const int DateNumberFormatId = 164;  // 自定义日期格式的编号（>=164 为自定义区）

        private readonly string _path;
        private readonly string _tempPath;
        private readonly ZipArchive _zip;
        private readonly StreamWriter _sheet;
        private readonly Dictionary<int, double> _widths = new();
        private readonly List<string> _colNameCache = new();
        private readonly StyleTable _styles = new();
        private readonly bool _freezeTopRow;

        private int _rowIndex;
        private string _rowIndexStr = "0";
        private int _colIndex;
        private bool _rowOpen;
        private bool _bodyStarted;
        private bool _completed;
        private bool _disposed;

        public XlsxWriter(string path, string sheetName = "Sheet1", bool freezeTopRow = false)
        {
            _path = path;
            _tempPath = path + ".tmp";
            _freezeTopRow = freezeTopRow;
            SheetName = string.IsNullOrWhiteSpace(sheetName) ? "Sheet1" : sheetName.Trim();

            if (File.Exists(_tempPath))
                File.Delete(_tempPath);

            _zip = ZipFile.Open(_tempPath, ZipArchiveMode.Create);
            ZipArchiveEntry entry = _zip.CreateEntry("xl/worksheets/sheet1.xml", CompressionLevel.Optimal);
            _sheet = new StreamWriter(entry.Open(), new UTF8Encoding(false));

            _sheet.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            _sheet.Write("<worksheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");
            _sheet.Write("<sheetViews><sheetView workbookViewId=\"0\">");
            if (_freezeTopRow)
                _sheet.Write("<pane ySplit=\"1\" topLeftCell=\"A2\" activePane=\"bottomLeft\" state=\"frozen\"/>");
            _sheet.Write("</sheetView></sheetViews>");
        }

        /// <summary>工作表名（长度会按 Excel 限制截断）。</summary>
        public string SheetName { get; }

        /// <summary>设置列宽（1 基）。必须在开始写数据之前调用。</summary>
        public void SetColumnWidth(int column, double width)
        {
            if (column < 1)
                throw new ArgumentOutOfRangeException(nameof(column));
            if (_bodyStarted)
                throw new InvalidOperationException("列宽必须在写数据之前设置。");

            _widths[column] = Math.Clamp(width, 0, 255);
        }

        public void WriteText(string? text, XlsxStyle style = default)
        {
            if (string.IsNullOrEmpty(text))
            {
                WriteBlank(style);
                return;
            }

            if (text.Length > MaxCellTextLength)
                text = text[..MaxCellTextLength];

            BeginCell(style);
            if (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[^1]))
                _sheet.Write(" t=\"inlineStr\"><is><t xml:space=\"preserve\">");
            else
                _sheet.Write(" t=\"inlineStr\"><is><t>");
            _sheet.Write(Escape(text));
            _sheet.Write("</t></is></c>");
        }

        public void WriteNumber(double value, XlsxStyle style = default)
        {
            if (double.IsNaN(value) || double.IsInfinity(value))
            {
                WriteBlank(style);
                return;
            }

            BeginCell(style);
            _sheet.Write("><v>");
            _sheet.Write(value.ToString("R", CultureInfo.InvariantCulture));
            _sheet.Write("</v></c>");
        }

        public void WriteDateTime(DateTime value, XlsxStyle style = default)
        {
            BeginCell(style, useDateFormat: true);
            _sheet.Write("><v>");
            _sheet.Write(value.ToOADate().ToString("R", CultureInfo.InvariantCulture));
            _sheet.Write("</v></c>");
        }

        public void WriteBool(bool value, XlsxStyle style = default)
        {
            BeginCell(style);
            _sheet.Write(" t=\"b\"><v>");
            _sheet.Write(value ? "1" : "0");
            _sheet.Write("</v></c>");
        }

        public void WriteFormula(string formula, XlsxStyle style = default)
        {
            if (string.IsNullOrWhiteSpace(formula))
            {
                WriteBlank(style);
                return;
            }

            BeginCell(style);
            _sheet.Write("><f>");
            _sheet.Write(Escape(formula.TrimStart('=')));
            _sheet.Write("</f></c>");
        }

        /// <summary>写一个空单元格（只为带上样式/底色，或者占位）。</summary>
        public void WriteBlank(XlsxStyle style = default)
        {
            BeginCell(style);
            _sheet.Write("/>");
        }

        /// <summary>结束当前行，下一行从第 1 列开始。</summary>
        public void NextRow()
        {
            if (_rowOpen)
            {
                _sheet.Write("</row>");
                _rowOpen = false;
            }
            _colIndex = 0;
        }

        public void Dispose()
        {
            if (_disposed)
                return;
            _disposed = true;

            try
            {
                NextRow();
                _sheet.Write("</sheetData></worksheet>");
                _sheet.Flush();
                _sheet.Dispose();

                WriteStyles();
                WriteWorkbook();
                WriteRelationships();
                WriteContentTypes();

                _zip.Dispose();
                _completed = true;

                File.Move(_tempPath, _path, overwrite: true);
            }
            finally
            {
                if (!_completed)
                {
                    try
                    {
                        _zip.Dispose();
                    }
                    catch
                    {
                        // 忽略，下面是删临时文件
                    }

                    try
                    {
                        if (File.Exists(_tempPath))
                            File.Delete(_tempPath);
                    }
                    catch
                    {
                        // 删不掉也没关系，调用方会看到原始异常
                    }
                }
            }
        }

        // ---------- 内部实现 ----------

        private void BeginCell(XlsxStyle style, bool useDateFormat = false)
        {
            EnsureBody();
            if (!_rowOpen)
            {
                _rowIndex++;
                _rowIndexStr = _rowIndex.ToString(CultureInfo.InvariantCulture);
                _colIndex = 0;
                _sheet.Write("<row r=\"");
                _sheet.Write(_rowIndexStr);
                _sheet.Write("\">");
                _rowOpen = true;
            }

            _colIndex++;
            int styleIndex = _styles.GetStyleIndex(style, useDateFormat);
            _sheet.Write("<c r=\"");
            _sheet.Write(GetCachedColumnName(_colIndex));
            _sheet.Write(_rowIndexStr);
            _sheet.Write("\" s=\"");
            _sheet.Write(styleIndex);
            _sheet.Write('"');
        }

        private string GetCachedColumnName(int column)
        {
            while (_colNameCache.Count < column)
                _colNameCache.Add(ColumnName(_colNameCache.Count + 1));
            return _colNameCache[column - 1];
        }

        /// <summary>写 &lt;cols&gt; 和 &lt;sheetData&gt;，只会执行一次。</summary>
        private void EnsureBody()
        {
            if (_bodyStarted)
                return;
            _bodyStarted = true;

            if (_widths.Count > 0)
            {
                _sheet.Write("<cols>");
                var columns = new List<int>(_widths.Keys);
                columns.Sort();
                foreach (int column in columns)
                {
                    _sheet.Write("<col min=\"");
                    _sheet.Write(column.ToString(CultureInfo.InvariantCulture));
                    _sheet.Write("\" max=\"");
                    _sheet.Write(column.ToString(CultureInfo.InvariantCulture));
                    _sheet.Write("\" width=\"");
                    _sheet.Write(_widths[column].ToString("0.##", CultureInfo.InvariantCulture));
                    _sheet.Write("\" customWidth=\"1\"/>");
                }
                _sheet.Write("</cols>");
            }

            _sheet.Write("<sheetData>");
        }

        private void WriteStyles()
        {
            ZipArchiveEntry entry = _zip.CreateEntry("xl/styles.xml", CompressionLevel.Optimal);
            using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            writer.Write("<styleSheet xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\">");

            if (_styles.UsesDateFormat)
            {
                writer.Write("<numFmts count=\"1\"><numFmt numFmtId=\"");
                writer.Write(DateNumberFormatId.ToString(CultureInfo.InvariantCulture));
                writer.Write("\" formatCode=\"yyyy-mm-dd hh:mm:ss\"/></numFmts>");
            }

            // 字体
            writer.Write("<fonts count=\"");
            writer.Write(_styles.Fonts.Count.ToString(CultureInfo.InvariantCulture));
            writer.Write("\">");
            foreach ((bool bold, string? color) in _styles.Fonts)
            {
                writer.Write("<font>");
                if (bold) writer.Write("<b/>");
                writer.Write("<sz val=\"11\"/>");
                if (!string.IsNullOrEmpty(color))
                {
                    writer.Write("<color rgb=\"");
                    writer.Write(ToArgb(color));
                    writer.Write("\"/>");
                }
                writer.Write("<name val=\"Calibri\"/></font>");
            }
            writer.Write("</fonts>");

            // 填充：0 必须是 none、1 必须是 gray125（Excel 约定）
            writer.Write("<fills count=\"");
            writer.Write(_styles.Fills.Count.ToString(CultureInfo.InvariantCulture));
            writer.Write("\">");
            foreach (string? color in _styles.Fills)
            {
                if (string.IsNullOrEmpty(color))
                    writer.Write("<fill><patternFill patternType=\"none\"/></fill>");
                else if (color == "gray125")
                    writer.Write("<fill><patternFill patternType=\"gray125\"/></fill>");
                else
                {
                    writer.Write("<fill><patternFill patternType=\"solid\"><fgColor rgb=\"");
                    writer.Write(ToArgb(color));
                    writer.Write("\"/></patternFill></fill>");
                }
            }
            writer.Write("</fills>");

            writer.Write("<borders count=\"1\"><border/></borders>");
            writer.Write("<cellStyleXfs count=\"1\"><xf numFmtId=\"0\" fontId=\"0\" fillId=\"0\" borderId=\"0\"/></cellStyleXfs>");

            // 单元格格式
            writer.Write("<cellXfs count=\"");
            writer.Write(_styles.CellFormats.Count.ToString(CultureInfo.InvariantCulture));
            writer.Write("\">");
            foreach ((int font, int fill, int numberFormat, bool center) in _styles.CellFormats)
            {
                writer.Write("<xf numFmtId=\"");
                writer.Write(numberFormat.ToString(CultureInfo.InvariantCulture));
                writer.Write("\" fontId=\"");
                writer.Write(font.ToString(CultureInfo.InvariantCulture));
                writer.Write("\" fillId=\"");
                writer.Write(fill.ToString(CultureInfo.InvariantCulture));
                writer.Write("\" borderId=\"0\" xfId=\"0\"");
                if (font > 0) writer.Write(" applyFont=\"1\"");
                if (fill > 0) writer.Write(" applyFill=\"1\"");
                if (numberFormat > 0) writer.Write(" applyNumberFormat=\"1\"");
                if (center) writer.Write(" applyAlignment=\"1\"><alignment horizontal=\"center\"/></xf>");
                else writer.Write("/>");
            }
            writer.Write("</cellXfs>");

            writer.Write("<cellStyles count=\"1\"><cellStyle name=\"Normal\" xfId=\"0\" builtinId=\"0\"/></cellStyles>");
            writer.Write("</styleSheet>");
        }

        private void WriteWorkbook()
        {
            ZipArchiveEntry entry = _zip.CreateEntry("xl/workbook.xml", CompressionLevel.Optimal);
            using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            writer.Write("<workbook xmlns=\"http://schemas.openxmlformats.org/spreadsheetml/2006/main\"");
            writer.Write(" xmlns:r=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships\">");
            writer.Write("<sheets><sheet name=\"");
            writer.Write(Escape(SafeSheetName(SheetName)));
            writer.Write("\" sheetId=\"1\" r:id=\"rId1\"/></sheets></workbook>");
        }

        private void WriteRelationships()
        {
            ZipArchiveEntry root = _zip.CreateEntry("_rels/.rels", CompressionLevel.Optimal);
            using (var writer = new StreamWriter(root.Open(), new UTF8Encoding(false)))
            {
                writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
                writer.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
                writer.Write("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument\" Target=\"xl/workbook.xml\"/>");
                writer.Write("</Relationships>");
            }

            ZipArchiveEntry workbookRels = _zip.CreateEntry("xl/_rels/workbook.xml.rels", CompressionLevel.Optimal);
            using var workbookWriter = new StreamWriter(workbookRels.Open(), new UTF8Encoding(false));
            workbookWriter.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            workbookWriter.Write("<Relationships xmlns=\"http://schemas.openxmlformats.org/package/2006/relationships\">");
            workbookWriter.Write("<Relationship Id=\"rId1\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet\" Target=\"worksheets/sheet1.xml\"/>");
            workbookWriter.Write("<Relationship Id=\"rId2\" Type=\"http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles\" Target=\"styles.xml\"/>");
            workbookWriter.Write("</Relationships>");
        }

        private void WriteContentTypes()
        {
            ZipArchiveEntry entry = _zip.CreateEntry("[Content_Types].xml", CompressionLevel.Optimal);
            using var writer = new StreamWriter(entry.Open(), new UTF8Encoding(false));
            writer.Write("<?xml version=\"1.0\" encoding=\"UTF-8\" standalone=\"yes\"?>");
            writer.Write("<Types xmlns=\"http://schemas.openxmlformats.org/package/2006/content-types\">");
            writer.Write("<Default Extension=\"rels\" ContentType=\"application/vnd.openxmlformats-package.relationships+xml\"/>");
            writer.Write("<Default Extension=\"xml\" ContentType=\"application/xml\"/>");
            writer.Write("<Override PartName=\"/xl/workbook.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml\"/>");
            writer.Write("<Override PartName=\"/xl/worksheets/sheet1.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml\"/>");
            writer.Write("<Override PartName=\"/xl/styles.xml\" ContentType=\"application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml\"/>");
            writer.Write("</Types>");
        }

        /// <summary>工作表名去掉 Excel 不允许的字符，并截到 31 字符。</summary>
        private static string SafeSheetName(string name)
        {
            var sb = new StringBuilder(name.Length);
            foreach (char c in name)
                sb.Append(c is '\\' or '/' or '?' or '*' or '[' or ']' or ':' ? '_' : c);
            string result = sb.ToString().Trim('\'');
            if (result.Length == 0)
                result = "Sheet1";
            return result.Length <= 31 ? result : result[..31];
        }

        private static string ToArgb(string color)
        {
            string hex = color.TrimStart('#').ToUpperInvariant();
            return hex.Length == 6 ? "FF" + hex : hex;
        }

        /// <summary>XML 转义 + 去掉 XML 1.0 不允许的控制字符。</summary>
        private static string Escape(string text)
        {
            int firstSpecial = -1;
            for (int i = 0; i < text.Length; i++)
            {
                char c = text[i];
                if (c is '&' or '<' or '>' or '"' or '\'' || (c < 0x20 && c is not ('\t' or '\n' or '\r')))
                {
                    firstSpecial = i;
                    break;
                }
            }

            if (firstSpecial < 0)
                return text;

            var sb = new StringBuilder(text.Length + 16);
            sb.Append(text, 0, firstSpecial);
            for (int i = firstSpecial; i < text.Length; i++)
            {
                char c = text[i];
                switch (c)
                {
                    case '&': sb.Append("&amp;"); break;
                    case '<': sb.Append("&lt;"); break;
                    case '>': sb.Append("&gt;"); break;
                    case '"': sb.Append("&quot;"); break;
                    case '\'': sb.Append("&apos;"); break;
                    case '\t':
                    case '\n':
                    case '\r': sb.Append(c); break;
                    default:
                        if (c >= 0x20)
                            sb.Append(c); // 控制字符直接丢弃，否则 Excel 打开会报文件损坏
                        break;
                }
            }
            return sb.ToString();
        }

        /// <summary>列号转字母：1→A、27→AA。写公式时也用得到。</summary>
        public static string ColumnName(int index)
        {
            var sb = new StringBuilder(3);
            while (index > 0)
            {
                int remainder = (index - 1) % 26;
                sb.Insert(0, (char)('A' + remainder));
                index = (index - 1) / 26;
            }
            return sb.ToString();
        }

        /// <summary>样式去重表：把 (加粗, 居中, 字色, 底色, 是否日期) 映射到 cellXfs 下标。</summary>
        private sealed class StyleTable
        {
            private readonly Dictionary<(bool, string?), int> _fontLookup = new();
            private readonly Dictionary<string, int> _fillLookup = new();
            private readonly Dictionary<(int, int, int, bool), int> _formatLookup = new();

            public List<(bool Bold, string? Color)> Fonts { get; } = new();
            public List<string?> Fills { get; } = new();
            public List<(int Font, int Fill, int NumberFormat, bool Center)> CellFormats { get; } = new();
            public bool UsesDateFormat { get; private set; }

            public StyleTable()
            {
                Fills.Add(null);        // 0：none
                Fills.Add("gray125");   // 1：gray125（Excel 约定）
                _fillLookup[""] = 0;
                _fillLookup["gray125"] = 1;

                Fonts.Add((false, null));
                _fontLookup[(false, null)] = 0;

                CellFormats.Add((0, 0, 0, false)); // 0：默认
            }

            public int GetStyleIndex(XlsxStyle style, bool useDateFormat)
            {
                int font = GetFont(style.Bold, style.FontColor);
                int fill = GetFill(style.FillColor);
                int numberFormat = 0;
                if (useDateFormat)
                {
                    numberFormat = DateNumberFormatId;
                    UsesDateFormat = true;
                }

                var key = (font, fill, numberFormat, style.Center);
                if (_formatLookup.TryGetValue(key, out int existing))
                    return existing;

                int index = CellFormats.Count;
                CellFormats.Add((font, fill, numberFormat, style.Center));
                _formatLookup[key] = index;
                return index;
            }

            private int GetFont(bool bold, string? color)
            {
                string? normColor = string.IsNullOrWhiteSpace(color) ? null : ToArgb(color);
                var key = (bold, normColor);
                if (_fontLookup.TryGetValue(key, out int index))
                    return index;

                index = Fonts.Count;
                Fonts.Add(key);
                _fontLookup[key] = index;
                return index;
            }

            private int GetFill(string? color)
            {
                string key = string.IsNullOrWhiteSpace(color) ? "" : ToArgb(color);
                if (_fillLookup.TryGetValue(key, out int index))
                    return index;

                index = Fills.Count;
                Fills.Add(key);
                _fillLookup[key] = index;
                return index;
            }
        }
    }
}
