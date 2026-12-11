using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DataTools.Shared.Services;
using ExcelDataReader;
using Xunit;

namespace MergeTool.Tests;

public sealed class XlsxWriterTests : IDisposable
{
    private readonly string _tempDir;

    static XlsxWriterTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public XlsxWriterTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "MergeToolTests_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Theory]
    [InlineData(1, "A")]
    [InlineData(26, "Z")]
    [InlineData(27, "AA")]
    [InlineData(52, "AZ")]
    [InlineData(702, "ZZ")]
    [InlineData(703, "AAA")]
    public void ColumnName_MapsExpectedLetters(int index, string expected)
    {
        Assert.Equal(expected, XlsxWriter.ColumnName(index));
    }

    [Fact]
    public void WriteAndReadBack_RoundTripsTypesAndEscaping()
    {
        string path = Path.Combine(_tempDir, "roundtrip.xlsx");
        var dt = new DateTime(2026, 5, 1, 14, 30, 0);

        using (var writer = new XlsxWriter(path, "测试表/1:2", freezeTopRow: true))
        {
            writer.SetColumnWidth(1, 20);
            writer.SetColumnWidth(2, 15);

            writer.WriteText("文本 & <标签> \"引号\" '单引号'");
            writer.WriteText("  前后空格  ");
            writer.WriteText("控制\x01\x02字符");
            writer.NextRow();

            writer.WriteNumber(123.45);
            writer.WriteNumber(double.NaN);
            writer.WriteBool(true);
            writer.WriteDateTime(dt);
            writer.WriteFormula("=MAX(A1:A2)");
            writer.WriteBlank(new XlsxStyle(FillColor: "#ECFDF5"));
            writer.NextRow();
        }

        Assert.True(File.Exists(path));

        using var fs = File.OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(fs);

        Assert.Equal("测试表_1_2", reader.Name);

        Assert.True(reader.Read());
        Assert.Equal("文本 & <标签> \"引号\" '单引号'", reader.GetString(0));
        Assert.Equal("  前后空格  ", reader.GetString(1));
        Assert.Equal("控制字符", reader.GetString(2));

        Assert.True(reader.Read());
        Assert.Equal(123.45, reader.GetDouble(0), 6);
        Assert.Null(reader.GetValue(1));
        Assert.True(reader.GetBoolean(2));
        Assert.Equal(dt, reader.GetDateTime(3));
        Assert.False(reader.Read());
    }

    [Fact]
    public void WriteText_TruncatesAtExcelLimit()
    {
        string path = Path.Combine(_tempDir, "long_text.xlsx");
        string longText = new('a', 33000);

        using (var writer = new XlsxWriter(path))
        {
            writer.WriteText(longText);
            writer.NextRow();
        }

        using var fs = File.OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(fs);
        Assert.True(reader.Read());
        Assert.Equal(32767, reader.GetString(0).Length);
    }

    [Fact]
    public void StyleTable_DeduplicatesNormalizedColors()
    {
        string path = Path.Combine(_tempDir, "styles.xlsx");

        using (var writer = new XlsxWriter(path))
        {
            writer.WriteText("A", new XlsxStyle(Bold: true, FontColor: "#ecfdf5", FillColor: "#b91c1c"));
            writer.WriteText("B", new XlsxStyle(Bold: true, FontColor: "ECFDF5", FillColor: "B91C1C"));
            writer.NextRow();
        }

        using ZipArchive zip = ZipFile.OpenRead(path);
        ZipArchiveEntry stylesEntry = zip.GetEntry("xl/styles.xml")!;
        using var sr = new StreamReader(stylesEntry.Open());
        XDocument doc = XDocument.Parse(sr.ReadToEnd());
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        // 0=默认字体, 1=加粗+颜色 -> 应只有 2 个字体
        Assert.Equal(2, doc.Root!.Element(ns + "fonts")!.Elements(ns + "font").Count());
        // 0=none, 1=gray125, 2=自定义填充 -> 应只有 3 个填充
        Assert.Equal(3, doc.Root!.Element(ns + "fills")!.Elements(ns + "fill").Count());
    }

    [Fact]
    public void Dispose_OverwritesExistingFile()
    {
        string path = Path.Combine(_tempDir, "overwrite.xlsx");
        File.WriteAllText(path, "dummy");

        using (var writer = new XlsxWriter(path))
        {
            writer.WriteText("updated");
            writer.NextRow();
        }

        using var fs = File.OpenRead(path);
        using var reader = ExcelReaderFactory.CreateReader(fs);
        Assert.True(reader.Read());
        Assert.Equal("updated", reader.GetString(0));
    }
}
