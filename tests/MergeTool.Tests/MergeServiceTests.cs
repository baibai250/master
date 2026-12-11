using System.Data;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Xml.Linq;
using DataTools.Shared.Services;
using MergeTool.Services;
using Xunit;

namespace MergeTool.Tests;

public sealed class MergeServiceTests : IDisposable
{
    private readonly string _tempDir;

    static MergeServiceTests()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);
    }

    public MergeServiceTests()
    {
        _tempDir = Path.Combine(Path.GetTempPath(), "MergeServiceTests_" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(_tempDir);
    }

    public void Dispose()
    {
        if (Directory.Exists(_tempDir))
            Directory.Delete(_tempDir, recursive: true);
    }

    [Theory]
    [InlineData("utf8_nobom", false)]
    [InlineData("utf8_bom", true)]
    public void Merge_DetectsUtf8CsvAndPreservesLeadingZeros(string name, bool withBom)
    {
        string path = Path.Combine(_tempDir, $"{name}.csv");
        File.WriteAllText(path, "编号,名称,数值\r\n007,测试A,12.5\r\n-001,测试B,0\r\n", new UTF8Encoding(withBom));

        MergedResult result = MergeService.Merge(new[] { new MergeFileInfo(path) });

        Assert.Equal(1, result.FileCount);
        Assert.Equal(2, result.TotalRows);
        Assert.Equal("007", result.Table.Rows[0]["编号"]);
        Assert.Equal("测试A", result.Table.Rows[0]["名称"]);
        Assert.Equal(12.5d, result.Table.Rows[0]["数值"]);
        Assert.Equal("-001", result.Table.Rows[1]["编号"]);
        Assert.Equal(0d, result.Table.Rows[1]["数值"]);
    }

    [Fact]
    public void Merge_DetectsUtf32LeAndUtf16AndGbkCsv()
    {
        string utf32Path = Path.Combine(_tempDir, "utf32.csv");
        File.WriteAllText(utf32Path, "列A;列B\n中文;10\n", new UTF32Encoding(bigEndian: false, byteOrderMark: true));

        string utf16BePath = Path.Combine(_tempDir, "utf16be.csv");
        File.WriteAllText(utf16BePath, "列A\t列B\n甲\t20\n", new UnicodeEncoding(bigEndian: true, byteOrderMark: true));

        string gbkPath = Path.Combine(_tempDir, "gbk.csv");
        File.WriteAllText(gbkPath, "列A,列B\n乙,30\n", Encoding.GetEncoding(936));

        MergedResult result = MergeService.Merge(new[]
        {
            new MergeFileInfo(utf32Path),
            new MergeFileInfo(utf16BePath),
            new MergeFileInfo(gbkPath)
        });

        Assert.Equal(3, result.FileCount);
        Assert.Equal(3, result.TotalRows);
        Assert.Equal("中文", result.Table.Rows[0]["列A"]);
        Assert.Equal(10d, result.Table.Rows[0]["列B"]);
        Assert.Equal("甲", result.Table.Rows[1]["列A"]);
        Assert.Equal(20d, result.Table.Rows[1]["列B"]);
        Assert.Equal("乙", result.Table.Rows[2]["列A"]);
        Assert.Equal(30d, result.Table.Rows[2]["列B"]);
    }

    [Fact]
    public void Merge_AlignsColumnsAcrossCsvAndXlsx_AndAddsSourceColumns()
    {
        string csvPath = Path.Combine(_tempDir, "a.csv");
        File.WriteAllText(csvPath, "名称,温度\n测点1,25.5\n", new UTF8Encoding(true));

        string xlsxPath = Path.Combine(_tempDir, "b.xlsx");
        using (var w = new XlsxWriter(xlsxPath))
        {
            w.WriteText("温度");
            w.WriteText("额外列");
            w.WriteText("名称");
            w.NextRow();
            w.WriteNumber(26.0);
            w.WriteText("ignored");
            w.WriteText("测点2");
            w.NextRow();
        }

        MergedResult result = MergeService.Merge(new[]
        {
            new MergeFileInfo(csvPath),
            new MergeFileInfo(xlsxPath)
        });

        Assert.Equal(2, result.FileCount);
        Assert.Equal(2, result.TotalRows);
        Assert.False(result.Table.Columns.Contains("额外列"));
        Assert.Equal("测点1", result.Table.Rows[0]["名称"]);
        Assert.Equal(25.5d, result.Table.Rows[0]["温度"]);
        Assert.Equal("a.csv", result.Table.Rows[0]["来源文件"]);
        Assert.Equal("测点2", result.Table.Rows[1]["名称"]);
        Assert.Equal(26.0d, result.Table.Rows[1]["温度"]);
        Assert.Equal("b.xlsx", result.Table.Rows[1]["来源文件"]);
    }

    [Fact]
    public void BuildCompareByRowOrder_ComputesStatsAndWritesFormulas()
    {
        string dir1 = Path.Combine(_tempDir, "2026-01");
        string dir2 = Path.Combine(_tempDir, "2026-02");
        Directory.CreateDirectory(dir1);
        Directory.CreateDirectory(dir2);

        string f1 = Path.Combine(dir1, "data.csv");
        string f2 = Path.Combine(dir2, "data.csv");
        File.WriteAllText(f1, "值\n0.1\n10\n", new UTF8Encoding(true));
        File.WriteAllText(f2, "值\n0.3\n\n", new UTF8Encoding(true));

        MergedResult merged = MergeService.Merge(new[]
        {
            new MergeFileInfo(f1),
            new MergeFileInfo(f2)
        });

        DataTable? compare = MergeService.BuildCompareByRowOrder(merged.Table, new[] { "值" }, includeStats: true, out string? error);

        Assert.Null(error);
        Assert.NotNull(compare);
        Assert.Equal(2, compare!.Rows.Count);
        Assert.True(compare.Columns.Contains("值[data.csv (2026-01)]"));
        Assert.True(compare.Columns.Contains("值[data.csv (2026-02)]"));

        // 第 1 行：0.1 与 0.3 -> decimal 精确计算，无浮点噪声
        Assert.Equal(0.3m, compare.Rows[0]["值[最大值]"]);
        Assert.Equal(0.1m, compare.Rows[0]["值[最小值]"]);
        Assert.Equal(0.2m, compare.Rows[0]["值[极差]"]);

        // 第 2 行：仅 1 个有效数值 -> 统计列留空
        Assert.Equal(DBNull.Value, compare.Rows[1]["值[最大值]"]);
        Assert.Equal(DBNull.Value, compare.Rows[1]["值[最小值]"]);
        Assert.Equal(DBNull.Value, compare.Rows[1]["值[极差]"]);

        // 导出 Excel 并校验第 1 行公式、第 2 行留空
        string outPath = Path.Combine(_tempDir, "compare.xlsx");
        MergeService.WriteMergedExcel(compare, outPath);

        using ZipArchive zip = ZipFile.OpenRead(outPath);
        ZipArchiveEntry sheetEntry = zip.GetEntry("xl/worksheets/sheet1.xml")!;
        using var sr = new StreamReader(sheetEntry.Open());
        XDocument doc = XDocument.Parse(sr.ReadToEnd());
        XNamespace ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

        var formulas = doc.Descendants(ns + "f").Select(e => e.Value).ToList();
        Assert.Equal(new[] { "MAX(B2:C2)", "MIN(B2:C2)", "MAX(B2:C2)-MIN(B2:C2)" }, formulas);
    }
}
