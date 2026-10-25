using System;
using System.Collections.Generic;
using System.Linq;
using System.Threading.Tasks;

namespace OutlierTool.Services
{
    public enum OutlierMethod
    {
        MedianReplacement,
        MadReplacement
    }

    public sealed class OutlierReplacement
    {
        public int Row { get; init; }
        public int Column { get; init; }
        public double OldValue { get; init; }
        public double NewValue { get; init; }
        public double Median { get; init; }
        public double Jitter { get; init; }
    }

    /// <summary>
    /// 与 VBA 宏逻辑一致：把数据按「分组数 × 每组行数」垂直堆叠，
    /// 每组内同一行偏移（i）的值构成一个样本组；
    /// 若该组极差 max-min 超过 rangeThreshold，则用中位数替换离群值。
    /// 离群判定方式：
    ///   MedianReplacement：|值 - 中位数| &gt; threshold × (max - min)（threshold 为相对极差的比例）
    ///   MadReplacement   ：|值 - 中位数| &gt; madFactor × 1.4826 × MAD（MAD=绝对中位差）
    /// 替换值 = 中位数 ± 随机小数（jitterDigits 位，幅度不超过 范围判定/2，避免随机增量把极差撑大）；
    /// jitterDigits=0 时为纯中位数。
    /// </summary>
    public static class OutlierProcessor
    {
        public static IReadOnlyList<OutlierReplacement> Process(
            double?[,] data,
            int rowCount,
            int colCount,
            int startRow,
            int groupSize,
            int numGroups,
            int[] columns,
            double threshold,
            double rangeThreshold,
            OutlierMethod method = OutlierMethod.MedianReplacement,
            double madFactor = 3.5,
            int jitterDigits = 0)
        {
            // 各列样本组互相独立：按列并行计算，结果按下标顺序合并，保证列序与日志顺序一致
            var results = new List<OutlierReplacement>[columns.Length];
            Parallel.For(0, columns.Length, k =>
            {
                results[k] = ProcessColumn(data, rowCount, colCount, startRow, groupSize, numGroups,
                    columns[k], threshold, rangeThreshold, method, madFactor, jitterDigits);
            });

            var log = new List<OutlierReplacement>();
            foreach (var list in results)
                if (list != null)
                    log.AddRange(list);
            return log;
        }

        /// <summary>处理单列：按列内偏移组成样本组，极差超限则替换离群值。</summary>
        private static List<OutlierReplacement> ProcessColumn(
            double?[,] data,
            int rowCount,
            int colCount,
            int startRow,
            int groupSize,
            int numGroups,
            int col,
            double threshold,
            double rangeThreshold,
            OutlierMethod method,
            double madFactor,
            int jitterDigits)
        {
            var log = new List<OutlierReplacement>();
            if (col < 0 || col >= colCount)
                return log;

            int offsetLimit = Math.Min(groupSize, rowCount); // 超出数据行数的偏移不可能有值，避免空转
            for (int i = 0; i < offsetLimit; i++)
            {
                var items = new List<(int Row, double Value)>();
                for (int j = 0; j < numGroups; j++)
                {
                    long rr = (long)startRow + i + (long)j * groupSize; // long 防 int 溢出
                    if (rr >= rowCount || rr < 0)
                        break;
                    int r = (int)rr;
                    double? v = data[r, col];
                    if (v.HasValue)
                        items.Add((r, v.Value));
                }

                if (items.Count < 2)
                    continue;

                double min = items.Min(it => it.Value);
                double max = items.Max(it => it.Value);
                double range = max - min;
                if (range <= rangeThreshold)
                    continue;

                double median = Median(items.Select(it => it.Value).ToArray());
                double relativeThreshold = threshold * range;
                double devThreshold = method == OutlierMethod.MadReplacement
                    ? MadThreshold(items, median, madFactor, relativeThreshold)
                    : relativeThreshold;

                foreach (var it in items)
                {
                    if (Math.Abs(it.Value - median) > devThreshold)
                    {
                        double jitter = jitterDigits > 0 ? Jitter(Random.Shared, jitterDigits, rangeThreshold / 2.0) : 0;
                        log.Add(new OutlierReplacement
                        {
                            Row = it.Row,
                            Column = col,
                            OldValue = it.Value,
                            NewValue = median + jitter,
                            Median = median,
                            Jitter = jitter
                        });
                    }
                }
            }

            return log;
        }

        private static double Jitter(Random rng, int digits, double maxMagnitude)
        {
            if (digits <= 0 || maxMagnitude <= 0)
                return 0;
            int scale = 1;
            for (int i = 0; i < digits; i++)
                scale *= 10;
            int maxUnits = (int)Math.Floor(maxMagnitude * scale);
            if (maxUnits <= 0)
                return 0;
            return rng.Next(-maxUnits, maxUnits + 1) / (double)scale;
        }

        private static double MadThreshold(List<(int Row, double Value)> items, double median, double madFactor, double fallback)
        {
            double mad = Median(items.Select(it => Math.Abs(it.Value - median)).ToArray());
            return mad == 0 ? fallback : madFactor * 1.4826 * mad;
        }

        private static double Median(double[] values)
        {
            Array.Sort(values);
            int n = values.Length;
            if (n % 2 == 1)
                return values[n / 2];
            return (values[n / 2 - 1] + values[n / 2]) / 2.0;
        }
    }
}
