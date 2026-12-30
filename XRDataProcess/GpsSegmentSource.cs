using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;

namespace XRDataProcess
{
    // 每个同步来源独立试算。分段候选只引用原始定位点，不覆盖原文件或修改单源坐标。
    internal sealed class GpsSegmentSource
    {
        public string Path, Name;
        public List<GPSInfo> Points;
        public readonly List<string> Repairs = new List<string>();
        public string Review;
        public bool NeedsReview;
        private Dictionary<DateTime, int> index;
        private readonly HashSet<int> interruptions = new HashSet<int>();
        public readonly List<GpsCoverageMark> Coverage = new List<GpsCoverageMark>();
        public readonly List<string> Intervals = new List<string>();
        private List<string> originalLines;
        public IEnumerable<string> OutputLines => originalLines ?? Points.Select(point => point.ToString());
        private const double JoinMeters = 5;
        private const double MaxSpeed = 60; // m/s，与应急匹配的跳点限值一致

        private static double Distance(GPSInfo a, GPSInfo b)
        {
            return SingleProject.CalculateHaversineDistance(a._latitude, a._longitude, b._latitude, b._longitude);
        }

        public void Read()
        {
            if (Points != null) return;
            var points = new List<GPSInfo>();
            int day = 0;
            double elevation = 0;
            var lines = new List<string>();
            foreach (string line in File.ReadLines(Path))
            {
                var fix = new GPSInfo(line);
                if (!fix._IsOK) continue;
                if (line.Contains("GGA,"))
                {
                    var fields = line.Split(',');
                    int quality;
                    if (fields.Length < 7 || !int.TryParse(fields[6], out quality) || quality < 1 || quality > 5) continue;
                }
                if (fix._elevation != 0) elevation = fix._elevation;
                bool first = points.Count == 0;
                if (!first)
                {
                    var previous = points[points.Count - 1];
                    if ((fix._utctime.TimeOfDay - previous._utctime.TimeOfDay).TotalHours < -20) day++;
                    fix._utctime = fix._utctime.AddDays(day);
                    if (fix._utctime == previous._utctime)
                    {
                        if (previous._elevation == 0) previous._elevation = elevation;
                        continue;
                    }
                }
                // 保留单源 GPSInfo 的原始高程，映射仍沿用前一有效高程补齐 RMC。
                lines.Add(fix.ToString());
                if (!first && fix._elevation == 0) fix._elevation = elevation;
                points.Add(fix);
            }
            Points = points;
            originalLines = lines;
        }

        // 保持原有来源顺序。当前来源存在实测断点时，先尝试局部补齐，再切换整条轨迹。
        public static IEnumerable<GpsSegmentSource> Candidates(IEnumerable<GpsSegmentSource> sources)
        {
            var all = sources.ToList();
            foreach (var source in all)
            {
                yield return source;
                if (source.interruptions.Count == 0 || all.Count < 2 || !source.Ordered()) continue;
                var donors = new List<GpsSegmentSource>();
                foreach (var other in all)
                {
                    if (other == source) continue;
                    double correction = GPSInfo._GGACorrection;
                    try { other.Read(); }
                    // 文件读取错误由该来源自己的轮次报告，不能阻断后续来源。
                    catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException ||
                        ex is FormatException || ex is OverflowException || ex is ArgumentException) { continue; }
                    finally { GPSInfo._GGACorrection = correction; }
                    if (other.Points.Count >= 5 && other.Ordered()) donors.Add(other);
                }
                if (donors.Count == 0) continue;
                var merged = source.Repair(donors);
                if (merged != null) yield return merged;
            }
        }

        private bool Ordered()
        {
            for (int i = 1; i < Points.Count; i++)
                if (Points[i]._utctime <= Points[i - 1]._utctime) return false;
            return true;
        }

        private static double Seconds(GPSInfo a, GPSInfo b) => (b._utctime - a._utctime).TotalSeconds;

        private static bool Jump(GPSInfo a, GPSInfo b)
        {
            return Distance(a, b) > Seconds(a, b) * MaxSpeed;
        }

        // 低频设备正常采样不能算断点。常规 1 Hz 数据沿用应急匹配的 5 秒连续性界限。
        private double GapLimit()
        {
            var periods = new List<double>();
            for (int i = 1; i < Points.Count; i++) periods.Add(Seconds(Points[i - 1], Points[i]));
            periods.Sort();
            return Math.Max(5, 3 * periods[periods.Count / 2]);
        }

        // 两端必须存在同一 UTC 的实测点，接缝误差不超过 5 米，内部连续且无超速跳点。
        private bool CanBridge(GPSInfo left, GPSInfo right, out int start, out int end)
        {
            start = end = 0;
            if (index == null)
            {
                index = new Dictionary<DateTime, int>();
                for (int i = 0; i < Points.Count; i++) index.Add(Points[i]._utctime, i);
            }
            if (!index.TryGetValue(left._utctime, out start) || !index.TryGetValue(right._utctime, out end) ||
                end <= start + 1 || Distance(left, Points[start]) > JoinMeters || Distance(right, Points[end]) > JoinMeters)
                return false;
            var previous = left;
            for (int j = start + 1; j <= end; j++)
            {
                var next = j == end ? right : Points[j];
                if (Seconds(previous, next) > 5 || Jump(previous, next)) return false;
                previous = next;
            }
            return true;
        }

        private GpsSegmentSource Repair(List<GpsSegmentSource> sources)
        {
            var merged = new GpsSegmentSource { Points = new List<GPSInfo> { Points[0] } };
            var names = new List<string> { Name };
            double limit = GapLimit();
            for (int i = 1; i < Points.Count; i++)
            {
                var left = Points[i - 1];
                int last = i;
                bool gap = Seconds(left, Points[i]) > limit;
                // 孤立跳点须同时满足进出两侧异常，不替换普通弯道或整段漂移。
                bool spike = i + 1 < Points.Count && Jump(left, Points[i]) && Jump(Points[i], Points[i + 1]);
                if (spike) last++;
                if ((gap || spike) && interruptions.Contains(i))
                {
                    var right = Points[last];
                    foreach (var donor in sources)
                    {
                        if (!donor.CanBridge(left, right, out int start, out int end)) continue;
                        merged.Points.AddRange(donor.Points.GetRange(start + 1, end - start - 1));
                        if (!names.Contains(donor.Name)) names.Add(donor.Name);
                        merged.Repairs.Add(string.Format("{0:HH:mm:ss.fff}–{1:HH:mm:ss.fff}：{2}，采用 {3} 的 {4} 个定位点。",
                            left._utctime, right._utctime, spike ? "跳点" : "中断", donor.Name, end - start - 1));
                        i = last;
                        break;
                    }
                }
                merged.Points.Add(Points[i]);
            }
            if (merged.Repairs.Count == 0) return null;
            merged.Name = "分段：" + string.Join(" + ", names);
            return merged;
        }

        // 按时间交集分摊触发步长。不把首尾外推、跨暂停直线或中断区间当成有效定位。
        public void Inspect(List<MapGPSMile> rows, int first, int last, HashSet<double> pauses, double project)
        {
            if (first < 0 || last <= first || !(project > 0)) return;
            foreach (int i in new[] { first, last })
            {
                var row = rows[i];
                Coverage.Add(GpsCoverageMark.Endpoint(i == first, row._gpsinfo._longitude, row._gpsinfo._latitude,
                    row._dmi, row._mile, project));
            }
            double limit = GapLimit(), missing = 0, valid = 0, measured = 0;
            int gaps = 0, jumps = 0, cursor = 1, lastBad = -1;
            for (int i = first + 1; i <= last; i++)
            {
                var a = rows[i - 1];
                var b = rows[i];
                double elapsed = Seconds(a._gpsinfo, b._gpsinfo);
                if (elapsed <= 0 || pauses.Contains(a._dmi)) continue;
                while (cursor < Points.Count && Points[cursor]._utctime <= a._gpsinfo._utctime) cursor++;
                double covered = 0, validDistance = 0;
                for (int j = cursor; j < Points.Count && Points[j - 1]._utctime < b._gpsinfo._utctime; j++)
                {
                    var left = Points[j - 1];
                    var right = Points[j];
                    double overlap = Math.Min(elapsed, Seconds(a._gpsinfo, right)) - Math.Max(0, Seconds(a._gpsinfo, left));
                    if (overlap <= 0) continue;
                    bool gap = Seconds(left, right) > limit;
                    if (!gap && !Jump(left, right))
                    {
                        covered += overlap;
                        // 边界步长的一部分可能横跨长缺口，不能把跳变距离按时间摊入有效区间。
                        validDistance += Distance(left, right) * overlap / Seconds(left, right);
                    }
                    else
                    {
                        double from = a._dmi + (b._dmi - a._dmi) * Math.Max(0, Seconds(a._gpsinfo, left)) / elapsed;
                        double meters = (b._dmi - a._dmi) * overlap / elapsed;
                        if (lastBad != j)
                            Coverage.Add(new GpsCoverageMark { Link = true, From = from,
                                Lon = left._longitude, Lat = left._latitude, EndLon = right._longitude, EndLat = right._latitude });
                        var mark = Coverage[Coverage.Count - 1];
                        mark.To = from + meters;
                        mark.Meters += meters;
                        mark.Title = $"{(gap ? "缺失" : "跳变")} {mark.Meters:0.##} 米";
                        if (lastBad == j) continue;
                        if (gap) gaps++; else jumps++;
                        lastBad = j;
                        interruptions.Add(j);
                        Intervals.Add(string.Format("{0} {1:HH:mm:ss.fff}–{2:HH:mm:ss.fff}（{3:F1} 秒）",
                            gap ? "中断" : "跳变", left._utctime, right._utctime, Seconds(left, right)));
                    }
                }
                double fraction = Math.Min(1, covered / elapsed);
                double step = b._dmi - a._dmi;
                missing += step * (1 - fraction);
                valid += step * fraction;
                measured += covered >= elapsed - 1e-8 ? Distance(a._gpsinfo, b._gpsinfo) : validDistance;
            }
            if (gaps + jumps == 0) return;
            // 缺失比例独立复核，不能用正常区间的偏差代替全程校验。
            NeedsReview = jumps > 0 || missing > project * 0.05 + 1e-8;
            string deviation = valid > 0.001 ? ((measured - valid) * 100 / valid).ToString("F2") + "%" : "无有效区间";
            Review = string.Format("中间定位中断 {0} 处，跳变 {1} 处，涉及 {2:F2} 米（{3:F2}%）；有效区间 {4:F2} 米，轨迹偏差 {5}。{6}",
                gaps, jumps, missing, missing * 100 / project, valid, deviation,
                NeedsReview ? "异常区间含估算坐标，需人工复核。" : "异常区间含估算坐标。");
        }
    }
}
