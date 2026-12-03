using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Security.Cryptography;

namespace XRDataProcess
{
    // 应急方案只拟合一个固定时间偏移，不改编码器、不缩放轨迹，也不覆盖原始 trigger/gps。
    internal sealed class GpsEmergencyPlan
    {
        public double OffsetSeconds, RmsMeters, MaxMeters;
        public double RawLength, MappedLength;
        public string[] SyncLines, GpsLines, MappedLines;
        public Dictionary<string, string> SourceHashes = new Dictionary<string, string>();
        public Dictionary<string, byte[]> OriginalOutputs;
        public static string Hash(string path)
        {
            using (var stream = File.OpenRead(path))
            using (var sha = SHA256.Create()) return Convert.ToBase64String(sha.ComputeHash(stream));
        }
    }

    internal static class GpsEmergencyRecovery
    {
        private static double Distance(GPSInfo a, GPSInfo b)
        {
            double x = (b._latitude - a._latitude) * Math.PI / 180;
            double y = (b._longitude - a._longitude) * Math.PI / 180;
            double q = Math.Pow(Math.Sin(x / 2), 2) + Math.Cos(a._latitude * Math.PI / 180)
                * Math.Cos(b._latitude * Math.PI / 180) * Math.Pow(Math.Sin(y / 2), 2);
            return 6371000 * 2 * Math.Asin(Math.Sqrt(Math.Min(1, q)));
        }
        private static double At(double[] times, double[] distances, double t)
        {
            int i = Array.BinarySearch(times, t);
            if (i >= 0) return distances[i];
            i = ~i;
            if (i == 0 || i == times.Length) throw new InvalidOperationException("候选时间超出 GPS 范围。");
            return distances[i - 1] + (distances[i] - distances[i - 1]) * (t - times[i - 1]) / (times[i] - times[i - 1]);
        }
        // 全部检验均在确认前只读进行。不满足可靠性条件时，不生成可执行恢复方案。
        public static bool IsTimeMismatch(List<GPSInfo> gps, List<MapGPSMile> sync)
        {
            if (gps.Count < 2 || sync.Count < 2) return false;

            // GPS 时间可能用 DateTime.MinValue 表示零点；直接比较间隔，避免移动端点时越界。
            TimeSpan tolerance = TimeSpan.FromSeconds(10);
            return gps.Min(x => x._utctime) - sync.Max(x => x._gpsinfo._utctime) > tolerance
                || sync.Min(x => x._gpsinfo._utctime) - gps.Max(x => x._utctime) > tolerance;
        }
        public static GpsEmergencyPlan Fit(List<GPSInfo> gps, List<MapGPSMile> sync, out string reason)
        {
            reason = null;
            if (!IsTimeMismatch(gps, sync)) { reason = "时间区间没有明显错位，无需应急估算。"; return null; }
            if (gps.Count < 20 || sync.Count < 20) { reason = "有效记录不足，不能估算恢复。"; return null; }
            if (gps.Count > 100000 || sync.Count > 200000) { reason = "记录过多，请交售后分段检查。"; return null; }
            if (gps.Any(x => double.IsNaN(x._latitude) || double.IsInfinity(x._latitude) || double.IsNaN(x._longitude)
                || double.IsInfinity(x._longitude) || Math.Abs(x._latitude) > 90 || Math.Abs(x._longitude) > 180)
                || sync.Any(x => float.IsNaN(x._dmi) || float.IsInfinity(x._dmi)))
            { reason = "存在无效坐标或里程，不能估算恢复。"; return null; }
            var times = gps.Select(x => x._utctime.Ticks / (double)TimeSpan.TicksPerSecond).ToArray();
            var triggerTimes = sync.Select(x => x._gpsinfo._utctime.Ticks / (double)TimeSpan.TicksPerSecond).ToArray();
            var distances = new double[gps.Count];
            for (int i = 1; i < gps.Count; i++)
            {
                double seconds = times[i] - times[i - 1];
                double distance = Distance(gps[i - 1], gps[i]);
                if (seconds <= 0 || seconds > 5 || distance / seconds > 60)
                { reason = "GPS 存在时间异常、长时间缺失或明显跳点，不能估算恢复。"; return null; }
                distances[i] = distances[i - 1] + distance;
            }
            for (int i = 1; i < sync.Count; i++)
                if (triggerTimes[i] <= triggerTimes[i - 1] || sync[i]._dmi <= sync[i - 1]._dmi)
                { reason = "同步时间或编码器未连续递增，不能估算恢复。"; return null; }
            double span = sync.Last()._dmi - sync[0]._dmi;
            if (span < 50 || triggerTimes.Last() - triggerTimes[0] < 20 || sync[0]._dmi < 0 || sync[0]._dmi > 10
                || span / distances.Last() < 0.9 || span / distances.Last() > 1.1)
            { reason = "GPS 与编码器的采集范围不一致或路程不足，不能估算恢复。"; return null; }
            double lower = times[0] - triggerTimes[0], upper = times.Last() - triggerTimes.Last();
            if (upper < lower || upper - lower > 1200)
            { reason = "无法在完整 GPS 时间范围内可靠定位同步区间。"; return null; }
            var indices = Enumerable.Range(0, Math.Min(128, sync.Count))
                .Select(i => (int)((long)i * (sync.Count - 1) / (Math.Min(128, sync.Count) - 1))).ToArray();
            Func<double, double> score = offset => {
                double sum = 0;
                foreach (int i in indices) { double e = At(times, distances, triggerTimes[i] + offset) - sync[i]._dmi; sum += e * e; }
                return sum / indices.Length;
            };
            double step = Math.Max(0.1, (upper - lower) / 10000), best = lower, bestScore = double.MaxValue;
            for (double shift = lower; shift <= upper; shift += step)
            { double s = score(shift); if (s < bestScore) { bestScore = s; best = shift; } }
            double refineStart = Math.Max(lower, best - step), refineEnd = Math.Min(upper, best + step);
            for (double shift = refineStart; shift <= refineEnd; shift += 0.01)
            { double s = score(shift); if (s < bestScore) { bestScore = s; best = shift; } }
            for (double shift = lower; shift <= upper; shift += step)
                if (Math.Abs(shift - best) > 2 && Math.Sqrt(score(shift)) <= Math.Sqrt(bestScore) + 0.5)
                { reason = "存在多个相近的时间候选，不能可靠判断时间偏移。"; return null; }
            double sumAll = 0, max = 0;
            for (int i = 0; i < sync.Count; i++)
            { double e = Math.Abs(At(times, distances, triggerTimes[i] + best) - sync[i]._dmi); sumAll += e * e; max = Math.Max(max, e); }
            double rms = Math.Sqrt(sumAll / sync.Count);
            if (rms > Math.Min(10, Math.Max(3, span * 0.01)) || max > Math.Min(25, Math.Max(8, span * 0.02)))
            { reason = "全段拟合误差过大，不能进行应急恢复。"; return null; }
            var plan = new GpsEmergencyPlan { OffsetSeconds = best, RmsMeters = rms, MaxMeters = max };
            var syncLines = new List<string>(); var mapped = new List<string>(); var mappedPoints = new List<GPSInfo>();
            int segment = 1;
            foreach (var item in sync)
            {
                var t = item._gpsinfo._utctime.AddSeconds(best);
                while (segment < gps.Count - 1 && gps[segment]._utctime < t) segment++;
                var point = new GPSInfo(gps[segment - 1], gps[segment], t);
                mappedPoints.Add(point);
                mapped.Add(new MapGPSMile { _gpsinfo = point, _dmi = item._dmi, _mile = item._mile }.ToString());
                syncLines.Add(t.ToString("HHmmssffffff", CultureInfo.InvariantCulture) + " " + item._dmi.ToString(CultureInfo.InvariantCulture));
            }
            plan.SyncLines = syncLines.ToArray(); plan.MappedLines = mapped.ToArray(); plan.GpsLines = gps.Select(x => x.ToString()).ToArray();
            plan.RawLength = distances.Last();
            plan.MappedLength = Enumerable.Range(1, mappedPoints.Count - 1).Sum(i => Distance(mappedPoints[i - 1], mappedPoints[i]));
            if (plan.MappedLength < plan.RawLength * 0.9 || plan.MappedLength > plan.RawLength * 1.1)
            { reason = "估算后的轨迹长度仍未通过检查。"; return null; }
            return plan;
        }
    }
}
