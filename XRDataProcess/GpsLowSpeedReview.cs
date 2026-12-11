using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace XRDataProcess
{
    internal sealed class GpsLowSpeedReview
    {
        private const double MinimumPauseSeconds = 15;
        // 路面 XRC 约每 2 米触发。只允许一个真实帧间隔内的极低速段参与复核。
        private const double MaximumPauseDmi = 2.5;
        private const double MaximumPauseRadius = 8;
        private const double MaximumFixGapSeconds = 5;
        private const double MinimumMovingDmi = 100;
        public double Raw { get; private set; }
        public double Matched { get; private set; }
        public List<string> Excluded { get; } = new List<string>();

        private sealed class Trigger
        {
            public uint Frame, Millimeters;
        }

        public static bool TryReview(string triggerPath, IList<GPSInfo> fixes, IList<MapGPSMile> mapped,
            int endDmi, out GpsLowSpeedReview result)
        {
            result = null;
            if (fixes.Count < 2 || mapped.Count < 2 || mapped[0]._dmi != 0 ||
                mapped[mapped.Count - 1]._dmi != endDmi ||
                fixes[0]._utctime > mapped[0]._gpsinfo._utctime ||
                fixes[fixes.Count - 1]._utctime < mapped[mapped.Count - 1]._gpsinfo._utctime)
                return false;

            // 缺测或倒序时不能把穿过空白数据的直线当成停车证据。
            for (int i = 1; i < fixes.Count; i++)
            {
                DateTime first = fixes[i - 1]._utctime, last = fixes[i]._utctime;
                if (first >= last || (last > mapped[0]._gpsinfo._utctime &&
                    first < mapped[mapped.Count - 1]._gpsinfo._utctime && (last - first).TotalSeconds > MaximumFixGapSeconds))
                    return false;
            }

            var triggers = ReadTriggers(triggerPath);
            if (triggers == null) return false;
            var review = new GpsLowSpeedReview();
            int fixIndex = 0;
            double movingDmi = 0;
            for (int i = 1; i < mapped.Count; i++)
            {
                var from = mapped[i - 1];
                var to = mapped[i];
                DateTime begin = from._gpsinfo._utctime, end = to._gpsinfo._utctime;
                double dmi = to._dmi - from._dmi;
                if (end <= begin || !(dmi > 0 && dmi <= MaximumPauseDmi)) return false;

                bool longInterval = (end - begin).TotalSeconds >= MinimumPauseSeconds;
                bool actualPair = longInterval && TryFindTrigger(triggers, begin.TimeOfDay, out var first) &&
                    TryFindTrigger(triggers, end.TimeOfDay, out var last) && (long)last.Frame - first.Frame == 1 &&
                    (long)last.Millimeters - first.Millimeters == dmi * 1000;
                GPSInfo prior = from._gpsinfo;
                double raw = 0, radius = 0;
                while (fixIndex < fixes.Count && fixes[fixIndex]._utctime < end)
                {
                    GPSInfo fix = fixes[fixIndex++];
                    if (fix._utctime <= begin) continue;
                    raw += Distance(prior, fix);
                    if (actualPair) radius = Math.Max(radius, Distance(from._gpsinfo, fix));
                    prior = fix;
                }
                raw += Distance(prior, to._gpsinfo);
                double chord = Distance(from._gpsinfo, to._gpsinfo);
                if (actualPair)
                {
                    // 大范围移动又回到原地也不能排除；必须检查整段定位而非只看首尾。
                    if (!(Math.Max(radius, chord) <= MaximumPauseRadius)) return false;
                    review.Excluded.Add(string.Format("{0:HH:mm:ss.fff}–{1:HH:mm:ss.fff}", begin, end));
                }
                else
                {
                    review.Raw += raw;
                    review.Matched += chord;
                    movingDmi += dmi;
                }
            }

            // 区间分别累加，不跨被排除区间连线；保留足够行驶距离才可签收。
            if (review.Excluded.Count == 0 || movingDmi < Math.Max(MinimumMovingDmi, endDmi * 0.5) ||
                !(review.Raw > 0 && review.Matched >= review.Raw * 0.90 && review.Matched <= review.Raw * 1.10))
                return false;
            result = review;
            return true;
        }

        private static bool TryFindTrigger(Dictionary<TimeSpan, Trigger> triggers, TimeSpan time, out Trigger trigger)
        {
            // 旧匹配输出把 DateTime 格式化到毫秒，浮点换算可能向下截掉 1 ms。
            time = TimeSpan.FromTicks(time.Ticks - time.Ticks % TimeSpan.TicksPerMillisecond);
            bool exact = triggers.TryGetValue(time, out trigger);
            bool next = triggers.TryGetValue(time.Add(TimeSpan.FromMilliseconds(1)), out var adjacent);
            if (exact == next) return false;
            if (next) trigger = adjacent;
            return true;
        }

        private static Dictionary<TimeSpan, Trigger> ReadTriggers(string path)
        {
            try
            {
                var byTime = new Dictionary<TimeSpan, Trigger>();
                var ambiguous = new HashSet<TimeSpan>();
                foreach (string line in File.ReadLines(path))
                {
                    if (!line.StartsWith("%XRC,", StringComparison.Ordinal)) continue;
                    string[] fields = line.Split(',');
                    if (fields.Length != 7 ||
                        !uint.TryParse(fields[1], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint frame) ||
                        frame == 0 || !DateTime.TryParseExact(fields[2], "HHmmssfff", CultureInfo.InvariantCulture,
                            DateTimeStyles.NoCurrentDateDefault, out DateTime utc) ||
                        !uint.TryParse(fields[3], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out uint dmi))
                        continue;
                    if (byTime.TryGetValue(utc.TimeOfDay, out var old) && (old.Frame != frame || old.Millimeters != dmi))
                        ambiguous.Add(utc.TimeOfDay);
                    byTime[utc.TimeOfDay] = new Trigger { Frame = frame, Millimeters = dmi };
                }
                foreach (TimeSpan time in ambiguous) byTime.Remove(time);
                return byTime;
            }
            catch (IOException) { return null; }
            catch (UnauthorizedAccessException) { return null; }
        }

        private static double Distance(GPSInfo a, GPSInfo b) =>
            SingleProject.CalculateHaversineDistance(a._latitude, a._longitude, b._latitude, b._longitude);
    }
}
