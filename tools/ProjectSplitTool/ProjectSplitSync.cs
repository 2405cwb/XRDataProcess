using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ProjectSplitTool
{
    internal sealed class ProjectSplitSync
    {
        private static readonly CultureInfo Format = CultureInfo.InvariantCulture;
        private readonly List<Point> points;
        private readonly DateTime date;
        public string GpsPath { get; set; }
        public int ImageStep { get; private set; }

        private ProjectSplitSync(List<Point> points, DateTime date)
        {
            this.points = points;
            this.date = date;
        }

        public static ProjectSplitSync Read(string path, DateTime date, int imageStep, ProjectSplitSync sharedClock = null)
        {
            var points = new List<Point>();
            var frames = new SortedDictionary<int, Point>();
            foreach (string line in File.ReadLines(path))
            {
                string[] fields = line.Split(',');
                if (fields.Length != 7)
                    continue;
                if (fields[0] == "%CDA" && decimal.TryParse(fields[5], NumberStyles.None, Format, out var dmi)
                    && DateTime.TryParseExact(fields[2] + fields[3], "yyyyMMddHHmmssfff", Format, DateTimeStyles.None, out var cda))
                    Add(points, dmi, cda);
                else if (fields[0] == "%XRC" && int.TryParse(fields[1], NumberStyles.HexNumber, Format, out var index)
                    && int.TryParse(fields[3], NumberStyles.HexNumber, Format, out var encoder) && TryTime(fields[2], date, out var xrc))
                    frames[index] = new Point { Distance = encoder / 1000m, Time = xrc };
                else if (fields[0].Length > 1 && fields[0][0] == '%' && char.IsDigit(fields[0][1])
                    && decimal.TryParse(fields[5], NumberStyles.None, Format, out var millimeters)
                    && DateTime.TryParseExact(fields[1] + fields[2] + fields[3] + fields[4], "yyyyMMddHHmmssffffff",
                        Format, DateTimeStyles.None, out var lineScan))
                    Add(points, millimeters / 1000, lineScan);
            }
            if (frames.Count >= 2)
            {
                var steps = frames.Zip(frames.Skip(1), (a, b) => (b.Value.Distance - a.Value.Distance) / (b.Key - a.Key))
                    .Where(step => step > 0).OrderBy(step => step).ToArray();
                if (steps.Length == 0)
                    throw new InvalidDataException("触发编码器里程无效：" + path);
                decimal actual = steps[steps.Length / 2];
                imageStep = actual == decimal.Truncate(actual) && actual <= int.MaxValue ? (int)actual : imageStep;
                foreach (var frame in frames)
                    Add(points, frame.Key * actual, Unwrap(points, frame.Value.Time));
            }
            if (points.Count == 1 && sharedClock != null
                && Math.Abs((sharedClock.At(points[0].Distance) - points[0].Time).TotalSeconds) <= 1)
                return new ProjectSplitSync(sharedClock.points, date) { ImageStep = imageStep };
            if (points.Count < 2)
                throw new InvalidDataException("同步触发格式无法定位：" + path);
            return new ProjectSplitSync(points, date) { ImageStep = imageStep };
        }

        private static void Add(List<Point> points, decimal distance, DateTime time)
        {
            if (points.Count > 0 && (distance <= points[points.Count - 1].Distance || time <= points[points.Count - 1].Time))
                return;
            points.Add(new Point { Distance = distance, Time = time });
        }

        private static DateTime Unwrap(List<Point> points, DateTime time)
        {
            if (points.Count > 0)
                while (time < points[points.Count - 1].Time.AddHours(-12))
                    time = time.AddDays(1);
            return time;
        }

        public DateTime At(decimal distance)
        {
            int low = 1;
            int high = points.Count - 1;
            while (low < high)
            {
                int middle = (low + high) / 2;
                if (points[middle].Distance < distance)
                    low = middle + 1;
                else
                    high = middle;
            }
            Point first = points[low - 1];
            Point last = points[low];
            decimal fraction = (distance - first.Distance) / (last.Distance - first.Distance);
            return first.Time.AddTicks((long)((last.Time - first.Time).Ticks * fraction));
        }

        public void WriteTriggers(string path, decimal from, decimal to)
        {
            // 两套导入器都支持十进制编码器毫米值的线阵同步报文。
            if (from >= points.Last().Distance && from != 0)
                return;
            decimal end = Math.Min(to, points.Last().Distance);
            int index = 0;
            using (var writer = new StreamWriter(path, false, new UTF8Encoding(false)))
            {
                for (decimal distance = from; distance < end; distance += 2)
                    WriteTrigger(writer, ++index, At(distance), distance - from);
                WriteTrigger(writer, ++index, At(end), end - from);
            }
        }

        private static void WriteTrigger(StreamWriter writer, int index, DateTime time, decimal distance)
        {
            writer.WriteLine(string.Format(Format, "%{0},{1:yyyyMMdd},{1:HHmmss},{1:fff},{2},{3:0},00",
                index, time, time.ToString("ffffff", Format).Substring(3), distance * 1000));
        }

        public void WriteGps(string input, string output, decimal from, decimal to)
        {
            if (from >= points.Last().Distance && from != 0)
                return;
            DateTime start = At(from);
            DateTime end = At(Math.Min(to, points.Last().Distance));
            var bytes = File.ReadAllBytes(input);
            var encoding = Encoding.GetEncoding(28591);
            string raw = encoding.GetString(bytes);
            string[] records;
            if (raw.StartsWith("\u00aaD\u0012", StringComparison.Ordinal))
                records = Regex.Split(raw, @"(?=\xAA\x44\x12\x1C)").Where(record => record.Length > 0).ToArray();
            else
            {
                if (Array.IndexOf(bytes, (byte)0) >= 0 && !raw.StartsWith("%ANS,", StringComparison.Ordinal))
                    throw new InvalidDataException("GPS 二进制或混合格式尚不支持拆分：" + input);
                records = Regex.Matches(raw, @"[^\n]*\n|[^\n]+$").Cast<Match>().Select(match => match.Value).ToArray();
            }

            var rows = new List<GpsRow>();
            DateTime? lastTime = null;
            foreach (string line in records)
            {
                // 保留整条原始记录，包括 NMEA 前面的接收机协议前缀。
                var match = Regex.Match(line, @"\$[A-Z]{2}(?:RMC|GGA|ZDA|GNS|GLL),([0-9]{6}(?:\.[0-9]+)?)");
                if (match.Success)
                {
                    string time = match.Groups[1].Value.Replace(".", "");
                    if (TryTime(time, date, out var parsed))
                    {
                        if (lastTime.HasValue)
                            while (parsed < lastTime.Value.AddHours(-12))
                                parsed = parsed.AddDays(1);
                        lastTime = parsed;
                    }
                }
                if (lastTime.HasValue)
                    rows.Add(new GpsRow { Time = lastTime.Value, Text = line });
            }

            var epochs = rows.Select(row => row.Time).Distinct().OrderBy(time => time).ToArray();
            if (epochs.Length < 2 || epochs.Last() < start || epochs.First() > end)
                throw new InvalidDataException("GPS 时间无法覆盖子工程：" + input);
            DateTime low = epochs.LastOrDefault(time => time <= start);
            DateTime high = epochs.FirstOrDefault(time => time >= end);
            if (high == default(DateTime))
                high = epochs.Last();
            string header = string.Concat(records.TakeWhile(record => record.TrimStart('\0').StartsWith("%ANS,", StringComparison.Ordinal)));
            var selected = rows.Where(row => row.Time >= low && row.Time <= high).Select(row => row.Text);
            File.WriteAllBytes(output, encoding.GetBytes(header + string.Concat(selected)));
        }

        public static ProjectSplitSync FromDaq(string[] files, DateTime date)
        {
            var points = new List<Point>();
            int? previous = null;
            long pulse = 0;
            foreach (string file in files)
            {
                foreach (string line in File.ReadLines(file))
                {
                    if (!TryDaq(line, date, out var time, out var signal))
                        continue;
                    if (!previous.HasValue)
                        Add(points, 0, time);
                    else if (previous.Value < 26000 && signal >= 26000)
                        Add(points, ++pulse * 0.05m, Unwrap(points, time));
                    previous = signal;
                }
            }
            return points.Count >= 2 ? new ProjectSplitSync(points, date) : null;
        }

        public static ProjectSplitSync FromRutPackets(string path, DateTime date)
        {
            const int packetSize = 176;
            var bytes = File.ReadAllBytes(path);
            if (bytes.Length < packetSize * 2 || bytes.Length % packetSize > 1)
                throw new InvalidDataException("车辙触发记录长度无效：" + path);
            var points = new List<Point>();
            long origin = 0;
            for (int offset = 0; offset + packetSize <= bytes.Length; offset += packetSize)
            {
                if (bytes[offset] != 10 || bytes[offset + 1] != 255 || bytes[offset + 2] != 255 || bytes[offset + 3] != 255
                    || bytes[offset + packetSize - 1] != 13)
                    throw new InvalidDataException("车辙触发帧边界无效：" + path);
                long encoder = BigEndian(bytes, offset + 14, 4);
                if (offset == 0)
                    origin = encoder;
                if (encoder - origin != offset / packetSize * 4000L)
                    throw new InvalidDataException("车辙触发计数不连续：" + path);
                DateTime time = GpsTime(BigEndian(bytes, offset + 5, 2), BigEndian(bytes, offset + 7, 3),
                    BigEndian(bytes, offset + 10, 2));
                Add(points, (encoder - origin) / 1000m, time);
            }
            if (points.Count != bytes.Length / packetSize || Math.Abs((points[0].Time.Date - date).TotalDays) > 1)
                throw new InvalidDataException("车辙触发时间无效：" + path);
            return new ProjectSplitSync(points, date) { rutPackets = bytes };
        }

        private byte[] rutPackets;
        public bool HasRutPackets => rutPackets != null;

        public void WriteRutPackets(string path, decimal from, decimal to)
        {
            const int packetSize = 176;
            int first = (int)decimal.Floor(from / 4);
            int last = Math.Min(points.Count, (int)decimal.Ceiling(to / 4) + 1);
            if (first >= last)
                return;
            using (var output = File.Create(path))
            {
                output.Write(rutPackets, first * packetSize, (last - first) * packetSize);
                output.WriteByte(10);
            }
        }

        public void WriteImu(string source, string target, decimal from, decimal to)
        {
            if (from >= points.Last().Distance)
                return;
            DateTime start = At(from);
            DateTime end = At(Math.Min(to, points.Last().Distance));
            File.WriteAllLines(target, File.ReadLines(source).Where(line =>
            {
                string[] fields = line.Split(',');
                if (fields.Length != 8 || fields[0] != "%SYN"
                    || !int.TryParse(fields[1], NumberStyles.HexNumber, Format, out var week)
                    || !int.TryParse(fields[2], NumberStyles.HexNumber, Format, out var second)
                    || !int.TryParse(fields[3], NumberStyles.HexNumber, Format, out var millisecond))
                    return false;
                DateTime time = GpsTime(week, second, millisecond);
                return time >= start && time < end;
            }), new UTF8Encoding(false));
        }

        private static DateTime GpsTime(long week, long seconds, long millisecond)
        {
            // 此设备样本使用 2017 年之后的 GPS 周秒，GPS 比 UTC 快 18 秒。
            return new DateTime(1980, 1, 6).AddDays(week * 7).AddSeconds(seconds - 18).AddMilliseconds(millisecond);
        }

        private static long BigEndian(byte[] bytes, int offset, int count)
        {
            long value = 0;
            for (int i = 0; i < count; i++)
                value = (value << 8) | bytes[offset + i];
            return value;
        }

        public void WriteDaq(string[] files, string folder, decimal from, decimal to)
        {
            if (from >= points.Last().Distance)
                return;
            DateTime start = At(from);
            DateTime end = At(Math.Min(to, points.Last().Distance));
            DateTime previous = date;
            foreach (string file in files)
            {
                StreamWriter writer = null;
                try
                {
                    foreach (string line in File.ReadLines(file))
                    {
                        if (!TryDaq(line, date, out var time, out _))
                            continue;
                        while (time < previous.AddHours(-12))
                            time = time.AddDays(1);
                        previous = time;
                        if (time >= end)
                            break;
                        if (time < start)
                            continue;
                        if (writer == null)
                        {
                            Directory.CreateDirectory(folder);
                            writer = new StreamWriter(Path.Combine(folder, Path.GetFileName(file)), false, new UTF8Encoding(false));
                        }
                        writer.WriteLine(line);
                    }
                }
                finally { writer?.Dispose(); }
            }
        }

        private static bool TryDaq(string line, DateTime date, out DateTime time, out int signal)
        {
            time = default(DateTime);
            signal = 0;
            string[] fields = line.Split(',');
            return fields.Length == 7 && fields[0] == "%AD" && TryTime(fields[1], date, out time)
                && int.TryParse(fields[4], out signal);
        }

        private static bool TryTime(string text, DateTime date, out DateTime time)
        {
            time = default(DateTime);
            if (text.Length < 6 || text.Length > 12 ||
                !DateTime.TryParseExact(text.PadRight(12, '0'), "HHmmssffffff", Format, DateTimeStyles.None, out var parsed))
                return false;
            time = date.Date.Add(parsed.TimeOfDay);
            return true;
        }

        private sealed class Point
        {
            public decimal Distance;
            public DateTime Time;
        }

        private sealed class GpsRow
        {
            public DateTime Time;
            public string Text;
        }
    }
}
