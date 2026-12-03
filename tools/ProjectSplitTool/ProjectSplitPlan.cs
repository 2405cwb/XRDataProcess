using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;

namespace ProjectSplitTool
{
    internal sealed class ProjectSplitPlan
    {
        private readonly List<Anchor> anchors;
        public string DirectoryName { get; }
        public string RoadName { get; }
        public string Direction { get; }
        public string Material { get; }
        public string RoadGrade { get; }
        public decimal Start => anchors[0].Station;
        public decimal End => anchors[anchors.Count - 1].Station;
        public decimal Length => anchors[anchors.Count - 1].Distance;

        private ProjectSplitPlan(string path, Dictionary<string, string> info, List<Anchor> anchors)
        {
            DirectoryName = new DirectoryInfo(path).Name;
            info.TryGetValue("工程起点道路名称", out var roadName);
            info.TryGetValue("行车方向", out var direction);
            RoadName = roadName;
            Direction = direction;
            Material = info.TryGetValue("路面材质", out var material) ? material : null;
            RoadGrade = info.TryGetValue("公路等级", out var grade) ? grade : null;
            this.anchors = anchors;
        }

        public static ProjectSplitPlan Read(string path)
        {
            var info = new Dictionary<string, string>();
            foreach (string line in ReadLines(Path.Combine(path, "ProjectInfo.txt")))
            {
                int separator = line.IndexOfAny(new[] { ':', '：' });
                if (separator >= 0)
                    info[line.Substring(0, separator).Trim()] = line.Substring(separator + 1).Trim();
            }

            decimal start = ReadStation(info, "工程起点桩号");
            decimal end = ReadStation(info, "工程终点道路标识桩号");
            decimal length = ReadStation(info, "工程总里程数");
            if (start == end || length <= 0)
                throw new InvalidDataException("工程有效范围无效。");

            var anchors = new List<Anchor> { new Anchor(0, start), new Anchor(length, end) };
            string calibrationPath = FieldSource(path, "MileStoneCaliInfo");
            if (File.Exists(calibrationPath))
            {
                foreach (string line in ReadLines(calibrationPath))
                {
                    if (string.IsNullOrWhiteSpace(line))
                        continue;
                    string[] fields = line.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
                    if (fields.Length != 2 || !TryReadStation(fields[0], out var distance)
                        || !TryReadStation(fields[1], out var station) || distance > length
                        || distance != decimal.Truncate(distance) || station != decimal.Truncate(station))
                        throw new InvalidDataException("校桩记录无效。");
                    if ((distance == 0 && station == start) || (distance == length && station == end))
                        continue;
                    anchors.Add(new Anchor(distance, station));
                }
            }

            anchors.Sort((left, right) => left.Distance.CompareTo(right.Distance));
            int direction = Math.Sign(end - start);
            for (int i = 1; i < anchors.Count; i++)
            {
                if (anchors[i - 1].Distance >= anchors[i].Distance
                    || Math.Sign(anchors[i].Station - anchors[i - 1].Station) != direction)
                    throw new InvalidDataException("校桩位置无法唯一换算。");
            }

            return new ProjectSplitPlan(path, info, anchors);
        }

        internal static string[] ReadLines(string path)
        {
            try
            {
                return File.ReadAllLines(path, new UTF8Encoding(false, true));
            }
            catch (DecoderFallbackException)
            {
                return File.ReadAllLines(path, Encoding.GetEncoding(936));
            }
        }

        internal static string FieldSource(string root, string name)
        {
            string corrected = Path.Combine(root, name + "_内业修正.txt");
            return File.Exists(corrected) ? corrected : Path.Combine(root, name + ".txt");
        }

        private static decimal ReadStation(Dictionary<string, string> info, string key)
        {
            if (info.TryGetValue(key, out var value) && TryReadStation(value, out var result))
                return result;
            throw new InvalidDataException(key + "缺失或格式无效。");
        }

        public static bool TryReadStation(string value, out decimal station)
        {
            value = (value ?? "").Trim();
            station = 0;
            if (value.StartsWith("K", StringComparison.OrdinalIgnoreCase))
            {
                string[] fields = value.Substring(1).Split('+');
                if (fields.Length != 2 || !int.TryParse(fields[0], NumberStyles.None, CultureInfo.InvariantCulture, out var km)
                    || !decimal.TryParse(fields[1], NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out var meters)
                    || meters >= 1000)
                    return false;
                station = km * 1000m + meters;
                return true;
            }
            return decimal.TryParse(value, NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out station);
        }

        public static string FormatStation(decimal station)
        {
            return "K" + decimal.Floor(station / 1000).ToString(CultureInfo.InvariantCulture)
                + "+" + (station % 1000).ToString("000.############################", CultureInfo.InvariantCulture);
        }

        public decimal GetDistance(decimal station)
        {
            if (station < Math.Min(Start, End) || station > Math.Max(Start, End))
                throw new ArgumentOutOfRangeException(nameof(station));

            for (int i = 1; i < anchors.Count; i++)
            {
                Anchor first = anchors[i - 1];
                Anchor last = anchors[i];
                if (station >= Math.Min(first.Station, last.Station) && station <= Math.Max(first.Station, last.Station))
                    return first.Distance + (station - first.Station) * (last.Distance - first.Distance)
                        / (last.Station - first.Station);
            }

            throw new InvalidDataException("切点无法定位。");
        }

        internal decimal GetStation(decimal distance)
        {
            for (int i = 1; i < anchors.Count; i++)
            {
                Anchor first = anchors[i - 1];
                Anchor last = anchors[i];
                if (distance <= last.Distance)
                    return first.Station + (distance - first.Distance) * (last.Station - first.Station)
                        / (last.Distance - first.Distance);
            }
            throw new ArgumentOutOfRangeException(nameof(distance));
        }

        internal System.Collections.Generic.IEnumerable<string> CalibrationBetween(decimal from, decimal to)
        {
            foreach (Anchor anchor in anchors)
                if (anchor.Distance > from && anchor.Distance < to)
                    yield return (anchor.Distance - from).ToString(CultureInfo.InvariantCulture) + " "
                        + anchor.Station.ToString(CultureInfo.InvariantCulture);
        }

        private sealed class Anchor
        {
            public decimal Distance { get; }
            public decimal Station { get; }

            public Anchor(decimal distance, decimal station)
            {
                Distance = distance;
                Station = station;
            }
        }
    }
}
