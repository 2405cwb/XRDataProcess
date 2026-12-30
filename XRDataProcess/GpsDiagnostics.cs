using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;

namespace XRDataProcess
{
    internal sealed class GpsDiagnosticSource
    {
        public string Name, SyncKind, TriggerPath, GpsPath;
        public bool HasSync;
        public string SyncPath;
        public override string ToString() => Name;

        public static List<GpsDiagnosticSource> Discover(string root)
        {
            var sources = new List<GpsDiagnosticSource>();
            foreach (string kind in new[] { "Road", "Street" })
            {
                string module = kind == "Road" ? "路面" : "景观";
                string folder = Path.Combine(root, kind + "Img");
                bool found = false;
                foreach (string channel in new[] { "SYN", "SYN0", "SYN1" })
                {
                    string sync = Path.Combine(folder, channel);
                    if (!Directory.Exists(sync) && Directory.Exists(sync + "_ERROR")) sync += "_ERROR";
                    if (channel != "SYN" && !Directory.Exists(sync)) continue;
                    if (channel == "SYN" && !Directory.Exists(sync) &&
                        (Directory.Exists(Path.Combine(folder, "SYN0")) || Directory.Exists(Path.Combine(folder, "SYN1")) ||
                         Directory.Exists(Path.Combine(folder, "SYN0_ERROR")) || Directory.Exists(Path.Combine(folder, "SYN1_ERROR")))) continue;
                    string trigger = Path.Combine(sync, "trigger.txt");
                    sources.Add(new GpsDiagnosticSource
                    {
                        Name = module + " / " + Path.GetFileName(sync), SyncKind = kind, TriggerPath = trigger, SyncPath = trigger,
                        GpsPath = Path.Combine(sync, "gps.txt"), HasSync = File.Exists(trigger)
                    });
                }
            }
            for (int i = 0; i < 2; i++)
            {
                string sync = Path.Combine(root, "IRIMTD", "SYN" + i);
                string daq = Path.Combine(root, "IRIMTD", "DAQ" + i);
                string gps = Path.Combine(sync, "gps.txt");
                string trigger = Path.Combine(sync, "trigger.txt");
                bool hasDaq = Directory.Exists(daq) && Directory.EnumerateFiles(daq, "*.daq").Any();
                if (i == 1 && !Directory.Exists(sync) && !Directory.Exists(daq)) continue;
                sources.Add(new GpsDiagnosticSource
                {
                    Name = "平整度 / DAQ" + i, SyncKind = "IRI" + i, GpsPath = gps, SyncPath = daq, HasSync = hasDaq
                });
                if (File.Exists(trigger))
                    sources.Add(new GpsDiagnosticSource
                    {
                        Name = "平整度 / SYN" + i, SyncKind = "IRI" + i, GpsPath = gps,
                        TriggerPath = trigger, SyncPath = trigger, HasSync = true
                    });
            }
            return sources;
        }
    }

    internal sealed class GpsDiagnosticRun
    {
        public static readonly string[] OutputNames = { "GPSInfo.txt", "GPSTime2Dmi.txt", "GPS2Mile.txt", "GenerateGPSMessage.txt" };
        public readonly Dictionary<string, string[]> Outputs = new Dictionary<string, string[]>();
        public readonly Dictionary<string, string[]> EmergencyOutputs = new Dictionary<string, string[]>();
        public string[] SyncInputs = Array.Empty<string>();
        public readonly GpsMatchingResult Result;
        public readonly string Name, RequestedGps;
        public GpsDiagnosticRun(GpsMatchingResult result, string name, string requestedGps)
        {
            Result = result;
            Name = name;
            RequestedGps = requestedGps;
        }
    }

    internal sealed class GpsDiagnosticPoint
    {
        public DateTime Time;
        public double Lon, Lat, Height, Distance;
        public double? Dmi, Mile, Interval, Speed;
        public int Line;
        public bool HasPosition = true;
        public bool HasTime = true;
        public bool OutsideGps, AcrossGap;
        public GpsDistanceBand Band;
        public bool BreakBefore, HiddenOnMap, BreakMapBefore, Interpolated;
        public string BandDetail => Interpolated ? "估算坐标 · " + Band?.Detail : Band?.Detail;
        public string Quality, Satellites, Origin;
        public override string ToString() => string.Format(
            "{0}   经度 {1:F7}   纬度 {2:F7}   高程 {3:F2} m   累计 {4:F2} m\r\n编码器 {5:F2} m   桩号 {6:F2}   第 {7} 行   定位质量 {8}   卫星 {9}\r\n采样间隔 {11:F3} s   相邻速度 {12:F1} km/h\r\n{10}",
            HasTime ? Time.ToString("yyyy-MM-dd HH:mm:ss.ffffff") + " UTC" : "无 UTC", Lon, Lat, Height, Distance, Dmi, Mile, Line, Quality ?? "—", Satellites ?? "—", Origin, Interval, Speed);
    }

    internal sealed class GpsDiagnosticIssue
    {
        public string Severity, Type, Detail;
        public GpsDiagnosticTrack Track;
        public GpsDiagnosticPoint Point, End;
        public int Count = 1;
        public string Range => Point == null ? "" : string.Format("{0:HH:mm:ss.fff} → {1:HH:mm:ss.fff} UTC  {2}",
            Point.Time, (End ?? Point).Time, Point.Dmi.HasValue ? $"{Point.Dmi:F1} → {(End ?? Point).Dmi:F1} m" : "");
    }

    internal sealed class GpsDistanceBand
    {
        public double From, To, Length;
        public bool Estimated;
        private readonly List<(bool interpolated, List<double[]> path)> paths = new List<(bool, List<double[]>)>();
        public IEnumerable<List<double[]>> PathsFor(bool showInterpolated) =>
            paths.Where(p => showInterpolated || !p.interpolated).Select(p => p.path);
        public double Deviation => (Length - (To - From)) * 100 / (To - From);
        public static int Level(double percent) => Math.Abs(percent) <= 5 ? 0 : Math.Abs(percent) <= 10 ? 1 : 2;
        public string Color => Level(Deviation) == 0 ? "#087F76" : Level(Deviation) == 1 ? "#ED8500" : "#D12C37";
        public string Detail => $"{From:0.##}–{To:0.##} 米    编码器 {To - From:0.##} 米    GPS {Length:F2} 米    偏差 {Deviation:+0.00;-0.00;0.00}%" +
            (Estimated ? "（含估算）" : "");

        public void Append(GpsDiagnosticPoint a, GpsDiagnosticPoint b, double from, double to, double length, bool pause)
        {
            double start = a.Dmi.Value, step = b.Dmi.Value - start;
            To = to;
            Length += length * (to - from) / step;
            if (pause) return;
            bool interpolated = a.Interpolated || b.Interpolated;
            if (a.HiddenOnMap || b.HiddenOnMap || b.BreakMapBefore)
            {
                Estimated = true;
                // 只展示缺口内已有的试算点，不跨首尾外推段或无点的断口连线。
                if (!interpolated || (a.HiddenOnMap && !a.Interpolated) || (b.HiddenOnMap && !b.Interpolated)) return;
            }
            double[] Position(double dmi)
            {
                double f = (dmi - start) / step;
                return new[] { a.Lon + (b.Lon - a.Lon) * f, a.Lat + (b.Lat - a.Lat) * f };
            }
            var last = paths.LastOrDefault();
            var path = last.interpolated == interpolated ? last.path : null;
            if (path == null || path.Last()[0] != a.Lon || path.Last()[1] != a.Lat)
            {
                path = new List<double[]> { Position(from) };
                paths.Add((interpolated, path));
            }
            path.Add(to == b.Dmi.Value ? new[] { b.Lon, b.Lat } : Position(to));
        }
    }

    internal sealed class GpsDiagnosticTrack
    {
        private const double GapSeconds = 5;
        private const double MaxSpeed = 60;
        public string Name, Source, Sampling;
        public bool Mapped;
        public List<GpsCoverageMark> Marks;

        public readonly List<GpsDistanceBand> Bands = new List<GpsDistanceBand>();
        public string BandSummary;

        // 以工程累计里程为基准，跨百米步长按比例拆分；校准桩号、地图缩放和显示抽样均不参与计算。
        public void BuildBands(HashSet<double> pauseStarts)
        {
            if (!Mapped || Points.Count < 2 || Bands.Count > 0 ||
                Points.Any(p => !p.Dmi.HasValue || p.Dmi < 0)) return;
            for (int i = 1; i < Points.Count; i++)
                if (Points[i].Dmi <= Points[i - 1].Dmi) return;
            GpsDistanceBand band = null;
            double boundary = 0;
            for (int i = 1; i < Points.Count; i++)
            {
                var a = Points[i - 1];
                var b = Points[i];
                double from = a.Dmi.Value, end = b.Dmi.Value;
                bool pause = pauseStarts != null && pauseStarts.Contains(from) && end - from <= 2;
                double length = pause ? end - from : Between(a, b);
                while (from < end)
                {
                    if (band == null || from >= boundary)
                    {
                        boundary = (Math.Floor(from / 100) + 1) * 100;
                        band = new GpsDistanceBand { From = from };
                        Bands.Add(band);
                    }
                    if (from == a.Dmi.Value) a.Band = band;
                    double to = Math.Min(boundary, end);
                    band.Append(a, b, from, to, length, pause);
                    from = to;
                }
                b.Band = band;
            }
            double span = End.Dmi.Value - Start.Dmi.Value;
            double percent = (Bands.Sum(b => b.Length) - span) * 100 / span;
            BandSummary = $"覆盖 {span:0.##} 米    总偏差 {percent:+0.00;-0.00;0.00}%";
            foreach (var group in Points.GroupBy(p => p.Band))
            {
                var segment = group.Key;
                Issue(GpsDistanceBand.Level(segment.Deviation) == 0 ? "提示" : "警告",
                    "百米偏差", segment.Detail, group.First());
            }
        }

        public void SetCoverage(List<GpsCoverageMark> marks)
        {
            if (marks == null || marks.Count < 2 || Points.Count == 0) return;
            Marks = marks;
            int gap = 2;
            bool split = false;
            foreach (var point in Points)
            {
                if (!point.Dmi.HasValue) continue;
                double dmi = point.Dmi.Value;
                while (gap < marks.Count && dmi >= marks[gap].To)
                {
                    split = true;
                    gap++;
                }
                bool outside = dmi < marks[0].From || dmi > marks[1].To;
                point.Interpolated = !outside && gap < marks.Count && dmi > marks[gap].From;
                if (point.Interpolated) marks[gap].HasInterpolation = true;
                point.HiddenOnMap = outside || point.Interpolated;
                if (!point.HiddenOnMap)
                {
                    point.BreakMapBefore = split;
                    split = false;
                }
            }
            int index = 0;
            foreach (var mark in marks.Where(m => m.Alert).OrderBy(m => m.From))
            {
                while (index < Points.Count - 1 && Points[index + 1].Dmi <= mark.From) index++;
                Issue("警告", mark.Link ? "中间定位异常" : "首尾定位缺失",
                    mark.Link ? $"{mark.Title}（里程 {mark.From:0.##}–{mark.To:0.##} 米）" : mark.Title + " · " + mark.Detail, Points[index]);
            }
        }
        public System.Drawing.Color DisplayColor;
        public readonly List<GpsDiagnosticPoint> Points = new List<GpsDiagnosticPoint>();
        public readonly List<GpsDiagnosticIssue> Issues = new List<GpsDiagnosticIssue>();
        private readonly Dictionary<string, GpsDiagnosticIssue> latest = new Dictionary<string, GpsDiagnosticIssue>();
        private DateTime diagnosticDate;
        public int RecordCount;
        public double Length, ContinuousLength;
        public GpsDiagnosticPoint Start => Points.FirstOrDefault();
        public GpsDiagnosticPoint End => Points.LastOrDefault();
        public override string ToString() => Name;

        public void Issue(string severity, string type, string detail, GpsDiagnosticPoint point = null)
        {
            string key = type + "|" + detail;
            latest.TryGetValue(key, out var previous);
            if (previous != null && (point == null || (previous.End ?? previous.Point)?.Line == point.Line - 1))
            {
                previous.Count++;
                previous.End = point;
                return;
            }
            var issue = new GpsDiagnosticIssue { Track = this, Severity = severity, Type = type, Detail = detail, Point = point };
            latest[key] = issue;
            Issues.Add(issue);
        }

        public static GpsDiagnosticTrack Read(string name, string path, DateTime date, bool mapped = false,
            IEnumerable<string> lines = null, bool highAccuracy = false, bool normalizedGps = false)
        {
            var track = new GpsDiagnosticTrack { Name = name, Source = path, Mapped = mapped, diagnosticDate = date.Date };
            if (lines == null && !File.Exists(path))
            {
                track.Issue("错误", "文件缺失", path);
                return track;
            }
            DateTime day = date.Date;
            DateTime? lastClock = null;
            double correction = GPSInfo._GGACorrection;
            try
            {
                foreach (string line in lines ?? File.ReadLines(path))
                {
                    track.RecordCount++;
                    GpsDiagnosticPoint point = Parse(line, mapped, track.RecordCount, highAccuracy, normalizedGps);
                    if (point == null)
                    {
                        if (mapped || normalizedGps || line.Contains("GGA") || line.Contains("FPD"))
                            track.Issue("警告", "定位记录无法解析", path + "；首条坏记录见明细",
                                new GpsDiagnosticPoint { Time = day, Line = track.RecordCount, Origin = line, HasPosition = false });
                        continue;
                    }
                    TimeSpan clock = point.Time.TimeOfDay;
                    if (lastClock.HasValue && (clock - lastClock.Value.TimeOfDay).TotalHours < -20)
                        day = day.AddDays(1);
                    lastClock = point.Time;
                    point.Time = day.Add(clock);
                    track.Add(point);
                }
            }
            catch (IOException ex) { track.Issue("错误", "读取失败", ex.Message); }
            catch (UnauthorizedAccessException ex) { track.Issue("错误", "读取失败", ex.Message); }
            finally { GPSInfo._GGACorrection = correction; }
            if (track.Points.Count < 2)
                track.Issue("错误", "有效定位不足", $"有效 {track.Points.Count} / {track.RecordCount}");
            if (track.Points.Count > 1)
            {
                var intervals = track.Points.Zip(track.Points.Skip(1), (a, b) => (b.Time - a.Time).TotalSeconds)
                    .Where(seconds => seconds > 0).OrderBy(seconds => seconds).ToArray();
                if (intervals.Length > 0)
                    track.Sampling = $"{(track.End.Time - track.Start.Time).TotalSeconds:F2} s / {intervals[intervals.Length / 2]:F3} s";
            }
            return track;
        }

        private static GpsDiagnosticPoint Parse(string line, bool mapped, int row, bool highAccuracy, bool normalizedGps)
        {
            var point = new GpsDiagnosticPoint { Line = row, Origin = line };
            if (highAccuracy)
            {
                string[] f = line.Split(',');
                if (f.Length != 4 || !Number(f[0], out point.Lon) || !Number(f[1], out point.Lat) ||
                    !Number(f[2], out point.Height) || !Number(f[3], out double mile)) return null;
                point.Mile = mile;
                point.HasTime = false;
            }
            else if (mapped || normalizedGps)
            {
                string[] f = line.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
                if (f.Length < (mapped ? 6 : 4) || !TryClock(f[0], out point.Time) ||
                    !Number(f[1], out point.Lon) || !Number(f[2], out point.Lat) ||
                    !Number(f[3], out point.Height)) return null;
                if (mapped)
                {
                    if (!Number(f[4], out double dmi) || !Number(f[5], out double mile)) return null;
                    point.Dmi = dmi;
                    point.Mile = mile;
                }
            }
            else
            {
                GPSInfo gps;
                try { gps = new GPSInfo(line); }
                catch (FormatException) { return null; }
                catch (ArgumentException) { return null; }
                catch (OverflowException) { return null; }
                if (!gps._IsOK) return null;
                point.Time = gps._utctime;
                point.Lon = gps._longitude;
                point.Lat = gps._latitude;
                point.Height = gps._elevation;
                if (line.Contains("GGA"))
                {
                    string[] f = line.Split(',');
                    point.Quality = f[6];
                    point.Satellites = f[7];
                }
            }
            return Math.Abs(point.Lat) <= 90 && Math.Abs(point.Lon) <= 180 &&
                !double.IsNaN(point.Height) && !double.IsInfinity(point.Height) ? point : null;
        }

        private static readonly string[] ClockFormats = { "HHmmssfff", "HHmmssffffff", "HHmmss.FFFFFF", "HHmmss" };
        public static bool TryClock(string value, out DateTime time) => DateTime.TryParseExact(value, ClockFormats,
            CultureInfo.InvariantCulture, DateTimeStyles.NoCurrentDateDefault, out time);

        private static bool Number(string value, out double number) =>
            (double.TryParse(value, NumberStyles.Float, CultureInfo.CurrentCulture, out number) ||
             double.TryParse(value, NumberStyles.Float, CultureInfo.InvariantCulture, out number)) &&
             !double.IsNaN(number) && !double.IsInfinity(number);

        private void Add(GpsDiagnosticPoint point)
        {
            var prior = End;
            if (prior != null)
            {
                double seconds = (point.Time - prior.Time).TotalSeconds;
                double delta = Between(prior, point);
                Length += delta;
                if (point.HasTime && seconds > 0)
                {
                    point.Interval = seconds;
                    point.Speed = delta / seconds * 3.6;
                }
                if (seconds < 0) Issue("错误", "时间倒退", "UTC 小于上一记录", point);
                if (point.HasTime && seconds == 0) Issue("提示", "重复时间", "同一 UTC 时间有多条记录", point);
                if (seconds > GapSeconds) Issue("警告", "定位缺测", "采样间隔 > 5 s", point);
                if (seconds > 0 && delta / seconds > MaxSpeed) Issue("警告", "跳点", "相邻点速度 > 216 km/h", point);
                if (seconds > 0 && delta < 0.01) Issue("提示", "位置重复", "相邻位置距离 < 0.01 m", point);
                if (seconds > 0 && point.Height != 0 && prior.Height != 0 && Math.Abs(point.Height - prior.Height) > 20) Issue("警告", "高程突变", "相邻高程差 > 20 m", point);
                if (point.Dmi < prior.Dmi) Issue("错误", "编码器里程倒退", "编码器里程小于上一记录", point);
                point.BreakBefore = seconds < 0 || seconds > GapSeconds ||
                    (seconds > 0 && delta / seconds > MaxSpeed) || point.Quality == "0" || prior.Quality == "0";
                if (!point.BreakBefore) ContinuousLength += delta;
            }
            if (point.Quality == "0") Issue("警告", "无效定位", "GGA 定位质量为 0", point);
            point.Distance = ContinuousLength;
            Points.Add(point);
        }

        public void InspectSync(GpsDiagnosticSource source)
        {
            if (!source.HasSync)
            {
                Issue("错误", "同步数据缺失", source.SyncPath);
                return;
            }
            try
            {
                var paths = source.TriggerPath == null
                    ? Directory.GetFiles(source.SyncPath, "*.daq").OrderBy(path => path, StringComparer.Ordinal).ToArray()
                    : new[] { source.TriggerPath };
                DateTime? first = null, previousTime = null;
                long? previousFrame = null, previousEncoder = null;
                int total = 0, invalid = 0, pulses = 0, repeatedFrames = 0;
                foreach (string path in paths)
                {
                    int row = 0;
                    foreach (string line in File.ReadLines(path))
                    {
                        row++;
                        total++;
                        if (!TrySyncRecord(line, source.TriggerPath == null, out var clock, out long? frame, out long encoder))
                        {
                            invalid++;
                            continue;
                        }
                        DateTime time = (previousTime?.Date ?? Start?.Time.Date ?? diagnosticDate).Add(clock.TimeOfDay);
                        // 比较时间差，避免未知日期回退到最小日期时减 20 小时越界。
                        if (previousTime.HasValue && (time - previousTime.Value).TotalHours < -20) time = time.AddDays(1);
                        first = first ?? time;
                        void Flag(string type, string detail)
                        {
                            Issue("警告", type, detail + " / " + path, new GpsDiagnosticPoint
                            {
                                Time = time, Line = row, HasPosition = false,
                                Origin = path + Environment.NewLine + line
                            });
                        }
                        if (time < previousTime) Flag("同步时间倒退", "UTC 小于上一条同步记录");
                        if ((time - previousTime)?.TotalSeconds > GapSeconds) Flag("同步中断", "同步间隔 > 5 s");
                        if (source.TriggerPath != null)
                        {
                            if (frame > 0 && previousFrame > 0)
                            {
                                if (frame < previousFrame) Flag("触发序号回退", "序号小于上一条记录");
                                if (frame == previousFrame) repeatedFrames++;
                                if (frame - previousFrame > 1) Flag("触发序号断档", "相邻序号差 > 1");
                            }
                            if (frame != 0 && encoder < previousEncoder) Flag("触发计数回退", "编码器计数小于上一条记录");
                        }
                        else if (encoder >= 26000 && previousEncoder < 26000) pulses++;
                        if (frame != 0)
                        {
                            previousFrame = frame;
                            previousEncoder = encoder;
                        }
                        previousTime = time;
                    }
                }
                string span = first.HasValue ? $"，UTC {first:MM-dd HH:mm:ss.ffffff} → {previousTime:MM-dd HH:mm:ss.ffffff}" : "";
                string pulseInfo = source.TriggerPath == null
                    ? $"，编码器脉冲 {pulses}，对应 {pulses * 0.05:F2} m"
                    : $"，重复序号记录 {repeatedFrames}";
                Issue(invalid > 0 ? "警告" : "提示", "同步原始记录",
                    $"{source.Name}，有效 {total - invalid}/{total}，无法解析 {invalid} 条{span}{pulseInfo}");
                if (source.TriggerPath == null && pulses == 0)
                    Issue("错误", "缺少编码器脉冲", source.SyncPath);
            }
            catch (IOException ex) { Issue("错误", "同步文件读取失败", ex.Message); }
            catch (UnauthorizedAccessException ex) { Issue("错误", "同步文件读取失败", ex.Message); }
        }

        private static bool TrySyncRecord(string line, bool daq, out DateTime time, out long? frame, out long encoder)
        {
            time = default;
            frame = null;
            encoder = 0;
            string[] fields = line.Split(',');
            if (fields.Length != 7) return false;
            if (daq)
                return TryClock(fields[1], out time) && long.TryParse(fields[4], out encoder);
            if (fields[0] == "%XRC")
            {
                if (!long.TryParse(fields[1], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out long index)) return false;
                frame = index;
                return TryClock(index == 0 && fields[2] == "000000000" ? fields[4] : fields[2], out time) &&
                    long.TryParse(fields[3], NumberStyles.HexNumber, CultureInfo.InvariantCulture, out encoder);
            }
            if (fields[0] == "%BDA" || fields[0] == "%CDA")
            {
                if (long.TryParse(fields[1], out long index)) frame = index;
                return TryClock(fields[3], out time) && long.TryParse(fields[5], out encoder);
            }
            if (!fields[0].StartsWith("%", StringComparison.Ordinal) ||
                !long.TryParse(fields[0].Substring(1), out long image)) return false;
            frame = image;
            return TryClock(fields[2] + fields[3] + fields[4], out time) && long.TryParse(fields[5], out encoder);
        }

        public void CheckCoverage(GpsDiagnosticTrack raw)
        {
            var valid = raw.Points.Where(p => p.Quality != "0").OrderBy(p => p.Time).ToList();
            if (valid.Count < 2) return;
            foreach (var point in Points)
            {
                int i = valid.BinarySearch(point, Comparer<GpsDiagnosticPoint>.Create((a, b) => a.Time.CompareTo(b.Time)));
                if (i >= 0)
                {
                    point.Origin += $"\r\nGPS 第 {valid[i].Line} 行";
                    continue;
                }
                i = ~i;
                if (i == 0 || i == valid.Count)
                {
                    point.BreakBefore = true;
                    point.OutsideGps = true;
                    Issue("警告", "首尾外推", "匹配时间超出有效 GPS 时间范围", point);
                }
                else
                {
                    var left = valid[i - 1];
                    var right = valid[i];
                    double span = (right.Time - left.Time).TotalSeconds;
                    point.Origin += $"\r\nGPS 第 {left.Line} / {right.Line} 行，间隔 {span:F3} s";
                    if (span > GapSeconds || right.BreakBefore)
                    {
                        point.BreakBefore = true;
                        point.AcrossGap = true;
                        Issue("警告", "跨缺口插值", "定位缺测或跳点区段", point);
                    }
                }
            }
            ContinuousLength = 0;
            GpsDiagnosticPoint previous = null;
            foreach (var point in Points)
            {
                if (previous != null && !point.BreakBefore) ContinuousLength += Between(previous, point);
                point.Distance = ContinuousLength;
                previous = point;
            }
        }

        public static double Between(GpsDiagnosticPoint a, GpsDiagnosticPoint b) =>
            SingleProject.CalculateHaversineDistance(a.Lat, a.Lon, b.Lat, b.Lon);
    }
}
