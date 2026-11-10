using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;

namespace ProjectSplitTool
{
    internal sealed class ProjectSplitExport
    {
        private static readonly CultureInfo Format = CultureInfo.InvariantCulture;
        private readonly string source;
        private readonly ProjectSplitPlan plan;
        private readonly string[] info;
        private readonly Mark[] marks;
        private readonly DateTime date;
        private readonly Dictionary<string, ProjectSplitSync> sync = new Dictionary<string, ProjectSplitSync>();
        private readonly Dictionary<int, ProjectSplitSync> daqClocks = new Dictionary<int, ProjectSplitSync>();

        private ProjectSplitExport(string source, ProjectSplitPlan plan)
        {
            this.source = source;
            this.plan = plan;
            info = ProjectSplitPlan.ReadLines(Path.Combine(source, "ProjectInfo.txt"));
            if (!DateTime.TryParseExact(Value(info, "采集日期"), "yyyyMMdd", Format, DateTimeStyles.None, out date))
                throw new InvalidDataException("采集日期缺失或格式无效。");
            string path = ProjectSplitPlan.FieldSource(source, "RoadStatuMarkInfo");
            marks = File.Exists(path) ? ProjectSplitPlan.ReadLines(path).Where(line => !string.IsNullOrWhiteSpace(line))
                .Select(line => Mark.Parse(line, plan.Length)).OrderBy(mark => mark.Distance).ToArray() : new Mark[0];
        }

        public static void Write(string source, string output, decimal[] stations, IProgress<string> progress,
            IProgress<int> completion = null)
        {
            XRDataProcess.SlimProjectExportPaths.Validate(new[] { source }, output);
            var plan = ProjectSplitPlan.Read(source);
            var exporter = new ProjectSplitExport(source, plan);
            var ordered = stations.OrderBy(plan.GetDistance).ToArray();
            var boundaries = new[] { plan.Start }.Concat(ordered).Concat(new[] { plan.End }).ToArray();
            var distances = boundaries.Select(station => decimal.Round(plan.GetDistance(station), 0, MidpointRounding.AwayFromZero)).ToArray();
            if (stations.Length == 0 || boundaries.Any(station => station != decimal.Truncate(station))
                || plan.Length != distances.Last() || distances.Zip(distances.Skip(1), (a, b) => a >= b).Any(invalid => invalid))
                throw new InvalidDataException("切点须为整米桩号，且换算后须形成不同的整米里程边界。");

            foreach (var pair in exporter.marks.Where(mark => mark.IsCrossing).Select((mark, i) => new { mark, i }).GroupBy(item => item.i / 2))
            {
                var points = pair.Select(item => item.mark).ToArray();
                if (points.Length != 2 || !points[0].Text.Contains("进路口") || !points[1].Text.Contains("出路口")
                    || distances.Skip(1).Take(distances.Length - 2).Any(cut => cut > points[0].Distance && cut <= points[1].Distance))
                    throw new InvalidDataException("切分后无法保留路口打标配对。");
            }

            var names = Enumerable.Range(0, ordered.Length + 1).Select(i => DirectoryName(plan, i, boundaries[i], boundaries[i + 1])).ToArray();
            if (names.Any(name => Directory.Exists(Path.Combine(output, name)) || File.Exists(Path.Combine(output, name))))
                throw new IOException("输出目录存在同名工程。");

            exporter.LoadSync();
            var staging = Path.Combine(output, ".split-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(staging);
            var published = new List<string>();
            try
            {
                for (int i = 0; i < names.Length; i++)
                {
                    string target = Path.Combine(staging, names[i]);
                    Directory.CreateDirectory(target);
                    int segment = i;
                    exporter.WriteSegment(target, boundaries[i], boundaries[i + 1], distances[i], distances[i + 1],
                        i == names.Length - 1, (stage, message) =>
                        {
                            progress.Report(string.Format(Format, "{0}/{1}  {2}", segment + 1, names.Length, message));
                            completion?.Report((int)((segment * 5L + stage) * 100 / (names.Length * 5L + 1)));
                        });
                }
                progress.Report("正在保存子工程…");
                completion?.Report((int)(names.Length * 5L * 100 / (names.Length * 5L + 1)));
                foreach (string name in names)
                {
                    string target = Path.Combine(output, name);
                    Directory.Move(Path.Combine(staging, name), target);
                    published.Add(target);
                }
            }
            catch
            {
                foreach (string target in published)
                    Directory.Move(target, Path.Combine(staging, Path.GetFileName(target)));
                throw;
            }
            finally
            {
                Directory.Delete(staging, true);
            }
        }

        public static string DirectoryName(ProjectSplitPlan plan, int index, decimal start, decimal end)
        {
            return string.Join("_", plan.DirectoryName, "S" + (index + 1).ToString("00", Format),
                ProjectSplitPlan.FormatStation(start), ProjectSplitPlan.FormatStation(end));
        }

        private void LoadSync()
        {
            foreach (string module in new[] { "RoadImg", "StreetImg" })
            {
                string relative = Path.Combine(module, "SYN");
                if (!Directory.Exists(Path.Combine(source, relative)) && Directory.Exists(Path.Combine(source, relative + "_ERROR")))
                    relative += "_ERROR";
                string trigger = Path.Combine(source, relative, "trigger.txt");
                if (File.Exists(trigger))
                {
                    sync.TryGetValue("RoadImg", out var roadClock);
                    sync[module] = ProjectSplitSync.Read(trigger, date, ImageStep(module, "Camera0"), roadClock);
                }
                else if (File.Exists(Path.Combine(source, relative, "gps.txt")))
                    throw new InvalidDataException(module + " 缺少同步触发记录。");
                if (sync.TryGetValue(module, out var mapping))
                    mapping.GpsPath = Path.Combine(source, relative, "gps.txt");
            }
            if (File.Exists(Path.Combine(source, "gps.dat")))
                throw new InvalidDataException("gps.dat 格式尚不支持拆分。");
            foreach (string camera in new[] { "camera0", "camera1" })
            {
                string trigger = Path.Combine(source, camera, "trigger.txt");
                if (File.Exists(trigger))
                {
                    using (var input = File.OpenRead(trigger))
                    {
                        bool binary = input.ReadByte() == 10 && input.ReadByte() == 255;
                        sync[camera] = binary ? ProjectSplitSync.FromRutPackets(trigger, date)
                            : ProjectSplitSync.Read(trigger, date, 1);
                    }
                }
                else if (File.Exists(Path.Combine(source, camera, "gps.txt")) || File.Exists(Path.Combine(source, camera, "imu.txt")))
                    throw new InvalidDataException(camera + " 缺少同步触发记录。");
            }
            for (int i = 0; i < 2; i++)
            {
                string[] files = DaqFiles(i);
                if (files.Length == 0)
                    continue;
                daqClocks[i] = ProjectSplitSync.FromDaq(files, date)
                    ?? throw new InvalidDataException("DAQ" + i + " 缺少有效同步脉冲。");
            }
        }

        private void WriteSegment(string target, decimal start, decimal end, decimal from, decimal to, bool final,
            Action<int, string> reportStage)
        {
            reportStage(0, "工程配置与校桩");
            var fields = new Dictionary<string, string>
            {
                ["工程起点桩号"] = ProjectSplitPlan.FormatStation(start),
                ["工程终点道路标识桩号"] = ProjectSplitPlan.FormatStation(end),
                ["工程总里程数"] = ProjectSplitPlan.FormatStation(to - from)
            };
            Mark material = marks.LastOrDefault(mark => mark.Distance <= from && mark.Material != null);
            if (material != null)
                fields["路面材质"] = material.Material;
            if (sync.TryGetValue("RoadImg", out var roadClock))
            {
                DateTime local = roadClock.At(from).AddHours(8);
                fields["采集日期"] = local.ToString("yyyyMMdd", Format);
                fields["工程开始时刻"] = local.ToString("HHmmss", Format);
            }

            var updated = new List<string>();
            foreach (string line in info)
            {
                string key = Key(line);
                updated.Add(key != null && fields.TryGetValue(key, out var value) ? key + "：" + value : line);
            }
            foreach (var field in fields.Where(field => Value(info, field.Key) == null))
                updated.Add(field.Key + "：" + field.Value);
            File.WriteAllLines(Path.Combine(target, "ProjectInfo.txt"), updated, Encoding.UTF8);
            File.WriteAllLines(Path.Combine(target, "MileStoneCaliInfo.txt"), plan.CalibrationBetween(from, to), Encoding.UTF8);
            var localMarks = marks
                .Where(mark => mark.Distance >= from && (mark.Distance < to || final && mark.Distance == to))
                .Select(mark => mark.Localize(from, plan.GetStation(mark.Distance))).ToList();
            foreach (string key in new[] { "路面等级", "路面标准", "路面情况" })
            {
                Mark effective = marks.LastOrDefault(mark => mark.Distance <= from && mark.HasType(key));
                if (effective != null && effective.Distance < from)
                    localMarks.Insert(0, new Mark { Distance = from, Text = effective.Text }.Localize(from, start));
            }
            File.WriteAllLines(Path.Combine(target, "RoadStatuMarkInfo.txt"), localMarks,
                localMarks.Count == 0 ? new UTF8Encoding(false) : Encoding.UTF8);

            foreach (string name in new[] { "Setting.ini", "RoadTypeInfo.txt", "DegreeInfo.txt", "CamSetting.ini", "mirroredSetting.ini",
                "ImageDisplayAdjust.ini", "u_d.bin", "u_d2.bin", "v_d.bin", "v_d2.bin",
                @"RoadImg\LineCamValidArea.ini", @"RoadImg\Camera0\LineCamSetting.ini" })
                CopyIfPresent(target, name);
            if (sync.TryGetValue("StreetImg", out var streetClock) && streetClock.ImageStep > 0
                && streetClock.ImageStep != ImageStep("StreetImg", "Camera0"))
                WriteImageStep(target, "StreetDis", streetClock.ImageStep);

            reportStage(1, "路面与景观影像");
            WriteImages(target, "RoadImg", from, to);
            WriteImages(target, "StreetImg", from, to);
            reportStage(2, "同步与 GPS 数据");
            foreach (var item in sync)
            {
                string relative = item.Key.EndsWith("Img", StringComparison.Ordinal) ? Path.Combine(item.Key, "SYN") : item.Key;
                string destination = Path.Combine(target, relative);
                Directory.CreateDirectory(destination);
                string trigger = Path.Combine(destination, "trigger.txt");
                if (item.Value.HasRutPackets)
                    item.Value.WriteRutPackets(trigger, from, to);
                else
                    item.Value.WriteTriggers(trigger, from, to);
                string gps = item.Value.GpsPath ?? Path.Combine(source, relative, "gps.txt");
                if (File.Exists(gps))
                    item.Value.WriteGps(gps, Path.Combine(destination, "gps.txt"), from, to);
                string imu = Path.Combine(source, relative, "imu.txt");
                if (File.Exists(imu))
                    item.Value.WriteImu(imu, Path.Combine(destination, "imu.txt"), from, to);
            }
            for (int i = 0; i < 2; i++)
            {
                string folder = Path.Combine("IRIMTD", "SYN" + i);
                string trigger = Path.Combine(source, folder, "trigger.txt");
                var clock = ReadDaqClock(i);
                if (File.Exists(trigger))
                {
                    clock = ProjectSplitSync.Read(trigger, date, 1, clock);
                    Directory.CreateDirectory(Path.Combine(target, folder));
                    clock.WriteTriggers(Path.Combine(target, folder, "trigger.txt"), from, to);
                }
                WriteGpsIfPresent(target, Path.Combine(folder, "gps.txt"), clock, from, to);
            }
            WriteGpsIfPresent(target, @"GPSModel\gps.txt", roadClock ?? streetClock ?? ReadDaqClock(0), from, to);

            reportStage(3, "平整度与构造深度");
            for (int i = 0; i < 3; i++)
            {
                string laser = Path.Combine("IRIMTD", "Laser" + i);
                CopyIfPresent(target, Path.Combine(laser, "Setting.ini"));
                SliceBinary(target, laser, "*.las", 24, from, to, 0.002m, final);
                if (i == 2)
                    continue;
                string daq = Path.Combine("IRIMTD", "DAQ" + i);
                CopyIfPresent(target, Path.Combine(daq, "Setting.ini"));
                CopyIfPresent(target, Path.Combine(daq, "Coeff.dat"));
                SliceLines(target, Path.Combine(daq, "resample.txt"), from, to, 0.05m, final);
                WriteDaq(target, i, from, to);
            }
            reportStage(4, "车辙数据");
            for (int i = 0; i < 2; i++)
                WriteRut(target, i, from, to, final);
        }

        private void WriteGpsIfPresent(string target, string relative, ProjectSplitSync clock, decimal from, decimal to)
        {
            string input = Path.Combine(source, relative);
            if (!File.Exists(input))
                return;
            if (clock == null)
                throw new InvalidDataException(relative + " 缺少同步时间。");
            string output = Path.Combine(target, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(output));
            clock.WriteGps(input, output, from, to);
        }

        private void WriteRut(string target, int index, decimal from, decimal to, bool final)
        {
            string camera = "camera" + index;
            string config = Path.Combine(camera, "rutcfg.ini");
            CopyIfPresent(target, config);
            CopyIfPresent(target, Path.Combine(camera, "c2cali.c2w"));
            string data = Path.Combine(camera, "data");
            if (Directory.Exists(Path.Combine(source, data)))
            {
                int pixels = ReadPositiveSetting(Path.Combine(source, config), "hpixel", 0);
                if (pixels == 0)
                    throw new InvalidDataException(camera + " 缺少横断面宽度。");
                SliceBinary(target, data, "*.dat", checked(pixels * 2), from, to, 0.1m, final);
            }
            string relative = Path.Combine(camera, "rut.txt");
            if (File.Exists(Path.Combine(source, relative)))
            {
                string destination = Path.Combine(target, relative);
                Directory.CreateDirectory(Path.GetDirectoryName(destination));
                using (var writer = new StreamWriter(destination, false, Encoding.UTF8))
                {
                    foreach (string line in File.ReadLines(Path.Combine(source, relative)))
                    {
                        int comma = line.IndexOf(',');
                        if (comma < 0 || !decimal.TryParse(line.Substring(0, comma), NumberStyles.None, Format, out var cm))
                            throw new InvalidDataException(relative + " 里程字段无效。");
                        decimal distance = cm / 100;
                        if (distance >= from && (distance < to || final && distance == to))
                            writer.WriteLine((cm - from * 100).ToString(Format) + line.Substring(comma));
                    }
                }
            }
        }

        private int ImageStep(string module, string camera)
        {
            string settings = Path.Combine(source, "Setting.ini");
            if (module == "RoadImg")
                return ReadPositiveSetting(settings, "RoadDis", 2);
            int fallback = ReadPositiveSetting(settings, "PanoDis", 20);
            int step = ReadPositiveSetting(settings, "StreetDis", fallback);
            return camera == "Camera1" ? ReadPositiveSetting(settings, "StreetDis2", step) : step;
        }

        private void WriteImages(string target, string module, decimal from, decimal to)
        {
            string root = Path.GetFullPath(Path.Combine(source, module));
            if (!Directory.Exists(root))
                return;
            bool road = module == "RoadImg";
            foreach (string camera in Directory.GetDirectories(root, "Camera*"))
            {
                string name = Path.GetFileName(camera);
                int step = sync.TryGetValue(module, out var cameraClock) && cameraClock.ImageStep > 0
                    && (name == "Camera0" || ImageStep(module, name) == ImageStep(module, "Camera0"))
                    ? cameraClock.ImageStep : ImageStep(module, name);
                int first = (int)(road ? decimal.Floor(from / step) : decimal.Ceiling(from / step));
                int last = (int)(road && to < plan.Length ? decimal.Floor(to / step) : decimal.Ceiling(to / step));
                if (road && first == last)
                    last++;
                var used = new HashSet<int>();
                foreach (string image in Directory.EnumerateFiles(camera, "*", SearchOption.AllDirectories))
                {
                    string extension = Path.GetExtension(image);
                    if (!new[] { ".jpg", ".jpeg", ".png", ".bmp" }.Contains(extension, StringComparer.OrdinalIgnoreCase))
                        continue;
                    Match match = Regex.Match(Path.GetFileName(image), @"^(\d+)(_.+)$");
                    if (!match.Success || !int.TryParse(match.Groups[1].Value, out var frame))
                        throw new InvalidDataException("无法识别影像编号：" + Path.GetFileName(image));
                    string parent = Path.GetDirectoryName(image);
                    int number = frame;
                    if (!string.Equals(parent, camera, StringComparison.OrdinalIgnoreCase))
                    {
                        Match folderNumber = Regex.Match(Path.GetFileName(parent), @"^Image_(\d{4})$", RegexOptions.IgnoreCase);
                        if (!folderNumber.Success || frame >= 1000
                            || !string.Equals(Path.GetDirectoryName(parent), camera, StringComparison.OrdinalIgnoreCase))
                            throw new InvalidDataException("无法识别影像分组：" + image);
                        number = int.Parse(folderNumber.Groups[1].Value, Format) * 1000 + frame;
                    }
                    if (number < first || number >= last)
                        continue;
                    int local = number - first;
                    if (!used.Add(local))
                        throw new InvalidDataException("相机影像编号重复：" + module + "/" + name + " #" + number);
                    string folder = Path.Combine(target, module, name, "Image_" + (local / 1000).ToString("0000", Format));
                    Directory.CreateDirectory(folder);
                    File.Copy(image, Path.Combine(folder, (local % 1000).ToString("000", Format) + match.Groups[2].Value));
                }
            }
        }

        private void SliceLines(string target, string relative, decimal from, decimal to, decimal step, bool final)
        {
            string input = Path.Combine(source, relative);
            if (!File.Exists(input))
                return;
            long start = SampleIndex(from, step, false);
            long stop = SampleIndex(to, step, final);
            string output = Path.Combine(target, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(output));
            long i = 0;
            StreamWriter writer = null;
            try
            {
                foreach (string line in File.ReadLines(input))
                {
                    if (i >= stop)
                        break;
                    if (i++ < start)
                        continue;
                    if (writer == null)
                        writer = new StreamWriter(output, false, new UTF8Encoding(false));
                    writer.WriteLine(line);
                }
            }
            finally { writer?.Dispose(); }
        }

        private void SliceBinary(string target, string relative, string pattern, int size, decimal from, decimal to, decimal step, bool final)
        {
            string input = Path.Combine(source, relative);
            if (!Directory.Exists(input))
                return;
            long start = SampleIndex(from, step, false);
            long stop = SampleIndex(to, step, final);
            long offset = 0;
            var buffer = new byte[1024 * 1024];
            foreach (string file in Directory.EnumerateFiles(input, pattern, SearchOption.AllDirectories).OrderBy(path => path, StringComparer.OrdinalIgnoreCase))
            {
                using (var reader = File.OpenRead(file))
                {
                    if (reader.Length % size != 0)
                        throw new InvalidDataException("采样文件包含不完整记录：" + Path.GetFileName(file));
                    long count = reader.Length / size;
                    long first = Math.Max(0, start - offset);
                    long last = Math.Min(count, stop - offset);
                    offset += count;
                    if (first >= last)
                        continue;
                    string output = Path.Combine(target, relative, file.Substring(input.Length + 1));
                    Directory.CreateDirectory(Path.GetDirectoryName(output));
                    reader.Position = first * size;
                    using (var writer = File.Create(output))
                    {
                        long remaining = (last - first) * size;
                        while (remaining > 0)
                        {
                            int read = reader.Read(buffer, 0, (int)Math.Min(buffer.Length, remaining));
                            if (read == 0)
                                throw new EndOfStreamException(file);
                            writer.Write(buffer, 0, read);
                            remaining -= read;
                        }
                    }
                }
            }
        }

        private static long SampleIndex(decimal distance, decimal interval, bool inclusive)
        {
            return inclusive ? (long)decimal.Floor(distance / interval) + 1 : (long)decimal.Ceiling(distance / interval);
        }

        private void CopyIfPresent(string target, string relative)
        {
            string input = Path.Combine(source, relative);
            if (!File.Exists(input))
                return;
            string output = Path.Combine(target, relative);
            Directory.CreateDirectory(Path.GetDirectoryName(output));
            File.Copy(input, output);
        }

        private static int ReadPositiveSetting(string path, string key, int fallback)
        {
            if (!File.Exists(path))
                return fallback;
            foreach (string line in ProjectSplitPlan.ReadLines(path))
            {
                var parts = line.Split('=');
                if (parts.Length == 2 && parts[0].Trim().Equals(key, StringComparison.OrdinalIgnoreCase)
                    && int.TryParse(parts[1].Trim(), out var result) && result > 0)
                    return result;
            }
            return fallback;
        }

        private static void WriteImageStep(string target, string key, int step)
        {
            string path = Path.Combine(target, "Setting.ini");
            if (!File.Exists(path))
                return;
            var lines = ProjectSplitPlan.ReadLines(path).ToList();
            int index = lines.FindIndex(line => line.Split('=')[0].Trim().Equals(key, StringComparison.OrdinalIgnoreCase));
            string value = key + "=" + step.ToString(Format);
            if (index >= 0)
                lines[index] = value;
            else
            {
                int section = lines.FindIndex(line => line.Trim().Equals("[Parm]", StringComparison.OrdinalIgnoreCase));
                if (section < 0)
                    throw new InvalidDataException("工程采集参数缺少 Parm 段。");
                lines.Insert(section + 1, value);
            }
            File.WriteAllLines(path, lines, Encoding.UTF8);
        }

        private static string Key(string line)
        {
            int separator = line.IndexOfAny(new[] { ':', '：' });
            return separator < 0 ? null : line.Substring(0, separator).Trim();
        }

        private static string Value(IEnumerable<string> lines, string key)
        {
            string line = lines.LastOrDefault(item => Key(item) == key);
            return line?.Substring(line.IndexOfAny(new[] { ':', '：' }) + 1).Trim();
        }

        private sealed class Mark
        {
            public decimal Distance;
            public string Text;
            public bool IsCrossing => Text.Contains("路面单元") && (Text.Contains("进路口") || Text.Contains("出路口"));
            public string Material => HasType("路面材质") ? Text.Substring(5).Trim() : null;

            public bool HasType(string key) => Text.StartsWith(key + ":", StringComparison.Ordinal)
                || Text.StartsWith(key + "：", StringComparison.Ordinal);

            public static Mark Parse(string line, decimal length)
            {
                string[] fields = line.Split(new[] { ' ', '\t' }, 4, StringSplitOptions.RemoveEmptyEntries);
                if (fields.Length != 4 || !decimal.TryParse(fields[2], NumberStyles.None, Format, out var distance) || distance > length)
                    throw new InvalidDataException("采集打标里程无效。");
                return new Mark { Distance = distance, Text = fields[3] };
            }

            public string Localize(decimal start, decimal station)
            {
                string formatted = decimal.Round(station).ToString(Format);
                return string.Join(" ", formatted, formatted, (Distance - start).ToString(Format), Text);
            }
        }

        private ProjectSplitSync ReadDaqClock(int index) => daqClocks.TryGetValue(index, out var clock) ? clock : null;

        private string[] DaqFiles(int index)
        {
            string folder = Path.Combine(source, "IRIMTD", "DAQ" + index);
            return Directory.Exists(folder) ? Directory.GetFiles(folder, "*.daq").OrderBy(path => path, StringComparer.OrdinalIgnoreCase).ToArray() : new string[0];
        }

        private void WriteDaq(string target, int index, decimal from, decimal to)
        {
            string[] files = DaqFiles(index);
            if (files.Length == 0)
                return;
            daqClocks[index].WriteDaq(files, Path.Combine(target, "IRIMTD", "DAQ" + index), from, to);
        }
    }
}
