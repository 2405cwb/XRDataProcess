using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;

namespace XRDataProcess
{
    public partial class SingleProject
    {
        internal static string[] InertialExportPaths(string daqPath, string route, string county,
            int startMetres, bool descending, DateTime surveyTime)
        {
            string code = route + county + (descending ? "B" : "A");
            string start = (startMetres / 1000m).ToString("F3", CultureInfo.InvariantCulture);
            string time = surveyTime.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture);
            string folder = Path.GetDirectoryName(daqPath);
            return new[]
            {
                Path.Combine(folder, string.Join("_", code, "a", start, time) + ".txt"),
                Path.Combine(folder, string.Join("-", code, "IRI", start, time) + ".txt")
            };
        }

        [DllImport("hnCalcuMethod")]
        [return: MarshalAs(UnmanagedType.I1)]
        private static extern bool exportInertialSamples(string path);

        [DllImport("hnCalcuMethod")]
        private static extern int integrateInertialArrays([In] double[] time, [In] double[] distance,
            [In] double[] acceleration, int count, [Out] double[] output, int capacity);

        internal static string[] ExportInertialDaq(string daqPath, string route, string county,
            int startMetres, bool descending, bool rightWheel, DateTime surveyTime)
        {
            return ExportInertialDaq(daqPath, route, county, startMetres, descending, rightWheel, surveyTime, null);
        }

        private static string[] ExportInertialDaq(string daqPath, string route, string county,
            int startMetres, bool descending, bool rightWheel, DateTime surveyTime, string projectOutput)
        {
            return ExportInertialDaqWithProgress(daqPath, route, county, startMetres, descending, rightWheel,
                surveyTime, projectOutput, null, out _);
        }

        internal static string[] ExportInertialDaqWithProgress(string daqPath, string route, string county,
            int startMetres, bool descending, bool rightWheel, DateTime surveyTime, string projectOutput,
            Action<int, string> progress, out InertialComparison comparison)
        {
            string folder = projectOutput ?? Path.GetDirectoryName(daqPath);
            string[] outputs = InertialExportPaths(Path.Combine(folder, Path.GetFileName(daqPath)),
                route, county, startMetres, descending, surveyTime);
            string stage = Path.Combine(folder, ".iri-export-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(stage);
            try
            {
                progress?.Invoke(0, "读取 DAQ");
                var samples = ReadInertialDaq(daqPath, Path.Combine(stage, "samples.txt"));
                double[] times = samples.Time;
                double[] distances = samples.Distance;
                double[] acceleration = samples.Acceleration;
                progress?.Invoke(8, "计算 DAQ 标定结果");
                double[] profile = CreateInertialProfileBuffer(distances.Last());
                double[] target = IntegrateIri(profile, times, distances, acceleration);
                progress?.Invoke(15, "生成 0.1 米加速度");
                int points = (int)Math.Floor(distances.Last() * 10) + 1;
                double[] positions = Enumerable.Range(0, points).Select(i => i / 10.0).ToArray();
                double[] gridTime = Interpolate(distances, times, positions);
                double[] gridAccel = SampleInertialAcceleration(distances, acceleration, positions);
                double firstTime = gridTime[0];
                for (int i = 0; i < points; i++) gridTime[i] -= firstTime;
                double[] gridSpeed = new double[points];
                for (int i = 1; i < points; i++)
                {
                    double elapsed = gridTime[i] - gridTime[i - 1];
                    if (elapsed <= 0) throw new InvalidDataException("加速度采样时间无效。");
                    gridSpeed[i] = 0.1 / elapsed;
                }
                ApplyInertialCalibration(target, InertialSegmentSpeeds(gridTime, positions, target.Length),
                    samples.K, samples.B);

                // 按提交文件的时间精度构建复算网格。
                for (int i = 0; i < points; i++) gridTime[i] = Math.Round(gridTime[i], 6);
                double[] timeGrid = Enumerable.Range(0, (int)Math.Floor(gridTime.Last() * 900) + 1)
                    .Select(i => i / 900.0).ToArray();
                double[] timeDistances = Interpolate(gridTime, positions, timeGrid);

                string accOutput = Path.Combine(stage, "acc.txt");
                int sections = (points + 99) / 100;
                double[] scale = Enumerable.Repeat(1.0, sections).ToArray();
                double average = gridAccel.Average();

                // Each candidate is rounded to submission precision before the full-route calculation.
                double[] BuildCandidate(double[] factors) => gridAccel.Select((value, i) =>
                    Math.Round(average + (value - average) * factors[i / 100], 5)).ToArray();
                double[] Evaluate(double[] candidate) => IntegrateIri(profile, timeGrid, timeDistances,
                    Interpolate(gridTime, candidate, timeGrid));

                progress?.Invoke(20, "校正加速度");
                double[] best = BuildCandidate(scale);
                double[] bestIri = Evaluate(best);
                double[] bestScale = (double[])scale.Clone();
                double bestError = InertialGlobalError(target, bestIri);
                double[] currentIri = bestIri;
                for (int pass = 1; pass < 16 && bestError > 0; pass++)
                {
                    progress?.Invoke(20 + pass * 2, "校正加速度");
                    int common = Math.Min(bestIri.Length, target.Length);
                    double[] previousIri = currentIri;
                    for (int i = 0; i < Math.Min(common, sections); i++)
                    {
                        if (previousIri[i] > 0.0001)
                            scale[i] = Math.Max(0.01, Math.Min(20, scale[i] *
                                Math.Pow(Math.Max(0.0001, target[i]) / previousIri[i], 0.35)));
                    }
                    double[] candidate = BuildCandidate(scale);
                    currentIri = Evaluate(candidate);
                    double error = InertialGlobalError(target, currentIri);
                    if (error >= bestError) continue;
                    bestError = error;
                    best = candidate;
                    bestIri = currentIri;
                    bestScale = (double[])scale.Clone();
                }

                // A change in one section can affect its neighbors through integration and suspension state.
                // Search the worst sections and their neighbors, accepting only whole-route improvements.
                bestError = InertialCalibrationError(target, bestIri);
                int attempts = 0;
                progress?.Invoke(52, "核对超限路段");
                for (int sweep = 0; sweep < 2 && bestError > 0 && attempts < 48; sweep++)
                {
                    int common = Math.Min(bestIri.Length, target.Length);
                    var worst = Enumerable.Range(0, common)
                        .Where(i => InertialRelativeError(target[i], bestIri[i]) >= 0.05)
                        .OrderByDescending(i => InertialRelativeError(target[i], bestIri[i])).ToArray();
                    foreach (int segment in worst)
                    {
                        if (InertialRelativeError(target[segment], bestIri[segment]) < 0.05) continue;
                        double ratio = Math.Max(0.01, target[segment]) / Math.Max(0.01, bestIri[segment]);
                        double preferred = Math.Max(0.5, Math.Min(2, Math.Sqrt(ratio)));
                        foreach (int control in new[] { segment, segment - 1, segment + 1 })
                        {
                            if (control < 0 || control >= sections || attempts >= 48 || bestError == 0) continue;
                            foreach (double factor in new[] { preferred, 1 / preferred })
                            {
                                if (attempts >= 48 || bestError == 0) break;
                                double previous = bestScale[control];
                                double adjusted = Math.Max(0.01, Math.Min(20, previous * factor));
                                if (Math.Abs(adjusted - previous) < 0.000001) continue;
                                bestScale[control] = adjusted;
                                double[] candidate = BuildCandidate(bestScale);
                                progress?.Invoke(52 + attempts * 38 / 48, "核对超限路段");
                                double[] computed = Evaluate(candidate);
                                attempts++;
                                double error = InertialCalibrationError(target, computed);
                                if (error < bestError)
                                {
                                    bestError = error;
                                    best = candidate;
                                    bestIri = computed;
                                }
                                else bestScale[control] = previous;
                            }
                        }
                    }
                }

                progress?.Invoke(92, "回读加速度并复算 IRI");
                File.WriteAllLines(accOutput, AccelerationReport(gridTime, positions, gridSpeed, best,
                    startMetres, descending, rightWheel));
                var submitted = ReadAccelerationReport(accOutput, startMetres, descending, rightWheel);
                double[] actual = CalculateAccelerationReportIri(submitted);
                string iriSource = Path.Combine(stage, "IRI_10m.txt");
                string speedSource = Path.Combine(stage, "Speed_10m.txt");
                string iriOutput = Path.Combine(stage, "report.txt");
                File.WriteAllLines(iriSource, IndexedValues(actual));
                File.WriteAllLines(speedSource, IndexedValues(
                    InertialSegmentSpeeds(submitted.Time, submitted.Distance, actual.Length)));
                string[] report = InertialIriLines(iriSource, speedSource, startMetres, descending, rightWheel).ToArray();
                File.WriteAllLines(iriOutput, report);

                progress?.Invoke(98, "保存成果");
                PublishInertialFiles(new[] { accOutput, iriOutput }, outputs);
                if (projectOutput != null)
                {
                    File.Copy(iriSource, Path.Combine(folder, "IRI_10m.txt"), true);
                    File.Copy(speedSource, Path.Combine(folder, "Speed_10m.txt"), true);
                }
                string check = Path.Combine(folder, Path.GetFileNameWithoutExtension(outputs[1]) + "-复核.txt");
                File.WriteAllLines(check, new[] { "段号,目标IRI,复算IRI,相对误差" }.Concat(
                    Enumerable.Range(0, target.Length).Select(i => i < actual.Length
                        ? string.Format(CultureInfo.InvariantCulture, "{0},{1:F5},{2:F5},{3:P2}", i + 1,
                            target[i], actual[i], Math.Abs(actual[i] - target[i]) / Math.Max(target[i], 0.01))
                        : string.Format(CultureInfo.InvariantCulture, "{0},{1:F5},,缺少复算段", i + 1, target[i]))));
                comparison = new InertialComparison { DaqIri = target, AccelerationIri = actual, AccelerationReport = report };
                progress?.Invoke(100, "计算完成");
                return outputs.Concat(new[] { check }).ToArray();
            }
            finally
            {
                try { Directory.Delete(stage, true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }

        private static double InertialRelativeError(double target, double actual)
        {
            return Math.Abs(actual - target) / Math.Max(target, 0.01);
        }

        private static double InertialGlobalError(double[] target, double[] actual)
        {
            int common = Math.Min(target.Length, actual.Length);
            if (common == 0) throw new InvalidDataException("没有可复核的 IRI 路段。");
            return Enumerable.Range(0, common).Sum(i =>
                Math.Max(0, InertialRelativeError(target[i], actual[i]) - 0.05))
                + Math.Abs(target.Length - actual.Length);
        }

        private static double InertialCalibrationError(double[] target, double[] actual)
        {
            int common = Math.Min(target.Length, actual.Length);
            if (common == 0) throw new InvalidDataException("没有可复核的 IRI 路段。");
            // Prioritize the number of failing segments, then reduce their remaining error.
            double error = Math.Abs(target.Length - actual.Length) * 2;
            for (int i = 0; i < common; i++)
            {
                double relative = InertialRelativeError(target[i], actual[i]);
                if (relative >= 0.05) error += 1 + relative / (1 + relative);
            }
            return error;
        }

        private sealed class InertialSamples
        {
            public double[] Time;
            public double[] Distance;
            public double[] Acceleration;
            public double K;
            public double B;
        }

        private static InertialSamples ReadInertialDaq(string daqPath, string raw)
        {
            setParam(daqPath, 900);
            if (!exportInertialSamples(raw))
                throw new InvalidDataException("DAQ 加速度读取失败。");

            string[] rows = File.ReadAllLines(raw);
            if (rows.Length < 2) throw new InvalidDataException("DAQ 缺少加速度采样。");
            double[] calibration = rows[0].Split(',').Select(ParseInertialValue).ToArray();
            var samples = rows.Skip(1).Select(row => row.Split(',').Select(ParseInertialValue).ToArray()).ToArray();
            return new InertialSamples
            {
                Time = samples.Select(row => row[0] - samples[0][0]).ToArray(),
                Distance = samples.Select(row => row[1] - samples[0][1]).ToArray(),
                Acceleration = samples.Select(row => row[2]).ToArray(),
                K = calibration[0],
                B = calibration[1]
            };
        }

        private static InertialSamples ReadAccelerationReport(string path, int startMetres, bool descending, bool rightWheel)
        {
            using (var reader = new StreamReader(path))
            {
                string[] header = (reader.ReadLine() ?? "").Split(',');
                if (header.Length != 5 || !header[0].Contains("时长") || !header[1].Contains("桩号")
                    || !header[2].Contains("加速度") || !header[3].Contains("加速度"))
                    throw new InvalidDataException("加速度 TXT 表头无效。");

                var time = new List<double>();
                var distance = new List<double>();
                var acceleration = new List<double>();
                string row;
                int line = 1;
                bool hasSignal = false;
                int column = rightWheel ? 3 : 2;
                while ((row = reader.ReadLine()) != null)
                {
                    line++;
                    string[] fields = row.Split(',');
                    if (fields.Length != 5)
                        throw new InvalidDataException("加速度 TXT 第 " + line + " 行字段数无效。");
                    double seconds = ParseInertialValue(fields[0]);
                    double metres = Math.Round((ParseInertialValue(fields[1]) * 1000 - startMetres)
                        * (descending ? -1 : 1), 3);
                    if (Math.Abs(metres - distance.Count / 10.0) > 0.0005)
                        throw new InvalidDataException("加速度 TXT 第 " + line + " 行桩号不符合起点、方向或 0.1 米间距。");
                    if (time.Count > 0 && seconds <= time[time.Count - 1])
                        throw new InvalidDataException("加速度 TXT 第 " + line + " 行时间未递增。");
                    double value = ParseInertialValue(fields[column]);
                    hasSignal |= value != 0;
                    time.Add(seconds);
                    distance.Add(metres);
                    acceleration.Add(value);
                }

                if (time.Count < 2 || !hasSignal)
                    throw new InvalidDataException("加速度 TXT 缺少所选轮迹的有效采样。");
                double epoch = time[0];
                return new InertialSamples
                {
                    Time = time.Select(value => value - epoch).ToArray(),
                    Distance = distance.ToArray(),
                    Acceleration = acceleration.ToArray()
                };
            }
        }

        private static double[] CalculateAccelerationReportIri(InertialSamples samples)
        {
            int count = checked((int)Math.Floor(samples.Time.Last() * 900) + 1);
            double[] grid = Enumerable.Range(0, count).Select(i => i / 900.0).ToArray();
            return IntegrateIri(CreateInertialProfileBuffer(samples.Distance.Last()), grid,
                Interpolate(samples.Time, samples.Distance, grid),
                Interpolate(samples.Time, samples.Acceleration, grid));
        }

        private static double[] InertialSegmentSpeeds(double[] time, double[] positions, int count)
        {
            var speed = new double[count];
            for (int i = 0; i < speed.Length; i++)
            {
                int first = Math.Min(i * 100, positions.Length - 1);
                int last = Math.Min(first + 100, positions.Length - 1);
                double elapsed = time[last] - time[first];
                speed[i] = elapsed > 0 ? (positions[last] - positions[first]) / elapsed * 3.6 : 0;
            }
            return speed;
        }

        private static void ApplyInertialCalibration(double[] iri, double[] speed, double k, double b)
        {
            var calibration = ReadInertialSpeedCalibration();
            for (int i = 0; i < iri.Length; i++)
            {
                iri[i] = Math.Max(0, k * iri[i] + b);
                double[] band = calibration.LastOrDefault(row => row[0] <= speed[i]);
                if (band != null) iri[i] = Math.Max(0, iri[i] * band[1] + band[2]);
            }
        }

        internal sealed class InertialComparison
        {
            public double[] DaqIri;
            public double[] AccelerationIri;
            public string[] AccelerationReport;
        }

        internal static InertialComparison CompareInertialSources(string daqPath, string accelerationPath,
            int startMetres, bool descending, bool rightWheel)
        {
            return CompareInertialSourcesWithProgress(daqPath, accelerationPath, startMetres, descending, rightWheel, null);
        }

        internal static InertialComparison CompareInertialSourcesWithProgress(string daqPath, string accelerationPath,
            int startMetres, bool descending, bool rightWheel, Action<int, string> progress)
        {
            progress?.Invoke(0, "读取加速度 TXT");
            var submitted = ReadAccelerationReport(accelerationPath, startMetres, descending, rightWheel);
            string stage = Path.Combine(Path.GetTempPath(), "iri-review-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(stage);
            try
            {
                progress?.Invoke(15, "复算 TXT 平整度");
                double[] actual = CalculateAccelerationReportIri(submitted);
                var result = new InertialComparison { AccelerationIri = actual };
                var iri = Path.Combine(stage, "IRI_10m.txt");
                var speed = Path.Combine(stage, "Speed_10m.txt");
                File.WriteAllLines(iri, IndexedValues(actual));
                File.WriteAllLines(speed, IndexedValues(InertialSegmentSpeeds(submitted.Time, submitted.Distance, actual.Length)));
                result.AccelerationReport = InertialIriLines(iri, speed, startMetres, descending, rightWheel).ToArray();

                if (!string.IsNullOrEmpty(daqPath))
                {
                    progress?.Invoke(55, "计算 DAQ 标定结果");
                    var daq = ReadInertialDaq(daqPath, Path.Combine(stage, "daq.txt"));
                    result.DaqIri = IntegrateIri(CreateInertialProfileBuffer(daq.Distance.Last()),
                        daq.Time, daq.Distance, daq.Acceleration);
                    int count = (int)Math.Floor(daq.Distance.Last() * 10) + 1;
                    double[] grid = Enumerable.Range(0, count).Select(i => i / 10.0).ToArray();
                    ApplyInertialCalibration(result.DaqIri,
                        InertialSegmentSpeeds(Interpolate(daq.Distance, daq.Time, grid), grid, result.DaqIri.Length),
                        daq.K, daq.B);
                }
                return result;
            }
            finally
            {
                try { Directory.Delete(stage, true); }
                catch (IOException) { }
                catch (UnauthorizedAccessException) { }
            }
        }


        private static double[][] ReadInertialSpeedCalibration()
        {
            string path = Path.Combine(Path.GetDirectoryName(typeof(SingleProject).Assembly.Location), "KBParam.ini");
            if (!File.Exists(path)) return new double[0][];
            return File.ReadLines(path).Where(row => !string.IsNullOrWhiteSpace(row))
                .Select(row => row.Split(',').Select(ParseInertialValue).ToArray())
                .Where(row => row.Length == 3).OrderBy(row => row[0]).ToArray();
        }

        private static IEnumerable<string> IndexedValues(IEnumerable<double> values)
        {
            return values.Select((value, i) => string.Format(CultureInfo.InvariantCulture, "{0} {1:R}", i + 1, value));
        }

        private static double[] Interpolate(double[] x, double[] y, double[] positions)
        {
            int index = 0;
            var result = new double[positions.Length];
            for (int i = 0; i < positions.Length; i++)
            {
                while (index + 1 < x.Length && x[index + 1] <= positions[i]) index++;
                if (index + 1 == x.Length || positions[i] <= x[index]) result[i] = y[index];
                else
                {
                    double fraction = (positions[i] - x[index]) / (x[index + 1] - x[index]);
                    result[i] = y[index] + (y[index + 1] - y[index]) * fraction;
                }
            }
            return result;
        }

        private static double[] SampleInertialAcceleration(double[] distances, double[] acceleration, double[] positions)
        {
            const double radius = 0.1;
            double[] result = Interpolate(distances, acceleration, positions);
            int first = 0;
            for (int i = 0; i < positions.Length; i++)
            {
                double position = positions[i];
                while (first + 1 < distances.Length && distances[first] < position - radius)
                    first++;

                // 里程等距取点前做加权低通，避免高频振动混入低频纵断面。
                double sum = 0;
                double weightSum = 0;
                for (int j = first; j < distances.Length && distances[j] <= position + radius; j++)
                {
                    double weight = 0.5 + 0.5 * Math.Cos(Math.PI * (distances[j] - position) / radius);
                    sum += acceleration[j] * weight;
                    weightSum += weight;
                }
                if (weightSum > 0)
                    result[i] = sum / weightSum;
            }
            return result;
        }

        private static double[] CreateInertialProfileBuffer(double distance)
        {
            // DLL 每 0.05 米输出一点。额外留一格覆盖毫米取整后的终点。
            return new double[checked((int)Math.Ceiling(distance / 0.05) + 2)];
        }

        private static double[] IntegrateIri(double[] raw, double[] times,
            double[] distances, double[] acceleration)
        {
            int count = integrateInertialArrays(times, distances, acceleration, times.Length, raw, raw.Length);
            if (count == 0)
                throw new InvalidDataException("加速度积分失败。");
            if (count < 5) throw new InvalidDataException("惯导有效纵断面长度不足。");
            // 使用与激光相同的 0.05 米高程预处理，再进入 0.1 米 IRI。
            double[] heights = Enumerable.Range(0, (count + 1) / 2).Select(i =>
            {
                int point = 2 * i;
                return point >= 2 && point < count - 2
                    ? (raw[point - 2] + raw[point - 1] + raw[point] + raw[point + 1] + raw[point + 2]) / 5
                    : raw[point];
            }).ToArray();
            return MyIRIMTD.CalculateInertialProfileIri(heights, 0.1);
        }

        private static IEnumerable<string> AccelerationReport(double[] time, double[] metres, double[] speed,
            double[] values, int start, bool descending, bool right)
        {
            yield return "时长,起点桩号(km),左加速度(m/s²),右加速度(m/s²),速度(m/s)";
            for (int i = 0; i < time.Length; i++)
            {
                string value = values[i].ToString("F5", CultureInfo.InvariantCulture);
                yield return string.Format(CultureInfo.InvariantCulture, "{0:F6},{1:F6},{2},{3},{4:F5}",
                    time[i], (start + (descending ? -metres[i] : metres[i])) / 1000,
                    right ? "0.00000" : value, right ? value : "0.00000", speed[i]);
            }
        }


        private static IEnumerable<string> InertialIriLines(string iriPath, string speedPath,
            int startMetres, bool descending, bool rightWheel)
        {
            double[] iri = ReadInertialSegments(iriPath);
            double[] speed = ReadInertialSegments(speedPath);
            if (iri.Length != speed.Length)
                throw new InvalidDataException("IRI 和速度段数不一致。");

            int direction = descending ? -1 : 1;
            long end = startMetres + direction * 10L * iri.Length;
            if (end < 0) throw new InvalidDataException("计算终点桩号小于零，请检查起点桩号和方向。");

            yield return "起点桩号(km),IRI_左(m/km),IRI_右(m/km),IRI(m/km),速度(m/s)";
            // 国检报表以整十米桩号分段，首段保留实际起点。
            for (long mile = startMetres; mile != end;)
            {
                long next = descending ? Math.Max(end, (mile - 1) / 10 * 10)
                    : Math.Min(end, (mile / 10 + 1) * 10);
                int first = Math.Min(iri.Length - 1, Math.Max(0,
                    (int)Math.Round((Math.Abs(mile - startMetres) - 0.5) / 10)));
                int last = Math.Max(first + 1, (int)Math.Round(Math.Abs(next - startMetres) / 10.0));
                int count = last - first;
                string value = iri.Skip(first).Take(count).Average().ToString("F2", CultureInfo.InvariantCulture);
                string velocity = (speed.Skip(first).Take(count).Average() / 3.6).ToString("F2", CultureInfo.InvariantCulture);
                yield return string.Join(",", (mile / 1000m).ToString("F3", CultureInfo.InvariantCulture),
                    rightWheel ? "" : value, rightWheel ? value : "", value, velocity);
                mile = next;
            }
        }

        private static double[] ReadInertialSegments(string path)
        {
            if (!File.Exists(path)) throw new InvalidDataException("缺少计算文件 " + Path.GetFileName(path));
            var values = new List<double>();
            foreach (string row in File.ReadLines(path))
            {
                string[] fields = row.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
                if (fields.Length != 2 || !int.TryParse(fields[0], out int segment) || segment != values.Count + 1)
                    throw new InvalidDataException("计算段号无效：" + Path.GetFileName(path));
                values.Add(ParseInertialValue(fields[1]));
            }
            if (values.Count == 0) throw new InvalidDataException("没有可导出的完整 10 米段。");
            return values.ToArray();
        }

        private static double ParseInertialValue(string text)
        {
            if (!double.TryParse(text, NumberStyles.Float, CultureInfo.InvariantCulture, out double value) ||
                double.IsNaN(value) || double.IsInfinity(value))
                throw new InvalidDataException("惯导计算结果包含无效数值。");
            return value;
        }

        private static void PublishInertialFiles(string[] staged, string[] outputs)
        {
            string backup = staged[0] + ".old";
            bool hadOriginal = File.Exists(outputs[0]);
            if (hadOriginal) File.Replace(staged[0], outputs[0], backup);
            else File.Move(staged[0], outputs[0]);

            try
            {
                if (File.Exists(outputs[1])) File.Replace(staged[1], outputs[1], null);
                else File.Move(staged[1], outputs[1]);
            }
            catch
            {
                if (hadOriginal) File.Replace(backup, outputs[0], null);
                else File.Delete(outputs[0]);
                throw;
            }
        }
    }
}
