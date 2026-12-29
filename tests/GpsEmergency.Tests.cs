using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using XRDataProcess;

class GpsEmergencyTests
{
    static int checks;
    static void Check(bool ok, string name) { if (!ok) throw new Exception(name); checks++; Console.WriteLine("PASS " + name); }
    static double Travel(double t) { return t <= 20 ? 0 : 4 * (t - 20) + 15 * Math.Sin((t - 20) / 10); }
    static List<GPSInfo> Gps()
    {
        return Enumerable.Range(0, 121).Select(i => new GPSInfo { _IsOK = true, _utctime = new DateTime().AddSeconds(10000 + i),
            _latitude = 30 + Travel(i) / (6371000 * Math.PI / 180), _longitude = 110 }).ToList();
    }
    static List<MapGPSMile> Sync()
    {
        return Enumerable.Range(0, 101).Select(i => new MapGPSMile { _gpsinfo = new GPSInfo { _utctime = new DateTime().AddSeconds(500 + i) },
            _dmi = (float)Travel(20 + i), _mile = (int)Travel(20 + i) }).ToList();
    }
    static bool TimeMismatch(DateTime gpsStart, DateTime gpsEnd, DateTime syncStart, DateTime syncEnd)
    {
        var gps = new List<GPSInfo> { new GPSInfo { _utctime = gpsStart }, new GPSInfo { _utctime = gpsEnd } };
        var sync = new List<MapGPSMile>
        {
            new MapGPSMile { _gpsinfo = new GPSInfo { _utctime = syncStart } },
            new MapGPSMile { _gpsinfo = new GPSInfo { _utctime = syncEnd } }
        };
        return GpsEmergencyRecovery.IsTimeMismatch(gps, sync);
    }

    static void CheckTimeBoundaries()
    {
        DateTime midnight = DateTime.MinValue;
        DateTime tenSeconds = midnight.AddSeconds(10);
        DateTime twentySeconds = midnight.AddSeconds(20);
        DateTime thirtySeconds = midnight.AddSeconds(30);
        Check(!TimeMismatch(midnight, twentySeconds, midnight.AddSeconds(2), tenSeconds), "overlap from UTC midnight does not overflow");
        Check(!TimeMismatch(midnight, tenSeconds, twentySeconds, thirtySeconds), "sync exactly ten seconds after GPS is tolerated");
        Check(TimeMismatch(midnight, tenSeconds, twentySeconds.AddTicks(1), thirtySeconds), "sync more than ten seconds after GPS is mismatched");
        Check(!TimeMismatch(twentySeconds, thirtySeconds, midnight, tenSeconds), "sync exactly ten seconds before GPS is tolerated");
        Check(TimeMismatch(twentySeconds, thirtySeconds, midnight, tenSeconds.AddTicks(-1)), "sync more than ten seconds before GPS is mismatched");
    }

    static void CheckGpsEnds()
    {
        var rows = Enumerable.Range(0, 101).Select(i => new MapGPSMile {
            _dmi = i, _mile = 100 - i, _gpsinfo = new GPSInfo {
                _utctime = new DateTime().AddMinutes(i), _latitude = 30 + i / 111195.0, _longitude = 110 }
        }).ToList();
        string note;
        rows[0]._gpsinfo._latitude = rows[100]._gpsinfo._latitude = 0;
        Check(SingleProject.FillGpsEnds(rows, 2, 97, 100, out note)
            && Math.Abs(rows[0]._gpsinfo._latitude - 30) < 1e-7
            && Math.Abs(rows[100]._gpsinfo._latitude - 30 - 100 / 111195.0) < 1e-7
            && rows[100]._mile == 0 && rows[100]._gpsinfo._utctime == new DateTime().AddMinutes(100),
            "combined 5% allowed regardless of time, descending stakes retained");
        Check(!SingleProject.FillGpsEnds(rows, 3, 97, 100, out note), "combined gap over 5% rejected");
        Check(!SingleProject.FillGpsEnds(rows, -1, -1, 100, out note), "no overlap rejected");
        rows.RemoveAt(99);
        Check(SingleProject.ClipGpsSync(rows, 99) && rows.Last()._dmi == 99
            && rows.Last()._gpsinfo._utctime == new DateTime().AddMinutes(99), "interpolate clipped endpoint");
        Check(SingleProject.ClipGpsSync(rows, 90) && rows.Count == 91, "clip exact endpoint");
        foreach (var row in rows) row._gpsinfo._latitude = 30;
        Check(!SingleProject.FillGpsEnds(rows, 0, 89, 90, out note), "no direction rejected");
    }

    static void Main(string[] args)
    {
        CheckTimeBoundaries();
        CheckGpsEnds();
        string reason; var gps = Gps(); var sync = Sync();
        var plan = GpsEmergencyRecovery.Fit(gps, sync, out reason);
        Check(plan != null, "variable-speed route can recover");
        Check(Math.Abs(plan.OffsetSeconds - 9520) < 0.03, "correct fixed clock offset");
        Check(plan.MappedLines.Length == sync.Count && plan.SyncLines.Length == sync.Count, "all triggers preserved");
        Check(sync[0]._gpsinfo._utctime.TimeOfDay.TotalSeconds == 500, "fit leaves source timestamps unchanged");
        var normal = Sync(); foreach (var x in normal) x._gpsinfo._utctime = x._gpsinfo._utctime.AddSeconds(9520);
        Check(GpsEmergencyRecovery.Fit(gps, normal, out reason) == null, "normal timing never uses emergency");
        Check(GpsEmergencyRecovery.Fit(gps.Take(10).ToList(), sync, out reason) == null, "too few GPS points refused");
        var reset = Sync(); reset[30]._dmi = 0;
        Check(GpsEmergencyRecovery.Fit(gps, reset, out reason) == null, "encoder reset refused");
        var shortRoute = Sync(); foreach (var x in shortRoute) x._dmi /= 2;
        Check(GpsEmergencyRecovery.Fit(gps, shortRoute, out reason) == null, "route mismatch refused");
        var jump = Gps(); jump[50]._latitude += 1;
        Check(GpsEmergencyRecovery.Fit(jump, sync, out reason) == null, "GPS jump refused");
        var missing = Gps().Where((p, i) => i < 40 || i > 50).ToList();
        Check(GpsEmergencyRecovery.Fit(missing, sync, out reason) == null, "GPS gap refused");
        var invalid = Gps(); invalid[30]._latitude = double.NaN;
        Check(GpsEmergencyRecovery.Fit(invalid, sync, out reason) == null, "nonfinite GPS refused");
        var stationary = Gps(); foreach (var x in stationary) x._latitude = 30;
        Check(GpsEmergencyRecovery.Fit(stationary, sync, out reason) == null, "stationary GPS refused");
        if (args.Length > 1)
        {
            foreach (double measured in new[] { 94.99, 95, 105, 105.01 })
            {
                Directory.CreateDirectory(args[1]);
                string track = Path.Combine(args[1], "boundary-GPS2Mile.txt");
                double latitude = measured * 180.0 / (6371000.0 * Math.PI);
                File.WriteAllLines(track, new[] { "070000000 0 0 0 0 1000",
                    "070010000 0 " + latitude.ToString("R", System.Globalization.CultureInfo.InvariantCulture) + " 0 100 1100" });
                Check(SingleProject.CheckProjectTrackForTest(track, 100) == (measured >= 95 && measured <= 105),
                    "project ±5% boundary " + measured);
            }
            foreach (string mode in new[] { "declined", "approved", "changed", "backup-failed", "validation-failed", "out-of-range-length" })
            {
                string folder = Path.Combine(args[1], "transaction-" + mode + "-" + Guid.NewGuid().ToString("N")); Directory.CreateDirectory(folder);
                var candidate = GpsEmergencyRecovery.Fit(Gps(), Sync(), out reason);
                candidate.OriginalOutputs = new Dictionary<string, byte[]>();
                foreach (string name in new[] { "GPSTime2Dmi.txt", "GPSInfo.txt", "GPS2Mile.txt", "GenerateGPSMessage.txt", "HighGps2Mile.txt" })
                { string path = Path.Combine(folder, name); File.WriteAllText(path, "original " + name); candidate.OriginalOutputs[path] = File.ReadAllBytes(path); }
                string input = Path.Combine(folder, "source-trigger.txt"); File.WriteAllText(input, "source"); candidate.SourceHashes[input] = GpsEmergencyPlan.Hash(input);
                if (mode == "changed") File.WriteAllText(input, "changed");
                if (mode == "backup-failed") File.WriteAllText(Path.Combine(folder, "GpsEmergencyBackup"), "blocks directory");
                if (mode == "validation-failed") candidate.MappedLines = new[] { "invalid" };
                if (mode == "out-of-range-length")
                {
                    var tail = candidate.MappedLines.Last().Split(' ');
                    tail[2] = "30.02";
                    candidate.MappedLines[candidate.MappedLines.Length - 1] = string.Join(" ", tail);
                }
                var result = new GpsMatchingResult { EmergencyPlan = candidate };
                var project = new SingleProject { _DataDir = new DirectoryInfo(folder) };
                project._ProjectInfo._EndDmi = sync.Last()._dmi;
                project.ApplyEmergencyGpsRecoveryAsync(result, mode != "declined").GetAwaiter().GetResult();
                if (mode == "approved")
                {
                    Check(result.Success && result.EmergencyUsed, "approved recovery commits marked results");
                    Check(Directory.GetDirectories(Path.Combine(folder, "GpsEmergencyBackup")).Length == 1, "durable backup exists");
                    Check(File.ReadAllText(input) == "source", "original trigger unchanged");
                }
                else Check(!result.Success && candidate.OriginalOutputs.All(x => File.ReadAllBytes(x.Key).SequenceEqual(x.Value)), mode + " preserves original outputs");
                Check(result.EmergencyPlan == null, mode + " cannot reuse stale consent plan");
            }
        }
        if (args.Length > 0 && args[0] != "--synthetic-only")
        {
            // 只读客户数据，仅在调用方给定的工作区目录写候选成果。
            string root = args[0], folder = Path.Combine(root, @"RoadImg\SYN");
            if (!Directory.Exists(folder)) folder += "_ERROR";
            var points = new List<GPSInfo>();
            foreach (var line in File.ReadAllLines(Path.Combine(folder, "gps.txt")))
            { var p = new GPSInfo(line); if (p._IsOK && (points.Count == 0 || p._utctime != points.Last()._utctime)) points.Add(p); }
            List<string> lines; bool detected; string error;
            Check(LineScanGpsTriggerParser.TryBuildMapping(File.ReadAllLines(Path.Combine(folder, "trigger.txt")), 1422, out detected, out lines, out error), "customer trigger parses");
            var records = lines.Select(line => { var f = line.Split(' '); var time = DateTime.ParseExact(f[0], "HHmmssffffff", System.Globalization.CultureInfo.InvariantCulture);
                return new MapGPSMile { _gpsinfo = new GPSInfo { _utctime = new DateTime().AddTicks(time.TimeOfDay.Ticks) }, _dmi = float.Parse(f[1]), _mile = int.Parse(f[1]) }; }).ToList();
            var candidate = GpsEmergencyRecovery.Fit(points, records, out reason);
            Check(candidate != null, "customer emergency candidate: " + reason);
            Check(Math.Abs(candidate.OffsetSeconds - 20880.795) < .1, "customer offset regression");
            Console.WriteLine("Customer offset={0:F3}s RMS={1:F2}m max={2:F2}m length={3:F2}/{4:F2}m", candidate.OffsetSeconds, candidate.RmsMeters, candidate.MaxMeters, candidate.MappedLength, candidate.RawLength);
            if (args.Length > 1) { Directory.CreateDirectory(args[1]); File.WriteAllLines(Path.Combine(args[1], "candidate-GPS2Mile.txt"), candidate.MappedLines); }
        }
        Console.WriteLine(checks + " checks passed");
    }
}
