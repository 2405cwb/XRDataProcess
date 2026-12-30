param([string]$CustomerProject, [string]$MileageCaseRoot)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$source = [IO.File]::ReadAllText((Join-Path $workspace 'XRDataProcess/SingleProject.cs'))
function Get-SourceSection([string]$start, [string]$end) {
    $a = $source.IndexOf($start)
    if ($a -lt 0) { throw "未找到源代码边界：$start" }
    $b = $source.IndexOf($end, $a)
    if ($b -lt 0) { throw "未找到源代码边界：$end" }
    return $source.Substring($a, $b - $a)
}
# 使用实际业务函数，仅隔离窗体、配置加载和高精度定位的外部依赖。
$body = Get-SourceSection '        private bool GetRoadGPSTime2Dmi(' '        private static void RenameFolder('
$body = $body.Replace('this.Cursor = Cursors.Default;', '')
$body = $body -replace '(?m)^\s*if \(result\.Success && _winmap != null && !_winmap\.IsDisposed\)\r?\n\s*await _winmap\.RefreshMatchedTrackAsync\(\);', ''
$body = $body.Replace('Console.WriteLine("Parsed DateTime: " + dtTemp.ToString());', '')
$distance = Get-SourceSection '        internal static double CalculateHaversineDistance(' '        public '
$classes = Get-SourceSection '    public class SynTrigInfo' '    public class DataIdx'
$parser = [IO.File]::ReadAllText((Join-Path $workspace 'XRDataProcess/LineScanGpsTriggerParser.cs'))
$recovery = [IO.File]::ReadAllText((Join-Path $workspace "XRDataProcess/GpsEmergencyRecovery.cs"))
$recovery = $recovery.Substring($recovery.IndexOf("namespace XRDataProcess"))
$parser = $parser.Substring($parser.IndexOf('namespace XRDataProcess'))
$coverage = [IO.File]::ReadAllText((Join-Path $workspace 'XRDataProcess/GpsCoverage.cs'))
$coverage = $coverage.Substring($coverage.IndexOf('namespace XRDataProcess'))
$segments = [IO.File]::ReadAllText((Join-Path $workspace 'XRDataProcess/GpsSegmentSource.cs'))
$segments = $segments.Substring($segments.IndexOf('namespace XRDataProcess')).Replace('SingleProject.CalculateHaversineDistance','GpsPipelineProbe.CalculateHaversineDistance')
$model = [IO.File]::ReadAllText((Join-Path $workspace 'XRDataProcess/GpsMatchingBatchDialog.cs'))
$a = $model.IndexOf('    internal sealed class GpsMatchingRound')
$b = $model.IndexOf('    // 同一窗口', $a)
$model = $model.Substring($a, $b - $a)
$head = @'
#pragma warning disable
#define 辽宁奔驰综合检测车
using System;
using System.IO;
using System.Linq;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Cryptography;
using System.Text;
using XRDataProcess;
public class DataIdx { }
public enum StandardParmType { CityRoad, CityRoadShanghai, Road }
public class ProjectStub {
    public float _PlusLength = 0;
    public int _EndDmi = 1582;
    public string _DataDate = "20261027";
    public int Dmi2Mile(float dmi) { return (int)Math.Round(dmi); }
}
public class SettingStub { public int equipType = 0; public StandardParmType ParmStyle = StandardParmType.Road; }
public class RoadStub { public int ImageWidth = 4096, ImageHeight = 2000; }
public class LoggerStub { public void Error(string message, Exception e) { } }
public class NeedSubOneSecTimeGpsHelp { public DateTime sTime, eTime; public NeedSubOneSecTimeGpsHelp(bool a, string[] b, DateTime c, string d) { } }
public static class MessageBox { public static int Count; public static void Show(string message) { Count++; } }
public static class HighAccuracyPositioning { public static bool writeHighAccPicture(string p, int w, int h, int t) { return true; } }
public class GpsDiagnosticSource { public string SyncKind, TriggerPath; }
public static class GpsDiagnosticRun {
    public static readonly string[] OutputNames = { "GPSTime2Dmi.txt", "GPSInfo.txt", "GPS2Mile.txt", "GenerateGPSMessage.txt" };
}
public class GpsPipelineProbe {
    private string _gpsDiagnosticOutput = null;
    private List<string> _gpsSyncInputs = new List<string>();
    private string GetGpsSyncFolder(string kind) { return Path.Combine(_DataDir.FullName, kind + "Img", "SYN"); }
    private string GpsMatchOutput(string name) { return Path.Combine(_gpsDiagnosticOutput ?? _DataDir.FullName, name); }
    public DirectoryInfo _DataDir;
    public ProjectStub _ProjectInfo = new ProjectStub();
    public SettingStub _Setting = new SettingStub();
    public RoadStub _RoadConfig = new RoadStub();
    public LoggerStub _log = new LoggerStub();
    public GpsPipelineProbe(string path) { _DataDir = new DirectoryInfo(path); }
    private bool LoadProjInfoData() { return true; }
    public bool RunSync(string source) {
        _gpsMatchingResult = new GpsMatchingResult { ProjectPath = _DataDir.FullName };
        try { return GetRoadGPSTime2Dmi(source); }
        finally { _gpsMatchingResult = null; }
    }
'@
$testCode = @'
public static class LineScanParserTests {
    public static int Checks;
    private static void Check(bool ok, string message) { Checks++; if (!ok) throw new Exception(message); }
    public static void VerifySegments(string root)
    {
        foreach (string mode in new[] { "missing", "full-donor", "offset-donor", "bad-fix", "joined", "spike", "length-fail" })
        {
            string project = Path.Combine(root, mode);
            string road = Directory.CreateDirectory(Path.Combine(project, "RoadImg", "SYN")).FullName;
            string other = Directory.CreateDirectory(Path.Combine(project, "IRIMTD", "SYN0")).FullName;
            var start = new DateTime(2026, 11, 1, 7, 0, 0);
            var triggers = new List<string>();
            var gps = new List<string>();
            var donor = new List<string>();
            for (int i = 0; i <= 100; i++)
            {
                triggers.Add(string.Format(CultureInfo.InvariantCulture, "%XRC,{0:X8},{1:HHmmssfff},{2:X8},0,0,0",
                    i, start.AddSeconds(i), i * 2000));
                double lat = 20 + i * 0.00108 * (mode == "length-fail" ? 1.1 : 1);
                Func<double, string> fix = v => string.Format(CultureInfo.InvariantCulture,
                    "$GPGGA,{0:HHmmss}.00,30{1:00.00000},N,10321.10000,E,1,09,0.96,545.4,M,-29.9,M,,*74",
                    start.AddSeconds(i), v);
                if (mode == "spike") gps.Add(fix(lat + (i == 40 ? 0.1 : 0)));
                else if (i <= 30 || i >= 60) gps.Add(fix(lat));
                if (mode != "missing" && (mode == "full-donor" || (i >= 25 && i <= 65)))
                {
                    string line = fix(lat + (mode == "offset-donor" ? 0.1 : 0));
                    donor.Add(mode == "bad-fix" ? line.Replace(",1,09,", ",0,09,") : line);
                }
            }
            File.WriteAllLines(Path.Combine(road, "trigger.txt"), triggers);
            File.WriteAllLines(Path.Combine(road, "gps.txt"), gps);
            if (donor.Count > 0) File.WriteAllLines(Path.Combine(other, "gps.txt"), donor);
            var probe = new GpsPipelineProbe(project);
            probe._Setting.equipType = 1;
            probe._ProjectInfo._DataDate = "20261101";
            probe._ProjectInfo._EndDmi = 200;
            var result = probe.MappingGPS2MileAsync().GetAwaiter().GetResult();
            if (mode == "missing")
            {
                Check(result.Coverage.Count == 3 && result.Coverage[2].Link &&
                    Math.Abs(result.Coverage[2].Meters - 60) < 0.001, "missing measured gap");
                Check(result.ExceptionTrack != null && result.ExceptionTrack.Interrupted, "missing confirmation");
                Check(result.ExceptionTrack.Note.Contains("有效区间 140.00 米"), "wrong valid length");
            }
            bool pass = mode == "full-donor" || mode == "joined" || mode == "spike";
            Check(result.Success == pass, mode + ": wrong verdict");
            if (pass)
            {
                Check(result.GpsSource.Contains("分段") && result.GpsSource.Contains("IRIMTD"), "missing donor");
                Check(File.ReadAllLines(Path.Combine(project, "GPSInfo.txt")).Length == 101, "missing measured fixes");
                Check(File.ReadAllLines(Path.Combine(project, "GPS2Mile.txt"))[40].Contains("30.3340533"), "wrong coordinate");
            }
            else
            {
                Check(result.ExceptionTrack != null && result.ExceptionTrack.Note.Contains("中断") &&
                    result.ExceptionTrack.Note.Contains("60.00 米") && result.ExceptionTrack.Note.Contains("30.00%"),
                    mode + ": missing review data");
                Check(!File.Exists(Path.Combine(project, "GPS2Mile.txt")), "unapproved output");
                if (mode == "missing")
                {
                    result.ExceptionTrack.WriteToProject(project);
                    Check(!result.Success && File.ReadAllText(Path.Combine(project, "GenerateGPSMessage.txt")).Contains("需人工复核"),
                        "manual write lost risk notice");
                }
            }
        }
    }

    public static void VerifyProjectLength(string root)
    {
        foreach (string scenario in new[] { "normal", "parked", "length-over", "length-under", "gap", "offset", "head-uncovered", "tail-uncovered", "head-filled", "tail-filled", "detour", "unmarked-jump", "detour-over" })
        {
            string project = Path.Combine(root, scenario);
            string syn = Directory.CreateDirectory(Path.Combine(project, "RoadImg", "SYN")).FullName;
            int pause = scenario == "normal" ? 0 : 70;
            DateTime start = new DateTime(2026, 11, 1, 7, 0, 0);
            bool detour = scenario.StartsWith("detour");
            var triggers = Enumerable.Range(0, 101).Select(i =>
                string.Format(CultureInfo.InvariantCulture, "%XRC,{0:X8},{1:HHmmssfff},{2:X8},0,0,0",
                    i, start.AddSeconds(i + (i > 30 ? pause : 0) + (scenario == "offset" ? 600 : 0)), i * 2000 + (detour && i > 30 ? 100000 : 0)));
            var gps = new List<string>();
            for (int second = 0; second <= 100 + pause; second++)
            {
                if ((scenario == "head-filled" && second < 2) || (scenario == "tail-filled" && second > 98 + pause)) continue;
                if ((scenario == "head-uncovered" && second < 6) || (scenario == "tail-uncovered" && second > 94 + pause)) continue;
                bool stationary = second > 30 && second <= 30 + pause;
                if (scenario == "gap" && stationary && second >= 44 && second <= 56) continue;
                int frame = stationary ? 30 : second > 30 ? second - pause : second;
                double scale = scenario == "length-over" || scenario == "detour-over" ? 1.06 : scenario == "length-under" ? 0.94 : 1.0;
                double lat = 20 + frame * 0.00108 * scale;
                if ((detour || scenario == "unmarked-jump") && frame > 30) lat += 0.054;
                double lon = 21.1 + (stationary && second % 2 != 0 ? 0.0018 : 0);
                gps.Add(string.Format(CultureInfo.InvariantCulture,
                    "$GPGGA,{0:HHmmss}.00,30{1:00.00000},N,103{2:00.00000},E,1,09,0.96,545.4,M,-29.9,M,,*74",
                    start.AddSeconds(second), lat, lon));
            }
            File.WriteAllLines(Path.Combine(syn, "trigger.txt"), triggers);
            File.WriteAllLines(Path.Combine(syn, "gps.txt"), gps);
            var probe = new GpsPipelineProbe(project);
            probe._Setting.equipType = 1;
            probe._ProjectInfo._DataDate = "20261101";
            probe._ProjectInfo._EndDmi = 200;
            var result = probe.MappingGPS2MileAsync().GetAwaiter().GetResult();
            Check(result.Success == (scenario == "normal" || scenario == "parked" || scenario == "gap" || scenario.EndsWith("-filled") || scenario == "detour"), scenario + ": wrong verdict");
            if (scenario == "detour")
                Check(result.LengthCheck.Contains("暂停") && result.LengthCheck.Contains("2.00 米"), "missing pause evidence");
            if (scenario.StartsWith("length-") || scenario == "detour-over" || scenario == "unmarked-jump")
            {
                Check(result.Rounds.SelectMany(round => round.Attempts).SelectMany(attempt => attempt.Notes)
                    .Any(note => note.Contains("工程里程校验未通过")), scenario + ": project length error missing");
            }
            if (scenario.EndsWith("-uncovered"))
            {
                Check(result.Rounds.SelectMany(round => round.Attempts).SelectMany(attempt => attempt.Notes)
                    .Any(note => note.Contains("首尾缺失超限")), scenario + ": coverage explanation missing");
                Check(!File.Exists(Path.Combine(project, "GPS2Mile.txt")), scenario + ": incomplete track published");
                int edge = scenario == "head-uncovered" ? 0 : 1;
                Check(result.Coverage[edge].Detail.Contains("12 米（6.00%）") && !result.Coverage[1-edge].Alert,
                    "endpoint coverage mismatch");
                Check(result.ExceptionTrack != null && result.ExceptionTrack.Partial, scenario + ": no covered interval for manual export");
            }
            if (scenario.StartsWith("length-"))
                Check(result.ExceptionTrack != null && !result.ExceptionTrack.Partial, scenario + ": no complete abnormal track");
            if (!result.Success && result.ExceptionTrack != null)
            {
                string track = Path.Combine(project, "GPS2Mile.txt");
                string high = Path.Combine(project, "HighGps2Mile.txt");
                string note = Path.Combine(project, "GenerateGPSMessage.txt");
                File.WriteAllText(track, "old track");
                File.WriteAllText(high, "old high");
                File.WriteAllText(note, "old note");
                if (scenario == "head-uncovered")
                {
                    string blocked = Directory.CreateDirectory(Path.Combine(root, "write-blocked")).FullName;
                    Directory.CreateDirectory(Path.Combine(blocked, "GPS2Mile.txt"));
                    File.WriteAllText(Path.Combine(blocked, "GenerateGPSMessage.txt"), "keep note");
                    File.WriteAllText(Path.Combine(blocked, "HighGps2Mile.txt"), "keep high");
                    bool failed = false;
                    try { result.ExceptionTrack.WriteToProject(blocked); }
                    catch (IOException) { failed = true; }
                    Check(failed && Directory.Exists(Path.Combine(blocked, "GPS2Mile.txt")) &&
                        File.ReadAllText(Path.Combine(blocked, "GenerateGPSMessage.txt")) == "keep note" &&
                        File.ReadAllText(Path.Combine(blocked, "HighGps2Mile.txt")) == "keep high",
                        "failed GPS publication did not preserve existing outputs");
                }
                string backup = result.ExceptionTrack.WriteToProject(project);
                Check(File.ReadAllLines(track).SequenceEqual(result.ExceptionTrack.Rows) &&
                    File.ReadAllText(note).Contains("提交可能被退回") && !result.Success,
                    scenario + ": write changed verdict or lost track/risk notice");
                Check(File.ReadAllText(Path.Combine(backup, "GPS2Mile.txt")) == "old track" &&
                    File.ReadAllText(Path.Combine(backup, "HighGps2Mile.txt")) == "old high" && !File.Exists(high) &&
                    File.ReadAllText(Path.Combine(backup, "GenerateGPSMessage.txt")) == "old note",
                    scenario + ": old outputs not recoverable");
            }
            if (result.Success)
            {
                var rows = File.ReadAllLines(Path.Combine(project, "GPS2Mile.txt"));
                Check(rows.Length == 101 && rows[30] == "070030000 103.3516667 30.3338733 545.40 60 60" &&
                    rows.Last().EndsWith(" 200 200"), scenario + ": matched coordinates or project coverage changed");
            }
        }
    }

    private static bool Parse(string[] lines, int end, out List<string> mapping) {
        bool detected; string error;
        return LineScanGpsTriggerParser.TryBuildMapping(lines, end, out detected, out mapping, out error);
    }
    public static void Run() {
        List<string> map;
        var lines = new[] { "%0000000001,20261027,063628,818,828,0000002000,?", "%0000000002,20261027,063635,151,419,0000004000,?" };
        Check(Parse(lines, 4, out map), "two-point parse failed");
        Check(map.SequenceEqual(new[] { "063622486237 0", "063628818828 2", "063635151419 4" }), "UTC precision or encoder origin changed");
        Check(Parse(lines, 3, out map) && map.Last().EndsWith(" 3"), "odd endpoint lost");
        Check(Parse(new[] { "%0000000010,20261027,063628,001,002,0000000000,?", "%0000000011,20261027,063629,001,002,0000002000,?" }, 2, out map), "decimal index failed");
        Check(map[0] == "063628001002 0", "zero encoder was dropped");
        Check(Parse(new[] { "%1,20261027,235959,900,500,2000,?", "%2,20261028,000000,100,500,4000,?" }, 4, out map), "midnight parse failed");
        Check(map[1] == "235959900500 2" && map[2] == "000000100500 4", "midnight UTC changed");
        Check(Parse(new[] { "%1,20261027,063628,818,828,2000,?", "%1,20261027,063628,819,829,2000,?", "%2,20261027,063635,151,419,4000,?" }, 4, out map), "duplicate image handling failed");
        Check(map[1] == "063628819829 2", "duplicate image did not retain latest record");
        Check(Parse(new[] { "%1,20261027,063628,000,000,2000,?", "%31,20261027,063638,000,000,62000,?" }, 62, out map), "frame-gap interpolation failed");
        Check(map.Last() == "063638000000 62", "encoder gap was compressed as a pause");
        Check(Parse(new[] { "1,20261027,235959,999,999,2000", "2,20261028,000000,0,1,4000" }, 4, out map)
            && map[1] == "235959999999 2" && map[2] == "000000000001 4", "optional prefix, tail or component padding changed");
        Check(!Parse(new string[0], 4, out map), "empty input accepted");
        Check(!Parse(new[] { "%XRC,00000001,063628000,000007D0,063628001,000007D0,00" }, 4, out map), "old format claimed by new parser");
        Check(!Parse(new[] { lines[0] }, 4, out map), "single trigger accepted");
        Check(!Parse(new[] { lines[0].Replace("%0000000001", "%0000000000"), lines[1] }, 4, out map), "image zero accepted");
        Check(!Parse(new[] { lines[0].Replace(",818,", ",1000,"), lines[1] }, 4, out map), "invalid millisecond accepted");
        Check(!Parse(new[] { lines[0].Replace(",828,", ",1000,"), lines[1] }, 4, out map), "invalid microsecond accepted");
        Check(!Parse(new[] { lines[0].Replace("20261027", "20260230"), lines[1] }, 4, out map), "invalid date accepted");
        Check(!Parse(new[] { lines[0], lines[1].Replace("063635", "063627") }, 4, out map), "reverse time accepted");
        Check(!Parse(new[] { lines[0], lines[1].Replace("0000004000", "0000002000") }, 4, out map), "duplicate encoder accepted");
        Check(!Parse(new[] { lines[0], "%CDA,1,20261027,063628000,1,2,00", lines[1] }, 4, out map), "mixed formats accepted");
        Check(!Parse(new[] { lines[0], lines[1].Replace("0000004000", "9223372036854775808") }, 4, out map), "encoder overflow accepted");
        var savedCulture = CultureInfo.CurrentCulture;
        try { CultureInfo.CurrentCulture = new CultureInfo("fr-FR"); Check(Parse(lines, 4, out map) && map[1] == "063628818828 2", "culture changed UTC format"); }
        finally { CultureInfo.CurrentCulture = savedCulture; }
    }
}
'@
Add-Type -TypeDefinition ($head + $body + $distance + '}' + $classes + $model + $parser + $recovery + $segments + $coverage + $testCode)
[LineScanParserTests]::Run()
Write-Output ('Parser checks passed: ' + [LineScanParserTests]::Checks)
$tempRoot = Join-Path ([IO.Path]::GetTempPath()) ('XR-LineScanGps-' + [guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($tempRoot) | Out-Null
try {
    $oldProject = Join-Path $tempRoot 'old-formats'
    $syn = Join-Path $oldProject 'StreetImg/SYN'
    [IO.Directory]::CreateDirectory($syn) | Out-Null
    $gpsLine = '$GPGGA,063617.00,3020.51863,N,10321.41888,E,1,09,0.96,545.4,M,-29.9,M,,*74'
    [IO.File]::WriteAllLines((Join-Path $syn 'gps.txt'), @($gpsLine))
    # Two pauses: 0, 2, 104, 106, 208 m must map to 0..8 once, then extend to 11 m.
    $frames = @(0, 2, 104, 106, 208)
    $rows = foreach ($i in 0..4) {
        '%XRC,{0:X8},0636{1:00}000,{2:X8},0,0,0' -f $i, (18+$i), ($frames[$i]*1000)
    }
    [IO.File]::WriteAllLines((Join-Path $syn 'trigger.txt'), [string[]]$rows)
    $probe = [GpsPipelineProbe]::new($oldProject)
    foreach ($end in 8, 11) {
        $probe._ProjectInfo._EndDmi = $end
        if (!$probe.RunSync('Street')) { throw 'Paused camera sync failed' }
        $sync = [IO.File]::ReadAllLines((Join-Path $oldProject 'GPSTime2Dmi.txt'))
        $expected = '063618000 0,063619000 2,063620000 4,063621000 6,063622000 8'
        if ($end -eq 11) { $expected += ',063623000 10,063623500 11' }
        if (($sync -join ',') -ne $expected) { throw "Unexpected sync: $sync" }
    }
    $oldCda = @('%CDA,00000001,20261027,063618000,1,2,00', '%CDA,00000002,20261027,063619000,1,4,00', '%CDA,00000003,20261027,063620000,1,6,00')
    foreach ($kind in @('CDA', 'BDA', 'XRC', 'empty', 'unknown', 'empty-gps')) {
        $probe = [GpsPipelineProbe]::new($oldProject)
        $probe._ProjectInfo._EndDmi = 6
        $rows = @(switch ($kind) {
            'CDA' { $oldCda }
            'BDA' { $oldCda.Replace('%CDA', '%BDA') }
            'XRC' { @('%XRC,00000001,063618000,000007D0,063618001,000007D0,00', '%XRC,00000002,063619000,00000FA0,063619001,00000FA0,00', '%XRC,00000003,063620000,00001770,063620001,00001770,00') }
            'empty' { @() }
            'unknown' { @('%UNKNOWN,1,2,3') }
            'empty-gps' { $oldCda }
        })
        [IO.File]::WriteAllLines((Join-Path $syn 'trigger.txt'), [string[]]$rows)
        if ($kind -eq 'empty-gps') { [IO.File]::WriteAllText((Join-Path $syn 'gps.txt'), '') }
        $actual = $probe.RunSync('Street')
        $expected = $kind -in @('CDA', 'BDA', 'XRC')
        if ($actual -ne $expected) { throw "旧格式或空输入回归失败：$kind" }
    }
    Write-Output 'Legacy CDA/BDA/XRC and empty/unknown input: PASS'
    $fallbackProject = Join-Path $tempRoot 'fallback'
    $roadSync = Join-Path $fallbackProject 'RoadImg/SYN'
    $streetSync = Join-Path $fallbackProject 'StreetImg/SYN'
    [IO.Directory]::CreateDirectory($roadSync) | Out-Null
    [IO.Directory]::CreateDirectory($streetSync) | Out-Null
    $roadTrigger = Join-Path $roadSync 'trigger.txt'
    $streetTrigger = Join-Path $streetSync 'trigger.txt'
    [IO.File]::WriteAllLines($roadTrigger, @('%CDA,01,20261027,010000000,1,0,00', '%CDA,02,20261027,010003000,1,6,00', '%CDA,03,20261027,010006000,1,12,00'))
    [IO.File]::WriteAllLines($streetTrigger, @(
        '%CDA,0A,20261027,063610000,1,0,00',
        '%CDA,0B,20261027,063611000,1,2,00',
        '%CDA,01,20261027,063610900,1,4,00',
        '%CDA,02,20261027,063613000,1,6,00',
        '%CDA,03,20261027,063616000,1,12,00'
    ))
    $gpsLines = foreach ($i in 0..6) {
        '$GPGGA,0636{0:00}.00,3020.51863,N,10321.{1:00000},E,1,09,0.96,545.4,M,-29.9,M,,*74' -f (10+$i),(41888+120*$i)
    }
    [IO.File]::WriteAllLines((Join-Path $streetSync 'gps.txt'), [string[]]$gpsLines)
    $originalRoadHash = (Get-FileHash -LiteralPath $roadTrigger).Hash
    $probe = [GpsPipelineProbe]::new($fallbackProject)
    $probe._ProjectInfo._EndDmi = 12
    $result = $probe.MappingGPS2MileAsync().GetAwaiter().GetResult()
    $sync = [IO.File]::ReadAllLines((Join-Path $fallbackProject 'GPSTime2Dmi.txt'))
    if (!$result.Success -or $result.SyncSource -ne '景观相机' -or
        (Test-Path -LiteralPath (Join-Path $fallbackProject 'RoadImg/SYN_ERROR')) -or
        (Get-FileHash -LiteralPath $roadTrigger).Hash -ne $originalRoadHash -or
        $sync[2] -ne '063612000 4') {
        throw ('GPS fallback or cumulative CDA regression: ' + ($result.Details -join ' | '))
    }
    Write-Output 'Fallback preserves SYN and recovers isolated CDA timestamp: PASS'
    if ($CustomerProject) {
        $copy = Join-Path $tempRoot 'customer-copy'
        foreach ($kind in @('Road', 'Street')) {
            $relative = $kind + 'Img/SYN'
            $destination = Join-Path $copy $relative
            [IO.Directory]::CreateDirectory($destination) | Out-Null
            foreach ($name in @('gps.txt', 'trigger.txt')) {
                Copy-Item -LiteralPath (Join-Path $CustomerProject ($relative + '/' + $name)) -Destination $destination
            }
        }
        # 样本 Dmi2Mile.txt 为 0→0、1582→1582，与隔离的 ProjectStub 映射一致。
        $result = [GpsPipelineProbe]::new($copy).MappingGPS2MileAsync().GetAwaiter().GetResult()
        if (!$result.Success -or $result.SyncSource -ne '路面相机' -or $result.GpsSource -ne 'RoadImg\SYN\gps.txt') {
            throw ('客户副本匹配失败：' + $result.Summary + ' ' + ($result.Details -join ' | '))
        }
        $mapping = [IO.File]::ReadAllLines((Join-Path $copy 'GPSTime2Dmi.txt'))
        if ($mapping.Count -ne 792 -or $mapping[1] -ne '063628818828 2' -or $mapping[-1] -ne '064542183794 1582') {
            throw '客户副本的时间精度、编码器基准或结束里程不符'
        }
        Write-Output ($result.Status + ': ' + $result.Summary)
        Get-Content -LiteralPath (Join-Path $copy 'GenerateGPSMessage.txt')
        Write-Output ('Customer mapping rows: ' + $mapping.Count + '; first trigger: ' + $mapping[1] + '; last: ' + $mapping[-1])
    }
    [LineScanParserTests]::VerifyProjectLength($tempRoot)
    [LineScanParserTests]::VerifySegments($tempRoot)
    Write-Output "GPS segment checks passed: $([LineScanParserTests]::Checks)"
    'Project ±5%, parked drift, time offset and uncovered endpoints: PASS'
    if ($MileageCaseRoot) {
        foreach ($case in @(@('C771',534,0,$false),@('C998',652,327,$true),@('CF07',94,48,$true))) {
            $prefix,$length,$expectedRows,$expected = $case
            $project = Get-ChildItem -LiteralPath $MileageCaseRoot -Directory -Filter "$prefix*" | Select-Object -First 1
            if (!$project) { throw "缺少样本：$prefix" }
            $copy = Join-Path $tempRoot $prefix
            $syn = Join-Path $copy 'RoadImg/SYN'
            [IO.Directory]::CreateDirectory($syn) | Out-Null
            foreach ($name in 'gps.txt','trigger.txt') {
                Copy-Item -LiteralPath (Join-Path $project.FullName ('RoadImg/SYN/' + $name)) -Destination $syn
            }
            $probe = [GpsPipelineProbe]::new($copy)
            $probe._Setting.equipType = 1
            $probe._ProjectInfo._EndDmi = $length
            $probe._ProjectInfo._DataDate = if($prefix -eq 'CF07'){'20261111'}else{'20261101'}
            $result = $probe.MappingGPS2MileAsync().GetAwaiter().GetResult()
            if ($result.Success -ne $expected) {throw "$prefix 匹配判定不符"}
            $mappedPath = Join-Path $copy 'GPS2Mile.txt'
            if (!$expected) {
                if (Test-Path -LiteralPath $mappedPath) {throw "$prefix 发布了缺少定位的成果"}
                $flags = [Reflection.BindingFlags]'NonPublic,Instance'
                $draft = $result.GetType().GetField('ExceptionTrack',$flags).GetValue($result)
                if (!$draft.Partial -or $draft.Rows.Count -ne 240) {throw "$prefix 未保留已覆盖轨迹"}
                $draft.Note
            } else {
                $mapped = @(Get-Content -LiteralPath $mappedPath)
                if ($mapped.Count -ne $expectedRows -or !$mapped[-1].EndsWith(" $length $length")) {throw "$prefix 匹配范围或行数不符"}
                Get-Content -LiteralPath (Join-Path $copy 'GenerateGPSMessage.txt')
            }
            "$prefix success=$($result.Success) rows=$expectedRows"
        }
    }
    if ([MessageBox]::Count -ne 0) { throw '匹配过程中出现了业务弹窗' }
    Write-Output 'Per-project modal messages: 0'
}
finally {
    # 仅清理本次创建的 GUID 临时目录，不保留测试程序或客户副本。
    $resolved = [IO.Path]::GetFullPath($tempRoot)
    if ((Split-Path $resolved -Parent) -ne [IO.Path]::GetTempPath().TrimEnd('\') -or
        !(Split-Path $resolved -Leaf).StartsWith('XR-LineScanGps-')) { throw '临时目录校验失败' }
    Get-ChildItem -LiteralPath $resolved -Recurse -File | ForEach-Object { Remove-Item -LiteralPath $_.FullName }
    Get-ChildItem -LiteralPath $resolved -Recurse -Directory | Sort-Object { $_.FullName.Length } -Descending | ForEach-Object { Remove-Item -LiteralPath $_.FullName }
    Remove-Item -LiteralPath $resolved
}
