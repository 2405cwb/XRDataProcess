param([string]$CustomerRoot, [string]$ReferenceExe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio/Installer/vswhere.exe'
$csc = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\Roslyn\csc.exe' | Select-Object -First 1
if (!$csc) { throw '未找到 Roslyn C# 编译器' }
$reference = (Get-Item -LiteralPath $ReferenceExe).FullName
$temp = Join-Path ([IO.Path]::GetTempPath()) ('XR-GpsDiagnosticsTests-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($temp) | Out-Null
try {
    $test = Join-Path $temp 'DiagnosticsTests.cs'
    @"
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using XRDataProcess;

static class DiagnosticsTests
{
    static int Main(string[] args)
    {
        string reference = args[0];
        AppDomain.CurrentDomain.AssemblyResolve += (s, e) =>
            new AssemblyName(e.Name).Name == Path.GetFileNameWithoutExtension(reference)
                ? Assembly.LoadFrom(reference) : null;
        try { Run(args); return 0; }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    static void Run(string[] args)
    {
        if (args.Length > 2 && !string.IsNullOrWhiteSpace(args[2]))
        {
            foreach (string project in Directory.GetDirectories(args[2]))
            {
                string date = File.ReadLines(Path.Combine(project, "ProjectInfo.txt"))
                    .First(line => line.StartsWith("采集日期：")).Substring("采集日期：".Length).Trim();
                DateTime day = DateTime.ParseExact(date, "yyyyMMdd", CultureInfo.InvariantCulture);
                foreach (var source in GpsDiagnosticSource.Discover(project).Where(s => s.HasSync))
                {
                    var track = GpsDiagnosticTrack.Read(source.Name, source.GpsPath, day);
                    track.InspectSync(source);
                    Assert(track.Issues.Any(i => i.Type == "同步原始记录"), "没有同步诊断摘要：" + source.Name);
                    Console.WriteLine("PASS: {0} / {1} / GPS 点 {2}", Path.GetFileName(project), source.Name, track.Points.Count);
                }
            }
        }

        var utc = new DateTime(2026, 12, 20);
        var joined = GpsDiagnosticTrack.Read("分段定位", "GPSInfo.txt", utc,
            lines: new[] { "235959000 107 30 1", "000001000 107.00001 30 2" }, normalizedGps: true);
        var matched = GpsDiagnosticTrack.Read("匹配", "GPS2Mile.txt", utc, true,
            new[] { "235958000 107 30 1 0 0", "000000000 107 30 1 2 2" });
        matched.CheckCoverage(joined);
        Assert(joined.Points.Count == 2 && matched.Points[0].OutsideGps && !matched.Points[1].OutsideGps &&
            !matched.Points[1].AcrossGap, "分段定位覆盖范围或跨日时间异常");
        var split = GpsDiagnosticTrack.Read("上下行分段", "GPS2Mile.txt", utc, true, new[] {
            "120000000 107 30 0 0 992", "120001000 107 30.00089 0 99 893",
            "120002000 107 30.00091 0 101 891", "120003000 107 30.00175 0 194 798" });
        split.BuildBands(null);
        Assert(split.Bands.Count == 2 && split.Bands[0].To == 100 && split.Bands[1].From == 100 &&
            split.Bands[1].To == 194 && Math.Abs(split.Bands.Sum(b => b.Length) - split.Length) < 1e-7,
            "按编码器里程拆分跨界步长和不足百米的尾段");
        Assert(GpsDistanceBand.Level(5) == 0 && GpsDistanceBand.Level(-5.01) == 1 &&
            GpsDistanceBand.Level(-10) == 1 && GpsDistanceBand.Level(10.01) == 2, "偏差颜色分界");
        var gap = GpsDiagnosticTrack.Read("插值", "GPS2Mile.txt", utc, true, new[] {
            "120000000 107 30 0 0 0", "120001000 107 30.001 0 99 99",
            "120002000 107 30.002 0 101 101", "120003000 107 30.003 0 194 194" });
        gap.SetCoverage(new List<GpsCoverageMark> { new GpsCoverageMark { From = 0 }, new GpsCoverageMark { To = 194 },
            new GpsCoverageMark { Link = true, From = 90, To = 110 } });
        gap.BuildBands(null);
        Assert(gap.Marks[2].HasInterpolation && gap.Bands.All(b => !b.PathsFor(false).Any()) &&
            gap.Bands[0].PathsFor(true).Single().Last().SequenceEqual(gap.Bands[1].PathsFor(true).Single().First()) &&
            gap.Points[1].BandDetail.Contains("估算坐标") && !gap.Points[0].BandDetail.Contains("估算坐标") &&
            Math.Abs(gap.Bands.Sum(b => b.Length) - gap.Length) < 1e-7, "插值显隐、百米分界和实测点标识");
        var paused = GpsDiagnosticTrack.Read("暂停", "GPS2Mile.txt", utc, true, new[] {
            "120000000 107 30 0 98 2", "120010000 107 31 0 100 0" });
        paused.BuildBands(new HashSet<double> { 98 });
        Assert(paused.Bands.Count == 1 && paused.Bands[0].Length == 2 && !paused.Bands[0].PathsFor(true).Any(),
            "暂停步长不累计跨段直线");
        string trigger = Path.Combine(args[1], "trigger.txt");
        var input = new GpsDiagnosticSource { Name = "trigger", HasSync = true, TriggerPath = trigger, SyncPath = trigger };
        DateTime dateKnown = new DateTime(2026, 11, 11);
        File.WriteAllLines(trigger, new[] { "%XRC,00000001,001624611,00000001,0,0,0", "%XRC,00000002,001623611,00000002,0,0,0" });
        foreach (var date in new[] { dateKnown, DateTime.MinValue })
        {
            var track = GpsDiagnosticTrack.Read("no GPS", null, date, lines: Array.Empty<string>());
            track.InspectSync(input);
            Assert(track.Issues.Single(i => i.Type == "同步时间倒退").Point.Time.Date == date, "无 GPS 时同步时间基准错误");
            Assert(track.Issues.Single(i => i.Type == "同步原始记录").Detail.Contains("有效 2/2"), "丢失有效同步记录");
        }

        File.WriteAllLines(trigger, new[] { "%XRC,00000001,235959000,00000001,0,0,0", "%XRC,00000003,000001000,00000002,0,0,0" });
        var midnight = GpsDiagnosticTrack.Read("no GPS", null, dateKnown, lines: Array.Empty<string>());
        midnight.InspectSync(input);
        Assert(midnight.Issues.Single(i => i.Type == "触发序号断档").Point.Time == dateKnown.AddDays(1).AddSeconds(1), "跨午夜时间错误");
        Assert(!midnight.Issues.Any(i => i.Type == "同步时间倒退" || i.Type == "同步中断"), "跨午夜误报");
        Console.WriteLine("PASS: 缺少有效 GPS 时的同步诊断、未知采集日期、普通倒退和跨午夜");

        // 覆盖试算结果使用的同步统计入口，而不只是打开窗口时的原始同步诊断。
        foreach (var date in new[] { DateTime.MinValue, dateKnown })
        {
            foreach (var sample in new[]
            {
                new { Rows = new[] { "001624611 0", "001623611 1" }, Min = "00:16:23.611", Max = "00:16:24.611", Days = 0 },
                new { Rows = new[] { "210000000 0", "010000000 1" }, Min = "01:00:00.000", Max = "21:00:00.000", Days = 0 },
                new { Rows = new[] { "235959000 0", "bad", "000001000 1" }, Min = "23:59:59.000", Max = "00:00:01.000", Days = 1 }
            })
            {
                var result = date == DateTime.MinValue
                    ? new GpsDiagnosticTrack { Name = "no result" }
                    : GpsDiagnosticTrack.Read("mapped", "GPS2Mile.txt", date, true, new[] { "120000000 110 30 1 2 3" });
                Assert(date == DateTime.MinValue || result.Start?.Time.Date == date, "已知日期测试未读到定位点");
                AddSyncStats(result, sample.Rows, null);
                string detail = result.Issues.Single(i => i.Type == "同步覆盖").Detail;
                Assert(detail.Contains($"同步点 2，UTC {date:yyyy-MM-dd} {sample.Min} → {date.AddDays(sample.Days):yyyy-MM-dd} {sample.Max}，无法解析 {sample.Rows.Length - 2} 条"),
                    "试算同步时间范围或无效记录计数错误：" + detail);
            }
        }
        Console.WriteLine("PASS: 试算同步统计的无定位、普通倒退、20 小时边界和跨午夜");
    }

    static void Assert(bool ok, string message) { if (!ok) throw new Exception(message); }
}
"@ | Set-Content -LiteralPath $test -Encoding UTF8
    # 将实际距离函数带入独立测试；它是主程序的 internal 成员。
    $projectSource = [IO.File]::ReadAllText((Join-Path $root 'XRDataProcess/SingleProject.cs'))
    $start = $projectSource.IndexOf('        internal static double CalculateHaversineDistance(')
    $end = $projectSource.IndexOf('        public ', $start)
    $distance = $projectSource.Substring($start, $end - $start)
    Add-Content -LiteralPath $test -Value ("namespace XRDataProcess { class SingleProject {" + $distance + "} }") -Encoding UTF8
    # 编译窗口实际调用的统计方法，避免测试副本与生产逻辑分叉。
    $dialog = [IO.File]::ReadAllText((Join-Path $root 'XRDataProcess/GpsDiagnosticsDialog.cs'))
    $syncStats = [regex]::Match($dialog, '(?ms)^        private static void AddSyncStats\(.*?^        \}')
    if (!$syncStats.Success) { throw '找不到同步统计方法' }
    $testSource = [IO.File]::ReadAllText($test).Replace('    static void Assert(', $syncStats.Value + "`n    static void Assert(")
    [IO.File]::WriteAllText($test, $testSource, [Text.UTF8Encoding]::new($true))
    $runner = Join-Path $temp 'DiagnosticsTests.exe'
    & $csc /nologo /target:exe /platform:x64 /langversion:latest "/r:$reference" "/out:$runner" $test (Join-Path $root 'XRDataProcess/GpsDiagnostics.cs') (Join-Path $root 'XRDataProcess/GpsCoverage.cs')
    if ($LASTEXITCODE) { throw '编译诊断测试失败' }
    & $runner $reference $temp $CustomerRoot
    if ($LASTEXITCODE) { throw 'GPS 轨迹诊断回归失败' }
} finally {
    $resolved = [IO.Path]::GetFullPath($temp)
    if ((Split-Path $resolved -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and (Split-Path $resolved -Leaf) -like 'XR-GpsDiagnosticsTests-*') {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
