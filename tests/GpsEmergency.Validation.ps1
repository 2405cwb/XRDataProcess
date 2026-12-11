param([string]$CustomerProject = '')
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
$testDir = Join-Path $root '_codex_build_verify\gps-emergency-tests'
New-Item -ItemType Directory -Path $testDir -Force | Out-Null
$source = [IO.File]::ReadAllText((Join-Path $root 'XRDataProcess\SingleProject.cs'))
function SourcePart([string]$start, [string]$end) {
    $a = $source.IndexOf($start); $b = $source.IndexOf($end, $a)
    if ($a -lt 0 -or $b -lt 0) { throw 'Source boundary not found' }
    return $source.Substring($a,$b-$a)
}
$types = SourcePart '    public class GPSInfo' '    public class ExcelGPS'
$length = SourcePart '        private static bool TryCheckProjectTrack' '        private static void RenameFolder'
$distance = SourcePart '        internal static double CalculateHaversineDistance' '        /// 拼接全景图像'
# 复用真实解析、长度计算、拟合和提交代码；只替换窗体及日志数据容器，避免初始化业务工程。
$stub = @'
using System; using System.IO; using System.Linq; using System.Collections.Generic;
namespace XRDataProcess {
public partial class SingleProject { public DirectoryInfo _DataDir; public ProjectStub _ProjectInfo = new ProjectStub(); public static bool CheckProjectTrackForTest(string path, double length) { string note; return TryCheckProjectTrack(path, length, out note); }
'@
$stub += $length + $distance + '}' + $types
$stub += @'
public class ProjectStub { public double _EndDmi; }
class GpsMatchingResult { public string LengthCheck;
 public GpsEmergencyPlan EmergencyPlan; public string SyncSource="test", GpsSource="test";
 public int MatchedRows; public bool Success, EmergencyUsed; public List<string> Details=new List<string>();
 public void AddDetail(string text) { Details.Add(text); }
}
}
'@
$stubFile = Join-Path $testDir 'GpsTypes.cs'
[IO.File]::WriteAllText($stubFile,$stub,[Text.Encoding]::UTF8)
$exe = Join-Path $testDir 'GpsEmergencyTests.exe'
$sources = @($stubFile, (Join-Path $root 'XRDataProcess\GpsEmergencyRecovery.cs'), (Join-Path $root 'XRDataProcess\SingleProject.GpsEmergency.cs'), (Join-Path $root 'XRDataProcess\LineScanGpsTriggerParser.cs'), (Join-Path $root 'tests\GpsEmergency.Tests.cs'))
& "$env:WINDIR\Microsoft.NET\Framework64\v4.0.30319\csc.exe" /nologo /target:exe "/out:$exe" @sources
if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed' }
if ($CustomerProject) { & $exe $CustomerProject (Join-Path $testDir 'results') }
else { & $exe '--synthetic-only' (Join-Path $testDir 'results') }
if ($LASTEXITCODE -ne 0) { throw 'GPS emergency tests failed' }
