$ErrorActionPreference = "Stop"
$root = Join-Path $PSScriptRoot "../XRDataProcess"
$source = Get-Content (Join-Path $root MyExcelDegree2018.cs) -Raw -Encoding UTF8
$routes = Get-Content (Join-Path $root SingleProject.cs) -Raw -Encoding UTF8
if (($routes.Split(@("forPqi: true"), [StringSplitOptions]::None).Length - 1) -ne 2 -or !$routes.Contains("forWear: true")) { throw "PQI/GPS/PWI routing" }
# Exercise the actual section selection without Office, project files or the application singleton.
$methods = $source.Substring($source.IndexOf("private static bool NeedsWear(")).Split(@("public static bool InitProData("), [StringSplitOptions]::None)[0]
$selection = [regex]::Match($source, '(?s)if \(forPqi\)\s*\{(.*?)\}').Groups[1].Value
Add-Type -TypeDefinition @"
using System;
using System.Collections.Generic;
using System.Linq;
public class PqiTest {
    class MilePart { public int roaddegree, roadtype; }
    static List<MilePart> _RoadPart;
    class Settings { public int Is_SnCarve = 1; }
    static Settings _Setting = new Settings();
    $methods
    public static void Run(int[] grades, int surface, bool extra, bool wear) {
        _RoadPart = grades.Select(g => new MilePart { roaddegree = g, roadtype = surface }).ToList();
        bool IsMeanRut = true, IsPBI = true, IsMeanMTD = true;
        $selection
        if (IsMeanRut != extra || IsPBI != extra || IsMeanMTD != wear) throw new Exception("wrong indicators");
    }
}
"@
[PqiTest]::Run(@(2,3,4,0),0,$false,$false)
[PqiTest]::Run(@(2,1,2),0,$true,$true)
[PqiTest]::Run(@(0,2),1,$true,$false)
[PqiTest]::Run(@(2,2),0,$false,$false)
foreach ($name in "WriteGPSAll2XlsUp","WriteGPSAll2XlsDown","WritePQI2Xls") {
    $body = $source.Substring($source.IndexOf("private static void $name(")).Split(@("private static void "),[StringSplitOptions]::None)[1]
    if ($body.IndexOf("if (NeedsWear(roadpart[i]))") -lt 0 -or $body.IndexOf("LMTDVal[i]") -lt $body.IndexOf("if (NeedsWear(roadpart[i]))")) { throw $name }
}
"PQI requirements passed"
