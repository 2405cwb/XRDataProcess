param([string]$OutputDirectory = (Join-Path $PSScriptRoot 'dist'))
$ErrorActionPreference = 'Stop'
$compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $compiler)) { $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe' }
New-Item -ItemType Directory -Path $OutputDirectory -Force | Out-Null
$excelInterop = Join-Path $PSScriptRoot '..\..\packages\Microsoft.Office.Interop.Excel.15.0.4795.1001\lib\net20\Microsoft.Office.Interop.Excel.dll'
if (-not (Test-Path -LiteralPath $excelInterop)) { throw 'Microsoft.Office.Interop.Excel package has not been restored.' }
$sources = Get-ChildItem -LiteralPath $PSScriptRoot -Filter '*.cs' | ForEach-Object { $_.FullName }
foreach ($architecture in @('x64', 'x86')) {
    $target = Join-Path $OutputDirectory "OfficeRepairTool-$architecture.exe"
    & $compiler /nologo /target:winexe /optimize+ "/platform:$architecture" "/out:$target" "/win32manifest:$PSScriptRoot\app.manifest" /reference:System.dll /reference:System.Core.dll /reference:System.Drawing.dll /reference:System.Windows.Forms.dll /reference:System.Web.Extensions.dll "/link:$excelInterop" @sources
    if ($LASTEXITCODE -ne 0) { throw "编译失败：$architecture" }
    Write-Output $target
}
