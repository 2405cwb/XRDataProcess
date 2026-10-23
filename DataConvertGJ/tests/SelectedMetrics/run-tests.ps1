param(
    [string]$RuntimePath = (Join-Path $PSScriptRoot '../../../Output'),
    [string]$Compiler = 'C:\Program Files\Microsoft Visual Studio\18\Insiders\MSBuild\Current\Bin\Roslyn\csc.exe'
)
$ErrorActionPreference = 'Stop'
$RuntimePath = [IO.Path]::GetFullPath($RuntimePath)
$buildPath = Join-Path ([IO.Path]::GetTempPath()) ('GjSelectedMetrics-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $buildPath | Out-Null
$exe = Join-Path $buildPath 'SelectedMetricsTests.exe'
& $Compiler /nologo /langversion:latest /target:exe /platform:x64 /r:System.Core.dll /r:System.Windows.Forms.dll "/r:$RuntimePath\DevExpress.XtraEditors.v22.1.dll" "/r:$RuntimePath\DevExpress.Utils.v22.1.dll" "/r:$RuntimePath\DevExpress.XtraBars.v22.1.dll" "/r:$RuntimePath\HNRoadFormatConverter.exe" "/out:$exe" (Join-Path $PSScriptRoot 'SelectedMetricsTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed' }
& $exe $RuntimePath (Join-Path $buildPath 'fixtures')
if ($LASTEXITCODE -ne 0) { throw "Tests failed: $LASTEXITCODE" }
