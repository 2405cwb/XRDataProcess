param(
    [string]$ProjectPath = 'D:\job\测试数据\线阵双相机数据\皮卡路面数据\_cld_上行__湖北省_武汉市_江夏区_20260929_162304'
)
$ErrorActionPreference = 'Stop'
$converterRoot = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$runtimePath = [IO.Path]::GetFullPath((Join-Path $converterRoot '../Output'))
$compiler = 'C:\Program Files\Microsoft Visual Studio\18\Insiders\MSBuild\Current\Bin\Roslyn\csc.exe'
$buildPath = Join-Path $PSScriptRoot '.build'
New-Item -ItemType Directory -Force -Path $buildPath | Out-Null
$exe = Join-Path $buildPath 'LineCameraCropTests.exe'
& $compiler /nologo /langversion:latest /target:exe /platform:x64 /r:System.Drawing.dll /r:System.Core.dll "/r:$runtimePath\HNRoadFormatConverter.exe" "/out:$exe" (Join-Path $PSScriptRoot 'LineCameraCropTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed' }
$runPath = Join-Path $buildPath ('run-' + (Get-Date -Format 'yyyyMMdd-HHmmss') + '-' + [guid]::NewGuid().ToString('N').Substring(0,6))
& $exe $runtimePath $runPath $ProjectPath
if ($LASTEXITCODE -ne 0) { throw "Tests failed: $LASTEXITCODE" }
