$ErrorActionPreference = 'Stop'
$repo = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$build = Join-Path $PSScriptRoot '.build'
New-Item -ItemType Directory -Force -Path $build | Out-Null
$exe = Join-Path $build 'SlimExportTests.exe'
$compiler = 'C:\Program Files\Microsoft Visual Studio\18\Insiders\MSBuild\Current\Bin\Roslyn\csc.exe'
& $compiler /nologo /target:exe /platform:x64 /r:System.Core.dll "/out:$exe" (Join-Path $repo 'XRDataProcess/SlimProjectExportPaths.cs') (Join-Path $PSScriptRoot 'SlimExportTests.cs')
if ($LASTEXITCODE -ne 0) { throw 'Test compilation failed' }
$fixture = Join-Path $build ('run-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$source = Join-Path $fixture '源数据/工程A'
New-Item -ItemType Directory -Path $source -Force | Out-Null
New-Item -ItemType Junction -Path (Join-Path $fixture '源目录别名') -Target $source | Out-Null
& $exe $fixture (Join-Path $repo 'Output')
if ($LASTEXITCODE -ne 0) { throw 'Tests failed' }
