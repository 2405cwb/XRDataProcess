param([ValidateSet('Debug','Release')][string]$Configuration='Release', [string[]]$CustomerImages=@())
$ErrorActionPreference='Stop'
$repoRoot=Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$testDir=Join-Path $repoRoot 'tmp\yuguang-safety-fixtures'
New-Item -ItemType Directory -Force $testDir | Out-Null
$csc=Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
$exe=Join-Path $repoRoot 'tmp\YuGuangSafetyTests.exe'
& $csc /nologo /platform:x64 /r:System.Drawing.dll ('/out:'+$exe) (Join-Path $repoRoot 'XRDataProcess\YuGuangBitmapBuffer.cs') (Join-Path $PSScriptRoot 'YuGuangSafetyTests.cs')
if($LASTEXITCODE -ne 0){throw '测试程序编译失败'}
$cjpeg=Join-Path $repoRoot ('tmp\libjpeg-turbo-v143-build\'+$Configuration+'\cjpeg-static.exe')
if(!(Test-Path -LiteralPath $cjpeg)){throw '请先运行 YuGuang\build-v143.ps1 构建 JPEG 工具。'}
& $exe (Join-Path $repoRoot 'Output') $testDir $cjpeg @CustomerImages
if($LASTEXITCODE -ne 0){throw 'YuGuang 安全回归测试失败'}
