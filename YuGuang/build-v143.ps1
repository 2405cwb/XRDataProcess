﻿# 在仓库根目录运行：powershell -ExecutionPolicy Bypass -File .\YuGuang\build-v143.ps1
param([ValidateSet('Release','Debug','Both')][string]$Configuration = 'Both')
$ErrorActionPreference = 'Stop'
$repoRoot = Split-Path -Parent $PSScriptRoot
$sourceDir = Join-Path $repoRoot 'tmp\libjpeg-turbo-3.1.3-src'
$buildDir = Join-Path $repoRoot 'tmp\libjpeg-turbo-v143-build'
$commit = 'af9c1c268520a29adf98cad5138dafe612b3d318'
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
$vsPath = & $vswhere -version '[17.0,18.0)' -latest -products * -requires Microsoft.VisualStudio.Component.VC.Tools.x86.x64 -property installationPath
if (!$vsPath) { throw '未找到安装了 C++ x64 工具的 VS2022。请在安装器添加“使用 C++ 的桌面开发”。' }
$msbuild = Join-Path $vsPath 'MSBuild\Current\Bin\MSBuild.exe'
$cmake = (Get-Command cmake -ErrorAction SilentlyContinue).Source
if (!$cmake) { $cmake = Join-Path $vsPath 'Common7\IDE\CommonExtensions\Microsoft\CMake\CMake\bin\cmake.exe' }
if (!(Test-Path -LiteralPath $cmake)) { throw '未找到 CMake，请通过 VS 安装器安装 C++ CMake 工具。' }
function Invoke-Checked([string]$Program, [string[]]$Arguments) {
    & $Program @Arguments
    if ($LASTEXITCODE -ne 0) { throw ('命令失败，退出码 '+$LASTEXITCODE+': '+$Program) }
}
if (!(Test-Path -LiteralPath $sourceDir)) {
    Invoke-Checked 'git' @('clone','--depth','1','--branch','3.1.3','https://github.com/libjpeg-turbo/libjpeg-turbo.git',$sourceDir)
}
$actualCommit = & git -C $sourceDir rev-parse HEAD
if ($LASTEXITCODE -ne 0 -or $actualCommit -ne $commit) { throw 'JPEG 源码版本不符合固定的 3.1.3 提交。' }
Invoke-Checked $cmake @('-S',$sourceDir,'-B',$buildDir,'-G','Visual Studio 17 2022','-A','x64','-T','v143',
    '-DENABLE_SHARED=OFF','-DENABLE_STATIC=ON','-DWITH_TURBOJPEG=OFF','-DWITH_CRT_DLL=OFF',
    '-DWITH_SIMD=OFF','-DCMAKE_POLICY_VERSION_MINIMUM=3.5')
$configurations = @($Configuration)
if ($Configuration -eq 'Both') { $configurations = @('Debug','Release') }
foreach ($cfg in $configurations) {
    Invoke-Checked $cmake @('--build',$buildDir,'--config',$cfg,'--parallel','8')
    $ctest = Join-Path (Split-Path -Parent $cmake) 'ctest.exe'
    Invoke-Checked $ctest @('--test-dir',$buildDir,'-C',$cfg,'--output-on-failure','-j','8')
    $prefix = Join-Path $repoRoot ('libjpeg-turbo-v143\x64\'+$cfg)
    Invoke-Checked $cmake @('--install',$buildDir,'--config',$cfg,'--prefix',$prefix)
    Invoke-Checked $msbuild @((Join-Path $PSScriptRoot 'YuGuang.vcxproj'),'/t:Rebuild',('/p:Configuration='+$cfg),'/p:Platform=x64','/m','/v:minimal','/nologo')
    & (Join-Path $PSScriptRoot 'tests\run.ps1') -Configuration $cfg
}
Write-Host '构建完成：Output\YuGuang.dll。Both 按 Debug、Release 顺序构建，最终保留 Release。'
