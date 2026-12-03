param(
    [string]$MainAssembly = (Join-Path (Split-Path $PSScriptRoot -Parent) '_codex_build_verify\office-repair\内业数据处理软件.exe')
)
$ErrorActionPreference = 'Stop'
$workspace = Split-Path $PSScriptRoot -Parent
$toolDir = Join-Path $workspace 'tools\OfficeRepairTool'
$vswhere = Join-Path ${env:ProgramFiles(x86)} 'Microsoft Visual Studio\Installer\vswhere.exe'
if (-not (Test-Path -LiteralPath $vswhere)) { throw 'MSBuild locator not found.' }
$msbuild = & $vswhere -latest -products '*' -requires Microsoft.Component.MSBuild -find 'MSBuild\**\Bin\MSBuild.exe' | Select-Object -First 1
if (-not $msbuild) { throw 'MSBuild not found.' }
foreach ($arch in @('x64', 'x86')) {
    # 使用与项目引用相同的标准路径验证，不用 OutputPath 覆盖，也不只验证 dist 目录。
    & $msbuild (Join-Path $toolDir 'OfficeRepairTool.csproj') /t:Build /p:Configuration=Release "/p:Platform=$arch" /p:UseSharedCompilation=false /v:minimal /nologo
    if ($LASTEXITCODE -ne 0) { throw "Project build failed: $arch" }
    $executable = Join-Path $toolDir "bin\$arch\Release\OfficeRepairTool.exe"
    if (-not (Test-Path -LiteralPath $executable)) { throw "Project output missing: $executable" }
    $report = Join-Path $toolDir "selftest-$arch.txt"
    $process = Start-Process -FilePath $executable -ArgumentList @('--self-test', ('"' + $report + '"')) -Wait -PassThru -WindowStyle Hidden
    if ($process.ExitCode -ne 0) { throw "$arch 分支测试失败，请查看 $report" }
    $passed = @(Get-Content -LiteralPath $report | Where-Object { $_ -like 'PASS *' }).Count
    Write-Output "$arch : $passed checks passed"
}

if (Test-Path -LiteralPath $MainAssembly) {
    Add-Type -AssemblyName System.Windows.Forms
    $mainDir = Split-Path $MainAssembly -Parent
    # 验证公共功能菜单的接线，不运行主窗口构造函数，不加载工程、不修改客户配置。
    $resolve = [ResolveEventHandler] {
        param($sender, $eventArgs)
        $fileName = ([Reflection.AssemblyName]$eventArgs.Name).Name + '.dll'
        foreach ($folder in @($mainDir, (Join-Path $workspace 'Output'), 'C:\Program Files\DevExpress 22.1\Components\Bin\Framework')) {
            $path = Join-Path $folder $fileName
            if (Test-Path -LiteralPath $path) { return [Reflection.Assembly]::LoadFrom($path) }
        }
        return $null
    }
    [AppDomain]::CurrentDomain.add_AssemblyResolve($resolve)
    try {
        $assembly = [Reflection.Assembly]::LoadFrom($MainAssembly)
        $type = $assembly.GetType('XRDataProcess.MainForm', $true)
        $flags = [Reflection.BindingFlags]'NonPublic,Instance'
        $main = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
        $baseConstructor = $type.BaseType.GetConstructor([Reflection.BindingFlags]'Public,NonPublic,Instance', $null, [Type]::EmptyTypes, $null)
        $baseConstructor.Invoke($main, [Reflection.BindingFlags]::Default, $null, @(), $null) | Out-Null
        try {
            $type.GetMethod('InitializeComponent', $flags).Invoke($main, @()) | Out-Null
            $group = $type.GetField('ribbonPageGroup8', $flags).GetValue($main)
            $buttons = @($group.ItemLinks | Where-Object { $_.Item.Name -eq 'barButtonOfficeRepair' })
            if ($buttons.Count -ne 1 -or $buttons[0].Item.Caption -ne '报表环境检测') { throw '公共功能入口验证失败' }
            if (-not ($assembly.GetReferencedAssemblies() | Where-Object Name -eq 'OfficeRepairTool')) { throw '检测工具引用缺失' }
        }
        finally { $main.Dispose() }
        Write-Output 'Main menu integration : passed'
    }
    finally { [AppDomain]::CurrentDomain.remove_AssemblyResolve($resolve) }
}
else { Write-Output 'Main menu integration skipped: build the main project first.' }
