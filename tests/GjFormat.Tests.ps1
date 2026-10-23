param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
$assembly = [Reflection.Assembly]::LoadFrom([IO.Path]::GetFullPath($Exe))
$flags = [Reflection.BindingFlags]'Static,Public,NonPublic'
$settingsType = $assembly.GetType('XRDataProcess.XRSetting', $true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($settingsType)
$settingsType.GetField('singleInstance', $flags).SetValue($null, $settings)
$standardField = $settingsType.GetField('gjStandardNew')
$standard = [Enum]::Parse($standardField.FieldType, '公路路面技术状况自动化检测规程')
$standardField.SetValue($settings, $standard)
$format = $assembly.GetType('XRDataProcess.GJNumberFormat', $true)
function Check($actual, $expected) {
    if ($actual -cne $expected) { throw "Actual=$actual Expected=$expected" }
}
foreach ($case in @(@(0.0,'0.00'),@(12.34,'12.34'),@(12.341,'12.341'),@(12.349,'12.349'),@(12.35,'12.35'),@(-12.341,'-12.341'),@(12.3499,'12.35'))) {
    Check ($format.GetMethod('StandardMileage', $flags).Invoke($null, @([double]$case[0],3))) $case[1]
}
Check ($format.GetMethod('StandardHeight', $flags).Invoke($null, @([double]1.234))) '1.23'
Check ($format.GetMethod('StandardHeight', $flags).Invoke($null, @([double]0))) '0.00'
$directory = Join-Path ([IO.Path]::GetTempPath()) ('GjFormatTests-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($directory) | Out-Null
try {
    $projectType = $assembly.GetType('XRDataProcess.ProjectInfo', $true)
    $project = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($projectType)
    $projectType.GetField('_IsDIRIMTD').SetValue($project, $true)
    foreach ($name in @('MyExcelDegree2018','MyExcelDegreeSmall2018')) {
        $type = $assembly.GetType('XRDataProcess.' + $name, $true)
        $mileType = $assembly.GetType('XRDataProcess.MilePartD', $true)
        $listType = [Collections.Generic.List``1].MakeGenericType($mileType)
        $rows = [Activator]::CreateInstance($listType)
        foreach ($mile in @(12340.0,12340.1)) {
            $row = [Activator]::CreateInstance($mileType)
            $mileType.GetField('mile').SetValue($row,[double]$mile)
            $rows.Add($row)
        }
        $methodName = if ($name -eq 'MyExcelDegree2018') {'writeAutoTestXls_hightDataStandard'} else {'writeAutoTestXls_hightData2023'}
        $file = Join-Path $directory ($name + '.txt')
        $method = $type.GetMethod($methodName, $flags)
        $arguments = New-Object object[] 6
        $arguments[0] = [string]$file
        $arguments[1] = $rows.PSObject.BaseObject
        $arguments[2] = [double[]]@(1.234)
        $arguments[3] = [double[]]@(-2.3451)
        $arguments[4] = [double[]]@(36.0)
        $arguments[5] = $project.PSObject.BaseObject
        $method.Invoke($null, $arguments) | Out-Null
        Check ([IO.File]::ReadAllLines($file)[1]) '12.3400,1.23,-2.35,10.00'
        $arguments[3] = $null
        $method.Invoke($null, $arguments) | Out-Null
        Check ([IO.File]::ReadAllLines($file)[1]) '12.3400,1.23,,10.00'
        $mileType = $assembly.GetType('XRDataProcess.MilePart', $true)
        $listType = [Collections.Generic.List``1].MakeGenericType($mileType)
        $segments = [Activator]::CreateInstance($listType)
        foreach ($mile in @(12340,12341,12351)) {
            $row = [Activator]::CreateInstance($mileType)
            $mileType.GetField('mile').SetValue($row,[int]$mile)
            $segments.Add($row)
        }
        $iriMethod = if ($name -eq 'MyExcelDegree2018') {'writeAutoTestXls_iri2024_Standard'} else {'writeAutoTestXls_iri2023'}
        $arguments[1] = $project.PSObject.BaseObject
        $arguments[2] = $segments.PSObject.BaseObject
        $arguments[3] = [double[]]@(1.234,1.234)
        $arguments[4] = [double[]]@(2.345,2.345)
        $arguments[5] = [double[]]@(36.0,36.0)
        $type.GetMethod($iriMethod,$flags).Invoke($null,$arguments) | Out-Null
        $lines = [IO.File]::ReadAllLines($file)
        Check $lines[1] '12.34,1.23,2.35,2.35,10.00'
        Check $lines[2] '12.341,1.23,2.35,2.35,10.00'
    }
    $otherStandard = [Enum]::GetValues($standardField.FieldType) | Where-Object { $_ -ne $standard } | Select-Object -First 1
    $standardField.SetValue($settings, $otherStandard.PSObject.BaseObject)
    Check ($format.GetMethod('StandardMileage', $flags).Invoke($null, @([double]12.34,3))) '12.340'
    Check ($format.GetMethod('StandardHeight', $flags).Invoke($null, @([double]1.234))) '1.234'
    'PASS: mileage, other-standard isolation, big/small LP dual/single height and IRI row output'
}
finally {
    # 只清理本次创建的合成输出目录。
    Get-ChildItem -LiteralPath $directory -File | ForEach-Object { Remove-Item -LiteralPath $_.FullName }
    Remove-Item -LiteralPath $directory
}
