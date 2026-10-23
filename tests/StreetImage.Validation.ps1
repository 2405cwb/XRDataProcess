$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$workspace = Split-Path $PSScriptRoot -Parent
$output = Join-Path $workspace 'Output'
$validation = Join-Path $PSScriptRoot 'StreetImageValidation'
$exe = Join-Path $validation 'bin/内业数据处理软件.exe'
$customer = 'D:\job\测试数据\等级公路2018数据\XC27211221_红德线_上行_2_辽宁省_铁岭市_铁岭经济技术开发区_20251027_153626'
$flags = [Reflection.BindingFlags]'Public,NonPublic,Static,Instance'
[Windows.Forms.Application].GetField('startupPath', $flags).SetValue($null, $output)
[Windows.Forms.Application].GetField('executablePath', $flags).SetValue($null, (Join-Path $output '内业数据处理软件.exe'))
$a = [Reflection.Assembly]::LoadFrom($exe)
$settingsType = $a.GetType('XRDataProcess.XRSetting', $true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($settingsType)
$settingsType.GetField('singleInstance', $flags).SetValue($null, $settings)
$dt = $a.GetType('XRDataProcess.DiseaseTypes', $true)
$dict = New-Object 'Collections.Generic.Dictionary[string,int]'
foreach ($name in @('边坡坍塌.重','防护设施缺损.轻','test')) { $dict.Add($name, $dict.Count) }
foreach ($name in @('streetdisIdx','roadbeddisIdx')) { $dt.GetField($name, $flags).SetValue($null, $dict) }
$rt = $a.GetType('XRDataProcess.StreetDisRecord', $true)
$listType = [Collections.Generic.List``1].MakeGenericType($rt)
$global = $a.GetType('XRDataProcess.GlobalExcel', $true)
$loader = $global.GetMethod('LoadStreetRecInfo', $flags)
$file = Join-Path $customer 'StreetImg/Camera0/Image_0000/025_154204557.jpg.rbd'
$file = [IO.Path]::GetFullPath($file)
$source = $file.Substring(0, $file.Length - 4)
$records = [Activator]::CreateInstance($listType)
$arguments = [object[]]@([string]$file, $records.PSObject.BaseObject, [double]7007, [int]1)
$loader.Invoke($null, $arguments) | Out-Null
$record = $arguments[1][0]
$script:checks = 0
function Check($actual, $expected) {
    if ($actual -cne $expected) { throw "Check=$script:checks Caller=$($MyInvocation.ScriptLineNumber) Actual=$actual Expected=$expected" }
    $script:checks++
}
Check $record._nmile 7014
Check $record.SourceImagePath $source
Check $record.SignRect.X 1041
Check $record.SignRect.Y 966
Check $record.SignRect.Width 304
Check $record.SignRect.Height 253
Check ($record.ToString()) ([IO.File]::ReadAllText($file).Trim())
$originalMile = [int](([IO.File]::ReadAllLines((Join-Path $customer 'StreetImg/Camera0/Street2Mile.txt')) | Where-Object { $_.Contains('025_154204557.jpg') }) -split '\s+')[0]
$types = @('MyExcelDegree2018','MyExcelDegreeSmall2018','MyExcelVillageDegree','MyExcelVillageDegreeSmall')
foreach ($name in $types) {
    $type = $a.GetType('XRDataProcess.' + $name, $true)
    $resolver = $type.GetMethod('getStreetPcitureFilePath', $flags)
    Check ($resolver.Invoke($null, [object[]]@([string]$customer, 7014, 0, [string]$source))) $source
    Check ($resolver.Invoke($null, [object[]]@([string]$customer, $originalMile, 0, $null))) $source
    foreach ($side in @(0,1)) {
        $map = Join-Path $customer ('StreetImg/Camera' + $side + '/Street2Mile.txt')
        $line = [IO.File]::ReadAllLines($map)[0] -split '\s+'
        $expected = Join-Path (Split-Path $map) $line[-1].TrimStart('\')
        Check ($resolver.Invoke($null, [object[]]@([string]$customer, [int]$line[0], $side, $null))) $expected
        Check ($resolver.Invoke($null, [object[]]@([string]$customer, 7014, $side, [string]$expected))) $expected
    }
    foreach ($missing in @($null, ($source + '.missing'))) {
        $failed = $false
        try { $resolver.Invoke($null, [object[]]@([string]$customer, 7014, 0, $(if($missing){[string]$missing}else{$null}))) | Out-Null }
        catch {
            $errorObject = $_.Exception.GetBaseException()
            Check ($errorObject -is [NullReferenceException]) $false
            Check ($errorObject.Message.Contains('K7+014')) $true
            Check ($errorObject.Message.Contains($(if ($missing) {$missing} else {'Street2Mile.txt'}))) $true
            $failed = $true
        }
        Check $failed $true
    }
}
$projectType = $a.GetType('XRDataProcess.ProjectInfo', $true)
$project = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($projectType)
$fields = @{_PrjPath=$customer;_Direction=1;_IsDStreet=$true;_RoadCode='X002';_RoadNum='X002';_RoadName='红德线';_StreetImgDis_Left=20;_StreetImgDis_Right=20}
foreach ($name in $fields.Keys) {
    $field = $projectType.GetField($name, $flags)
    $field.SetValue($project, [Convert]::ChangeType($fields[$name], $field.FieldType))
}
$type = $a.GetType('XRDataProcess.MyExcelDegree2018', $true)
$type.GetMethod('InitStreetData', $flags).Invoke($null, [object[]]@($project, [IO.DirectoryInfo]$customer)) | Out-Null
$reports = Join-Path $validation 'reports'
[IO.Directory]::CreateDirectory($reports) | Out-Null
$excel = New-Object -ComObject Excel.Application
$excel.Visible = $false
$excel.DisplayAlerts = $false
try {
    $type.GetMethod('OutputStreetAllDis', $flags).Invoke($null, [object[]]@($excel.PSObject.BaseObject, [string]$reports, $project, [IO.DirectoryInfo]$customer)) | Out-Null
    $bookPath = Join-Path $reports ((Split-Path $customer -Leaf) + '_景观病害明细表.xlsx')
    $book = $excel.Workbooks.Open($bookPath, 0, $true)
    try {
        $sheet = $book.Worksheets.Item(1)
        $found = $false
        for ($row=2; $row -le $sheet.UsedRange.Rows.Count; $row++) {
            if ($sheet.Cells.Item($row, 4).Value2 -eq 7014) { $found = $true }
        }
        Check $found $true
    } finally { $book.Close($false) }
    $image = Join-Path $reports 'X002/0/025_154204557.jpg'
    Check ([IO.File]::Exists($image)) $true
    $grouped = $type.GetField('curProjectStreetDic', $flags).GetValue($null)
    $found = $false
    foreach ($key in $grouped.Keys) {
        if ($key.Item1 -eq $source) {
            Check $grouped[$key][0].Mile 7014
            Check $grouped[$key][0].Rect.X 1041
            $found = $true
        }
    }
    Check $found $true
    # 仅在内存中追加一条测试病害，验证同一原图上的多项病害不会丢失。
    $clone = [Activator]::CreateInstance($rt, [object[]]@($record.ToString().Replace('K0007+014','K0007+015'), [int]7007, [int]1))
    $clone.SourceImagePath = $source
    $type.GetField('_StreetDisRecord_RoadBed', $flags).GetValue($null).Add($clone)
    $type.GetMethod('OutputStreetAllDis', $flags).Invoke($null, [object[]]@($excel.PSObject.BaseObject, [string]$reports, $project, [IO.DirectoryInfo]$customer)) | Out-Null
    $grouped = $type.GetField('curProjectStreetDic', $flags).GetValue($null)
    foreach ($key in $grouped.Keys) {
        if ($key.Item1 -eq $source) {
            Check $grouped[$key].Count 2
            Check $grouped[$key][0].Mile 7014
            Check $grouped[$key][1].Mile 7015
        }
    }
    Check ([IO.File]::Exists($image)) $true
    "PASS: $script:checks checks; actual Excel=$bookPath; annotated image=$image"
} finally {
    foreach ($book in @($excel.Workbooks)) { $book.Close($false) }
    $excel.Quit()
    [Runtime.InteropServices.Marshal]::FinalReleaseComObject($excel) | Out-Null
}
