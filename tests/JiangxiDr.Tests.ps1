param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -TypeDefinition 'public static class JiangxiExcelOwner { [System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint process); }'
$exePath = (Get-Item -LiteralPath $Exe).FullName
$flags = [Reflection.BindingFlags]'Public,NonPublic,Static,Instance'
[Windows.Forms.Application].GetField('startupPath',$flags).SetValue($null,[IO.Path]::GetDirectoryName($exePath))
[Windows.Forms.Application].GetField('executablePath',$flags).SetValue($null,$exePath)
$app = [Reflection.Assembly]::LoadFrom($exePath)
function TypeOf($name) { $app.GetType("XRDataProcess.$name",$true) }
function SetField($o,$name,$value) { $field = $o.GetType().GetField($name,$flags); if ($field.FieldType.IsPrimitive) { $value = [Convert]::ChangeType($value,$field.FieldType) }; $field.SetValue($o,$value) }

$settingType = TypeOf 'XRSetting'
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($settingType)
$settingType.GetField('singleInstance',$flags).SetValue($null,$settings)
SetField $settings 'ParmStyle' ([Enum]::Parse($settingType.GetField('ParmStyle').FieldType,'RuralRoadlowLevel'))
$types = TypeOf 'RoadDiseaseTypes'
$types.GetMethod('LoadRoadDisParm').Invoke($null,@())
$report = TypeOf 'MyExcelVillageDegree'
$report.GetMethod('LoadXlsParm').Invoke($null,@())
$config = (TypeOf 'RoadConfig').GetMethod('GetInstance').Invoke($null,@())
SetField $config 'DetectWidth' ([double]3.2)

$project = [Runtime.Serialization.FormatterServices]::GetUninitializedObject((TypeOf 'ProjectInfo'))
SetField $project '_RoadCode' 'Y161360603'
SetField $project '_Direction' -1
SetField $project '_RoadNum' '1'
$partType = TypeOf 'MilePart'
$parts = [Activator]::CreateInstance([Collections.Generic.List``1].MakeGenericType($partType))
foreach ($mile in 930,920,910,900) {
    $part = [Activator]::CreateInstance($partType)
    SetField $part 'mile' $mile
    SetField $part 'roadtype' 0
    $parts.Add($part)
}
$report.GetField('_RoadPart',$flags).SetValue($null,$parts.PSObject.BaseObject)
$diseaseType = TypeOf 'Disease'
$marks = [ordered]@{
    '纵向裂缝.重' = 0.321
    '横向裂缝.重' = 0.202600359
    '纵向裂缝.轻' = 1.222
    '横向裂缝.轻' = 1.444
    '网裂' = 4.875
    '坑槽' = 0.625
    '松散' = 0.15
}
$diseases = [Array]::CreateInstance($diseaseType,$marks.Count)
$i=0
foreach ($entry in $marks.GetEnumerator()) {
    $d = [Activator]::CreateInstance($diseaseType)
    SetField $d 'm_mile' 919
    SetField $d 'RoadType' '沥青'
    SetField $d 'RoadDisType' $entry.Key
    SetField $d 'Area' ([double]$entry.Value)
    $diseases.SetValue($d,$i++)
}
$report.GetField('_RoadDisList',$flags).SetValue($null,$diseases)

$temp = Join-Path ([IO.Path]::GetTempPath()) ('JiangxiDrTests-'+[Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($temp) | Out-Null
try {
    [IO.File]::WriteAllLines((Join-Path $temp 'RoadTypeInfo.txt'),@('0.930-0.900km沥青路面'))
    $existing = @(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
    $excel = New-Object -ComObject Excel.Application
    [uint32]$owner=0
    [JiangxiExcelOwner]::GetWindowThreadProcessId([IntPtr][int]$excel.Hwnd,[ref]$owner) | Out-Null
    if (!$owner -or $owner -in $existing) { throw '未取得独立 Excel 实例。' }
    try {
        $excel.DisplayAlerts=$false
        $export = $report.GetMethod('江西农村路沥青病害')
        function CheckExport($case) {
            $dest = Join-Path $temp $case
            [IO.Directory]::CreateDirectory($dest) | Out-Null
            $export.Invoke($null,[object[]]@($excel.PSObject.BaseObject,[string]$dest,$project,([IO.DirectoryInfo]::new($temp)),$config))
            $file = Get-ChildItem -LiteralPath $dest -Filter '*.xlsx' | Select-Object -First 1
            if (!$file) { throw "未生成报表：$case" }
            $book = $excel.Workbooks.Open($file.FullName)
            try {
                $sheet = $book.Sheets.Item(1)
                $expected = [ordered]@{D6=0.910; E6=0.920; F6=0.321; G6=0.203; H6=4.875; I6=0.625; J6=0.15; K6=3.2; L6=(100.0*(0.321+0.202600359*0.8+4.875+0.625+0.15*0.2)/32); F5=0; G5=0; L5=0; F7=0; G7=0; L7=0}
                foreach ($entry in $expected.GetEnumerator()) {
                    $actual = $sheet.Range($entry.Key).Value2
                    if ($null -eq $actual -or [Math]::Abs([double]$actual-$entry.Value) -gt 0.0000001) {
                        throw "${case}: $($entry.Key) expected $($entry.Value), actual $actual"
                    }
                }
            } finally { $book.Close($false) }
        }
        CheckExport 'default-order'
        # 反转参数顺序，验证模板列不依赖参数文件的病害排列。
        $asphalt = $types.GetField('roaddis',$flags).GetValue($null)[0]
        $index = $types.GetField('DiseaseTypeDict',$flags).GetValue($null)[0]
        [Array]::Reverse($asphalt)
        foreach ($key in @($index.Keys)) { $index[$key] = $asphalt.Length - 1 - $index[$key] }
        CheckExport 'reordered'
        'PASS: 江西 10 m 沥青 DR 两种病害排序、轻重裂缝、其他面积列、空区间及 DR'
    } finally { $excel.Quit() }
} finally {
    $resolved = [IO.Path]::GetFullPath($temp)
    if ((Split-Path $resolved -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and (Split-Path $resolved -Leaf) -like 'JiangxiDrTests-*') {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
