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

# 从旧的多区间设置打开实际报表窗口；江西十项必须选中 10，普通报表仍可改。
SetField $settings 'IsExcel' ([bool[]]::new(32))
SetField $settings 'LenExcel' ([string[]](@('100,1000') * 32))
$formType = TypeOf '导出路面报表区间'
foreach ($case in @(@('DegreeRoad2018',21,6,0),@('DegreeRoad2018',21,6,1),@('RuralRoadlowLevel',13,4),@('DegreeRoad2018',19,2))) {
    SetField $settings 'ParmStyle' ([Enum]::Parse($settingType.GetField('ParmStyle').FieldType,$case[0]))
    SetField $settings 'ExcelType' $case[1]
    SetField $settings 'SelectDrawDis' ([int]$case[3])
    $form = [Activator]::CreateInstance($formType,[object[]]@(1,$null))
    try {
        $form.Show()
        $panel = $formType.GetField('tableLayoutPanel1',$flags).GetValue($form)
        $combos = @($panel.Controls | Where-Object { $_ -is [Windows.Forms.ComboBox] -and [int]$_.Tag -ge 0 -and $_.Visible })
        if ($combos.Count -ne $case[2]) { throw "可见区间数不符：$($case[0]) $($combos.Count)" }
        foreach ($c in $combos) {
            if ($case[1] -eq 19) {
                if (!$c.Enabled -or $c.Text -ne '100,1000') { throw '普通报表区间受影响' }
            } elseif ($c.Enabled -or $c.SelectedItem -ne '10') { throw "未锁定10米：$($c.Name)" }
        }
    } finally { $form.Dispose() }
}
SetField $settings 'ParmStyle' ([Enum]::Parse($settingType.GetField('ParmStyle').FieldType,'RuralRoadlowLevel'))
'PASS: 江西大框、小框和农村路区间均可见、选中10且禁用，普通报表保留原区间'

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
                $expected = [ordered]@{D6=0.910; E6=0.920; F6=4.875; G6=0.321; H6=0.203; I6=0.625; J6=0.15; K6=3.2; L6=(100.0*(0.321+0.202600359*0.8+4.875+0.625+0.15*0.2)/32); F5=0; G5=0; L5=0; F7=0; G7=0; L7=0}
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
        # 水泥列序按模板取名，轻度裂缝不进入重度列。
        foreach ($part in $parts) { SetField $part 'roadtype' 1 }
        [IO.File]::WriteAllLines((Join-Path $temp 'RoadTypeInfo.txt'),@('0.930-0.900km水泥路面'))
        function CheckSurface($reportType,$method,$rows,$expected,$surface="水泥") {
            $marks = [Array]::CreateInstance($diseaseType,$rows.Count)
            for ($n=0;$n -lt $rows.Count;$n++) {
                $m = [Activator]::CreateInstance($diseaseType)
                SetField $m 'RoadType' $surface; SetField $m 'm_mile' 919
                SetField $m 'RoadDisType' $rows[$n][0]; SetField $m 'Area' $rows[$n][1]
                SetField $m 'realwidth' $rows[$n][2]; SetField $m 'realheight' $rows[$n][3]
                $marks.SetValue($m,$n)
            }
            $reportType.GetField('_RoadDisList',$flags).SetValue($null,$marks)
            $reportType.GetField('_RoadPart',$flags).SetValue($null,$parts.PSObject.BaseObject)
            $dest=[IO.Directory]::CreateDirectory((Join-Path $temp $method))
            $reportType.GetMethod($method).Invoke($null,[object[]]@($excel.PSObject.BaseObject,$dest.FullName,$project,([IO.DirectoryInfo]::new($temp)),$config))
            $book=$excel.Workbooks.Open((Get-ChildItem $dest.FullName -Filter '*.xlsx').FullName)
            try {
                foreach ($e in $expected.GetEnumerator()) {
                    $v=$book.Sheets.Item(1).Range($e.Key).Value2
                    if ($null -eq $v -or $v -ne $e.Value) { throw "$method $($e.Key): expected $($e.Value), got $v" }
                }
            } finally { $book.Close($false) }
        }
        CheckSurface $report '江西农村路水泥病害' @(@('破碎板',1,0,0),@('裂缝.轻',8,0,0),@('裂缝.重',2,0,0),@('错台',3,0,0),@('拱起',4,0,0),@('坑洞',5,0,0),@('露骨',6,0,0)) @{F6=1;G6=2;H6=3;I6=4;J6=5;K6=6}
        foreach ($part in $parts) { SetField $part 'roadtype' 2 }
        [IO.File]::WriteAllLines((Join-Path $temp 'RoadTypeInfo.txt'),@('0.930-0.900km砂石路面'))
        CheckSurface $report '江西农村路砂石病害' @(@('坑槽',1,0,0),@('沉陷',2,0,0),@('车辙',3,0,0),@('波浪搓板',4,0,0)) @{D6=0.910;E6=0.920;F6=1;G6=2;H6=3;I6=4;J6=3.2;K6=31.25;K5=0;K7=0} '砂石'
        foreach ($part in $parts) { SetField $part 'roadtype' 1 }
        [IO.File]::WriteAllLines((Join-Path $temp 'RoadTypeInfo.txt'),@('0.930-0.900km水泥路面'))
        SetField $settings 'ParmStyle' ([Enum]::Parse($settingType.GetField('ParmStyle').FieldType,'DegreeRoad2018'))
        $types.GetMethod('LoadRoadDisParm').Invoke($null,@())
        $high=TypeOf 'MyExcelDegree2018'
        $high.GetMethod('LoadXlsParm').Invoke($null,@())
        # 原面积合计 8，长边合计 5；DR 应用原面积，不能跟着明细变。
        CheckSurface $high '江西公路水泥病害' @(@('唧泥',4,2,1),@('唧泥',4,1,3)) @{N2='唧泥(m)';N5=0;N6=5;N7=0;S6=25}
        foreach ($name in '_LIRIMeanVal','_RIRIMeanVal','_LRutMeanVal','_RRutMeanVal','_LMPDMeanVal','_RMPDMeanVal','_CMPDMeanVal') {
            $high.GetField($name,$flags).SetValue($null,[double[]]@(1.2,1.2,1.2))
        }
        $report.GetField('_LIRIMeanVal',$flags).SetValue($null,[double[]]@(1.2,1.2,1.2))
        $high.GetField('_PBIVal',$flags).SetValue($null,[int[][]]@(@(0,1,2,3),@(0,1,2,3),@(0,1,2,3)))
        foreach ($method in '江西磨耗','江西跳车','江西车辙','江西平整度','江西农村路平整度') {
            $dest=[IO.Directory]::CreateDirectory((Join-Path $temp $method))
            $arguments=[object[]]@($excel.PSObject.BaseObject,$dest.FullName,$project,$dest)
            if ($method -eq '江西农村路平整度') {
                $report.GetMethod($method).Invoke($null,($arguments+@($config)))
            } else {
                [IO.Directory]::CreateDirectory((Join-Path $dest.FullName 'IRIMTD/DAQ1')) | Out-Null
                $high.GetMethod($method).Invoke($null,$arguments)
            }
            $book=$excel.Workbooks.Open((Get-ChildItem $dest.FullName -Filter '*.xlsx').FullName)
            try {
                $sheet=$book.Sheets.Item(1)
                if ($sheet.Name -cne 'Sheet0') { throw "$method : $($sheet.Name)" }
                if ($method -like '*平整度') {
                    $left=if ($method -eq '江西平整度') {0} else {1.2}
                    if ([double]$sheet.Range('F3').Value2 -ne $left -or [double]$sheet.Range('G3').Value2 -ne (1.2-$left) -or [double]$sheet.Range('H3').Value2 -ne 1.2) { throw "$method 单侧列值错误" }
                }
            } finally { $book.Close($false) }
        }
        # 大框的 8 平方米唧泥仍留在内存；小框必须只使用自己的标注和指标。
        SetField $settings 'SelectDrawDis' 1
        SetField $settings 'ExcelType' 21
        SetField $config 'PartWidthNum' 32
        $types.GetMethod('LoadAutoDectRoadDisParm').Invoke($null,@())
        $small=TypeOf 'MyExcelDegreeSmall2018'
        $small.GetMethod('LoadXlsParm').Invoke($null,@())
        $small.GetField('_RoadPart',$flags).SetValue($null,$parts.PSObject.BaseObject)
        SetField $config 'PartHeightNum' 20
        SetField $project '_RoadGrade' '四级公路'
        SetField $project '_StartMile' 930
        SetField $project '_EndMile' 900
        SetField $project '_EndDmi' 30
        $singleType=TypeOf 'SingleProject'
        $single=[Runtime.Serialization.FormatterServices]::GetUninitializedObject($singleType)
        SetField $single '_Setting' $settings
        SetField $single '_ProjectInfo' $project
        SetField $single '_DataDir' ([IO.DirectoryInfo]::new($temp))
        $camera=[IO.Directory]::CreateDirectory((Join-Path $temp 'RoadImg\Camera0'))
        [IO.File]::WriteAllLines((Join-Path $camera.FullName 'Road2Mile.txt'),@('920 \001.jpg'))
        foreach ($name in '_LIRIMeanVal','_RIRIMeanVal','_LRutMeanVal','_RRutMeanVal','_LMPDMeanVal','_RMPDMeanVal','_CMPDMeanVal') {
            $small.GetField($name,$flags).SetValue($null,[double[]]@(2.4,2.5,2.6))
        }
        $small.GetField('_PBIVal',$flags).SetValue($null,[int[][]]@(@(0,4,5,6),@(0,1,2,3),@(0,1,2,3)))
        foreach ($idx in 0..5) {
            $dest=[IO.Directory]::CreateDirectory((Join-Path $temp "small$idx"))
            if ($idx -lt 2) {
                $surface=@('沥青','水泥')[$idx]
                SetField $project '_RoadType' $idx
                $kinds=if ($idx -eq 0) { @('龟裂','坑槽') } else { @('唧泥','唧泥') }
                [IO.File]::WriteAllLines((Join-Path $camera.FullName '001.jpg_PartClass.txt'),
                    @("$($kinds[0]) 0 $surface 3-4-5","$($kinds[1]) 0 $surface 10-42"))
                $selected=[bool[]]::new(6)
                $selected[$idx]=$true
                $singleType.GetMethod('GenerateExcel_Degree2018_SmallRect',$flags).Invoke($single,
                    [object[]]@($excel.PSObject.BaseObject,$dest.FullName,$null,$selected))
            } else {
                $small.GetMethod('WriteJiangxi',$flags).Invoke($null,[object[]]@($idx,$excel.PSObject.BaseObject,$dest.FullName,$project,([IO.DirectoryInfo]::new($temp))))
            }
            $files=@(Get-ChildItem $dest.FullName -Filter '*.xlsx')
            if ($files.Count -ne 1) { throw "小框 $idx 文件数错误" }
            $book=$excel.Workbooks.Open($files[0].FullName)
            try {
                $sheet=$book.Sheets.Item(1)
                if ($sheet.Name -cne 'Sheet0') { throw "小框 $idx 页签错误" }
                $expected=@(@{F6=0.03;M6=0.02;S6=0.15625;S5=0;S7=0;D6=0.910;E6=0.920;R6=3.2},
                    @{N6=0.5;S6=1.5625;S5=0;S7=0},@{F3=2.4;G3=0;H3=2.4},
                    @{F3=2.4;G4=2.5;H5=2.6},@{F3=4;G3=5;H3=6},@{F3=2.4;G4=2.5;H5=2.6})[$idx]
                foreach ($e in $expected.GetEnumerator()) {
                    $v=$sheet.Range($e.Key).Value2
                    if ($null -eq $v -or [Math]::Abs([double]$v-$e.Value) -gt 1e-7) { throw "小框 $idx $($e.Key): expected $($e.Value), got $v" }
                }
            } finally { $book.Close($false) }
        }
        'PASS: 小框六表实际导出，桩号边界、唧泥长边、原面积DR和四项独立指标正确'
        'PASS: 五张指标表实际页签均为Sheet0，左右单侧IRI及代表值正确'
        'PASS: 江西沥青、水泥、砂石实际导出，病害列序、长边、区间和软件DR核对通过'
    } finally { $excel.Quit() }
} finally {
    $resolved = [IO.Path]::GetFullPath($temp)
    if ((Split-Path $resolved -Parent) -eq [IO.Path]::GetTempPath().TrimEnd('\') -and (Split-Path $resolved -Leaf) -like 'JiangxiDrTests-*') {
        Remove-Item -LiteralPath $resolved -Recurse -Force
    }
}
