param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$output = [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Exe))
$flags = [Reflection.BindingFlags]'Static,Instance,Public,NonPublic'
[Windows.Forms.Application].GetField('startupPath', $flags).SetValue($null, $output)
[Windows.Forms.Application].GetField('executablePath', $flags).SetValue($null, [IO.Path]::GetFullPath($Exe))
$a = [Reflection.Assembly]::LoadFrom([IO.Path]::GetFullPath($Exe))
$settingsType = $a.GetType('XRDataProcess.XRSetting', $true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($settingsType)
$settingsType.GetField('singleInstance', $flags).SetValue($null, $settings)
function SetValue($object, $name, $value) {
    $field = $object.GetType().GetField($name,$flags)
    if (!$field) { throw ('Missing field ' + $object.GetType().Name + '.' + $name) }
    if ($field.FieldType.IsPrimitive) { $value = [Convert]::ChangeType($value,$field.FieldType) }
    $field.SetValue($object,$value)
}
function Assert($ok, $message) { if (!$ok) { throw $message } }
$mode = $settingsType.GetField('gjStandardNew').FieldType
SetValue $settings 'gjStandardNew' ([Enum]::Parse($mode,'公路路面技术状况自动化检测规程'))
$style = $settingsType.GetField('ParmStyle').FieldType
SetValue $settings 'ParmStyle' ([Enum]::Parse($style,'RuralRoadlowLevel'))
SetValue $settings 'SelectDrawDis' 1
SetValue $settings 'ExcelType' 4
SetValue $settings 'banMarkSign' $true
$types = $a.GetType('XRDataProcess.RoadDiseaseTypes', $true)
$types.GetMethod('LoadAutoDectRoadDisParm').Invoke($null,@()) | Out-Null
$report = $a.GetType('XRDataProcess.MyExcelVillageDegreeSmall', $true)
$report.GetMethod('LoadXlsParm').Invoke($null,@()) | Out-Null
$configType = $a.GetType('XRDataProcess.RoadConfig', $true)
$config = $configType.GetMethod('GetInstance').Invoke($null,@())
SetValue $config 'DetectWidth' ([double]3.2)
SetValue $config 'RealWidth' ([double]3.2)
SetValue $config 'RealHeight' ([double]2)
SetValue $config 'PartWidthNum' 32
SetValue $config 'PartHeightNum' 20
$diseaseType = $a.GetType('XRDataProcess.SmalRectDisease', $true)
$disease = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($diseaseType)
SetValue $disease 'Area' ([double]0.23)
SetValue $disease 'RoadType' '水泥'
SetValue $disease 'RoadDisType' '裂缝.重'
SetValue $disease 'm_mile' 1
$diseases = [Array]::CreateInstance($diseaseType,1)
$diseases.SetValue($disease,0)
$mileType = $a.GetType('XRDataProcess.MilePart',$true)
$list = [Activator]::CreateInstance([Collections.Generic.List``1].MakeGenericType($mileType))
foreach($m in @(0,10)) {
    $item = [Activator]::CreateInstance($mileType)
    SetValue $item 'mile' $m
    SetValue $item 'roadtype' 1
    $list.Add($item)
}
$projectType = $a.GetType('XRDataProcess.ProjectInfo',$true)
$project = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($projectType)
SetValue $project '_Direction' 1
$temp = Join-Path ([IO.Path]::GetTempPath()) ('GjExportTests-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($temp) | Out-Null
try {
    $writer = $report.GetMethod('WriteDis_Damage2Xls_gj2024_AnHui',$flags)
    $args = [object[]]@([string](Join-Path $temp 'result.txt'),$project.PSObject.BaseObject,[IO.DirectoryInfo]$temp,$list.PSObject.BaseObject,$diseases.PSObject.BaseObject,1,[double]0,[double]0.01)
    $writer.Invoke($null,$args) | Out-Null
    $row = ([IO.File]::ReadAllLines($args[0])[1]).Split(',')
    Assert ($row[4] -eq '1.84') ('Calculated area expected 1.84, got ' + $row[4])
    Assert ($row[2] -eq '5.75') ('DR must remain 5.75, got ' + $row[2])
    Assert ($disease.Area -eq 0.23) 'Raw disease area was mutated'
    $writer.Invoke($null,$args) | Out-Null
    Assert (([IO.File]::ReadAllLines($args[0])[1]).Split(',')[4] -eq '1.84') 'Repeated export multiplied twice'
    $helper = $a.GetType('XRDataProcess.GjDiseaseArea',$true).GetMethod('Calculated',$flags)
    $roadType = $a.GetType('XRDataProcess.RoadDiseaseType',$true)
    foreach($weight in @(0,0.2,1,1.6,2,8)) {
        $t = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($roadType)
        SetValue $t 'totalarea' ([double]0.23)
        SetValue $t 'weight' ([double]$weight)
        $value = $helper.Invoke($null,@($t))
        Assert ([Math]::Abs($value - 0.23*$weight) -lt 0.000001) 'Weight conversion failed'
        Assert ($t.totalarea -eq 0.23) 'Accumulated area was mutated'
    }
    foreach ($roadKind in @(0,1,2)) {
        $configured = $types.GetField('roaddis',$flags).GetValue($null)[$roadKind]
        $samples = [Array]::CreateInstance($diseaseType,$configured.Length)
        $sum = 0.0
        for ($i=0; $i -lt $configured.Length; $i++) {
            $sample = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($diseaseType)
            SetValue $sample 'Area' ([double]0.23)
            SetValue $sample 'RoadType' $configured[$i].roadtype
            SetValue $sample 'RoadDisType' $configured[$i].disname
            SetValue $sample 'm_mile' 1
            $samples.SetValue($sample,$i)
            $sum += 0.23 * $configured[$i].weight
        }
        foreach ($segment in $list) { SetValue $segment 'roadtype' $roadKind }
        $arguments = [object[]]@([string](Join-Path $temp ('all-' + $roadKind + '.txt')),$project.PSObject.BaseObject,[IO.DirectoryInfo]$temp,$list.PSObject.BaseObject,$samples,$roadKind,[double]0,[double]0.01)
        $writer.Invoke($null,$arguments) | Out-Null
        $columns = ([IO.File]::ReadAllLines($arguments[0])[1]).Split(',')
        $exportedSum = 0.0
        foreach ($column in $columns[3..($columns.Length-1)]) { $exportedSum += [double]$column }
        Assert ([Math]::Abs($exportedSum-$sum) -lt 0.011) ('All categories weighted area failed for road ' + $roadKind)
        Assert ($columns[2] -eq (100*$sum/32).ToString('f2')) 'DR changed during weighted export'
    }
    foreach ($segment in $list) { SetValue $segment 'roadtype' 1 }
    # 缺失 IRI 时在生成目录前失败，并恢复全局设置。
    $singleType = $a.GetType('XRDataProcess.SingleProject',$true)
    $single = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($singleType)
    SetValue $single '_Setting' $settings
    SetValue $single '_ProjectInfo' $project
    SetValue $single '_DataDir' ([IO.DirectoryInfo]$temp)
    $selection = New-Object 'Collections.Generic.HashSet[string]'
    $selection.Add('IRI') | Out-Null
    SetValue $settings 'zcSplit' $true
    SetValue $settings 'hefeiOutExcel2' $true
    $failed = $false
    try { $singleType.GetMethod('ExportSelectedGj',$flags).Invoke($single,@([string]$temp,'C078422823A',$selection.PSObject.BaseObject)) | Out-Null }
    catch { $failed = $_.Exception.ToString().Contains('IRI') }
    Assert $failed 'Missing selected source must fail'
    Assert (!(Test-Path (Join-Path $temp 'IRI'))) 'Missing source created output directory'
    Assert ($settings.ExcelType -eq 4 -and $settings.banMarkSign) 'Global options not restored'
    Assert ($settings.zcSplit -and $settings.hefeiOutExcel2) 'Asset options not restored after failure'
    # 只导出 DR：不存在 IRIMTD/车辙/GPS，仍应能生成病害成果。
    SetValue $project '_StartMile' 0
    SetValue $project '_EndMile' 10
    SetValue $project '_EndDmi' 10
    SetValue $project '_RoadGrade' '四级公路'
    SetValue $project '_RoadType' 1
    SetValue $project '_PrjPath' $temp
    SetValue $project '_RoadCode' 'C078422823'
    SetValue $project '_RoadImgDis' 2
    SetValue $project '_DataDate' '20230424'
    SetValue $project '_DataTime' '161550'
    [IO.File]::WriteAllLines((Join-Path $temp 'RoadTypeInfo.txt'),@('0-0.01km 水泥'))
    [IO.File]::WriteAllLines((Join-Path $temp 'Dmi2Mile.txt'),@('0 0','10 10'))
    $road = Join-Path $temp 'RoadImg/Camera0/Image_0000'
    [IO.Directory]::CreateDirectory($road) | Out-Null
    [IO.File]::WriteAllLines((Join-Path $temp 'RoadImg/Camera0/Road2Mile.txt'),@('0 \Image_0000\000.jpg'))
    [IO.File]::WriteAllLines((Join-Path $road '000.jpg_PartClass.txt'),@('裂缝.重 桩号:K0+000 水泥 301-302-304-307-303-305-306-308-311-309-310-313-315-316-317-312-314-318-319-320-321-322-323-'))
    $selection.Clear(); $selection.Add('DR') | Out-Null
    $destination = Join-Path $temp 'selected'
    $singleType.GetMethod('ExportSelectedGj',$flags).Invoke($single,@([string]$destination,'C078422823A',$selection.PSObject.BaseObject)) | Out-Null
    Assert ((Get-ChildItem $destination -Directory).Count -eq 1) 'Unchecked output directories created'
    $file = Get-ChildItem (Join-Path $destination 'DR') -File | Select-Object -First 1
    $row = ([IO.File]::ReadAllLines($file.FullName)[1]).Split(',')
    Assert ($row[4] -eq '1.84' -and $row[2] -eq '5.75') ('DR-only export failed: ' + ($row -join ','))
    Assert ($settings.zcSplit -and $settings.hefeiOutExcel2) 'Asset options not restored after successful export'
    foreach ($asset in @($false, $true)) {
        foreach ($template in @($false, $true)) {
            SetValue $settings 'zcSplit' $asset
            SetValue $settings 'hefeiOutExcel2' $template
            $target = Join-Path $temp ('isolated-' + $asset + '-' + $template)
            $singleType.GetMethod('ExportSelectedGj',$flags).Invoke($single,@([string]$target,'C078422823A',$selection.PSObject.BaseObject)) | Out-Null
            $actual = Get-ChildItem (Join-Path $target 'DR') -File | Select-Object -First 1
            Assert ([IO.File]::ReadAllText($actual.FullName) -eq [IO.File]::ReadAllText($file.FullName)) 'Asset report settings changed national conversion data'
            Assert ($settings.zcSplit -eq $asset -and $settings.hefeiOutExcel2 -eq $template) 'Report settings leaked after conversion'
        }
    }
    SetValue $settings 'zcSplit' $false
    SetValue $settings 'hefeiOutExcel2' $false
    # 显式选择资产分段时，必须真正使用资产区间，而不是忽略下拉框。
    $assetService = $a.GetType('XRDataProcess.AssetLedgerService',$true)
    $assetService.GetField('StorageOverride',$flags).SetValue($null,(Join-Path $temp 'asset-library'))
    [Reflection.Assembly]::LoadFrom((Join-Path $output 'Newtonsoft.Json.dll')) | Out-Null
    $source = Join-Path $temp 'asset-source.txt'
    [IO.File]::WriteAllText($source,'isolated test asset source')
    $json = @{Source=$source;Records=@(
        @{RoadCode='C078422823';Start=0;End=6;Grade='四级公路';Material='水泥';Width=8.0;Location='row 2'},
        @{RoadCode='C078422823';Start=6;End=10;Grade='四级公路';Material='水泥';Width=2.0;Location='row 3'}
    )} | ConvertTo-Json -Depth 5
    $ledger = [Newtonsoft.Json.JsonConvert]::DeserializeObject($json,$a.GetType('XRDataProcess.AssetLedger',$true))
    $projects = [Array]::CreateInstance($project.GetType(),1); $projects.SetValue($project,0)
    $map = New-Object 'double[,]' 2,2
    $map[0,0]=0; $map[0,1]=0; $map[1,0]=10; $map[1,1]=10
    SetValue $project '_DmiMileLen' 2
    SetValue $project '_DmiMile' $map
    SetValue $project '_D2MScale' ([double[]]@(1,1))
    $assetService.GetMethod('SaveAndBind',$flags).Invoke($null,@($ledger,$projects)) | Out-Null
    $target = Join-Path $temp 'explicit-assets'
    $singleType.GetMethod('ExportSelectedGjWithSegmentation',$flags).Invoke($single,@([string]$target,'C078422823A',$selection.PSObject.BaseObject,$true)) | Out-Null
    $actual = Get-ChildItem (Join-Path $target 'DR') -File | Select-Object -First 1
    Assert ([IO.File]::ReadAllLines($actual.FullName).Length -eq 3) 'Explicit asset selection did not produce two asset intervals'
    Assert (!$settings.zcSplit -and !$settings.hefeiOutExcel2) 'Explicit asset selection changed saved report settings'
    $formType = $a.GetType('XRDataProcess.toolForms.gjModelSelectForm',$true)
    $form = [Activator]::CreateInstance($formType)
    try {
        $form.Show()
        [Windows.Forms.Application]::DoEvents()
        $checks = $formType.GetField('outputChecks',$flags).GetValue($form)
        $segmentation = $formType.GetField('segmentation',$flags).GetValue($form)
        Assert ($segmentation.SelectedIndex -eq 0 -and !$form.UsesAssetSegmentation) 'National conversion must default to independent standard intervals'
        $segmentation.SelectedIndex = 1
        Assert $form.UsesAssetSegmentation 'Asset segmentation dropdown not connected'
        $segmentation.SelectedIndex = 0
        Assert (@($checks.Values | Where-Object {$_.Visible}).Count -eq 4) 'Rural output options incorrect'
        $combo = $formType.GetField('comboBoxEdit1',$flags).GetValue($form)
        Assert ($combo.Properties.Items.Count -eq 2) 'Rural 2026 mode should not be offered'
        foreach ($box in $checks.Values | Where-Object {$_.Visible}) {
            Assert ($box.Width -gt 180 -and $box.Height -gt 28) 'Output checkbox clipped'
        }
        $image = New-Object Drawing.Bitmap $form.Width,$form.Height
        try {
            $form.DrawToBitmap($image,(New-Object Drawing.Rectangle 0,0,$form.Width,$form.Height))
            $image.Save((Join-Path ([IO.Path]::GetTempPath()) 'xr-gj-ui.png'))
        } finally { $image.Dispose() }
        SetValue $settings 'ParmStyle' ([Enum]::Parse($style,'DegreeRoad2018'))
        $formType.GetMethod('RefreshOutputOptions',$flags).Invoke($form,@()) | Out-Null
        Assert (@($checks.Values | Where-Object {$_.Visible}).Count -eq 9) 'Degree-road output options incorrect'
        $combo.Properties.Items.Add('农养国省道路况检测数据提交格式_2026年') | Out-Null
        $combo.SelectedIndex = 2
        Assert (@($checks.Values | Where-Object {$_.Visible}).Count -eq 4) '2026 output options incorrect'
    } finally { $form.Close(); $form.Dispose() }
    $types.GetMethod('LoadAutoDectRoadDisParm').Invoke($null,@()) | Out-Null
    $degreeReport = $a.GetType('XRDataProcess.MyExcelDegreeSmall2018',$true)
    $degreeReport.GetMethod('LoadXlsParm').Invoke($null,@()) | Out-Null
    $degreeWriter = $degreeReport.GetMethod('WriteDis_Damage2Xls_gj2023',$flags)
    foreach ($roadKind in @(0,1)) {
        $configured = $types.GetField('roaddis',$flags).GetValue($null)[$roadKind]
        $samples = [Array]::CreateInstance($diseaseType,$configured.Length)
        $sum = 0.0
        for ($i=0; $i -lt $configured.Length; $i++) {
            $sample = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($diseaseType)
            SetValue $sample 'Area' ([double]0.2)
            SetValue $sample 'RoadType' $configured[$i].roadtype
            SetValue $sample 'RoadDisType' $configured[$i].disname
            SetValue $sample 'm_mile' 1
            $samples.SetValue($sample,$i)
            $sum += 0.2 * $configured[$i].weight
        }
        foreach ($segment in $list) { SetValue $segment 'roadtype' $roadKind }
        $arguments = [object[]]@([string](Join-Path $temp ('degree-' + $roadKind + '.txt')),$project.PSObject.BaseObject,[IO.DirectoryInfo]$temp,$list.PSObject.BaseObject,$samples,$roadKind,[double]0,[double]0.01)
        $degreeWriter.Invoke($null,$arguments) | Out-Null
        $columns = ([IO.File]::ReadAllLines($arguments[0])[1]).Split(',')
        $exportedSum = 0.0
        foreach ($column in $columns[3..($columns.Length-1)]) { $exportedSum += [double]$column }
        Assert ([Math]::Abs($exportedSum-$sum) -lt 0.011) 'Degree-road weighted/merged areas inconsistent'
    }
    'PASS: weighted area, unchanged DR/raw area, repeated export, missing selected source, settings restoration, DR-only export without IRI/RUT/GPS'
}
finally {
    # 只删除本次测试创建且已验证位于临时目录下的目录。
    $root = [IO.Path]::GetFullPath($temp)
    Assert ($root.StartsWith([IO.Path]::GetTempPath()) -and ([IO.Path]::GetFileName($root)).StartsWith('GjExportTests-')) 'Unsafe cleanup path'
    Remove-Item -LiteralPath $root -Recurse -Force
}
