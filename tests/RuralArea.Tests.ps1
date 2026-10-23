param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$flags = [Reflection.BindingFlags]'Public,NonPublic,Static,Instance'
$output = [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Exe))
[Windows.Forms.Application].GetField('startupPath',$flags).SetValue($null,$output)
[Windows.Forms.Application].GetField('executablePath',$flags).SetValue($null,[IO.Path]::GetFullPath($Exe))
$a = [Reflection.Assembly]::LoadFrom([IO.Path]::GetFullPath($Exe))
$st = $a.GetType('XRDataProcess.XRSetting',$true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($st)
$st.GetField('singleInstance',$flags).SetValue($null,$settings)
function SetField($o,$n,$v) {
    $f = $o.GetType().GetField($n,$flags)
    if ($f.FieldType.IsPrimitive) {$v=[Convert]::ChangeType($v,$f.FieldType)}
    $f.SetValue($o,$v)
}
function Assert($condition,$text) { if (!$condition) {throw $text} }
function Style($name) {SetField $settings 'ParmStyle' ([Enum]::Parse($st.GetField('ParmStyle').FieldType,$name))}
Style 'RuralRoadlowLevel'
$roadTypes = $a.GetType('XRDataProcess.RoadDiseaseTypes',$true)
$roadTypes.GetMethod('LoadAutoDectRoadDisParm').Invoke($null,@()) | Out-Null
$config = $a.GetType('XRDataProcess.RoadConfig',$true).GetMethod('GetInstance').Invoke($null,@())
SetField $config 'PartWidthNum' 50
SetField $config 'PartHeightNum' 20
SetField $config 'ImageWidth' 100
SetField $config 'ImageHeight' 100
SetField $config 'WidthScale' ([double]1)
SetField $config 'HeightScale' ([double]0.001)
SetField $config 'DetectWidth' ([double]3.2)
$smallType = $a.GetType('XRDataProcess.SmalRectDisease',$true)
$bigType = $a.GetType('XRDataProcess.Disease',$true)
$rule = $a.GetType('XRDataProcess.RuralDiseaseAreaRule',$true)
function MakeDisease($type,$name,$material,$area,$mile) {
    $d=[Activator]::CreateInstance($type)
    SetField $d 'Area' ([double]$area)
    SetField $d 'RoadType' $material
    SetField $d 'RoadDisType' $name
    SetField $d 'm_mile' $mile
    return $d
}
foreach($type in @($smallType,$bigType)) {
    $listType=[Collections.Generic.List``1].MakeGenericType($type)
    $filter=$rule.GetMethods($flags) | Where-Object {$_.Name -eq 'Filter' -and $_.GetParameters()[0].ParameterType -eq $listType}
    $cases = @(
        @{Data=,@('松散','沥青',19.99,0); Count=0},
        @{Data=,@('松散','沥青',20.0,0); Count=1},
        @{Data=@(@('松散','沥青',12.0,0),@('松散','沥青',8.0,3)); Count=2},
        @{Data=@(@('松散','沥青',12.0,0),@('松散','沥青',8.0,4)); Count=0},
        @{Data=@(@('松散','沥青',10.0,0),@('露骨','水泥',10.0,1)); Count=0},
        @{Data=@(@('松散','沥青',10.0,0),@('松散','水泥',10.0,1)); Count=0},
        @{Data=@(@('松散','沥青',8.0,6),@('松散','沥青',8.0,0),@('松散','沥青',4.0,3)); Count=3},
        @{Data=@(@('松散','沥青',6.666666666666667,0),@('松散','沥青',6.666666666666667,2),@('松散','沥青',6.666666666666667,4)); Count=3}
    )
    foreach($case in $cases) {
        $list=[Activator]::CreateInstance($listType)
        foreach($row in $case.Data) {$list.Add((MakeDisease $type $row[0] $row[1] $row[2] $row[3]))}
        $filtered=$filter.Invoke($null,(,$list.PSObject.BaseObject))
        Assert ($filtered.Count -eq $case.Count) ('Grouping failed ' + $type.Name + ' expected ' + $case.Count)
    }
    $list=[Activator]::CreateInstance($listType)
    $below=MakeDisease $type '露骨' '水泥' 19.99 0
    $list.Add($below)
    $filter.Invoke($null,(,$list.PSObject.BaseObject)) | Out-Null
    $text=$type.GetMethod('GetRectInfoStr').Invoke($below,@())
    Assert ($text.Contains('计算面积:0.00㎡') -and $text.Contains('暂不计入')) 'Excluded label missing reason/zero'
    SetField $below 'Area' ([double]20)
    $filter.Invoke($null,(,$list.PSObject.BaseObject)) | Out-Null
    $text=$type.GetMethod('GetRectInfoStr').Invoke($below,@())
    Assert ($text.Contains('计算面积:4.00㎡') -and $text.Contains('计入评价')) 'Eligible weighted label incorrect'
    $crack=MakeDisease $type '裂缝.重' '水泥' 0.23 0
    $text=$type.GetMethod('GetRectInfoStr').Invoke($crack,@())
    Assert ($text.Contains('计算面积:1.84㎡')) 'Crack weighted label incorrect'
    Style 'RuralRoadHunan'
    $list=[Activator]::CreateInstance($listType)
    $list.Add((MakeDisease $type '松散' '沥青' 10.0 0))
    $list.Add((MakeDisease $type '松散' '沥青' 10.0 3))
    $filtered=$filter.Invoke($null,(,$list.PSObject.BaseObject))
    Assert ($filtered.Count -eq $(if($type -eq $smallType){0}else{2})) 'Hunan continuity gap regression'
    Style 'DegreeRoad2018'
    $filtered=$filter.Invoke($null,(,$list.PSObject.BaseObject))
    Assert ($filtered.Count -eq 2) 'Rural rule leaked into degree-road mode'
    Style 'RuralRoadlowLevel'
}
$temp=Join-Path ([IO.Path]::GetTempPath()) ('RuralAreaTests-'+[Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory((Join-Path $temp 'RoadImg/Camera0')) | Out-Null
try {
    $imageType=$a.GetType('XRDataProcess.MyImgMile',$true)
    $images=[Activator]::CreateInstance([Collections.Generic.List``1].MakeGenericType($imageType))
    foreach($mile in @(0,2,6)) {$images.Add([Activator]::CreateInstance($imageType,@([string]"$mile \$mile.jpg")))}
    foreach($type in @($smallType,$bigType)) {
        $small=$type -eq $smallType
        $suffix=if($small){'_PartClass.txt'}else{'.txt'}
        $line=if($small){'松散 桩号:K0+002 沥青 '+((0..999)-join '-')+'-'}else{'0 0 100 100 松散 桩号:K0+002 沥青'}
        [IO.File]::WriteAllLines((Join-Path $temp ('RoadImg/Camera0/2.jpg'+$suffix)),@($line))
        $preview=[Activator]::CreateInstance($a.GetType('XRDataProcess.RuralDiseaseAreaPreview',$true),$true)
        $listType=[Collections.Generic.List``1].MakeGenericType($type)
        $current=[Activator]::CreateInstance($listType)
        $seed=MakeDisease $type '松散' '沥青' 10.0 0
        $current.Add($seed)
        $arguments=[object[]]@([string]$temp,$images.PSObject.BaseObject,0,1,$current.PSObject.BaseObject)
        # 实例 Update 的五个参数：项目、图像索引、当前帧、方向、当前病害。
        $update=$preview.GetType().GetMethods($flags) | Where-Object {$_.Name -eq 'Update' -and $_.GetParameters()[4].ParameterType -eq $listType}
        $update.Invoke($preview,$arguments) | Out-Null
        $assessment=$type.GetField('AreaAssessment',$flags).GetValue($seed)
        Assert $assessment.Included 'Cross-frame 10+10 must count'
        SetField $seed 'Area' ([double]5)
        $update.Invoke($preview,$arguments) | Out-Null
        $assessment=$type.GetField('AreaAssessment',$flags).GetValue($seed)
        Assert (!$assessment.Included -and [Math]::Abs($assessment.ContinuousArea-15) -lt 0.00001) 'Edit must update cross-frame eligibility'
        $update.Invoke($preview,$arguments) | Out-Null
        Assert ($type.GetMethod('GetRectInfoStr').Invoke($seed,@()).Contains('计算面积:0.00㎡')) 'Preview and report label mismatch'
    }
    'PASS: big/small labels, 20sqm boundary, continuity/gaps, type/material isolation, out-of-order bridge, cross-frame preview and live edits'
}
finally {
    $resolved=[IO.Path]::GetFullPath($temp)
    Assert ($resolved.StartsWith([IO.Path]::GetTempPath()) -and ([IO.Path]::GetFileName($resolved)).StartsWith('RuralAreaTests-')) 'Unsafe cleanup'
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
