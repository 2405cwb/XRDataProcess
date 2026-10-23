param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$a = [Reflection.Assembly]::LoadFrom([IO.Path]::GetFullPath($Exe))
$flags = [Reflection.BindingFlags]'Public,NonPublic,Instance,Static'
$type = $a.GetType('XRDataProcess.XRSetting', $true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
$type.GetField('singleInstance', $flags).SetValue($null, $settings)
$normalize = $type.GetMethod('NormalizeSegmentationOptions', $flags)
function Assert($condition, $message) { if (!$condition) { throw $message } }
foreach ($asset in @($false, $true)) {
    foreach ($merge in @($false, $true)) {
        $settings.zcSplit = $asset
        $settings.is5211MergeArea500 = $merge
        $normalize.Invoke($settings, @()) | Out-Null
        Assert ($settings.zcSplit -eq $asset) 'Asset selection must be preserved'
        Assert ($settings.is5211MergeArea500 -eq ($merge -and !$asset)) 'Old conflicting settings not normalized'
    }
}
$settings.zcSplit = $false
$settings.is5211MergeArea500 = $true
$formType = $a.GetType('XRDataProcess.软件设置', $true)
$form = [Activator]::CreateInstance($formType)
try {
    $asset = $formType.GetField('checkBox8', $flags).GetValue($form)
    $merge = $formType.GetField('is5211MergeArea500_ck', $flags).GetValue($form)
    $merge.Checked = $true
    $asset.Checked = $true
    Assert ($asset.Checked -and !$merge.Checked) 'Selecting asset segmentation must clear merge'
    $merge.Checked = $true
    Assert ($merge.Checked -and !$asset.Checked) 'Selecting merge must clear asset segmentation'
    $merge.Checked = $false
    Assert (!$merge.Checked -and !$asset.Checked) 'Both unchecked must be allowed'
    for ($i = 0; $i -lt 20; $i++) {
        $asset.Checked = $true
        Assert (!$merge.Checked) 'Repeated asset selection failed'
        $merge.Checked = $true
        Assert (!$asset.Checked) 'Repeated merge selection failed'
    }
    Assert (!$settings.zcSplit -and $settings.is5211MergeArea500) 'Unconfirmed UI edits must not change saved options'
    'PASS: bidirectional exclusion, both unchecked, repeated toggles, old-config normalization, cancel isolation'
}
finally { $form.Dispose() }
