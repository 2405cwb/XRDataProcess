param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$a = [Reflection.Assembly]::LoadFrom([IO.Path]::GetFullPath($Exe))
$flags = [Reflection.BindingFlags]'Public,NonPublic,Instance,Static'
$type = $a.GetType('XRDataProcess.XRSetting', $true)
$settings = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
$type.GetField('singleInstance', $flags).SetValue($null, $settings)
function Assert($condition, $message) { if (!$condition) { throw $message } }
$roadType = $a.GetType('XRDataProcess.RoadConfig', $true)
$roadType.GetField('singleInstance', $flags).SetValue($null, [Runtime.Serialization.FormatterServices]::GetUninitializedObject($roadType))
$formType = $a.GetType('XRDataProcess.软件设置', $true)
$getState = [Windows.Forms.Control].GetMethod('GetState', $flags)
foreach ($standard in 'RuralRoadlowLevel', 'DegreeRoad2018') {
    $settings.ParmStyle = [Enum]::Parse($type.GetField('ParmStyle', $flags).FieldType, $standard)
    foreach ($enabled in $true, $false) {
        $settings.MergeShortRuralSegments = $enabled
        $form = [Activator]::CreateInstance($formType)
        try {
            $merge = $formType.GetField('is5211MergeArea500_ck', $flags).GetValue($form)
            # Use the control's own visibility flag because the parent form is hidden.
            Assert (($merge.Parent -ne $null) -and ($getState.Invoke($merge, @([int]2)) -eq ($standard -eq 'RuralRoadlowLevel'))) 'Merge option visibility must follow the road standard'
            Assert ($merge.Checked -eq $enabled) 'Merge option must load stored value'
            $merge.Checked = !$enabled
            Assert ($settings.MergeShortRuralSegments -eq $enabled) 'Unconfirmed edits must not change saved options'
        }
        finally { $form.Dispose() }
    }
}
'PASS: short-segment merge option visibility, saved value and cancel isolation'
