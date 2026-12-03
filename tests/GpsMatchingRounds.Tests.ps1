param([Parameter(Mandatory=$true)][string]$Exe, [Parameter(Mandatory=$true)][string]$Project, [string]$Screenshot)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$flags = [Reflection.BindingFlags]'Public,NonPublic,Instance,Static'
$exePath = (Resolve-Path -LiteralPath $Exe).Path
[Windows.Forms.Application].GetField('startupPath', $flags).SetValue($null, [IO.Path]::GetDirectoryName($exePath))
[Windows.Forms.Application].GetField('executablePath', $flags).SetValue($null, $exePath)
$assembly = [Reflection.Assembly]::LoadFrom($exePath)
$settings = $assembly.GetType('XRDataProcess.XRSetting', $true).GetMethod('GetInstance').Invoke($null,@())
$settings.equipType = 1
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('XR-GpsRounds-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($scratch) | Out-Null
try {
    foreach ($file in @('ProjectInfo.txt','Dmi2Mile.txt','CamSetting.ini','Setting.ini',
        'RoadImg/SYN/trigger.txt','RoadImg/SYN/gps.txt','StreetImg/SYN/trigger.txt','StreetImg/SYN/gps.txt','IRIMTD/SYN0/gps.txt')) {
        $original = Join-Path $Project $file
        if (!(Test-Path -LiteralPath $original -PathType Leaf)) { continue }
        $copy = Join-Path $scratch $file
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($copy)) | Out-Null
        [IO.File]::Copy($original, $copy)
    }
    $inputDirectory = Join-Path $Project 'IRIMTD\DAQ0'
    Copy-Item -LiteralPath $inputDirectory -Destination (Join-Path $scratch 'IRIMTD') -Recurse
    $projectType = $assembly.GetType('XRDataProcess.ProjectInfo', $true)
    $info = $projectType.GetConstructor([type[]]@([string])).Invoke([object[]]@([string]$scratch))
    $singleType = $assembly.GetType('XRDataProcess.SingleProject', $true)
    $single = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($singleType)
    $singleType.GetField('_DataDir',$flags).SetValue($single,[IO.DirectoryInfo]$scratch)
    $singleType.GetField('_ProjectInfo',$flags).SetValue($single,$info)
    $singleType.GetField('_Setting',$flags).SetValue($single,$settings)
    $run = $singleType.GetMethod('PreviewGpsMatchAsync',$flags).Invoke($single,[object[]]@($null,$null)).GetAwaiter().GetResult()
    $result = $run.Result
    $format = $result.GetType().GetMethod('Format',$flags)
    $expanded = $format.Invoke($result,[object[]]@($true))
    $folded = $format.Invoke($result,[object[]]@($false))
    if (!$result.Success -or $result.EmergencyUsed -or $result.GpsSource -ne 'RoadImg\SYN\gps.txt' -or
        $result.SyncSource -ne '景观相机' -or $run.Outputs['GPS2Mile.txt'].Count -ne 877) { throw $expanded }
    if ($folded -notmatch '第 3 轮' -or $folded -notmatch '877 条' -or $folded -notmatch '-0\.11%' -or
        $folded -match '应急候选|第 1 轮|成功（有提示）' -or $expanded -notmatch '第 1 轮 · 路面相机 · 未采用' -or
        $expanded -notmatch '第 2 轮 · 左侧平整度 · 未采用' -or $expanded -notmatch '第 3 轮 · 景观相机 · 已采用' -or
        $expanded -notmatch '应急候选，未采用' -or $expanded -notmatch '定位记录不足' -or
        $expanded -notmatch '范围外的 9 条' -or $expanded -match '待确认应急恢复') { throw $expanded }

    $result.ProjectPath = (Get-Item -LiteralPath $Project).FullName
    $dialogType = $assembly.GetType('XRDataProcess.GpsMatchingBatchDialog', $true)
    $projects = [Array]::CreateInstance($singleType, 1)
    $projects.SetValue($single, 0)
    $dialog = $dialogType.GetConstructors($flags)[0].Invoke([object[]]@($projects, $single))
    try {
        $dialog.Show()
        $grid = $dialogType.GetField('grid',$flags).GetValue($dialog)
        $grid.Rows.Clear()
        $dialogType.GetMethod('AddRow',$flags).Invoke($dialog,[object[]]@($result)) | Out-Null
        $toggle = $dialogType.GetField('showProcess',$flags).GetValue($dialog)
        $details = $dialogType.GetField('details',$flags).GetValue($dialog)
        if (!$toggle.Enabled -or $toggle.Checked -or $details.Text.Contains('匹配过程')) { throw 'Expected collapsed process.' }
        $toggle.Checked = $true
        if (!$details.Text.Contains('第 3 轮 · 景观相机 · 已采用')) { throw 'Expanded process not displayed.' }
        if ($Screenshot) {
            $bitmap = New-Object Drawing.Bitmap($dialog.Width, $dialog.Height)
            try {
                $dialog.DrawToBitmap($bitmap, [Drawing.Rectangle]::new(0, 0, $bitmap.Width, $bitmap.Height))
                $bitmap.Save($Screenshot, [Drawing.Imaging.ImageFormat]::Png)
            } finally { $bitmap.Dispose() }
        }
        $toggle.Checked = $false
        if ($details.Text.Contains('匹配过程')) { throw 'Process did not collapse.' }
    } finally { $dialog.Dispose() }
    # 移除副本中的常规同步来源，确认待处理和放弃应急后的文案不会混淆。
    [IO.File]::Delete((Join-Path $scratch 'StreetImg/SYN/trigger.txt'))
    $pending = $singleType.GetMethod('PreviewGpsMatchAsync',$flags).Invoke($single,[object[]]@($null,$null)).GetAwaiter().GetResult().Result
    if ($pending.Success -or $pending.Status -ne '待确认应急恢复' -or
        $format.Invoke($pending,[object[]]@($true)) -notmatch 'GPS 1：RoadImg\\SYN\\gps.txt · 待确认应急恢复') {
        throw 'Expected the selected emergency candidate to be marked as pending.'
    }
    $pending.GetType().GetProperty('EmergencyPlan',$flags).SetValue($pending,$null)
    $pending.AddDetail('未同意应急估算恢复，原匹配文件保持不变。')
    if ($format.Invoke($pending,[object[]]@($true)) -match '待确认应急恢复|· 已采用') { throw 'Declined candidate still looks actionable.' }
    $expanded
    'PASS: fallback rounds, adopted source, result display and emergency status'
}
finally {
    $scratchPath = [IO.Path]::GetFullPath($scratch)
    $tempPath = [IO.Path]::GetFullPath([IO.Path]::GetTempPath()).TrimEnd('\') + '\XR-GpsRounds-'
    if (!$scratchPath.StartsWith($tempPath, [StringComparison]::OrdinalIgnoreCase)) { throw 'Unexpected scratch directory.' }
    [IO.Directory]::Delete($scratchPath, $true)
}
