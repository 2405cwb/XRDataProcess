param([string]$Exe,[string]$BatchRoot,[string]$BatchOutput)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$flags = [Reflection.BindingFlags]'Public,NonPublic,Instance,Static'
$exePath = (Resolve-Path -LiteralPath $Exe).Path
[Windows.Forms.Application].GetField('startupPath', $flags).SetValue($null, [IO.Path]::GetDirectoryName($exePath))
[Windows.Forms.Application].GetField('executablePath', $flags).SetValue($null, $exePath)
$assembly = [Reflection.Assembly]::LoadFrom($exePath)
$settings = $assembly.GetType('XRDataProcess.XRSetting', $true).GetMethod('GetInstance').Invoke($null,@())
$settings.equipType = 1
$infoType = $assembly.GetType('XRDataProcess.ProjectInfo', $true)
$singleType = $assembly.GetType('XRDataProcess.SingleProject', $true)
$preview = $singleType.GetMethod('PreviewGpsMatchAsync',$flags)
[IO.Directory]::CreateDirectory($BatchOutput) | Out-Null
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('XR-GpsParity-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($scratch) | Out-Null
try {
    $rows = foreach ($project in (Get-ChildItem -LiteralPath $BatchRoot -Directory | Sort-Object Name)) {
        foreach ($name in @('ProjectInfo.txt','Dmi2Mile.txt','CamSetting.ini','Setting.ini')) {
            $original = Join-Path $project.FullName $name
            $copy = Join-Path $scratch $name
            [IO.File]::Delete($copy)
            if (Test-Path -LiteralPath $original -PathType Leaf) { [IO.File]::Copy($original,$copy) }
        }
        # 构造工程信息可能转换文本编码，始终传副本。匹配试算从真实采集目录读取，派生成果在独立临时目录生成。
        $info = $infoType.GetConstructor([type[]]@([string])).Invoke([object[]]@([string]$scratch))
        $single = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($singleType)
        $singleType.GetField('_DataDir',$flags).SetValue($single,[IO.DirectoryInfo]$project.FullName)
        $singleType.GetField('_ProjectInfo',$flags).SetValue($single,$info)
        $singleType.GetField('_Setting',$flags).SetValue($single,$settings)
        $run = $preview.Invoke($single,[object[]]@($null,$null)).GetAwaiter().GetResult()
        $r = $run.Result
        $pending = $null -ne $r.GetType().GetProperty('EmergencyPlan',$flags).GetValue($r)
        $lines = $run.Outputs['GPS2Mile.txt']
        $first = $null; $last = $null; $count = 0
        if ($r.Success) {
            $count = $lines.Count; $first = $lines[0].Split(' ')[5]; $last = $lines[$count-1].Split(' ')[5]
            [IO.File]::WriteAllLines((Join-Path $BatchOutput ($project.Name+'.txt')),$lines)
        }
        $detail = $r.GetType().GetMethod('Format',$flags).Invoke($r,[object[]]@($true))
        [IO.File]::WriteAllText((Join-Path $BatchOutput ($project.Name+'.log')),$detail)
        [pscustomobject]@{Project=$project.Name;Success=[int]$r.Success;Pending=[int]$pending;Sync=$r.SyncSource;Gps=$r.GpsSource;Rows=$count;First=$first;Last=$last;EndDmi=$info._EndDmi}
    }
    $rows | Export-Csv -NoTypeInformation -Encoding UTF8 -Delimiter ([char]9) -LiteralPath (Join-Path $BatchOutput 'results.tsv')
}
finally {
    foreach ($name in @('ProjectInfo.txt','Dmi2Mile.txt','CamSetting.ini','Setting.ini')) { [IO.File]::Delete((Join-Path $scratch $name)) }
    [IO.Directory]::Delete($scratch)
}
