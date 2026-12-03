param([Parameter(Mandatory=$true)][string]$Exe, [Parameter(Mandatory=$true)][string]$Project)

$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Windows.Forms
$flags = [Reflection.BindingFlags]'Public,NonPublic,Instance,Static'
$exePath = (Resolve-Path -LiteralPath $Exe).Path
[Windows.Forms.Application].GetField('startupPath', $flags).SetValue($null, [IO.Path]::GetDirectoryName($exePath))
[Windows.Forms.Application].GetField('executablePath', $flags).SetValue($null, $exePath)
$assembly = [Reflection.Assembly]::LoadFrom($exePath)
$settings = $assembly.GetType('XRDataProcess.XRSetting', $true).GetMethod('GetInstance').Invoke($null,@())
$settings.equipType = 1
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('XR-GpsRangeTest-' + [Guid]::NewGuid().ToString('N'))
[IO.Directory]::CreateDirectory($scratch) | Out-Null
try {
    foreach ($file in @('ProjectInfo.txt','Dmi2Mile.txt','CamSetting.ini','Setting.ini',
        'StreetImg/SYN/trigger.txt','StreetImg/SYN/gps.txt','IRIMTD/SYN0/gps.txt')) {
        $original = Join-Path $Project $file
        if (!(Test-Path -LiteralPath $original -PathType Leaf)) { continue }
        $copy = Join-Path $scratch $file
        [IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($copy)) | Out-Null
        [IO.File]::Copy($original, $copy)
    }
    $projectType = $assembly.GetType('XRDataProcess.ProjectInfo', $true)
    $info = $projectType.GetConstructor([type[]]@([string])).Invoke([object[]]@([string]$scratch))
    $singleType = $assembly.GetType('XRDataProcess.SingleProject', $true)
    $single = [Runtime.Serialization.FormatterServices]::GetUninitializedObject($singleType)
    $singleType.GetField('_DataDir',$flags).SetValue($single,[IO.DirectoryInfo]$scratch)
    $singleType.GetField('_ProjectInfo',$flags).SetValue($single,$info)
    $singleType.GetField('_Setting',$flags).SetValue($single,$settings)
    $run = $singleType.GetMethod('PreviewGpsMatchAsync',$flags).Invoke($single,[object[]]@($null,$null)).GetAwaiter().GetResult()
    if (!$run.Result.Success -or $null -ne $run.Result.EmergencyPlan) {
        throw ('Expected a regular match: ' + ($run.Result.Details -join '; '))
    }
    $matched = $run.Outputs['GPS2Mile.txt']
    $raw = $run.Outputs['GPSInfo.txt']
    $lastFields = $matched[-1].Split(' ')
    if ([int]$lastFields[4] -ne $info._EndDmi -or [int]$lastFields[5] -ne $info._EndMile) {
        throw 'The match did not reach the project endpoint.'
    }
    if ([int]$raw[-1].Split(' ')[0] -le [int]$lastFields[0]) { throw 'Fixture has no raw GPS tail.' }
    $mapType = $assembly.GetType('XRDataProcess.WinMap', $true)
    $loader = $mapType.GetMethod('ReadMatchedTrack', $flags)
    $arguments = [object[]]@([string]$scratch, [int]$info._EndDmi)
    if ($loader.Invoke($null, $arguments).Count -ne 0) { throw 'The map fell back to raw GPS.' }
    $matchedPath = Join-Path $scratch 'GPS2Mile.txt'
    $outsidePoint = '075724000 103.9176460 30.2834915 0 {0} -2' -f ($info._EndDmi + 2)
    [IO.File]::WriteAllLines($matchedPath, [string[]]($matched + @($outsidePoint)))
    $points = $loader.Invoke($null,$arguments)
    if ($points.Count -ne $matched.Count -or [Math]::Abs($points[$points.Count-1]._Long - [double]$lastFields[1]) -gt 0.0000001) {
        throw 'The map displayed points outside the matched project range.'
    }
    $run.Outputs['GenerateGPSMessage.txt']
    'PASS: regular match covers the full project, preserves raw GPS and excludes its tail from the map'
}
finally {
    [IO.Directory]::Delete($scratch, $true)
}
