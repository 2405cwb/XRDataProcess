param([Parameter(Mandatory=$true)][string]$SourceProject)

$ErrorActionPreference='Stop'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$root = [IO.Path]::GetFullPath((Join-Path $PSScriptRoot '../..'))
$out=Join-Path $root 'Output'
$flags=[Reflection.BindingFlags]'Public,NonPublic,Static,Instance'
[Windows.Forms.Application].GetField('startupPath',$flags).SetValue($null,$out)
[Windows.Forms.Application].GetField('executablePath',$flags).SetValue($null,(Join-Path $out '内业数据处理软件.exe'))
$app=[Reflection.Assembly]::LoadFrom((Join-Path $out '内业数据处理软件.exe'))
$st=$app.GetType('XRDataProcess.XRSetting',$true)
$settings=$st.GetMethod('GetInstance').Invoke($null,@())
function SetValue($o,$n,$v) { $f=$o.GetType().GetField($n,$flags); if ($f.FieldType.IsPrimitive){$v=[Convert]::ChangeType($v,$f.FieldType)}; $f.SetValue($o,$v) }
SetValue $settings 'ParmStyle' ([Enum]::Parse($st.GetField('ParmStyle').FieldType,'RuralRoadlowLevel'))
SetValue $settings 'SelectDrawDis' 1
SetValue $settings 'ExcelType' 0
SetValue $settings 'OutRut' 0
SetValue $settings 'IsWarning' $false
$app.GetType('XRDataProcess.RoadDiseaseTypes').GetMethod('LoadAutoDectRoadDisParm').Invoke($null,@()) | Out-Null
$report=$app.GetType('XRDataProcess.MyExcelVillageDegreeSmall',$true)
$report.GetMethod('LoadXlsParm').Invoke($null,@()) | Out-Null
$c=$app.GetType('XRDataProcess.RoadConfig',$true)
$config=$c.GetMethod('GetInstance').Invoke($null,@())
SetValue $config 'RealWidth' 3.75; SetValue $config 'RealHeight' 2.0; SetValue $config 'DetectWidth' 3.75
$s = (Get-Item -LiteralPath $SourceProject).FullName
$temp=Join-Path $env:TEMP ('xr-a8-geometry-'+[Guid]::NewGuid().ToString('N'))
$full=Join-Path (Join-Path $temp 'source') ([IO.Path]::GetFileName($s))
$exports=Join-Path $temp 'packages'
New-Item -ItemType Directory -Path $full,$exports -Force | Out-Null
foreach($file in Get-ChildItem -LiteralPath $s -File | Where-Object {$_.Extension -in '.txt','.ini','.bin'}){Copy-Item -LiteralPath $file.FullName -Destination $full}
foreach($name in 'RoadImg','StreetImg','IRIMTD','RUT'){ $p=Join-Path $s $name; if(Test-Path -LiteralPath $p){Copy-Item -LiteralPath $p -Destination $full -Recurse} }
$type=$app.GetType('XRDataProcess.SingleProject',$true)
$project=[Runtime.Serialization.FormatterServices]::GetUninitializedObject($type)
SetValue $project '_DataDir' (Get-Item -LiteralPath $full); SetValue $project '_Setting' $settings
$infoType=$app.GetType('XRDataProcess.ProjectInfo',$true)
SetValue $project '_ProjectInfo' ($infoType.GetConstructor([type[]]@([string])).Invoke([object[]]@([string]$full)))
$slim=$type.GetMethod('CreateSlimProj',[type[]]@([string])).Invoke($project,[object[]]@([string]$exports))
$geo=$app.GetType('XRDataProcess.SlimProjectGeometry',$true)
function Compute($path, $detectionWidth = $null) {
  $g=$geo.GetMethod('Read',$flags).Invoke($null,[object[]]@([string]$path,$config.PSObject.BaseObject,$true))
  $p=$project.GetType().GetConstructor([type[]]@([string])).Invoke([object[]]@([string]$path))
  try {
    $intervals = [int[][]]::new(12)
    $intervals[8] = [int[]]@(1000)
    $selected = [bool[]]::new(12)
    $selected[11] = $true
    $p.GetType().GetMethod('GenerateExcelWithDetectionWidth',$flags).Invoke($p,[object[]]@($excel.PSObject.BaseObject,[string]$script:reportDir,$intervals,$selected,$null,$detectionWidth)) | Out-Null
    $parts=@($report.GetField('_RoadPart',$flags).GetValue($null) | ForEach-Object { '{0}/{1}/{2}' -f $_.mile,$_.roadtype,$_.roaddegree })
    $d=@($report.GetField('_SmallRoadDisList',$flags).GetValue($null) | ForEach-Object { [ordered]@{mile=$_.m_mile;area=$_.Area;type=$_.RoadDisType;surface=$_.RoadType;shape=$_.dispos} })
    $iris=$report.GetField('_LIRIMeanVal',$flags).GetValue($null)
    return [ordered]@{width=$g.DetectWidth;pixels=@($g.ImageWidth,$g.ImageHeight);parts=$parts;iri=$iris;diseases=$d}
  } finally {$p.Dispose()}
}
Add-Type -TypeDefinition 'public static class ExcelOwner { [System.Runtime.InteropServices.DllImport("user32.dll")] public static extern uint GetWindowThreadProcessId(System.IntPtr hwnd, out uint process); }'
$existing=@(Get-Process Excel -ErrorAction SilentlyContinue | Select-Object -ExpandProperty Id)
$excel=New-Object -ComObject Excel.Application
[uint32]$processId=0
[ExcelOwner]::GetWindowThreadProcessId([IntPtr][int]$excel.Hwnd,[ref]$processId) | Out-Null
if(!$processId -or $processId -in $existing){throw '未取得独立 Excel 实例，未使用当前 Excel 会话。'}
try {
  $excel.Visible=$false; $excel.DisplayAlerts=$false
  $script:reportDir=Join-Path $temp 'a8-full'
  New-Item -ItemType Directory -Path $script:reportDir | Out-Null
  $a=Compute $full
  SetValue $config 'RealWidth' 7; SetValue $config 'RealHeight' 6; SetValue $config 'DetectWidth' 5; SetValue $config 'ImageWidth' 999; SetValue $config 'ImageHeight' 777
  $script:reportDir=Join-Path $temp 'a8-slim'
  New-Item -ItemType Directory -Path $script:reportDir | Out-Null
  $b=Compute $slim
  $script:reportDir=Join-Path $temp 'a8-slim-width-3.2'
  New-Item -ItemType Directory -Path $script:reportDir | Out-Null
  $override=Compute $slim ([double]3.2)
} finally {$excel.Quit()}
if(($a|ConvertTo-Json -Depth 5 -Compress) -ne ($b|ConvertTo-Json -Depth 5 -Compress)){throw 'A8 inputs differ'}
if(($b|ConvertTo-Json -Depth 5 -Compress) -ne ($override|ConvertTo-Json -Depth 5 -Compress)){throw 'Override changed package geometry or disease measurements'}
Add-Type -AssemblyName System.IO.Compression.FileSystem
function SheetValues($dir) {
 $xlsx=Get-ChildItem -LiteralPath (Join-Path $temp $dir) -File -Filter '*.xlsx' | Select-Object -First 1
 if(!$xlsx){throw "Missing exported xlsx for $dir"}
 $zip=[IO.Compression.ZipFile]::OpenRead($xlsx.FullName)
 try {
   function Part($n){$r=[IO.StreamReader]::new($zip.GetEntry($n).Open()); try{[xml]$r.ReadToEnd()}finally{$r.Dispose()}}
   $ss=@((Part 'xl/sharedStrings.xml').sst.si | ForEach-Object {$_.InnerText})
   $x=Part 'xl/worksheets/sheet1.xml'
   foreach($row in $x.worksheet.sheetData.row){foreach($cell in $row.c){$v=$cell.v;if($null -ne $v){if($cell.t -eq 's'){$v=$ss[[int]$v]};"$($cell.r)=$v"}}}
 } finally {$zip.Dispose()}
}
$left=@(SheetValues 'a8-full'); $right=@(SheetValues 'a8-slim')
if($left.Count -eq 0 -or ($left -join '|') -ne ($right -join '|')){Compare-Object $left $right | Format-Table; throw 'A8 worksheet differs'}
'PASS: A8 full/slim XLSX have identical populated cells: '+$left.Count
$overrideCells=@(SheetValues 'a8-slim-width-3.2')
if('J4=3.75' -notin $right -or 'J4=3.2' -notin $overrideCells){throw 'A8 detection width was not updated from 3.75 to 3.2'}
'PASS: A8 detection width changed from 3.75 to 3.2 without changing disease measurements'
$temp
