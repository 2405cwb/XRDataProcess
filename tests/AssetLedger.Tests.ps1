param([string]$Exe = (Join-Path $PSScriptRoot '../Output/内业数据处理软件.exe'))
$ErrorActionPreference = 'Stop'
$bin = [IO.Path]::GetDirectoryName([IO.Path]::GetFullPath($Exe))
$compiler = Get-ChildItem -Path "$env:ProgramFiles\Microsoft Visual Studio\*\*\MSBuild\Current\Bin\Roslyn\csc.exe" -ErrorAction SilentlyContinue | Select-Object -First 1 -ExpandProperty FullName
if (!$compiler) { throw 'C# compiler not found' }
$references = @('内业数据处理软件.exe','HNDtos.dll','Farmework.dll','Newtonsoft.Json.dll','NPOI.Core.dll','NPOI.OOXML.dll','NPOI.OpenXml4Net.dll','NPOI.OpenXmlFormats.dll','System.Data.SQLite.dll') | ForEach-Object { '/reference:' + (Join-Path $bin $_) }
& $compiler /nologo /platform:x64 /target:exe /langversion:12 /reference:System.Windows.Forms.dll /reference:System.Drawing.dll /reference:System.Data.dll ('/out:' + (Join-Path $bin 'AssetLedgerTests.exe')) $references (Join-Path $PSScriptRoot 'AssetLedger.Tests.cs') (Join-Path $PSScriptRoot '../XRDataProcess/AssetLedgerService.cs') (Join-Path $PSScriptRoot '../XRDataProcess/AssetLedgerExcel.cs')
if ($LASTEXITCODE -ne 0) { exit $LASTEXITCODE }
Copy-Item -LiteralPath ($Exe + '.config') -Destination (Join-Path $bin 'AssetLedgerTests.exe.config') -Force
& (Join-Path $bin 'AssetLedgerTests.exe')
exit $LASTEXITCODE
