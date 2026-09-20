# Errors

Command failures and integration errors.

---

## [ERR-20260825-002] temporary-test-recursive-cleanup-policy

**Logged**: 2026-08-25T15:15:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
An isolated XRSetting reflection test was rejected because its command included recursive temporary-directory deletion.

### Error
```
CreateProcess rejected: blocked by policy
```

### Context
- The command created a uniquely named directory under the system temporary directory.
- Its finally block used `Remove-Item -Recurse`, so policy rejected the command before execution.

### Suggested Fix
Use a fixed verified workspace test directory, delete only explicitly named test files, then remove the empty directory without recursion.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/XRSetting.cs
- Recurrence-Count: 2

### Resolution
- **Resolved**: 2026-08-25T15:15:00+08:00
- **Notes**: Recursive and explicit-delete variants were both rejected before execution; do not combine temporary test setup and cleanup in one command under this policy.

---

## [ERR-20260825-001] legacy-msbuild-imagesharp-props

**Logged**: 2026-08-25T15:10:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
The .NET Framework 4.0 MSBuild executable cannot parse the ImageSharp 3.1.11 SDK-style props file used by XRDataProcess.

### Error
```
MSB4041: 项目的默认 XML 命名空间必须为 MSBuild XML 命名空间。
```

### Context
- Attempted to build XRDataProcess.csproj with `C:\Windows\Microsoft.NET\Framework64\v4.0.30319\MSBuild.exe`.
- The failure occurred while loading `packages\SixLabors.ImageSharp.3.1.11\build\SixLabors.ImageSharp.props`, before C# compilation.

### Suggested Fix
Use the installed Visual Studio 2022 full-framework MSBuild, consistent with ERR-20260724-002.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/XRDataProcess.csproj
- See Also: ERR-20260724-002

### Resolution
- **Resolved**: 2026-08-25T15:10:00+08:00
- **Notes**: Located Visual Studio 2022 Build Tools MSBuild for the next build attempt.

---

## [ERR-20260821-001] powershell-byte-read

**Logged**: 2026-08-21T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
PowerShell rejected `-Encoding Byte` while inspecting a UTF-8 BOM.

### Suggested Fix
Use `[System.IO.File]::ReadAllBytes()` for byte-level encoding checks.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/MyIRIMTD_new.cs

---

## [ERR-20260820-002] PowerShell 7 cannot reflection-load .NET Framework WinExe

**Logged**: 2026-08-20T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: testing

### Summary
PowerShell 7 rejected the .NET Framework 4.8 WinExe during a read-only reflection scan harness.

### Error
```
Format of the executable (.exe) or library (.dll) is invalid.
```

### Context
- The tool targets .NET Framework 4.8 while the current `pwsh` process runs on modern .NET.
- The application build and its own self-test were unaffected.

### Suggested Fix
Run the reflection harness under Windows PowerShell 5.1 (`powershell.exe`) or add a dedicated diagnostic CLI entrypoint.

### Resolution
- **Resolved**: 2026-08-20T00:00:00+08:00
- **Notes**: Retried the read-only harness with Windows PowerShell 5.1.

---

## [ERR-20260820-001] winforms-validation-invocation

**Logged**: 2026-08-20T19:40:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
WinExe validation initially returned before the self-test result existed, and Computer Use could not launch the target window.

### Error
```
Cannot find path ... GJImageIndexRepairTool_selftest.txt because it does not exist.
computer-use request timed out: launch_app
```

### Context
- Invoking a .NET Framework WinExe directly from PowerShell did not wait for process completion.
- A later Windows PowerShell 5.1 reflection check also rejected a newer calculated-property expression.
- Computer Use retried once after a kernel reset but still timed out without exposing a target window.

### Suggested Fix
Run WinExe command-line self-tests with `Start-Process -Wait -PassThru -WindowStyle Hidden`, keep reflection scripts compatible with Windows PowerShell 5.1, and report UI automation as unverified after the documented retry limit.

### Metadata
- Reproducible: yes
- Related Files: DataConvertGJ/GJImageIndexRepairTool/Program.cs

### Resolution
- **Resolved**: 2026-08-20T19:40:00+08:00
- **Notes**: The hidden self-test completed successfully; UI launch remains a declared manual verification gap.

---

## [ERR-20260812-003] powershell-function-alias-conflict

**Logged**: 2026-08-12T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
The short PowerShell function name R resolved to the history command alias instead of the local helper.

### Error
```
Cannot locate the history for command line
```

### Context
- Read-only comparison of two GPS2Mile files.

### Suggested Fix
Use descriptive helper names that do not collide with PowerShell aliases.

### Metadata
- Reproducible: yes
- Related Files: GPS2Mile.txt

### Resolution
- **Resolved**: 2026-08-12T00:00:00+08:00
- **Notes**: Replacing R with ReadGpsPoints.

---

## [ERR-20260812-002] powershell-gps-stream-syntax

**Logged**: 2026-08-12T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
A nested PowerShell GPS inspection loop had an unmatched brace and did not run.

### Error
```
Missing closing '}' in statement block or type definition.
```

### Context
- Read-only K9-K12 GPS trajectory anomaly check.

### Suggested Fix
Use smaller scoped loops or a here-string script for nested streaming checks.

### Metadata
- Reproducible: yes
- Related Files: GPS2Mile.txt

### Resolution
- **Resolved**: 2026-08-12T00:00:00+08:00
- **Notes**: Replacing with a simpler streaming loop.

---

## [ERR-20260812-001] powershell-large-text-scan

**Logged**: 2026-08-12T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: tests

### Summary
Whole-file Get-Content plus unique-value analysis exceeded the default command timeout on a 220k-line LP export.

### Error
```
command timed out after 30089 milliseconds
```

### Context
- Read-only diagnosis of a large RIFile LP text export.
- The boundary lines were produced before timeout; full suffix grouping was unnecessary for the next step.

### Suggested Fix
Use a streaming reader or narrow line ranges when diagnosing large text exports.

### Metadata
- Reproducible: yes
- Related Files: RIFile LP export

### Resolution
- **Resolved**: 2026-08-12T00:00:00+08:00
- **Notes**: Subsequent checks will use streaming or targeted reads.

---

## [ERR-20260730-002] excel-temporary-lock-file

**Logged**: 2026-07-30T10:05:00+08:00
**Priority**: low
**Status**: resolved
**Area**: docs

### Summary
Workbook discovery included an Excel temporary lock file that cannot be opened as a ZIP workbook.

### Error
```
PermissionError: [Errno 13] Permission denied: '~$...xlsx'
```

### Suggested Fix
Exclude filenames beginning with `~$` when scanning user folders for Excel workbooks.

### Metadata
- Reproducible: yes
- Related Files: 原始平整度结果

### Resolution
- **Resolved**: 2026-07-30T10:05:00+08:00
- **Notes**: Analysis scan filters Excel temporary files.

---

## [ERR-20260730-001] powershell-empty-pipeline-report-stats

**Logged**: 2026-07-30T09:35:00+08:00
**Priority**: low
**Status**: resolved
**Area**: docs

### Summary
A compound PowerShell report-statistics command contained an empty pipeline element.

### Error
```
An empty pipe element is not allowed.
```

### Suggested Fix
Split multi-stage detail extraction into named intermediate variables before formatting output.

### Metadata
- Reproducible: yes
- Related Files: LP_KB_Test_Result.txt

### Resolution
- **Resolved**: 2026-07-30T09:35:00+08:00
- **Notes**: Continued with file-based aggregation in the document generator.

---

## [ERR-20260727-003] ref-parameter-lambda-capture

**Logged**: 2026-07-27T10:45:00+08:00
**Priority**: low
**Status**: resolved
**Area**: backend

### Summary
The local LP search attempted to capture a `ref` List parameter in LINQ lambdas.

### Error
```
CS1628: cannot use ref, out, or in parameter in an anonymous method or lambda expression
```

### Suggested Fix
Assign the current list reference to a non-ref local variable before using it in LINQ.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/GlobalExcel.cs

### Resolution
- **Resolved**: 2026-07-27T10:45:00+08:00
- **Notes**: Lambda now uses a non-ref local list reference.

---

## [ERR-20260727-002] powershell-if-expression

**Logged**: 2026-07-27T10:35:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
A diagnostic projection attempted to use a PowerShell `if` statement as an expression.

### Error
```
if : The term 'if' is not recognized as the name of a cmdlet
```

### Suggested Fix
Assign the conditional result to a local variable before constructing the projected object.

### Metadata
- Reproducible: yes
- Related Files: IRIMTD/DAQ0/LP_KB_Test_Result.txt

### Resolution
- **Resolved**: 2026-07-27T10:35:00+08:00
- **Notes**: Continued with a statement-based projection.

---

## [ERR-20260727-001] display-path-star-separator

**Logged**: 2026-07-27T10:30:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
Project paths copied with asterisks as display separators did not match the actual Windows directory name.

### Error
```
Test-Path -LiteralPath returned false for the supplied path.
```

### Context
- The actual project uses underscores in its directory name.
- Located the directory safely by project identifier and timestamp before continuing.

### Suggested Fix
When project paths contain asterisks in user text, first resolve the physical directory by a stable project identifier and timestamp.

### Metadata
- Reproducible: yes
- Related Files: C:\\Users\\cwb\\Desktop\\job\\01二维公路软件\\temp

### Resolution
- **Resolved**: 2026-07-27T10:30:00+08:00
- **Notes**: Resolved to `C0A0360121_和丰驼洲_上行_1_江西省_南昌市_南昌县_20251024_105830`.

---

## [ERR-20260724-004] word-com-docx-render-timeout

**Logged**: 2026-07-24T11:40:30+08:00
**Priority**: low
**Status**: pending
**Area**: docs

### Summary
Hidden Word COM conversion of a generated DOCX to PDF timed out while another interactive Word instance was open.

### Error
```
command timed out after 60015 milliseconds
```

### Context
- Attempted `ExportAsFixedFormat` for visual page validation.
- LibreOffice was unavailable, so the normal `render_docx.py` path could not be used.
- A separate hidden WINWORD process remained after timeout; it was identified by start time and stopped without touching the user's older interactive Word process.
- Retrying from an ASCII-only temporary DOCX path reached the PDF export call but timed out again.
- Both bundled and system Python lacked `win32com`, so `DispatchEx` was not available as an isolation alternative.

### Suggested Fix
Prefer LibreOffice rendering when available. Otherwise copy the DOCX to an ASCII-only temporary path and launch an isolated Word instance, or fall back to OOXML and text/table structural validation while clearly reporting the rendering limitation.

### Metadata
- Reproducible: unknown
- Related Files: output/doc/IRI_KB等效反映到LP方案说明.docx

---

## [ERR-20260724-003] broad-output-config-search

**Logged**: 2026-07-24T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
A recursive PowerShell config search traversed unintended binary files and timed out.

### Error
```
command timed out after 20054 milliseconds
```

### Context
- Searched Output recursively with `-Include` and piped results to Select-String.
- PowerShell included binary build outputs despite the intended config-only scope.

### Suggested Fix
Resolve the exact settings file first and use `Select-String -LiteralPath`.

### Metadata
- Reproducible: yes
- Related Files: Output/XRSetting.ini

### Resolution
- **Resolved**: 2026-07-24T00:00:00+08:00
- **Notes**: Confirmed the active setting directly as sheetRoundingOffNum=5.

---

## [ERR-20260724-002] dotnet-msbuild-com-reference

**Logged**: 2026-07-24T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
The .NET SDK MSBuild cannot build the .NET Framework project because it contains Office COM references.

### Error
```
MSB4803: .NET Core MSBuild does not support ResolveComReference.
```

### Context
- Attempted to validate XRDataProcess.csproj with `dotnet msbuild`.
- The project targets .NET Framework 4.8 and contains Office Interop COM references.

### Suggested Fix
Use Visual Studio's full .NET Framework MSBuild executable for this project.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/XRDataProcess.csproj

### Resolution
- **Resolved**: 2026-07-24T00:00:00+08:00
- **Notes**: Debug x64 build succeeded with Visual Studio 2022 MSBuild.

---

## [ERR-20260724-001] powershell-rg-probe

**Logged**: 2026-07-24T00:00:00+08:00
**Priority**: low
**Status**: resolved
**Area**: infra

### Summary
Repository inspection commands returned non-zero because of an invalid rg escape and because rg returns 1 when no matches are found.

### Error
```
rg: regex parse error: unrecognized escape sequence
```

### Context
- A PowerShell inspection command embedded a quoted MSBuild pattern in an rg regular expression.
- A later optional no-match search also propagated rg exit code 1.

### Suggested Fix
Use `Select-String -LiteralPath` for fixed MSBuild searches and append an explicit no-match handler when rg results are optional.

### Metadata
- Reproducible: yes
- Related Files: XRDataProcess/XRDataProcess.csproj

### Resolution
- **Resolved**: 2026-07-24T00:00:00+08:00
- **Notes**: Switched fixed metadata lookup to Select-String and will isolate optional rg exit codes.

---
