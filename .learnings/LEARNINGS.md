# Learnings

Corrections, insights, and knowledge gaps captured during development.

**Categories**: correction | insight | knowledge_gap | best_practice

---

## [LRN-20260825-001] correction

**Logged**: 2026-08-25T15:10:00+08:00
**Priority**: high
**Status**: pending
**Area**: config

### Summary
Missing INI fields can cascade into a full overwrite of user settings with code defaults.

### Details
XRSetting.ReadData substitutes defaults for missing or malformed fields. A later whole-object WriteData then persists those fallback values, so repairing only the originally observed count after loading is too late.

### Suggested Action
Repair the narrow report configuration group before ReadData, preserve valid user keys, maintain a last-known-good backup after successful full saves, and never overwrite that backup during corruption repair.

### Metadata
- Source: user_feedback
- Related Files: XRDataProcess/XRSetting.cs
- Tags: ini, configuration, recovery, data-preservation

---

## [LRN-20260812-001] correction

**Logged**: 2026-08-12T00:00:00+08:00
**Priority**: high
**Status**: resolved
**Area**: backend

### Summary
Old-device resample rows are one encoder pulse apart, not universally 0.05 m apart.

### Details
For the examined project, 331858 DAQ DMI rising edges equal 331858 resample rows. At 66.52807 mm per pulse this covers 22.077872 km. Treating every row as 0.05 m incorrectly produces 16.5929 km and causes LP tail-value padding.

### Suggested Action
Use ProjectInfo._PlusLength / 1000.0 as the old-device raw interval and interpolate LP values at requested output distances; do not hard-code 0.05 m in shared old-device paths.

### Metadata
- Source: error
- Related Files: XRDataProcess/GlobalExcel.cs, XRDataProcess/MyIRIMTD_new.cs
- Tags: old-device, iri, lp, resample

### Resolution
- **Resolved**: 2026-08-12T00:00:00+08:00
- **Notes**: Diagnosis corrected with DAQ rising-edge, resample-row, and pulse-distance evidence.

---

## [LRN-20261029-001] correction Office activation must match installed product

- Priority: high
- Status: resolved
- Area: OfficeRepairTool

### Summary
Current HomeStudent2021Retail was licensed, but the tool used a stale O365HomePrem grace record and blocked usable Excel.

### Details
Windows PowerShell 5.1 running Office vNextDiag with -File can return null LicenseState when Get-Date overflows while converting the permanent-license date 9999-12-31T23:59:59Z to local time. Never interpret a failed modern query by falling back to unrelated legacy OSPP licensing. Query the installed product identifiers and LicensingNext mode; retain unknown if evidence is incomplete. For complete Provisioned records, calculate validity in UTC without changing licenses or scripts. Licensing evidence must not prevent the independent Excel automation/read-write check.

### Resolution
Matched current product, prevented legacy fallback for modern licensing, separated grace from unlicensed, added guarded UTC date handling, and removed the license hard stop. Added regressions including the actual HomeStudent2021Retail plus stale O365 scenario. Both architectures passed 23 cases; the local installed suite was verified Licensed.

### Metadata
- Source: user_feedback
- Related Files: tools/OfficeRepairTool/LicenseInspector.cs, tools/OfficeRepairTool/RepairService.cs, tools/OfficeRepairTool/SelfTests.cs
- Tags: office, activation, licensing, powershell, timezone

---
