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
