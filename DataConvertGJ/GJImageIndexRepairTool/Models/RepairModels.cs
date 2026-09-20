using System.Collections.Generic;

namespace GJImageIndexRepairTool.Models
{
    public enum ProjectDirection { Unknown = 0, Up = 1, Down = 2 }
    public enum RepairStatus { Unknown = 0, Normal = 1, Repairable = 2, Repaired = 3, NeedConfirm = 4, CannotRepair = 5, Skipped = 6 }
    public enum ImageSetKind { Road = 0, Street = 1 }

    public static class TransactionStatuses
    {
        public const string Prepared = "Prepared";
        public const string InProgress = "InProgress";
        public const string RollingBack = "RollingBack";
        public const string Completed = "Completed";
        public const string RolledBack = "RolledBack";
        public const string Failed = "Failed";
    }

    public sealed class IndexLineInfo
    {
        public int LineNumber { get; set; }
        public string OriginalText { get; set; }
        public string ProjectName { get; set; }
        public string MileText { get; set; }
        public int MileMeters { get; set; }
        public int MileDecimalDigits { get; set; }
        public string PackageName { get; set; }
        public string FileName { get; set; }
        public string FullImagePath { get; set; }
        public bool IsValid { get; set; }
        public string ErrorMessage { get; set; }
    }

    public sealed class ImageRepairOperation
    {
        public string Kind { get; set; }
        public string SegmentTime { get; set; }
        public int LineNumber { get; set; }
        public string OldMileText { get; set; }
        public string NewMileText { get; set; }
        public int OldMileMeters { get; set; }
        public int NewMileMeters { get; set; }
        public string OldFileName { get; set; }
        public string NewFileName { get; set; }
        public string OldFullPath { get; set; }
        public string NewFullPath { get; set; }
        public string TemporaryFullPath { get; set; }
        public string OldIndexLine { get; set; }
        public string NewIndexLine { get; set; }
    }

    public sealed class ImageSetScanResult
    {
        public ImageSetScanResult()
        {
            IndexLines = new List<IndexLineInfo>();
            Operations = new List<ImageRepairOperation>();
            Issues = new List<string>();
        }

        public ImageSetKind Kind { get; set; }
        public string DisplayName { get; set; }
        public string RootPath { get; set; }
        public string IndexFilePath { get; set; }
        public string IndexSha256 { get; set; }
        public string SegmentTime { get; set; }
        public int? SegmentStartMileMeters { get; set; }
        public int? SegmentEndMileMeters { get; set; }
        public string MileSource { get; set; }
        public int IndexRowCount { get; set; }
        public int ImageFileCount { get; set; }
        public int MissingImageCount { get; set; }
        public int DuplicateMileCount { get; set; }
        public int DuplicateFileCount { get; set; }
        public int FileNameMileMismatchCount { get; set; }
        public int IntervalMeters { get; set; }
        public int PlannedOperationCount { get; set; }
        public RepairStatus Status { get; set; }
        public string Summary { get; set; }
        public List<IndexLineInfo> IndexLines { get; private set; }
        public List<ImageRepairOperation> Operations { get; private set; }
        public List<string> Issues { get; private set; }
    }

    public sealed class ProjectScanResult
    {
        public ProjectScanResult()
        {
            ImageSets = new List<ImageSetScanResult>();
            Issues = new List<string>();
            CompletedIndexPaths = new List<string>();
        }

        public string ProjectName { get; set; }
        public string ProjectPath { get; set; }
        public ProjectDirection Direction { get; set; }
        public int? StartMileMeters { get; set; }
        public int? EndMileMeters { get; set; }
        public string MileSource { get; set; }
        public int SegmentCount { get; set; }
        public RepairStatus Status { get; set; }
        public string Summary { get; set; }
        public bool HasRepairManifest { get; set; }
        public bool HasRecoverableTransaction { get; set; }
        public bool HasRecoveryConflict { get; set; }
        public string TransactionSummary { get; set; }
        public string PlanSignature { get; set; }
        public List<string> CompletedIndexPaths { get; private set; }
        public List<ImageSetScanResult> ImageSets { get; private set; }
        public List<string> Issues { get; private set; }
    }

    public sealed class RepairProgress
    {
        public string Message { get; set; }
        public int TotalProjects { get; set; }
        public int CurrentProjectIndex { get; set; }
        public int CurrentProjectTotalItems { get; set; }
        public int CurrentProjectDoneItems { get; set; }
    }

    public sealed class RepairBatchManifest
    {
        public RepairBatchManifest()
        {
            Projects = new List<ProjectRepairSummary>();
            Warnings = new List<string>();
        }

        public int SchemaVersion { get; set; }
        public string ToolVersion { get; set; }
        public string BatchId { get; set; }
        public string StartedAt { get; set; }
        public string CompletedAt { get; set; }
        public string RootPath { get; set; }
        public string ReportPath { get; set; }
        public bool IsCancelled { get; set; }
        public List<ProjectRepairSummary> Projects { get; set; }
        public List<string> Warnings { get; set; }
    }

    public sealed class ProjectRepairManifest
    {
        public ProjectRepairManifest()
        {
            ImageSets = new List<ImageSetRepairManifest>();
        }

        public int SchemaVersion { get; set; }
        public string ToolVersion { get; set; }
        public string TransactionId { get; set; }
        public string TransactionStatus { get; set; }
        public string CurrentPhase { get; set; }
        public string RollbackSourcePhase { get; set; }
        public string StartedAt { get; set; }
        public string CompletedAt { get; set; }
        public string Error { get; set; }
        public bool RequiresManualConfirmation { get; set; }
        public string ProjectName { get; set; }
        public string ProjectPath { get; set; }
        public string Direction { get; set; }
        public string StartMile { get; set; }
        public string EndMile { get; set; }
        public string LogDirectory { get; set; }
        public List<ImageSetRepairManifest> ImageSets { get; set; }
    }

    public sealed class ImageSetRepairManifest
    {
        public string Kind { get; set; }
        public string SegmentTime { get; set; }
        public string IndexFilePath { get; set; }
        public string BackupIndexPath { get; set; }
        public string OperationDetailPath { get; set; }
        public int OperationCount { get; set; }
        public string OperationDetailSha256 { get; set; }
        public string OriginalIndexSha256 { get; set; }
        public string UpdatedIndexSha256 { get; set; }
        public string BackupIndexSha256 { get; set; }
    }

    public sealed class ProjectRepairSummary
    {
        public string ProjectName { get; set; }
        public string ProjectPath { get; set; }
        public string TransactionId { get; set; }
        public string Status { get; set; }
        public string Error { get; set; }
        public bool RequiresManualConfirmation { get; set; }
        public string ProjectManifestPath { get; set; }
    }

    public sealed class RepairBatchResult
    {
        public RepairBatchResult()
        {
            Projects = new List<ProjectRepairSummary>();
            Warnings = new List<string>();
        }

        public int SuccessCount { get; set; }
        public int FailedCount { get; set; }
        public int RolledBackCount { get; set; }
        public int NeedConfirmCount { get; set; }
        public bool IsCancelled { get; set; }
        public string ReportPath { get; set; }
        public string BatchManifestPath { get; set; }
        public List<ProjectRepairSummary> Projects { get; private set; }
        public List<string> Warnings { get; private set; }
    }

    public sealed class ProjectTransactionState
    {
        public ProjectTransactionState()
        {
            CompletedIndexPaths = new List<string>();
        }

        public bool HasHistoricalCompleted { get; set; }
        public bool HasRecoverableTransaction { get; set; }
        public bool RequiresManualConfirmation { get; set; }
        public string Summary { get; set; }
        public List<string> CompletedIndexPaths { get; private set; }
    }

    public sealed class RecoveryBatchResult
    {
        public RecoveryBatchResult()
        {
            Warnings = new List<string>();
        }

        public int RecoveredCount { get; set; }
        public int NeedConfirmCount { get; set; }
        public List<string> Warnings { get; private set; }
    }
}
