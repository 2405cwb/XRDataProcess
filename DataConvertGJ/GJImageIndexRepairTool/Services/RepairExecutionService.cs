using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace GJImageIndexRepairTool.Services
{
    public sealed class RepairExecutionService
    {
        private const int SchemaVersion = 3;
        private static readonly string ToolVersion = typeof(RepairExecutionService).Assembly.GetName().Version.ToString();
        private readonly OperationDetailService detailService = new OperationDetailService();
        private readonly RecoveryService recoveryService = new RecoveryService();
        private readonly ReportService reportService = new ReportService();
        private readonly ProjectScanService scanService = new ProjectScanService();
        private readonly Action<string> afterIndexBackupForTest;

        public RepairExecutionService()
            : this(null)
        {
        }

        internal RepairExecutionService(Action<string> afterIndexBackupForTest)
        {
            this.afterIndexBackupForTest = afterIndexBackupForTest;
        }

        public RepairBatchResult RepairProjects(
            IList<ProjectScanResult> projects,
            string batchRootPath,
            IProgress<RepairProgress> progress,
            CancellationToken cancellationToken)
        {
            PathSafetyService.EnsureNoReparsePointInAncestors(batchRootPath, "批次根目录");
            var result = new RepairBatchResult();
            var targets = projects.Where(t => t.Status == RepairStatus.Repairable).ToList();
            string batchId = Guid.NewGuid().ToString("N");
            string batchDirectory = CreateBatchDirectory(batchRootPath, batchId);
            string batchManifestPath = Path.Combine(batchDirectory, "batch_manifest.json");
            string reportPath = Path.Combine(batchDirectory, "repair_report.csv");
            var batchManifest = new RepairBatchManifest
            {
                SchemaVersion = SchemaVersion,
                ToolVersion = ToolVersion,
                BatchId = batchId,
                StartedAt = NowText(),
                RootPath = batchRootPath,
                ReportPath = reportPath
            };
            result.BatchManifestPath = batchManifestPath;
            result.ReportPath = reportPath;

            foreach (ProjectScanResult project in projects)
            {
                ProjectRepairSummary initial = CreateInitialSummary(project);
                result.Projects.Add(initial);
                batchManifest.Projects.Add(initial);
                if (project.Status == RepairStatus.CannotRepair)
                    result.FailedCount++;
                else if (project.Status == RepairStatus.NeedConfirm)
                {
                    result.FailedCount++;
                    result.NeedConfirmCount++;
                }
            }

            WriteBatchManifest(batchManifestPath, batchManifest);

            for (int i = 0; i < targets.Count; i++)
            {
                if (cancellationToken.IsCancellationRequested)
                {
                    result.IsCancelled = true;
                    break;
                }

                ProjectScanResult projectSummary = targets[i];
                Report(progress, "正在生成工程修复计划：" + projectSummary.ProjectName, targets.Count, i + 1, 0, 0);
                ProjectRepairSummary summary;
                bool cancelled = false;
                try
                {
                    PathSafetyService.EnsurePathInsideRoot(projectSummary.ProjectPath, batchRootPath, "工程", true);
                    PathSafetyService.EnsureNoReparsePointInAncestors(projectSummary.ProjectPath, "工程");
                    ProjectScanResult project = scanService.ScanProject(new DirectoryInfo(projectSummary.ProjectPath), true, cancellationToken);
                    if (project.Status != RepairStatus.Repairable)
                    {
                        summary = CreateBlockedSummary(project);
                    }
                    else if (string.IsNullOrWhiteSpace(projectSummary.PlanSignature) ||
                             !string.Equals(project.PlanSignature, projectSummary.PlanSignature, StringComparison.Ordinal))
                    {
                        summary = CreateStatusSummary(
                            project,
                            TransactionStatuses.Failed,
                            "最终确认后修复计划发生变化，已停止该工程，请重新检测并确认。",
                            true);
                    }
                    else
                    {
                        summary = RepairProject(project, progress, targets.Count, i + 1, cancellationToken, out cancelled);
                    }
                }
                catch (OperationCanceledException)
                {
                    result.IsCancelled = true;
                    break;
                }
                catch (Exception ex)
                {
                    summary = new ProjectRepairSummary
                    {
                        ProjectName = projectSummary.ProjectName,
                        ProjectPath = projectSummary.ProjectPath,
                        Status = TransactionStatuses.Failed,
                        Error = "生成工程修复计划失败：" + ex.Message,
                        RequiresManualConfirmation = true
                    };
                }

                ReplaceSummary(result.Projects, projectSummary.ProjectPath, summary);
                ReplaceSummary(batchManifest.Projects, projectSummary.ProjectPath, summary);
                AddSummaryCount(result, summary);
                try
                {
                    WriteBatchManifest(batchManifestPath, batchManifest);
                }
                catch (Exception ex)
                {
                    result.Warnings.Add("批次清单更新失败，已停止后续工程：" + ex.Message);
                    result.IsCancelled = true;
                    break;
                }
                if (cancelled)
                {
                    result.IsCancelled = true;
                    break;
                }
            }

            if (result.IsCancelled)
            {
                foreach (ProjectRepairSummary summary in result.Projects.Where(t => string.Equals(t.Status, "Pending", StringComparison.OrdinalIgnoreCase)))
                {
                    summary.Status = "Cancelled";
                    summary.Error = "用户取消，未处理。";
                }
            }

            batchManifest.IsCancelled = result.IsCancelled;
            batchManifest.CompletedAt = NowText();
            try
            {
                reportService.ExportRepairReport(reportPath, result.Projects);
            }
            catch (Exception ex)
            {
                result.ReportPath = null;
                result.Warnings.Add("批次报告写入失败：" + ex.Message);
            }

            batchManifest.Warnings.Clear();
            batchManifest.Warnings.AddRange(result.Warnings);
            TryWriteBatchManifest(batchManifestPath, batchManifest, result.Warnings);

            Report(progress, result.IsCancelled ? "修复已取消" : "修复批次结束", targets.Count, targets.Count, 0, 0);
            return result;
        }

        private ProjectRepairSummary RepairProject(
            ProjectScanResult project,
            IProgress<RepairProgress> progress,
            int totalProjects,
            int currentProjectIndex,
            CancellationToken cancellationToken,
            out bool cancelled)
        {
            cancelled = false;
            string transactionId = Guid.NewGuid().ToString("N");
            string logDirectory = Path.Combine(project.ProjectPath, "RepairLogs", CreateUniqueName(transactionId));
            string manifestPath = Path.Combine(logDirectory, "repair_manifest.json");
            var manifest = new ProjectRepairManifest
            {
                SchemaVersion = SchemaVersion,
                ToolVersion = ToolVersion,
                TransactionId = transactionId,
                TransactionStatus = TransactionStatuses.Failed,
                CurrentPhase = "Preparing",
                StartedAt = NowText(),
                ProjectName = project.ProjectName,
                ProjectPath = project.ProjectPath,
                Direction = project.Direction.ToString(),
                StartMile = MileFormatService.FormatDisplay(project.StartMileMeters),
                EndMile = MileFormatService.FormatDisplay(project.EndMileMeters),
                LogDirectory = logDirectory
            };
            bool prepared = false;
            FileStream projectLock = null;

            try
            {
                projectLock = ProjectLockService.Acquire(project.ProjectPath);
                PathSafetyService.EnsurePathInsideRoot(logDirectory, project.ProjectPath, "工程修复日志", false);
                Directory.CreateDirectory(logDirectory);
                PathSafetyService.EnsurePathInsideRoot(logDirectory, project.ProjectPath, "工程修复日志", false);
                List<ImageSetScanResult> sets = project.ImageSets.Where(t => t.Status == RepairStatus.Repairable).ToList();
                PrepareOperationMetadata(sets, manifest, transactionId, logDirectory, cancellationToken);
                PreflightProject(project, sets, cancellationToken);
                WritePreparationFiles(sets, manifest, cancellationToken);
                ValidateOriginalIndexes(sets, manifest, "准备事务后");

                manifest.TransactionStatus = TransactionStatuses.Prepared;
                manifest.CurrentPhase = "Prepared";
                recoveryService.WriteManifest(manifestPath, manifest);
                prepared = true;
                cancellationToken.ThrowIfCancellationRequested();

                manifest.TransactionStatus = TransactionStatuses.InProgress;
                manifest.CurrentPhase = "MovingImagesToTemporary";
                recoveryService.WriteManifest(manifestPath, manifest);

                int totalOperations = sets.Sum(t => t.Operations.Count);
                int doneOperations = 0;
                foreach (ImageSetScanResult set in sets)
                {
                    foreach (ImageRepairOperation operation in set.Operations)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        File.Move(operation.OldFullPath, operation.TemporaryFullPath);
                    }
                }

                manifest.CurrentPhase = "MovingImagesToFinal";
                recoveryService.WriteManifest(manifestPath, manifest);
                foreach (ImageSetScanResult set in sets)
                {
                    foreach (ImageRepairOperation operation in set.Operations)
                    {
                        cancellationToken.ThrowIfCancellationRequested();
                        File.Move(operation.TemporaryFullPath, operation.NewFullPath);
                        doneOperations++;
                        Report(progress, "正在修复：" + project.ProjectName + " " + set.DisplayName, totalProjects, currentProjectIndex, doneOperations, totalOperations);
                    }
                }

                manifest.CurrentPhase = "UpdatingIndexes";
                recoveryService.WriteManifest(manifestPath, manifest);
                for (int setIndex = 0; setIndex < sets.Count; setIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    ReplaceIndexFile(sets[setIndex], manifest.ImageSets[setIndex]);
                }

                VerifyCompletedState(sets, manifest);

                manifest.TransactionStatus = TransactionStatuses.Completed;
                manifest.CurrentPhase = "Completed";
                manifest.CompletedAt = NowText();
                recoveryService.WriteManifest(manifestPath, manifest);
                return CreateSummary(manifest, manifestPath);
            }
            catch (Exception ex)
            {
                cancelled = ex is OperationCanceledException;
                manifest.Error = cancelled ? "用户取消，事务已进入回滚。" : ex.Message;
                manifest.CompletedAt = NowText();

                if (prepared)
                {
                    try
                    {
                        manifest.RollbackSourcePhase = manifest.CurrentPhase;
                        manifest.TransactionStatus = TransactionStatuses.RollingBack;
                        recoveryService.WriteManifest(manifestPath, manifest);
                    }
                    catch
                    {
                    }

                    string rollbackError;
                    if (!recoveryService.TryRollbackManifestWithHeldLock(manifestPath, project.ProjectPath, out rollbackError))
                    {
                        manifest.TransactionStatus = TransactionStatuses.Failed;
                        manifest.RequiresManualConfirmation = true;
                        manifest.Error = AppendError(manifest.Error, rollbackError);
                    }
                    else
                    {
                        manifest.TransactionStatus = TransactionStatuses.RolledBack;
                        manifest.CurrentPhase = "Restored";
                        manifest.RequiresManualConfirmation = false;
                    }
                }
                else
                {
                    manifest.TransactionStatus = TransactionStatuses.Failed;
                    manifest.CurrentPhase = "PreparationFailed";
                    manifest.RequiresManualConfirmation = false;
                    TryWriteFailureManifest(manifestPath, manifest);
                }

                return CreateSummary(manifest, manifestPath);
            }
            finally
            {
                if (projectLock != null)
                    projectLock.Dispose();
            }
        }

        private static void PrepareOperationMetadata(
            IList<ImageSetScanResult> sets,
            ProjectRepairManifest manifest,
            string transactionId,
            string logDirectory,
            CancellationToken cancellationToken)
        {
            for (int setIndex = 0; setIndex < sets.Count; setIndex++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                ImageSetScanResult set = sets[setIndex];
                string kind = set.Kind == ImageSetKind.Road ? "Road" : "Street";
                string safeTime = SanitizeFilePart(string.IsNullOrWhiteSpace(set.SegmentTime) ? "NoTime" : set.SegmentTime);
                string prefix = (setIndex + 1).ToString("D3") + "_" + kind + "_" + safeTime;

                for (int operationIndex = 0; operationIndex < set.Operations.Count; operationIndex++)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    ImageRepairOperation operation = set.Operations[operationIndex];
                    IndexLineInfo indexLine = set.IndexLines.FirstOrDefault(t => t.LineNumber == operation.LineNumber);
                    if (indexLine == null)
                        throw new InvalidDataException("找不到操作对应的 index 行：" + operation.LineNumber);

                    operation.Kind = kind;
                    operation.SegmentTime = set.SegmentTime ?? "";
                    operation.OldIndexLine = indexLine.OriginalText;
                    string tempName = "." + Path.GetFileName(operation.OldFullPath) + ".gjrepair." + transactionId.Substring(0, 12) + "." +
                                      (setIndex + 1).ToString("D3") + "." + (operationIndex + 1).ToString("D8") + ".tmp";
                    operation.TemporaryFullPath = Path.Combine(Path.GetDirectoryName(operation.OldFullPath), tempName);
                }

                manifest.ImageSets.Add(new ImageSetRepairManifest
                {
                    Kind = kind,
                    SegmentTime = set.SegmentTime,
                    IndexFilePath = set.IndexFilePath,
                    BackupIndexPath = Path.Combine(logDirectory, prefix + "_fileindex_backup.txt"),
                    OperationDetailPath = Path.Combine(logDirectory, prefix + "_operations.csv"),
                    OperationCount = set.Operations.Count
                });
            }
        }

        private static void PreflightProject(ProjectScanResult project, IEnumerable<ImageSetScanResult> sets, CancellationToken cancellationToken)
        {
            var checkedDirectories = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (ImageSetScanResult set in sets)
            {
                cancellationToken.ThrowIfCancellationRequested();
                PathSafetyService.EnsurePathInsideRoot(set.RootPath, project.ProjectPath, "图像集", false);
                PathSafetyService.EnsurePathInsideRoot(set.IndexFilePath, set.RootPath, "index", false);
                if (!File.Exists(set.IndexFilePath))
                    throw new FileNotFoundException("index 文件不存在。", set.IndexFilePath);
                EnsureWritableAndUnlocked(set.IndexFilePath, "index");
                if (string.IsNullOrWhiteSpace(set.IndexSha256) ||
                    !string.Equals(AtomicFileService.ComputeSha256(set.IndexFilePath), set.IndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("index完整内容已变化，不能执行未确认的修复计划：" + set.IndexFilePath);
                string indexDirectory = Path.GetDirectoryName(set.IndexFilePath);
                if (checkedDirectories.Add(indexDirectory))
                    EnsureDirectoryWritable(indexDirectory);

                string[] currentLines = TextFileFormatService.Read(set.IndexFilePath).Lines;
                var oldPaths = new HashSet<string>(set.Operations.Select(t => t.OldFullPath), StringComparer.OrdinalIgnoreCase);
                var newPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                var tempPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

                foreach (ImageRepairOperation operation in set.Operations)
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if (operation.LineNumber < 1 || operation.LineNumber > currentLines.Length ||
                        !string.Equals(currentLines[operation.LineNumber - 1], operation.OldIndexLine, StringComparison.Ordinal))
                        throw new InvalidDataException("index 已变化，不能执行旧修复计划：第 " + operation.LineNumber + " 行。");
                    if (!File.Exists(operation.OldFullPath))
                        throw new FileNotFoundException("待修复图片不存在。", operation.OldFullPath);
                    PathSafetyService.EnsurePathInsideRoot(operation.OldFullPath, set.RootPath, "待修复图片", false);
                    PathSafetyService.EnsurePathInsideRoot(operation.NewFullPath, set.RootPath, "目标图片", false);
                    PathSafetyService.EnsurePathInsideRoot(operation.TemporaryFullPath, set.RootPath, "临时图片", false);
                    EnsureReadableAndUnlocked(operation.OldFullPath, "待修复图片");
                    string imageDirectory = Path.GetDirectoryName(operation.OldFullPath);
                    if (checkedDirectories.Add(imageDirectory))
                        EnsureDirectoryWritable(imageDirectory);
                    if (!newPaths.Add(operation.NewFullPath))
                        throw new InvalidOperationException("修复后目标文件名重复：" + operation.NewFullPath);
                    if (!tempPaths.Add(operation.TemporaryFullPath) || File.Exists(operation.TemporaryFullPath))
                        throw new IOException("事务临时文件冲突：" + operation.TemporaryFullPath);
                }

                foreach (string newPath in newPaths)
                {
                    if (File.Exists(newPath) && !oldPaths.Contains(newPath))
                        throw new IOException("目标文件已存在：" + newPath);
                }
            }
        }

        private static void EnsureWritableAndUnlocked(string path, string label)
        {
            if ((File.GetAttributes(path) & FileAttributes.ReadOnly) != 0)
                throw new IOException(label + "为只读文件：" + path);
            using (new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
            }
        }

        private static void EnsureReadableAndUnlocked(string path, string label)
        {
            if ((File.GetAttributes(path) & FileAttributes.ReadOnly) != 0)
                throw new IOException(label + "为只读文件：" + path);
            using (new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.None))
            {
            }
        }

        private static void EnsureDirectoryWritable(string directory)
        {
            string probe = Path.Combine(directory, ".gjrepair_writecheck_" + Guid.NewGuid().ToString("N") + ".tmp");
            using (new FileStream(probe, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1, FileOptions.DeleteOnClose))
            {
            }
            if (File.Exists(probe))
                File.Delete(probe);
        }

        private void WritePreparationFiles(IList<ImageSetScanResult> sets, ProjectRepairManifest manifest, CancellationToken cancellationToken)
        {
            for (int i = 0; i < sets.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                ImageSetRepairManifest setManifest = manifest.ImageSets[i];
                setManifest.OriginalIndexSha256 = AtomicFileService.ComputeSha256(sets[i].IndexFilePath);
                if (!string.Equals(setManifest.OriginalIndexSha256, sets[i].IndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("准备事务时index完整内容已变化：" + sets[i].IndexFilePath);
                AtomicFileService.CopyFile(sets[i].IndexFilePath, manifest.ImageSets[i].BackupIndexPath);
                setManifest.BackupIndexSha256 = AtomicFileService.ComputeSha256(setManifest.BackupIndexPath);
                if (!string.Equals(setManifest.OriginalIndexSha256, setManifest.BackupIndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new IOException("index备份校验失败：" + sets[i].IndexFilePath);
                if (afterIndexBackupForTest != null)
                    afterIndexBackupForTest(sets[i].IndexFilePath);
                detailService.WriteOperations(setManifest.OperationDetailPath, sets[i].Operations, cancellationToken);
                setManifest.OperationDetailSha256 = AtomicFileService.ComputeSha256(setManifest.OperationDetailPath);

                string expectedPath = AtomicFileService.CreateTempPath(setManifest.BackupIndexPath + ".expected");
                try
                {
                    TextFileSnapshot format = TextFileFormatService.Read(setManifest.BackupIndexPath);
                    TextFileFormatService.Write(expectedPath, format, BuildUpdatedIndexLines(sets[i], format.Lines));
                    setManifest.UpdatedIndexSha256 = AtomicFileService.ComputeSha256(expectedPath);
                }
                finally
                {
                    if (File.Exists(expectedPath))
                        File.Delete(expectedPath);
                }
            }
        }

        private static void ValidateOriginalIndexes(
            IList<ImageSetScanResult> sets,
            ProjectRepairManifest manifest,
            string phase)
        {
            for (int i = 0; i < sets.Count; i++)
            {
                string actualHash = AtomicFileService.ComputeSha256(sets[i].IndexFilePath);
                if (!string.Equals(actualHash, manifest.ImageSets[i].OriginalIndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException(phase + "index完整内容已变化：" + sets[i].IndexFilePath);
            }
        }

        private static void ReplaceIndexFile(ImageSetScanResult set, ImageSetRepairManifest setManifest)
        {
            TextFileSnapshot format = TextFileFormatService.Read(setManifest.BackupIndexPath);
            string[] lines = BuildUpdatedIndexLines(set, format.Lines);
            string tempPath = AtomicFileService.CreateTempPath(set.IndexFilePath);
            try
            {
                TextFileFormatService.Write(tempPath, format, lines);
                string actualHash = AtomicFileService.ComputeSha256(set.IndexFilePath);
                if (!string.Equals(actualHash, setManifest.OriginalIndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("替换前index完整内容已变化：" + set.IndexFilePath);
                AtomicFileService.CommitTempFile(tempPath, set.IndexFilePath);
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        private static string[] BuildUpdatedIndexLines(ImageSetScanResult set, string[] sourceLines)
        {
            string[] lines = sourceLines.ToArray();
            foreach (ImageRepairOperation operation in set.Operations)
            {
                int index = operation.LineNumber - 1;
                if (index < 0 || index >= lines.Length || !string.Equals(lines[index], operation.OldIndexLine, StringComparison.Ordinal))
                    throw new InvalidDataException("写入前 index 已被修改：第 " + operation.LineNumber + " 行。");
                lines[index] = operation.NewIndexLine;
            }
            return lines;
        }

        private static void VerifyCompletedState(IList<ImageSetScanResult> sets, ProjectRepairManifest manifest)
        {
            for (int setIndex = 0; setIndex < sets.Count; setIndex++)
            {
                ImageSetScanResult set = sets[setIndex];
                string[] lines = TextFileFormatService.Read(set.IndexFilePath).Lines;
                foreach (ImageRepairOperation operation in set.Operations)
                {
                    if (!File.Exists(operation.NewFullPath) || File.Exists(operation.TemporaryFullPath))
                        throw new IOException("修复后图片状态校验失败：" + operation.NewFullPath);
                    int index = operation.LineNumber - 1;
                    if (index < 0 || index >= lines.Length || !string.Equals(lines[index], operation.NewIndexLine, StringComparison.Ordinal))
                        throw new InvalidDataException("修复后 index 校验失败：第 " + operation.LineNumber + " 行。");
                }
                string actualHash = AtomicFileService.ComputeSha256(set.IndexFilePath);
                if (!string.Equals(actualHash, manifest.ImageSets[setIndex].UpdatedIndexSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("修复后index完整哈希校验失败：" + set.IndexFilePath);
            }
        }

        private static string CreateBatchDirectory(string rootPath, string batchId)
        {
            string directory = Path.Combine(rootPath, "GJImageIndexRepairLogs", CreateUniqueName(batchId));
            PathSafetyService.EnsurePathInsideRoot(directory, rootPath, "批次日志", false);
            Directory.CreateDirectory(directory);
            PathSafetyService.EnsurePathInsideRoot(directory, rootPath, "批次日志", false);
            return directory;
        }

        private static void WriteBatchManifest(string path, RepairBatchManifest manifest)
        {
            var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            AtomicFileService.WriteAllText(path, serializer.Serialize(manifest), new UTF8Encoding(false));
        }

        private static void TryWriteBatchManifest(string path, RepairBatchManifest manifest, IList<string> warnings)
        {
            try
            {
                WriteBatchManifest(path, manifest);
            }
            catch (Exception ex)
            {
                warnings.Add("批次清单更新失败：" + ex.Message);
            }
        }

        public void RefreshBatchArtifacts(RepairBatchResult result)
        {
            if (result == null)
                return;
            try
            {
                if (!string.IsNullOrWhiteSpace(result.ReportPath))
                    reportService.ExportRepairReport(result.ReportPath, result.Projects);

                if (!string.IsNullOrWhiteSpace(result.BatchManifestPath) && File.Exists(result.BatchManifestPath))
                {
                    var serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
                    RepairBatchManifest manifest = serializer.Deserialize<RepairBatchManifest>(File.ReadAllText(result.BatchManifestPath, Encoding.UTF8));
                    if (manifest == null)
                        throw new InvalidDataException("批次清单为空。");
                    manifest.Projects = result.Projects.ToList();
                    manifest.Warnings = result.Warnings.ToList();
                    WriteBatchManifest(result.BatchManifestPath, manifest);
                }
            }
            catch (Exception ex)
            {
                result.Warnings.Add("追加恢复结果到批次报告失败：" + ex.Message);
            }
        }

        private static ProjectRepairSummary CreateInitialSummary(ProjectScanResult project)
        {
            if (project.Status == RepairStatus.Repairable)
                return CreateStatusSummary(project, "Pending", "等待处理。", false);
            if (project.Status == RepairStatus.NeedConfirm)
                return CreateStatusSummary(project, TransactionStatuses.Failed, project.Summary, true);
            if (project.Status == RepairStatus.CannotRepair)
                return CreateStatusSummary(project, TransactionStatuses.Failed, project.Summary, false);
            return CreateStatusSummary(project, "Skipped", "无需修复：" + project.Summary, false);
        }

        private static ProjectRepairSummary CreateBlockedSummary(ProjectScanResult project)
        {
            if (project.Status == RepairStatus.NeedConfirm)
                return CreateStatusSummary(project, TransactionStatuses.Failed, "重新扫描后需人工确认：" + project.Summary, true);
            if (project.Status == RepairStatus.CannotRepair)
                return CreateStatusSummary(project, TransactionStatuses.Failed, "重新扫描后无法自动修复：" + project.Summary, false);
            return CreateStatusSummary(project, "Skipped", "重新扫描后已无需修复：" + project.Summary, false);
        }

        private static ProjectRepairSummary CreateStatusSummary(ProjectScanResult project, string status, string error, bool manual)
        {
            return new ProjectRepairSummary
            {
                ProjectName = project.ProjectName,
                ProjectPath = project.ProjectPath,
                Status = status,
                Error = error,
                RequiresManualConfirmation = manual
            };
        }

        private static void ReplaceSummary(IList<ProjectRepairSummary> summaries, string projectPath, ProjectRepairSummary replacement)
        {
            for (int i = 0; i < summaries.Count; i++)
            {
                if (string.Equals(summaries[i].ProjectPath, projectPath, StringComparison.OrdinalIgnoreCase))
                {
                    summaries[i] = replacement;
                    return;
                }
            }
            summaries.Add(replacement);
        }

        private static string CreateUniqueName(string id)
        {
            return DateTime.Now.ToString("yyyyMMddHHmmssfff") + "_" + id.Substring(0, 8);
        }

        private static string SanitizeFilePart(string value)
        {
            foreach (char invalid in Path.GetInvalidFileNameChars())
                value = value.Replace(invalid, '_');
            return value;
        }

        private void TryWriteFailureManifest(string path, ProjectRepairManifest manifest)
        {
            try
            {
                recoveryService.WriteManifest(path, manifest);
            }
            catch (Exception ex)
            {
                manifest.Error = AppendError(manifest.Error, "失败清单写入失败：" + ex.Message);
            }
        }

        private static ProjectRepairSummary CreateSummary(ProjectRepairManifest manifest, string manifestPath)
        {
            return new ProjectRepairSummary
            {
                ProjectName = manifest.ProjectName,
                ProjectPath = manifest.ProjectPath,
                TransactionId = manifest.TransactionId,
                Status = manifest.TransactionStatus,
                Error = manifest.Error,
                RequiresManualConfirmation = manifest.RequiresManualConfirmation,
                ProjectManifestPath = File.Exists(manifestPath) ? manifestPath : ""
            };
        }

        private static void AddSummaryCount(RepairBatchResult result, ProjectRepairSummary summary)
        {
            if (string.Equals(summary.Status, TransactionStatuses.Completed, StringComparison.OrdinalIgnoreCase))
                result.SuccessCount++;
            else if (string.Equals(summary.Status, TransactionStatuses.RolledBack, StringComparison.OrdinalIgnoreCase))
                result.RolledBackCount++;
            else if (string.Equals(summary.Status, TransactionStatuses.Failed, StringComparison.OrdinalIgnoreCase))
                result.FailedCount++;
            if (summary.RequiresManualConfirmation)
                result.NeedConfirmCount++;
        }

        private static string AppendError(string current, string addition)
        {
            return string.IsNullOrEmpty(current) ? addition : current + "；" + addition;
        }

        private static string NowText()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
        }

        private static void Report(IProgress<RepairProgress> progress, string message, int total, int current, int itemDone, int itemTotal)
        {
            if (progress == null)
                return;
            progress.Report(new RepairProgress
            {
                Message = message,
                TotalProjects = total,
                CurrentProjectIndex = current,
                CurrentProjectDoneItems = itemDone,
                CurrentProjectTotalItems = itemTotal
            });
        }
    }
}
