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
    public sealed class RecoveryService
    {
        private readonly OperationDetailService detailService = new OperationDetailService();
        private readonly JavaScriptSerializer serializer = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };

        public ProjectTransactionState InspectProject(string projectPath)
        {
            return InspectProject(projectPath, CancellationToken.None);
        }

        public ProjectTransactionState InspectProject(string projectPath, CancellationToken cancellationToken)
        {
            var result = new ProjectTransactionState();
            string logRoot = Path.Combine(projectPath, "RepairLogs");
            if (!Directory.Exists(logRoot))
                return result;

            PathSafetyService.EnsurePathInsideRoot(logRoot, projectPath, "RepairLogs", false);
            foreach (string manifestPath in PathSafetyService.EnumerateFilesSafe(logRoot, "repair_manifest.json", true, cancellationToken))
            {
                cancellationToken.ThrowIfCancellationRequested();
                try
                {
                    if (IsLegacyManifest(manifestPath))
                    {
                        result.HasHistoricalCompleted = true;
                        continue;
                    }

                    ProjectRepairManifest manifest = ReadManifest(manifestPath);
                    ValidateManifestLocation(manifestPath, manifest, projectPath);
                    string status = manifest.TransactionStatus ?? "";
                    if (string.Equals(status, TransactionStatuses.Completed, StringComparison.OrdinalIgnoreCase))
                    {
                        result.HasHistoricalCompleted = true;
                        foreach (ImageSetRepairManifest set in manifest.ImageSets ?? new List<ImageSetRepairManifest>())
                        {
                            if (!string.IsNullOrWhiteSpace(set.IndexFilePath) &&
                                !result.CompletedIndexPaths.Contains(set.IndexFilePath, StringComparer.OrdinalIgnoreCase))
                                result.CompletedIndexPaths.Add(Path.GetFullPath(set.IndexFilePath));
                        }
                    }
                    else if (IsRecoverableStatus(status))
                        result.HasRecoverableTransaction = true;
                    else if (string.Equals(status, TransactionStatuses.Failed, StringComparison.OrdinalIgnoreCase) && manifest.RequiresManualConfirmation)
                        result.RequiresManualConfirmation = true;
                }
                catch (Exception ex)
                {
                    result.RequiresManualConfirmation = true;
                    result.Summary = "修复清单无法读取：" + Path.GetFileName(Path.GetDirectoryName(manifestPath)) + "（" + ex.Message + "）";
                }
            }

            if (result.RequiresManualConfirmation && string.IsNullOrEmpty(result.Summary))
                result.Summary = "存在回滚冲突，需人工确认";
            else if (result.HasRecoverableTransaction && string.IsNullOrEmpty(result.Summary))
                result.Summary = "存在未完成事务，可由一键修复先安全回滚";
            return result;
        }

        public RecoveryBatchResult RecoverPendingTransactions(
            string rootPath,
            IProgress<RepairProgress> progress,
            CancellationToken cancellationToken)
        {
            var result = new RecoveryBatchResult();
            string[] manifests = PathSafetyService.EnumerateFilesSafe(rootPath, "repair_manifest.json", true, cancellationToken)
                .OrderBy(t => t, StringComparer.OrdinalIgnoreCase)
                .ToArray();

            for (int i = 0; i < manifests.Length; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                string manifestPath = manifests[i];
                ProjectRepairManifest manifest;
                try
                {
                    if (IsLegacyManifest(manifestPath))
                        continue;
                    manifest = ReadManifest(manifestPath);
                    ValidateManifestLocation(manifestPath, manifest, rootPath);
                }
                catch (Exception ex)
                {
                    result.NeedConfirmCount++;
                    result.Warnings.Add("清单读取失败，需人工确认：" + manifestPath + "；" + ex.Message);
                    continue;
                }

                if (!IsRecoverableStatus(manifest.TransactionStatus))
                    continue;

                Report(progress, "正在恢复未完成事务：" + manifest.ProjectName, manifests.Length, i + 1);
                string error;
                if (TryRollbackManifest(manifestPath, rootPath, out error))
                    result.RecoveredCount++;
                else
                {
                    result.NeedConfirmCount++;
                    result.Warnings.Add((manifest.ProjectName ?? manifestPath) + "：" + error);
                }
            }

            return result;
        }

        public bool TryRollbackManifest(string manifestPath, string allowedRootPath, out string error)
        {
            return TryRollbackManifestCore(manifestPath, allowedRootPath, true, out error);
        }

        internal bool TryRollbackManifestWithHeldLock(string manifestPath, string allowedRootPath, out string error)
        {
            return TryRollbackManifestCore(manifestPath, allowedRootPath, false, out error);
        }

        private bool TryRollbackManifestCore(string manifestPath, string allowedRootPath, bool acquireProjectLock, out string error)
        {
            error = null;
            ProjectRepairManifest manifest = null;
            FileStream projectLock = null;
            try
            {
                manifest = ReadManifest(manifestPath);
                ValidateManifestLocation(manifestPath, manifest, allowedRootPath);
                if (acquireProjectLock)
                    projectLock = ProjectLockService.Acquire(manifest.ProjectPath);
                string sourcePhase = GetRollbackSourcePhase(manifest);
                List<ImageSetRecoveryPlan> plans = BuildRecoveryPlans(manifest, sourcePhase);

                manifest.RollbackSourcePhase = sourcePhase;
                manifest.TransactionStatus = TransactionStatuses.RollingBack;
                manifest.CurrentPhase = "Restoring";
                WriteManifest(manifestPath, manifest);

                if (IsFinalStage(sourcePhase))
                {
                    // Final files may occupy another operation's old path. Move every final
                    // file back to its own deterministic temporary path before restoring olds.
                    foreach (ImageSetRecoveryPlan plan in plans)
                    {
                        foreach (ImageRepairOperation operation in plan.Operations.AsEnumerable().Reverse())
                        {
                            if (File.Exists(operation.NewFullPath))
                            {
                                if (File.Exists(operation.TemporaryFullPath))
                                    throw new IOException("回滚时新文件与临时文件同时存在：" + operation.NewFullPath);
                                File.Move(operation.NewFullPath, operation.TemporaryFullPath);
                            }
                        }
                    }
                }

                manifest.CurrentPhase = "RestoringOldNames";
                WriteManifest(manifestPath, manifest);
                foreach (ImageSetRecoveryPlan plan in plans)
                {
                    foreach (ImageRepairOperation operation in plan.Operations.AsEnumerable().Reverse())
                    {
                        if (File.Exists(operation.TemporaryFullPath))
                        {
                            if (File.Exists(operation.OldFullPath))
                                throw new IOException("回滚时原文件与临时文件同时存在：" + operation.OldFullPath);
                            File.Move(operation.TemporaryFullPath, operation.OldFullPath);
                        }
                    }
                }

                foreach (ImageSetRecoveryPlan plan in plans)
                    RestoreIndex(plan);

                ValidateRollbackCompleted(plans);
                manifest.TransactionStatus = TransactionStatuses.RolledBack;
                manifest.CurrentPhase = "Restored";
                manifest.CompletedAt = NowText();
                manifest.RequiresManualConfirmation = false;
                WriteManifest(manifestPath, manifest);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                if (manifest != null)
                {
                    manifest.TransactionStatus = TransactionStatuses.Failed;
                    manifest.CurrentPhase = "RollbackConflict";
                    manifest.CompletedAt = NowText();
                    manifest.Error = AppendError(manifest.Error, "回滚失败：" + ex.Message);
                    manifest.RequiresManualConfirmation = true;
                    try
                    {
                        WriteManifest(manifestPath, manifest);
                    }
                    catch (Exception writeException)
                    {
                        error += "；清单更新失败：" + writeException.Message;
                    }
                }
                return false;
            }
            finally
            {
                if (projectLock != null)
                    projectLock.Dispose();
            }
        }

        public void WriteManifest(string path, ProjectRepairManifest manifest)
        {
            AtomicFileService.WriteAllText(path, serializer.Serialize(manifest), new UTF8Encoding(false));
        }

        private List<ImageSetRecoveryPlan> BuildRecoveryPlans(ProjectRepairManifest manifest, string sourcePhase)
        {
            if (manifest.SchemaVersion != 3)
                throw new InvalidDataException("修复清单版本不受当前工具支持，不能自动回滚。");
            if (string.IsNullOrWhiteSpace(manifest.ProjectPath) || string.IsNullOrWhiteSpace(manifest.LogDirectory))
                throw new InvalidDataException("修复清单缺少工程或日志目录。");

            string projectRoot = NormalizeDirectory(manifest.ProjectPath);
            string logRoot = NormalizeDirectory(manifest.LogDirectory);
            if (!IsUnderDirectory(logRoot, Path.Combine(projectRoot, "RepairLogs")))
                throw new InvalidDataException("修复清单日志目录越界。");

            var plans = new List<ImageSetRecoveryPlan>();
            foreach (ImageSetRepairManifest set in manifest.ImageSets ?? new List<ImageSetRepairManifest>())
            {
                ValidateManifestPath(set.IndexFilePath, projectRoot, "index");
                ValidateManifestPath(set.BackupIndexPath, logRoot, "index 备份");
                ValidateManifestPath(set.OperationDetailPath, logRoot, "操作明细");
                if (!File.Exists(set.BackupIndexPath))
                    throw new FileNotFoundException("index 备份不存在。", set.BackupIndexPath);
                if (!File.Exists(set.OperationDetailPath))
                    throw new FileNotFoundException("操作明细不存在。", set.OperationDetailPath);
                if (string.IsNullOrWhiteSpace(set.OperationDetailSha256) ||
                    !string.Equals(AtomicFileService.ComputeSha256(set.OperationDetailPath), set.OperationDetailSha256, StringComparison.OrdinalIgnoreCase))
                    throw new InvalidDataException("操作明细哈希不一致，不能自动回滚：" + set.OperationDetailPath);

                List<ImageRepairOperation> operations = detailService.ReadOperations(set.OperationDetailPath);
                if (operations.Count != set.OperationCount)
                    throw new InvalidDataException("操作明细数量与清单不一致：" + set.OperationDetailPath);

                var plan = new ImageSetRecoveryPlan { Manifest = set, Operations = operations };
                ValidateOperationsForRecovery(plan, projectRoot, sourcePhase);
                ValidateIndexForRecovery(plan);
                plans.Add(plan);
            }

            return plans;
        }

        private void ValidateOperationsForRecovery(ImageSetRecoveryPlan plan, string projectRoot, string sourcePhase)
        {
            var oldPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var newPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var tempPaths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            foreach (ImageRepairOperation operation in plan.Operations)
            {
                ValidateManifestPath(operation.OldFullPath, projectRoot, "旧图片");
                ValidateManifestPath(operation.NewFullPath, projectRoot, "新图片");
                ValidateManifestPath(operation.TemporaryFullPath, projectRoot, "临时图片");
                if (!oldPaths.Add(operation.OldFullPath) || !newPaths.Add(operation.NewFullPath) || !tempPaths.Add(operation.TemporaryFullPath))
                    throw new InvalidDataException("操作明细存在重复路径。");
            }

            if (tempPaths.Overlaps(oldPaths) || tempPaths.Overlaps(newPaths))
                throw new InvalidDataException("事务临时路径与图片路径重叠。");

            foreach (ImageRepairOperation operation in plan.Operations)
            {
                bool oldExists = File.Exists(operation.OldFullPath);
                bool newExists = File.Exists(operation.NewFullPath);
                bool tempExists = File.Exists(operation.TemporaryFullPath);
                int existingCount = IsFinalStage(sourcePhase)
                    ? (newExists ? 1 : 0) + (tempExists ? 1 : 0)
                    : (oldExists ? 1 : 0) + (tempExists ? 1 : 0);
                if (existingCount != 1)
                    throw new IOException("旧/新/临时文件状态冲突或缺失：" + operation.OldFullPath);
                if (string.Equals(sourcePhase, "Prepared", StringComparison.OrdinalIgnoreCase) && !oldExists)
                    throw new IOException("Prepared 事务中的图片已发生变化：" + operation.OldFullPath);
            }
        }

        private static void ValidateIndexForRecovery(ImageSetRecoveryPlan plan)
        {
            if (string.IsNullOrWhiteSpace(plan.Manifest.OriginalIndexSha256) ||
                string.IsNullOrWhiteSpace(plan.Manifest.UpdatedIndexSha256) ||
                string.IsNullOrWhiteSpace(plan.Manifest.BackupIndexSha256))
                throw new InvalidDataException("修复清单缺少完整index哈希，不能自动回滚。");

            string backupHash = AtomicFileService.ComputeSha256(plan.Manifest.BackupIndexPath);
            if (!string.Equals(backupHash, plan.Manifest.BackupIndexSha256, StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(backupHash, plan.Manifest.OriginalIndexSha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("index备份哈希不一致，需人工确认。");
            if (!File.Exists(plan.Manifest.IndexFilePath))
                throw new FileNotFoundException("当前index不存在，不能自动覆盖恢复。", plan.Manifest.IndexFilePath);
            string currentHash = AtomicFileService.ComputeSha256(plan.Manifest.IndexFilePath);
            if (!string.Equals(currentHash, plan.Manifest.OriginalIndexSha256, StringComparison.OrdinalIgnoreCase) &&
                !string.Equals(currentHash, plan.Manifest.UpdatedIndexSha256, StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("当前index存在未知修改，不能自动覆盖恢复。");

            string[] backupLines = TextFileFormatService.Read(plan.Manifest.BackupIndexPath).Lines;

            foreach (ImageRepairOperation operation in plan.Operations)
            {
                int index = operation.LineNumber - 1;
                if (index < 0 || index >= backupLines.Length || !string.Equals(backupLines[index], operation.OldIndexLine, StringComparison.Ordinal))
                    throw new InvalidDataException("index 备份与操作明细不一致：第 " + operation.LineNumber + " 行。");

            }
        }

        private static void RestoreIndex(ImageSetRecoveryPlan plan)
        {
            AtomicFileService.CopyFile(plan.Manifest.BackupIndexPath, plan.Manifest.IndexFilePath);
        }

        private static void ValidateRollbackCompleted(IEnumerable<ImageSetRecoveryPlan> plans)
        {
            var oldPaths = new HashSet<string>(plans.SelectMany(t => t.Operations).Select(t => t.OldFullPath), StringComparer.OrdinalIgnoreCase);
            foreach (ImageSetRecoveryPlan plan in plans)
            {
                foreach (ImageRepairOperation operation in plan.Operations)
                {
                    bool unexpectedNew = !oldPaths.Contains(operation.NewFullPath) && File.Exists(operation.NewFullPath);
                    if (!File.Exists(operation.OldFullPath) || unexpectedNew || File.Exists(operation.TemporaryFullPath))
                        throw new IOException("回滚后的图片状态不完整：" + operation.OldFullPath);
                }
            }
        }

        private ProjectRepairManifest ReadManifest(string path)
        {
            string json = File.ReadAllText(path, Encoding.UTF8);
            ProjectRepairManifest manifest = serializer.Deserialize<ProjectRepairManifest>(json);
            if (manifest == null)
                throw new InvalidDataException("修复清单为空。");
            return manifest;
        }

        private static bool IsLegacyManifest(string path)
        {
            string json = File.ReadAllText(path, Encoding.UTF8);
            if (string.IsNullOrWhiteSpace(json))
                throw new InvalidDataException("修复清单为空。");

            var parser = new JavaScriptSerializer { MaxJsonLength = int.MaxValue };
            var root = parser.DeserializeObject(json) as Dictionary<string, object>;
            if (root == null)
                throw new InvalidDataException("修复清单不是有效 JSON 对象。");
            if (root.ContainsKey("SchemaVersion") || root.ContainsKey("TransactionStatus"))
                return false;

            RequireLegacyString(root, "ProjectName");
            RequireLegacyString(root, "ProjectPath");
            RequireLegacyString(root, "LogDirectory");
            object imageSetsValue;
            object[] imageSets;
            if (!root.TryGetValue("ImageSets", out imageSetsValue) || (imageSets = imageSetsValue as object[]) == null || imageSets.Length == 0)
                throw new InvalidDataException("旧版修复清单缺少 ImageSets。");

            foreach (object value in imageSets)
            {
                var set = value as Dictionary<string, object>;
                if (set == null)
                    throw new InvalidDataException("旧版修复清单 ImageSets 格式无效。");
                RequireLegacyString(set, "IndexFilePath");
                RequireLegacyString(set, "BackupIndexPath");
                object operationsValue;
                if (!set.TryGetValue("Operations", out operationsValue) || !(operationsValue is object[]))
                    throw new InvalidDataException("旧版修复清单缺少 Operations。");
            }
            return true;
        }

        private static void RequireLegacyString(IDictionary<string, object> values, string name)
        {
            object value;
            if (!values.TryGetValue(name, out value) || string.IsNullOrWhiteSpace(value as string))
                throw new InvalidDataException("旧版修复清单缺少 " + name + "。");
        }

        private static bool IsRecoverableStatus(string status)
        {
            return string.Equals(status, TransactionStatuses.Prepared, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, TransactionStatuses.InProgress, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, TransactionStatuses.RollingBack, StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(status, "Rollback", StringComparison.OrdinalIgnoreCase);
        }

        private static string GetRollbackSourcePhase(ProjectRepairManifest manifest)
        {
            if (string.Equals(manifest.CurrentPhase, "RestoringOldNames", StringComparison.OrdinalIgnoreCase))
                return manifest.CurrentPhase;

            string phase = string.IsNullOrWhiteSpace(manifest.RollbackSourcePhase)
                ? manifest.CurrentPhase
                : manifest.RollbackSourcePhase;
            if (string.Equals(phase, "Prepared", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(phase, "MovingImagesToTemporary", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(phase, "MovingImagesToFinal", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(phase, "UpdatingIndexes", StringComparison.OrdinalIgnoreCase) ||
                string.Equals(phase, "RestoringOldNames", StringComparison.OrdinalIgnoreCase))
                return phase;
            throw new InvalidDataException("无法判断未完成事务的中断阶段：" + phase);
        }

        private static bool IsFinalStage(string phase)
        {
            return string.Equals(phase, "MovingImagesToFinal", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(phase, "UpdatingIndexes", StringComparison.OrdinalIgnoreCase);
        }

        private static void ValidateManifestPath(string path, string root, string label)
        {
            if (string.IsNullOrWhiteSpace(path))
                throw new InvalidDataException(label + "路径为空。");
            PathSafetyService.EnsurePathInsideRoot(path, root, label, false);
        }

        private static void ValidateManifestLocation(string manifestPath, ProjectRepairManifest manifest, string allowedRootPath)
        {
            if (string.IsNullOrWhiteSpace(allowedRootPath))
                throw new InvalidDataException("缺少本次恢复允许的根目录。");
            string projectPath = Path.GetFullPath(manifest.ProjectPath ?? "");
            string allowedRoot = Path.GetFullPath(allowedRootPath);
            if (!PathSafetyService.IsSameOrUnderDirectory(projectPath, allowedRoot))
                throw new InvalidDataException("修复清单指向本次选择目录之外的工程，已拒绝恢复：" + projectPath);
            PathSafetyService.EnsurePathInsideRoot(projectPath, allowedRoot, "工程", true);

            string logDirectory = Path.GetFullPath(manifest.LogDirectory ?? "");
            string repairRoot = Path.Combine(projectPath, "RepairLogs");
            PathSafetyService.EnsurePathInsideRoot(logDirectory, repairRoot, "修复清单日志", false);

            string actualDirectory = Path.GetFullPath(Path.GetDirectoryName(manifestPath));
            if (!string.Equals(actualDirectory.TrimEnd(Path.DirectorySeparatorChar), logDirectory.TrimEnd(Path.DirectorySeparatorChar), StringComparison.OrdinalIgnoreCase) ||
                !string.Equals(Path.GetFileName(manifestPath), "repair_manifest.json", StringComparison.OrdinalIgnoreCase))
                throw new InvalidDataException("修复清单实际位置与清单声明不一致，已拒绝恢复。");
        }

        private static bool IsUnderDirectory(string path, string root)
        {
            string fullPath = Path.GetFullPath(path);
            string fullRoot = NormalizeDirectory(root);
            return fullPath.StartsWith(fullRoot, StringComparison.OrdinalIgnoreCase);
        }

        private static string NormalizeDirectory(string path)
        {
            string fullPath = Path.GetFullPath(path).TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
            return fullPath + Path.DirectorySeparatorChar;
        }

        private static string AppendError(string current, string addition)
        {
            return string.IsNullOrEmpty(current) ? addition : current + "；" + addition;
        }

        private static string NowText()
        {
            return DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff");
        }

        private static void Report(IProgress<RepairProgress> progress, string message, int total, int current)
        {
            if (progress == null)
                return;
            progress.Report(new RepairProgress
            {
                Message = message,
                TotalProjects = total,
                CurrentProjectIndex = current
            });
        }

        private sealed class ImageSetRecoveryPlan
        {
            public ImageSetRepairManifest Manifest { get; set; }
            public List<ImageRepairOperation> Operations { get; set; }
        }
    }
}
