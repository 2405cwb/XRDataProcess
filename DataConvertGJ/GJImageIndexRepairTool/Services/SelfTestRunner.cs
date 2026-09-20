using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Web.Script.Serialization;

namespace GJImageIndexRepairTool.Services
{
    internal static class SelfTestRunner
    {
        public static int Run(string resultPath)
        {
            string workRoot = Path.Combine(Path.GetDirectoryName(resultPath), "fixture_" + Guid.NewGuid().ToString("N"));
            var messages = new List<string>();
            try
            {
                Directory.CreateDirectory(workRoot);
                TestCsvRoundTrip(workRoot);
                messages.Add("PASS CSV 可逆转义");
                TestInterruptedTransactionRecovery(workRoot);
                messages.Add("PASS InProgress 安全回滚");
                TestConflictDoesNotOverwrite(workRoot);
                messages.Add("PASS 冲突状态不覆盖未知文件");
                TestOverlappingNameRecovery(workRoot);
                messages.Add("PASS 新旧文件名重叠时可安全回滚");
                TestLargeOperationJournal(workRoot);
                messages.Add("PASS 50000条操作明细流式读写");
                TestMultiSegmentRepair(workRoot);
                messages.Add("PASS 多分段路面与景观完整修复");
                TestRecoveryRootBoundary(workRoot);
                messages.Add("PASS 恢复清单不能越过选择根目录");
                TestInvalidManifestNeedsConfirmation(workRoot);
                messages.Add("PASS 损坏清单进入人工确认");
                TestIndexEncodingRoundTrip(workRoot);
                messages.Add("PASS UTF-8中文index格式保留");
                TestProjectLock(workRoot);
                messages.Add("PASS 工程并发互斥锁");
                TestScanFailureIsolation(workRoot);
                messages.Add("PASS 单工程扫描失败不阻断批次");
                TestBlockingImageSetPreventsPartialRepair(workRoot);
                messages.Add("PASS 阻断图像集禁止工程局部修复");
                TestUnsafeIndexPathsRejected(workRoot);
                messages.Add("PASS 索引路径越界被拒绝");
                TestSequenceGapRejected(workRoot);
                messages.Add("PASS 成对缺图造成的桩号断档被拒绝");
                TestIncompleteSegmentMappingNeedsConfirmation(workRoot);
                messages.Add("PASS 分段时间缺失进入人工确认");
                TestRelativeFileNameConflictNeedsConfirmation(workRoot);
                messages.Add("PASS 相对桩号与文件名冲突进入人工确认");
                TestOccupiedIndexBlocksRepair(workRoot);
                messages.Add("PASS 执行前index占用阻断修复");
                TestClampedEndpointSequence(workRoot);
                messages.Add("PASS 非整除终点短步修复");
                TestRegularIntervalMayStopBeforeEndpoint(workRoot);
                messages.Add("PASS 无额外原图时按完整采集间隔结束");
                TestRepairedStateBoundToImageSet(workRoot);
                messages.Add("PASS 已修复状态按图像集关联");
                TestBatchManifestFailureStopsNextProject(workRoot);
                messages.Add("PASS 批次清单失败停止后续工程");
                TestMaterialDrFilesMergedByTime(workRoot);
                messages.Add("PASS 同时间材质DR合并为单采集段");
                TestConfirmedPlanChangeIsBlocked(workRoot);
                messages.Add("PASS 最终确认后计划变化被阻断");
                TestPreparationIndexChangeIsBlocked(workRoot);
                messages.Add("PASS index备份后的外部改动被阻断");
                TestMissingIriNeedsConfirmation(workRoot);
                messages.Add("PASS IRI缺失进入人工确认");
                TestAggregateStatusPriority();
                messages.Add("PASS 混合图像集状态按阻断优先聚合");
                TestRecoveryRejectsUnknownIndexChanges(workRoot);
                messages.Add("PASS 恢复拒绝未知index改动与损坏备份");
                TestMissingImageCategoryNeedsConfirmation(workRoot);
                messages.Add("PASS 整类路面或景观缺失进入人工确认");
                TestMaterialDrGapNeedsConfirmation(workRoot);
                messages.Add("PASS DR材质分段缺口进入人工确认");
                TestCandidateWithMissingSideIsReported(workRoot);
                messages.Add("PASS 图片侧或里程侧全缺仍进入报告");
                TestCancellationIsNotSwallowed(workRoot);
                messages.Add("PASS 扫描与最终重扫取消信号不被吞掉");
                messages.Add("SELFTEST PASSED");
                WriteResult(resultPath, messages);
                return 0;
            }
            catch (Exception ex)
            {
                messages.Add("SELFTEST FAILED: " + ex);
                WriteResult(resultPath, messages);
                return 1;
            }
            finally
            {
                if (Directory.Exists(workRoot))
                    Directory.Delete(workRoot, true);
            }
        }

        private static void TestCsvRoundTrip(string workRoot)
        {
            string path = Path.Combine(workRoot, "roundtrip.csv");
            var expected = new ImageRepairOperation
            {
                Kind = "Road,主图",
                SegmentTime = "20260820\"A",
                LineNumber = 7,
                OldMileText = "1.000",
                NewMileText = "2.000",
                OldMileMeters = 1000,
                NewMileMeters = 2000,
                OldFileName = "旧,图\".jpg",
                NewFileName = "新图.jpg",
                OldFullPath = @"D:\旧,目录\旧图.jpg",
                NewFullPath = @"D:\新目录\新图.jpg",
                TemporaryFullPath = @"D:\临时\图.tmp",
                OldIndexLine = "旧行\r\n续行",
                NewIndexLine = "新行"
            };

            var service = new OperationDetailService();
            service.WriteOperations(path, new[] { expected });
            ImageRepairOperation actual = service.ReadOperations(path).Single();
            AssertEqual(expected.Kind, actual.Kind, "Kind");
            AssertEqual(expected.SegmentTime, actual.SegmentTime, "SegmentTime");
            AssertEqual(expected.OldFileName, actual.OldFileName, "OldFileName");
            AssertEqual(expected.OldIndexLine, actual.OldIndexLine, "OldIndexLine");
            AssertEqual(expected.TemporaryFullPath, actual.TemporaryFullPath, "TemporaryFullPath");
        }

        private static void TestInterruptedTransactionRecovery(string workRoot)
        {
            RecoveryFixture fixture = CreateFixture(Path.Combine(workRoot, "recover"));
            File.Move(fixture.Operation.OldFullPath, fixture.Operation.TemporaryFullPath);
            fixture.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            fixture.Manifest.CurrentPhase = "MovingImagesToTemporary";
            fixture.Recovery.WriteManifest(fixture.ManifestPath, fixture.Manifest);

            string error;
            string projectPath = Path.GetDirectoryName(Path.GetDirectoryName(fixture.Manifest.LogDirectory));
            using (ProjectLockService.Acquire(projectPath))
            {
                if (!fixture.Recovery.TryRollbackManifestWithHeldLock(fixture.ManifestPath, projectPath, out error))
                    throw new InvalidOperationException("预期回滚成功：" + error);
            }
            if (!File.Exists(fixture.Operation.OldFullPath) || File.Exists(fixture.Operation.NewFullPath) || File.Exists(fixture.Operation.TemporaryFullPath))
                throw new InvalidOperationException("回滚后的图片状态不正确。");
            AssertEqual(fixture.Operation.OldIndexLine, File.ReadAllLines(fixture.IndexPath, Encoding.Default)[0], "恢复后的 index");

            ProjectRepairManifest restored = new JavaScriptSerializer().Deserialize<ProjectRepairManifest>(File.ReadAllText(fixture.ManifestPath, Encoding.UTF8));
            AssertEqual(TransactionStatuses.RolledBack, restored.TransactionStatus, "回滚状态");
        }

        private static void TestConflictDoesNotOverwrite(string workRoot)
        {
            RecoveryFixture fixture = CreateFixture(Path.Combine(workRoot, "conflict"));
            File.WriteAllText(fixture.Operation.TemporaryFullPath, "未知临时文件", Encoding.UTF8);
            byte[] oldBefore = File.ReadAllBytes(fixture.Operation.OldFullPath);
            byte[] tempBefore = File.ReadAllBytes(fixture.Operation.TemporaryFullPath);
            fixture.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            fixture.Manifest.CurrentPhase = "MovingImagesToTemporary";
            fixture.Recovery.WriteManifest(fixture.ManifestPath, fixture.Manifest);

            string error;
            if (fixture.Recovery.TryRollbackManifest(fixture.ManifestPath, Path.GetDirectoryName(Path.GetDirectoryName(fixture.Manifest.LogDirectory)), out error))
                throw new InvalidOperationException("冲突状态不应自动回滚。");
            if (!oldBefore.SequenceEqual(File.ReadAllBytes(fixture.Operation.OldFullPath)) ||
                !tempBefore.SequenceEqual(File.ReadAllBytes(fixture.Operation.TemporaryFullPath)))
                throw new InvalidOperationException("冲突检测覆盖了未知文件。");

            ProjectRepairManifest failed = new JavaScriptSerializer().Deserialize<ProjectRepairManifest>(File.ReadAllText(fixture.ManifestPath, Encoding.UTF8));
            if (!failed.RequiresManualConfirmation || failed.TransactionStatus != TransactionStatuses.Failed)
                throw new InvalidOperationException("冲突清单未标记需人工确认。");
        }

        private static void TestOverlappingNameRecovery(string workRoot)
        {
            string projectPath = Path.Combine(workRoot, "overlap");
            string imageDirectory = Path.Combine(projectPath, "Images", "20260820130000", "Pack1");
            string indexDirectory = Path.GetDirectoryName(imageDirectory);
            string logDirectory = Path.Combine(projectPath, "RepairLogs", "fixture");
            Directory.CreateDirectory(imageDirectory);
            Directory.CreateDirectory(logDirectory);

            string old1 = Path.Combine(imageDirectory, "Project_1.000.jpg");
            string old2 = Path.Combine(imageDirectory, "Project_2.000.jpg");
            string new2 = Path.Combine(imageDirectory, "Project_3.000.jpg");
            string temp1 = Path.Combine(imageDirectory, ".Project_1.tmp");
            string temp2 = Path.Combine(imageDirectory, ".Project_2.tmp");
            File.WriteAllBytes(old1, new byte[] { 1 });
            File.WriteAllBytes(old2, new byte[] { 2 });

            string indexPath = Path.Combine(indexDirectory, "fileindex.txt");
            string backupPath = Path.Combine(logDirectory, "fileindex_backup.txt");
            string detailPath = Path.Combine(logDirectory, "operations.csv");
            string[] oldLines =
            {
                "Project->1.000->Pack1->Project_1.000.jpg",
                "Project->2.000->Pack1->Project_2.000.jpg"
            };
            File.WriteAllLines(indexPath, oldLines, Encoding.Default);
            File.Copy(indexPath, backupPath);

            var operations = new[]
            {
                new ImageRepairOperation
                {
                    Kind = "Road", SegmentTime = "20260820130000", LineNumber = 1,
                    OldMileText = "1.000", NewMileText = "2.000", OldMileMeters = 1000, NewMileMeters = 2000,
                    OldFileName = Path.GetFileName(old1), NewFileName = Path.GetFileName(old2),
                    OldFullPath = old1, NewFullPath = old2, TemporaryFullPath = temp1,
                    OldIndexLine = oldLines[0], NewIndexLine = "Project->2.000->Pack1->Project_2.000.jpg"
                },
                new ImageRepairOperation
                {
                    Kind = "Road", SegmentTime = "20260820130000", LineNumber = 2,
                    OldMileText = "2.000", NewMileText = "3.000", OldMileMeters = 2000, NewMileMeters = 3000,
                    OldFileName = Path.GetFileName(old2), NewFileName = Path.GetFileName(new2),
                    OldFullPath = old2, NewFullPath = new2, TemporaryFullPath = temp2,
                    OldIndexLine = oldLines[1], NewIndexLine = "Project->3.000->Pack1->Project_3.000.jpg"
                }
            };
            new OperationDetailService().WriteOperations(detailPath, operations);

            var manifest = new ProjectRepairManifest
            {
                SchemaVersion = 3,
                ToolVersion = "self-test",
                TransactionId = Guid.NewGuid().ToString("N"),
                TransactionStatus = TransactionStatuses.InProgress,
                CurrentPhase = "MovingImagesToFinal",
                StartedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"),
                ProjectName = "ProjectOverlap",
                ProjectPath = projectPath,
                LogDirectory = logDirectory
            };
            manifest.ImageSets.Add(new ImageSetRepairManifest
            {
                Kind = "Road", SegmentTime = "20260820130000", IndexFilePath = indexPath,
                BackupIndexPath = backupPath, OperationDetailPath = detailPath, OperationCount = operations.Length,
                OperationDetailSha256 = AtomicFileService.ComputeSha256(detailPath),
                OriginalIndexSha256 = AtomicFileService.ComputeSha256(indexPath),
                BackupIndexSha256 = AtomicFileService.ComputeSha256(backupPath),
                UpdatedIndexSha256 = ComputeExpectedIndexHash(indexPath, operations.Select(t => t.NewIndexLine))
            });

            var recovery = new RecoveryService();
            string manifestPath = Path.Combine(logDirectory, "repair_manifest.json");
            recovery.WriteManifest(manifestPath, manifest);
            File.Move(old1, temp1);
            File.Move(old2, temp2);
            File.Move(temp1, old2);

            string error;
            if (!recovery.TryRollbackManifest(manifestPath, projectPath, out error))
                throw new InvalidOperationException("重叠文件名回滚失败：" + error);
            if (!File.Exists(old1) || !File.Exists(old2) || File.Exists(new2) || File.Exists(temp1) || File.Exists(temp2))
                throw new InvalidOperationException("重叠文件名回滚后的文件状态不正确。");
            if (File.ReadAllBytes(old1)[0] != 1 || File.ReadAllBytes(old2)[0] != 2)
                throw new InvalidOperationException("重叠文件名回滚后的图片归属不正确。");
        }

        private static void TestLargeOperationJournal(string workRoot)
        {
            string path = Path.Combine(workRoot, "large_operations.csv");
            IEnumerable<ImageRepairOperation> operations = Enumerable.Range(1, 50000).Select(i => new ImageRepairOperation
            {
                Kind = "Road",
                SegmentTime = "20260820150000",
                LineNumber = i,
                OldMileText = i.ToString(),
                NewMileText = (i + 1000).ToString(),
                OldMileMeters = i,
                NewMileMeters = i + 1000,
                OldFileName = "Project_" + i + ".jpg",
                NewFileName = "Project_" + (i + 1000) + ".jpg",
                OldFullPath = @"D:\fixture\old\Project_" + i + ".jpg",
                NewFullPath = @"D:\fixture\new\Project_" + (i + 1000) + ".jpg",
                TemporaryFullPath = @"D:\fixture\temp\Project_" + i + ".tmp",
                OldIndexLine = "Project->" + i + "->01->Project_" + i + ".jpg",
                NewIndexLine = "Project->" + (i + 1000) + "->01->Project_" + (i + 1000) + ".jpg"
            });

            var service = new OperationDetailService();
            service.WriteOperations(path, operations);
            if (new FileInfo(path).Length <= 2097152)
                throw new InvalidOperationException("大数据操作明细未超过原 JSON 限制，测试无效。");
            List<ImageRepairOperation> restored = service.ReadOperations(path);
            if (restored.Count != 50000 || restored[0].LineNumber != 1 || restored[49999].LineNumber != 50000)
                throw new InvalidOperationException("大数据操作明细读写数量不一致。");
        }

        private static void TestMultiSegmentRepair(string workRoot)
        {
            string root = Path.Combine(workRoot, "integration");
            string projectPath = Path.Combine(root, "包装目录", "T001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "T001A-DR-0.010-0.030-20260820160000.txt"), "fixture");
            File.WriteAllText(Path.Combine(projectPath, "DR", "T001A-DR-0.100-0.120-20260820161000.txt"), "fixture");

            CreateImageSet(projectPath, "Images", "20260820160000", 2, 20, 2);
            CreateImageSet(projectPath, "Images", "20260820161000", 2, 20, 2);

            var scanService = new ProjectScanService();
            List<ProjectScanResult> before = scanService.ScanRoot(root, null, CancellationToken.None);
            if (before.Count != 1 || before[0].Status != RepairStatus.Repairable || before[0].SegmentCount != 2 || before[0].ImageSets.Count != 4)
                throw new InvalidOperationException("多分段测试工程未生成完整修复计划：" + (before.Count == 0 ? "未扫描到工程" : before[0].Summary));

            RepairBatchResult result = new RepairExecutionService().RepairProjects(before, root, null, CancellationToken.None);
            if (result.SuccessCount != 1 || result.FailedCount != 0 || result.RolledBackCount != 0)
                throw new InvalidOperationException("多分段测试工程修复失败。");

            List<ProjectScanResult> after = scanService.ScanRoot(root, null, CancellationToken.None);
            if (after.Count != 1 || after[0].Status != RepairStatus.Repaired ||
                after[0].ImageSets.Any(t => t.Status != RepairStatus.Repaired || t.MissingImageCount != 0 || t.FileNameMileMismatchCount != 0))
                throw new InvalidOperationException("多分段测试工程修复后复检未通过：" + (after.Count == 0 ? "未扫描到工程" : after[0].Summary));
        }

        private static void CreateImageSet(string projectPath, string setName, string time, int firstMile, int lastMile, int interval)
        {
            string projectName = new DirectoryInfo(projectPath).Name;
            EnsureIriForTime(projectPath, projectName, time);
            string indexDirectory = Path.Combine(projectPath, setName, time);
            string packageDirectory = Path.Combine(indexDirectory, "01");
            Directory.CreateDirectory(packageDirectory);
            var lines = new List<string>();
            for (int mile = firstMile; mile <= lastMile; mile += interval)
            {
                string fileName = "20260820_" + projectName + "_" + MileFormatService.FormatKmFileToken(mile) + ".jpg";
                string mileText = MileFormatService.FormatIndexMile(mile, 3);
                lines.Add(projectName + "->" + mileText + "->01->" + fileName);
                File.WriteAllBytes(Path.Combine(packageDirectory, fileName), new byte[] { (byte)(mile % 251) });
            }
            File.WriteAllLines(Path.Combine(indexDirectory, "fileindex.txt"), lines, Encoding.Default);
            if (string.Equals(setName, "Images", StringComparison.OrdinalIgnoreCase))
                CreateImageSet(projectPath, "ViewImages", time, firstMile, lastMile, interval);
        }

        private static void TestRecoveryRootBoundary(string workRoot)
        {
            RecoveryFixture fixture = CreateFixture(Path.Combine(workRoot, "outside_project"));
            fixture.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            fixture.Manifest.CurrentPhase = "MovingImagesToTemporary";
            fixture.Recovery.WriteManifest(fixture.ManifestPath, fixture.Manifest);
            string allowedRoot = Path.Combine(workRoot, "selected_root");
            Directory.CreateDirectory(allowedRoot);

            byte[] before = File.ReadAllBytes(fixture.Operation.OldFullPath);
            string error;
            if (fixture.Recovery.TryRollbackManifest(fixture.ManifestPath, allowedRoot, out error))
                throw new InvalidOperationException("越界清单不应执行恢复。");
            if (!before.SequenceEqual(File.ReadAllBytes(fixture.Operation.OldFullPath)))
                throw new InvalidOperationException("越界清单修改了选择目录之外的图片。");
        }

        private static void TestInvalidManifestNeedsConfirmation(string workRoot)
        {
            string projectPath = Path.Combine(workRoot, "invalid_manifest_project");
            string logDirectory = Path.Combine(projectPath, "RepairLogs", "broken");
            Directory.CreateDirectory(logDirectory);
            File.WriteAllText(Path.Combine(logDirectory, "repair_manifest.json"), "{broken", Encoding.UTF8);
            ProjectTransactionState state = new RecoveryService().InspectProject(projectPath);
            if (!state.RequiresManualConfirmation || state.HasHistoricalCompleted)
                throw new InvalidOperationException("损坏清单未进入人工确认。");
        }

        private static void TestIndexEncodingRoundTrip(string workRoot)
        {
            string sourcePath = Path.Combine(workRoot, "utf8_index.txt");
            string targetPath = Path.Combine(workRoot, "utf8_index_rewritten.txt");
            byte[] preamble = new byte[] { 0xEF, 0xBB, 0xBF };
            byte[] body = new UTF8Encoding(false).GetBytes("中文工程->000+002->01->图片_0.002.jpg\n第二行");
            using (var stream = new FileStream(sourcePath, FileMode.CreateNew, FileAccess.Write))
            {
                stream.Write(preamble, 0, preamble.Length);
                stream.Write(body, 0, body.Length);
            }

            TextFileSnapshot snapshot = TextFileFormatService.Read(sourcePath);
            snapshot.Lines[0] = snapshot.Lines[0].Replace("000+002", "000+012");
            TextFileFormatService.Write(targetPath, snapshot, snapshot.Lines);
            byte[] rewritten = File.ReadAllBytes(targetPath);
            if (rewritten.Length < 3 || rewritten[0] != 0xEF || rewritten[1] != 0xBB || rewritten[2] != 0xBF)
                throw new InvalidOperationException("UTF-8 BOM 未保留。");
            string text = new UTF8Encoding(false, true).GetString(rewritten, 3, rewritten.Length - 3);
            if (!text.Contains("中文工程") || text.Contains("\r") || text.EndsWith("\n", StringComparison.Ordinal))
                throw new InvalidOperationException("中文、LF 换行或末尾换行格式未保留。");

            Encoding gbk = Encoding.GetEncoding(936);
            string gbkSource = Path.Combine(workRoot, "gbk_index.txt");
            string gbkTarget = Path.Combine(workRoot, "gbk_index_rewritten.txt");
            File.WriteAllText(gbkSource, "中文工程->000+002->01->图片_0.002.jpg\r\n第二行\r\n", gbk);
            TextFileSnapshot gbkSnapshot = TextFileFormatService.Read(gbkSource);
            TextFileFormatService.Write(gbkTarget, gbkSnapshot, gbkSnapshot.Lines);
            byte[] gbkBytes = File.ReadAllBytes(gbkTarget);
            string gbkText = gbk.GetString(gbkBytes);
            if (!gbkText.Contains("中文工程") || !gbkText.Contains("\r\n") || !gbkText.EndsWith("\r\n", StringComparison.Ordinal) ||
                (gbkBytes.Length >= 3 && gbkBytes[0] == 0xEF && gbkBytes[1] == 0xBB && gbkBytes[2] == 0xBF))
                throw new InvalidOperationException("GBK中文、CRLF或末尾换行格式未保留。");
        }

        private static void TestProjectLock(string workRoot)
        {
            string projectPath = Path.Combine(workRoot, "locked_project");
            Directory.CreateDirectory(projectPath);
            using (FileStream first = ProjectLockService.Acquire(projectPath))
            {
                bool rejected = false;
                try
                {
                    using (ProjectLockService.Acquire(projectPath))
                    {
                    }
                }
                catch (IOException)
                {
                    rejected = true;
                }
                if (!rejected)
                    throw new InvalidOperationException("第二个工程锁未被拒绝。");
            }
        }

        private static void TestScanFailureIsolation(string workRoot)
        {
            string root = Path.Combine(workRoot, "scan_isolation");
            string goodProject = Path.Combine(root, "G001A");
            string badProject = Path.Combine(root, "B001A");
            Directory.CreateDirectory(Path.Combine(goodProject, "DR"));
            Directory.CreateDirectory(Path.Combine(badProject, "DR"));
            File.WriteAllText(Path.Combine(goodProject, "DR", "G001A-DR-0.010-0.030-20260820170000.txt"), "fixture");
            File.WriteAllText(Path.Combine(badProject, "DR", "B001A-DR-0.010-0.030-20260820170000.txt"), "fixture");
            CreateImageSet(goodProject, "Images", "20260820170000", 2, 20, 2);
            CreateImageSet(badProject, "Images", "20260820170000", 2, 20, 2);

            string lockedIndex = Path.Combine(badProject, "Images", "20260820170000", "fileindex.txt");
            using (new FileStream(lockedIndex, FileMode.Open, FileAccess.Read, FileShare.None))
            {
                List<ProjectScanResult> results = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
                ProjectScanResult good = results.Single(t => t.ProjectName == "G001A");
                ProjectScanResult bad = results.Single(t => t.ProjectName == "B001A");
                if (good.Status != RepairStatus.Repairable || bad.Status != RepairStatus.CannotRepair)
                    throw new InvalidOperationException("工程级扫描异常未被正确隔离。");
            }
        }

        private static void TestBlockingImageSetPreventsPartialRepair(string workRoot)
        {
            string root = Path.Combine(workRoot, "partial_repair_guard");
            string projectPath = Path.Combine(root, "P001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "P001A-DR-0.010-0.030-20260820180000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260820180000", 2, 20, 2);

            string invalidViewDirectory = Path.Combine(projectPath, "ViewImages", "20260820180000");
            Directory.CreateDirectory(invalidViewDirectory);
            File.WriteAllText(Path.Combine(invalidViewDirectory, "fileindex.txt"), "无法解析的索引行", Encoding.Default);

            string originalRoadImage = Directory.GetFiles(
                Path.Combine(projectPath, "Images"), "*.jpg", SearchOption.AllDirectories).First();
            List<ProjectScanResult> before = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (before.Count != 1 || before[0].Status != RepairStatus.CannotRepair ||
                !before[0].ImageSets.Any(t => t.Status == RepairStatus.Repairable) ||
                !before[0].ImageSets.Any(t => t.Status == RepairStatus.CannotRepair))
                throw new InvalidOperationException("混合状态工程未被整体标记为不可修复。");

            RepairBatchResult result = new RepairExecutionService().RepairProjects(before, root, null, CancellationToken.None);
            if (result.SuccessCount != 0 || !File.Exists(originalRoadImage) || Directory.Exists(Path.Combine(projectPath, "RepairLogs")))
                throw new InvalidOperationException("存在阻断图像集时仍执行了工程局部修复。");
        }

        private static void TestUnsafeIndexPathsRejected(string workRoot)
        {
            string directory = Path.Combine(workRoot, "unsafe_index");
            Directory.CreateDirectory(directory);
            string indexPath = Path.Combine(directory, "fileindex.txt");
            string[] lines =
            {
                "P001A->000+002->..\\outside->outside.jpg",
                "P001A->000+004->C:\\outside->outside.jpg",
                "P001A->000+006->01->..\\outside.jpg",
                "P001A->000+008->\\\\server\\share->outside.jpg"
            };
            File.WriteAllLines(indexPath, lines, Encoding.Default);
            List<IndexLineInfo> parsed = new IndexFileService().ReadIndexLines(indexPath);
            if (parsed.Count != lines.Length || parsed.Any(t => t.IsValid))
                throw new InvalidOperationException("危险索引路径未被全部拒绝。");
            string driveRoot = Path.GetPathRoot(Path.GetFullPath(workRoot));
            if (!string.Equals(PathSafetyService.NormalizeDirectory(driveRoot), driveRoot, StringComparison.OrdinalIgnoreCase))
                throw new InvalidOperationException("盘符根目录被错误规范化为盘符相对路径。");
        }

        private static void TestSequenceGapRejected(string workRoot)
        {
            string root = Path.Combine(workRoot, "sequence_gap");
            string projectPath = Path.Combine(root, "S001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "S001A-DR-0.010-0.020-20260820190000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260820190000", 2, 10, 2);

            string indexPath = Path.Combine(projectPath, "Images", "20260820190000", "fileindex.txt");
            List<string> lines = File.ReadAllLines(indexPath, Encoding.Default).ToList();
            string removedFile = lines[2].Split(new[] { "->" }, StringSplitOptions.None)[3];
            lines.RemoveAt(2);
            File.WriteAllLines(indexPath, lines, Encoding.Default);
            File.Delete(Path.Combine(projectPath, "Images", "20260820190000", "01", removedFile));

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.CannotRepair || !project.Summary.Contains("断档"))
                throw new InvalidOperationException("成对删除index和图片后未识别出桩号断档。");
        }

        private static void TestIncompleteSegmentMappingNeedsConfirmation(string workRoot)
        {
            string root = Path.Combine(workRoot, "missing_segment_time");
            string projectPath = Path.Combine(root, "M001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "M001A-DR-0.010-0.030-20260820200000.txt"), "fixture");
            File.WriteAllText(Path.Combine(projectPath, "DR", "M001A-DR-0.100-0.120-20260820201000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260820200000", 2, 20, 2);

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.NeedConfirm || !project.Summary.Contains("一一对应"))
                throw new InvalidOperationException("缺少分段时间目录时未进入人工确认。");
        }

        private static void TestRelativeFileNameConflictNeedsConfirmation(string workRoot)
        {
            string root = Path.Combine(workRoot, "relative_name_conflict");
            string projectPath = Path.Combine(root, "F001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "F001A-DR-0.010-0.020-20260820210000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260820210000", 2, 10, 2);

            string indexPath = Path.Combine(projectPath, "Images", "20260820210000", "fileindex.txt");
            List<string> lines = File.ReadAllLines(indexPath, Encoding.Default).ToList();
            string[] parts = lines[0].Split(new[] { "->" }, StringSplitOptions.None);
            string changedName = parts[3].Replace("0.002.jpg", "0.003.jpg");
            File.Move(
                Path.Combine(projectPath, "Images", "20260820210000", "01", parts[3]),
                Path.Combine(projectPath, "Images", "20260820210000", "01", changedName));
            parts[3] = changedName;
            lines[0] = string.Join("->", parts);
            File.WriteAllLines(indexPath, lines, Encoding.Default);

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.NeedConfirm || !project.Summary.Contains("文件名冲突"))
                throw new InvalidOperationException("相对桩号与图片文件名冲突时仍允许自动修复。");
        }

        private static void TestOccupiedIndexBlocksRepair(string workRoot)
        {
            string root = Path.Combine(workRoot, "occupied_index");
            string projectPath = Path.Combine(root, "O001A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "O001A-DR-0.010-0.020-20260820220000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260820220000", 2, 10, 2);
            string indexPath = Path.Combine(projectPath, "Images", "20260820220000", "fileindex.txt");
            string originalImage = Directory.GetFiles(Path.Combine(projectPath, "Images"), "*.jpg", SearchOption.AllDirectories).First();
            List<ProjectScanResult> projects = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);

            RepairBatchResult result;
            using (new FileStream(indexPath, FileMode.Open, FileAccess.Read, FileShare.Read))
                result = new RepairExecutionService().RepairProjects(projects, root, null, CancellationToken.None);
            if (result.SuccessCount != 0 || result.FailedCount == 0 || !File.Exists(originalImage))
                throw new InvalidOperationException("index被占用时未在移动图片前阻断修复。");
        }

        private static void TestClampedEndpointSequence(string workRoot)
        {
            string root = Path.Combine(workRoot, "clamped_endpoint");
            string upProjectPath = Path.Combine(root, "N001A");
            Directory.CreateDirectory(Path.Combine(upProjectPath, "DR"));
            File.WriteAllText(Path.Combine(upProjectPath, "DR", "N001A-DR-0.010-0.015-20260820230000.txt"), "fixture");
            CreateImageSetWithMiles(upProjectPath, "Images", "20260820230000", new[] { 2, 4, 5 });

            string downProjectPath = Path.Combine(root, "N001B");
            Directory.CreateDirectory(Path.Combine(downProjectPath, "DR"));
            File.WriteAllText(Path.Combine(downProjectPath, "DR", "N001B-DR-0.015-0.010-20260820231000.txt"), "fixture");
            CreateImageSetWithMiles(downProjectPath, "Images", "20260820231000", new[] { 3, 1, 0 });

            List<ProjectScanResult> before = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (before.Count != 2 || before.Any(t => t.Status != RepairStatus.Repairable))
                throw new InvalidOperationException("合法的终点短步未被识别为可修复。");
            RepairBatchResult result = new RepairExecutionService().RepairProjects(before, root, null, CancellationToken.None);
            List<ProjectScanResult> after = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (result.SuccessCount != 2 || after.Any(t => t.Status != RepairStatus.Repaired))
                throw new InvalidOperationException("非整除终点短步修复失败。");
        }

        private static void TestRegularIntervalMayStopBeforeEndpoint(string workRoot)
        {
            string root = Path.Combine(workRoot, "regular_interval_before_endpoint");
            string upProjectPath = Path.Combine(root, "C039620621A");
            string upTime = "20260808094336";
            Directory.CreateDirectory(Path.Combine(upProjectPath, "DR"));
            File.WriteAllText(
                Path.Combine(upProjectPath, "DR", "C039620621A-DR-0.760-1.742-" + upTime + ".txt"),
                "fixture");
            CreateImageSetWithMiles(upProjectPath, "Images", upTime, Enumerable.Range(1, 491).Select(t => t * 2));
            Directory.Delete(Path.Combine(upProjectPath, "ViewImages"), true);
            CreateImageSetWithMiles(upProjectPath, "ViewImages", upTime, Enumerable.Range(1, 98).Select(t => t * 10));

            string downProjectPath = Path.Combine(root, "C039620621B");
            string downTime = "20260808095336";
            Directory.CreateDirectory(Path.Combine(downProjectPath, "DR"));
            File.WriteAllText(
                Path.Combine(downProjectPath, "DR", "C039620621B-DR-1.742-0.760-" + downTime + ".txt"),
                "fixture");
            CreateImageSetWithMiles(downProjectPath, "Images", downTime, Enumerable.Range(0, 491).Select(t => 980 - t * 2));
            Directory.Delete(Path.Combine(downProjectPath, "ViewImages"), true);
            CreateImageSetWithMiles(downProjectPath, "ViewImages", downTime, Enumerable.Range(0, 98).Select(t => 972 - t * 10));

            List<ProjectScanResult> before = new ProjectScanService().ScanRoot(root, null, CancellationToken.None, true);
            if (before.Count != 2 || before.Any(t => t.Status != RepairStatus.Repairable))
                throw new InvalidOperationException("完整采集间隔结束的图像序列未识别为可修复。" +
                    string.Join("；", before.Select(t => t.ProjectName + "：" + t.Summary)));

            ImageSetScanResult upStreet = before.Single(t => t.ProjectName == "C039620621A")
                .ImageSets.Single(t => t.Kind == ImageSetKind.Street);
            ImageSetScanResult downStreet = before.Single(t => t.ProjectName == "C039620621B")
                .ImageSets.Single(t => t.Kind == ImageSetKind.Street);
            if (upStreet.Operations.Count == 0 || downStreet.Operations.Count == 0)
                throw new InvalidOperationException(
                    "未生成景观修复计划：上行=" + upStreet.Status + "/" + upStreet.Summary + "/" + upStreet.Operations.Count +
                    "，下行=" + downStreet.Status + "/" + downStreet.Summary + "/" + downStreet.Operations.Count);
            if (upStreet.Operations.Last().NewMileMeters != 1740 || downStreet.Operations.Last().NewMileMeters != 762)
                throw new InvalidOperationException("景观图像末桩号与国检转换软件不一致。");

            RepairBatchResult result = new RepairExecutionService().RepairProjects(before, root, null, CancellationToken.None);
            List<ProjectScanResult> after = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (result.SuccessCount != 2 || after.Any(t => t.Status != RepairStatus.Repaired))
                throw new InvalidOperationException("完整采集间隔结束的上下行工程修复失败。");
        }

        private static void CreateImageSetWithMiles(string projectPath, string setName, string time, IEnumerable<int> miles)
        {
            string projectName = new DirectoryInfo(projectPath).Name;
            EnsureIriForTime(projectPath, projectName, time);
            string indexDirectory = Path.Combine(projectPath, setName, time);
            string packageDirectory = Path.Combine(indexDirectory, "01");
            Directory.CreateDirectory(packageDirectory);
            var lines = new List<string>();
            foreach (int mile in miles)
            {
                string fileName = "20260820_" + projectName + "_" + MileFormatService.FormatKmFileToken(mile) + ".jpg";
                lines.Add(projectName + "->" + MileFormatService.FormatIndexMile(mile, 3) + "->01->" + fileName);
                File.WriteAllBytes(Path.Combine(packageDirectory, fileName), new byte[] { (byte)(mile % 251) });
            }
            File.WriteAllLines(Path.Combine(indexDirectory, "fileindex.txt"), lines, Encoding.Default);
            if (string.Equals(setName, "Images", StringComparison.OrdinalIgnoreCase))
                CreateImageSetWithMiles(projectPath, "ViewImages", time, miles.ToArray());
        }

        private static void EnsureIriForTime(string projectPath, string projectName, string time)
        {
            string iriDirectory = Path.Combine(projectPath, "IRI");
            Directory.CreateDirectory(iriDirectory);
            if (Directory.GetFiles(iriDirectory, "*-IRI-*-" + time + ".txt", SearchOption.TopDirectoryOnly).Length > 0)
                return;

            string drDirectory = Path.Combine(projectPath, "DR");
            var endpoints = new List<int>();
            foreach (string drFile in Directory.GetFiles(drDirectory, "*-DR-*-" + time + ".txt", SearchOption.TopDirectoryOnly))
            {
                Match match = Regex.Match(Path.GetFileName(drFile), @"-DR-(?<start>\d+(?:\.\d+)?)-(?<end>\d+(?:\.\d+)?)-" + Regex.Escape(time));
                int start;
                int end;
                if (match.Success && MileFormatService.TryParseKmText(match.Groups["start"].Value, out start) &&
                    MileFormatService.TryParseKmText(match.Groups["end"].Value, out end))
                {
                    endpoints.Add(start);
                    endpoints.Add(end);
                }
            }
            if (endpoints.Count == 0)
                return;

            bool down = projectName.EndsWith("B", StringComparison.OrdinalIgnoreCase);
            int startMile = down ? endpoints.Max() : endpoints.Min();
            string iriPath = Path.Combine(iriDirectory, projectName + "-IRI-" + MileFormatService.FormatKmFileToken(startMile) + "-" + time + ".txt");
            File.WriteAllText(iriPath, "fixture");
        }

        private static void TestRepairedStateBoundToImageSet(string workRoot)
        {
            string root = Path.Combine(workRoot, "repaired_set_binding");
            string projectPath = Path.Combine(root, "R001A");
            string drDirectory = Path.Combine(projectPath, "DR");
            Directory.CreateDirectory(drDirectory);
            File.WriteAllText(Path.Combine(drDirectory, "R001A-DR-0.010-0.020-20260821000000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260821000000", 2, 10, 2);

            List<ProjectScanResult> firstScan = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            RepairBatchResult repair = new RepairExecutionService().RepairProjects(firstScan, root, null, CancellationToken.None);
            if (repair.SuccessCount != 1)
                throw new InvalidOperationException("构造已修复状态失败。");

            File.WriteAllText(Path.Combine(drDirectory, "R001A-DR-0.100-0.110-20260821001000.txt"), "fixture");
            CreateImageSetWithMiles(projectPath, "Images", "20260821001000", new[] { 102, 104, 106, 108, 110 });
            ProjectScanResult after = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            ImageSetScanResult oldSet = after.ImageSets.Single(t => t.Kind == ImageSetKind.Road && t.SegmentTime == "20260821000000");
            ImageSetScanResult newSet = after.ImageSets.Single(t => t.Kind == ImageSetKind.Road && t.SegmentTime == "20260821001000");
            if (oldSet.Status != RepairStatus.Repaired || newSet.Status != RepairStatus.Normal)
                throw new InvalidOperationException("新增正常图像集错误继承了历史已修复状态。");
        }

        private static void TestBatchManifestFailureStopsNextProject(string workRoot)
        {
            string root = Path.Combine(workRoot, "batch_manifest_fail_closed");
            foreach (string projectName in new[] { "B101A", "B102A" })
            {
                string projectPath = Path.Combine(root, projectName);
                Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
                File.WriteAllText(Path.Combine(projectPath, "DR", projectName + "-DR-0.010-0.020-20260821010000.txt"), "fixture");
                CreateImageSet(projectPath, "Images", "20260821010000", 2, 10, 2);
            }

            List<ProjectScanResult> projects = new ProjectScanService().ScanRoot(root, null, CancellationToken.None)
                .OrderBy(t => t.ProjectName, StringComparer.OrdinalIgnoreCase)
                .ToList();
            string secondOriginalImage = Directory.GetFiles(Path.Combine(root, "B102A", "Images"), "*.jpg", SearchOption.AllDirectories).First();
            RepairBatchResult result;
            using (var progress = new BatchManifestLockProgress(root))
                result = new RepairExecutionService().RepairProjects(projects, root, progress, CancellationToken.None);

            if (!result.IsCancelled || result.SuccessCount != 1 || !File.Exists(secondOriginalImage) ||
                Directory.Exists(Path.Combine(root, "B102A", "RepairLogs")))
                throw new InvalidOperationException("批次清单更新失败后仍处理了后续工程。");
        }

        private static void TestMaterialDrFilesMergedByTime(string workRoot)
        {
            string root = Path.Combine(workRoot, "material_dr_segments");
            string projectPath = Path.Combine(root, "D201A");
            string time = "20260821020000";
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            Directory.CreateDirectory(Path.Combine(projectPath, "IRI"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "D201A-DR-0.010-0.020-" + time + ".txt"), "fixture");
            File.WriteAllText(Path.Combine(projectPath, "DR", "D201A-DR-0.020-0.030-" + time + ".txt"), "fixture");
            File.WriteAllText(Path.Combine(projectPath, "IRI", "D201A-IRI-0.010-" + time + ".txt"), "fixture");
            CreateImageSet(projectPath, "Images", time, 2, 20, 2);

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.Repairable || project.SegmentCount != 1 ||
                !project.ImageSets.Single(t => t.Kind == ImageSetKind.Road).MileSource.Contains("材质分段2个"))
                throw new InvalidOperationException("同一采集时间的多个材质DR未正确合并。");
        }

        private static void TestConfirmedPlanChangeIsBlocked(string workRoot)
        {
            string root = Path.Combine(workRoot, "confirmed_plan_changed");
            string projectPath = Path.Combine(root, "P301A");
            string time = "20260821030000";
            string drDirectory = Path.Combine(projectPath, "DR");
            Directory.CreateDirectory(drDirectory);
            File.WriteAllText(Path.Combine(drDirectory, "P301A-DR-0.010-0.020-" + time + ".txt"), "fixture");
            CreateImageSet(projectPath, "Images", time, 2, 10, 2);
            List<ProjectScanResult> confirmed = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            string originalImage = Directory.GetFiles(Path.Combine(projectPath, "Images"), "*.jpg", SearchOption.AllDirectories).First();

            foreach (string file in Directory.GetFiles(drDirectory))
                File.Delete(file);
            foreach (string file in Directory.GetFiles(Path.Combine(projectPath, "IRI")))
                File.Delete(file);
            File.WriteAllText(Path.Combine(drDirectory, "P301A-DR-0.020-0.030-" + time + ".txt"), "fixture");
            EnsureIriForTime(projectPath, "P301A", time);

            RepairBatchResult result = new RepairExecutionService().RepairProjects(confirmed, root, null, CancellationToken.None);
            ProjectRepairSummary summary = result.Projects.Single(t => t.ProjectName == "P301A");
            if (result.SuccessCount != 0 || !summary.RequiresManualConfirmation || !File.Exists(originalImage) ||
                !summary.Error.Contains("计划发生变化"))
                throw new InvalidOperationException("最终确认后的新修复计划未经确认仍被执行。");

            string hashRoot = Path.Combine(workRoot, "confirmed_full_index_hash");
            string hashProject = Path.Combine(hashRoot, "H301A");
            string hashTime = "20260821031000";
            Directory.CreateDirectory(Path.Combine(hashProject, "DR"));
            File.WriteAllText(Path.Combine(hashProject, "DR", "H301A-DR-0.010-0.020-" + hashTime + ".txt"), "fixture");
            CreateImageSetWithMiles(hashProject, "Images", hashTime, new[] { 12, 14, 16, 18, 20 });
            string indexPath = Path.Combine(hashProject, "Images", hashTime, "fileindex.txt");
            List<string> indexLines = File.ReadAllLines(indexPath, Encoding.Default).ToList();
            string[] first = indexLines[0].Split(new[] { "->" }, StringSplitOptions.None);
            string mismatchedName = first[3].Replace("0.012.jpg", "0.011.jpg");
            File.Move(Path.Combine(hashProject, "Images", hashTime, "01", first[3]), Path.Combine(hashProject, "Images", hashTime, "01", mismatchedName));
            first[3] = mismatchedName;
            indexLines[0] = string.Join("->", first);
            File.WriteAllLines(indexPath, indexLines, Encoding.Default);
            List<ProjectScanResult> hashConfirmed = new ProjectScanService().ScanRoot(hashRoot, null, CancellationToken.None);
            if (hashConfirmed.Single().Status != RepairStatus.Repairable)
                throw new InvalidOperationException("未能构造只修文件名的确认计划。");

            indexLines = File.ReadAllLines(indexPath, Encoding.Default).ToList();
            indexLines[1] = indexLines[1].Replace("000+014", "000+014000");
            File.WriteAllLines(indexPath, indexLines, Encoding.Default);
            RepairBatchResult hashResult = new RepairExecutionService().RepairProjects(hashConfirmed, hashRoot, null, CancellationToken.None);
            if (hashResult.SuccessCount != 0 || !File.Exists(Path.Combine(hashProject, "Images", hashTime, "01", mismatchedName)))
                throw new InvalidOperationException("非操作行变化未被完整index哈希阻断。");
        }

        private static void TestPreparationIndexChangeIsBlocked(string workRoot)
        {
            string root = Path.Combine(workRoot, "preparation_index_changed");
            string projectPath = Path.Combine(root, "W301A");
            string time = "20260821032000";
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "W301A-DR-0.010-0.030-" + time + ".txt"), "fixture");
            CreateImageSet(projectPath, "Images", time, 2, 20, 2);

            List<ProjectScanResult> confirmed = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            ProjectScanResult project = confirmed.Single();
            if (project.Status != RepairStatus.Repairable)
                throw new InvalidOperationException("未能构造准备阶段index变化测试工程。" + project.Summary);

            string changedIndexPath = project.ImageSets.First().IndexFilePath;
            string[] originalImages = Directory.GetFiles(projectPath, "*.jpg", SearchOption.AllDirectories)
                .OrderBy(t => t, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            bool changed = false;
            var service = new RepairExecutionService(path =>
            {
                if (changed || !string.Equals(path, changedIndexPath, StringComparison.OrdinalIgnoreCase))
                    return;
                File.AppendAllText(path, Environment.NewLine + "外部追加行", Encoding.Default);
                changed = true;
            });

            RepairBatchResult result = service.RepairProjects(confirmed, root, null, CancellationToken.None);
            ProjectRepairSummary summary = result.Projects.Single(t => t.ProjectName == "W301A");
            if (!changed || result.SuccessCount != 0 || !summary.Error.Contains("准备事务后index完整内容已变化"))
                throw new InvalidOperationException("index备份后的外部变化未阻断修复。" + summary.Error);
            if (!File.ReadAllText(changedIndexPath, Encoding.Default).Contains("外部追加行"))
                throw new InvalidOperationException("准备阶段阻断时覆盖了外部index改动。");
            string[] currentImages = Directory.GetFiles(projectPath, "*.jpg", SearchOption.AllDirectories)
                .OrderBy(t => t, StringComparer.OrdinalIgnoreCase)
                .ToArray();
            if (!originalImages.SequenceEqual(currentImages, StringComparer.OrdinalIgnoreCase) ||
                Directory.GetFiles(projectPath, "*.gjrepair.*.tmp", SearchOption.AllDirectories).Length != 0)
                throw new InvalidOperationException("准备阶段index变化后仍移动了图片。");
        }

        private static void TestMissingIriNeedsConfirmation(string workRoot)
        {
            string root = Path.Combine(workRoot, "missing_iri");
            string projectPath = Path.Combine(root, "I301A");
            string time = "20260821040000";
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "I301A-DR-0.010-0.020-" + time + ".txt"), "fixture");
            CreateImageSet(projectPath, "Images", time, 2, 10, 2);
            Directory.Delete(Path.Combine(projectPath, "IRI"), true);

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.NeedConfirm || !project.Summary.Contains("IRI"))
                throw new InvalidOperationException("IRI完全缺失时仍允许自动修复。");
        }

        private static void TestAggregateStatusPriority()
        {
            var sets = new List<ImageSetScanResult>
            {
                new ImageSetScanResult { Status = RepairStatus.Repairable },
                new ImageSetScanResult { Status = RepairStatus.CannotRepair }
            };
            if (new ReportService().GetAggregateStatus(sets) != RepairStatus.CannotRepair)
                throw new InvalidOperationException("混合图像集状态错误显示为可修复。");
        }

        private static void TestRecoveryRejectsUnknownIndexChanges(string workRoot)
        {
            RecoveryFixture changed = CreateFixture(Path.Combine(workRoot, "recovery_unknown_index"));
            changed.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            changed.Manifest.CurrentPhase = "MovingImagesToTemporary";
            changed.Recovery.WriteManifest(changed.ManifestPath, changed.Manifest);
            File.AppendAllText(changed.IndexPath, Environment.NewLine + "未知追加行", Encoding.Default);
            byte[] changedBytes = File.ReadAllBytes(changed.IndexPath);
            string error;
            if (changed.Recovery.TryRollbackManifest(changed.ManifestPath, Path.GetDirectoryName(Path.GetDirectoryName(changed.Manifest.LogDirectory)), out error) ||
                !changedBytes.SequenceEqual(File.ReadAllBytes(changed.IndexPath)))
                throw new InvalidOperationException("恢复覆盖了未知index改动。");

            RecoveryFixture missing = CreateFixture(Path.Combine(workRoot, "recovery_missing_index"));
            missing.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            missing.Manifest.CurrentPhase = "MovingImagesToTemporary";
            missing.Recovery.WriteManifest(missing.ManifestPath, missing.Manifest);
            File.Delete(missing.IndexPath);
            if (missing.Recovery.TryRollbackManifest(missing.ManifestPath, Path.GetDirectoryName(Path.GetDirectoryName(missing.Manifest.LogDirectory)), out error) ||
                File.Exists(missing.IndexPath))
                throw new InvalidOperationException("恢复重新创建了未知原因缺失的index。");

            RecoveryFixture damaged = CreateFixture(Path.Combine(workRoot, "recovery_damaged_backup"));
            damaged.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            damaged.Manifest.CurrentPhase = "MovingImagesToTemporary";
            damaged.Recovery.WriteManifest(damaged.ManifestPath, damaged.Manifest);
            File.AppendAllText(damaged.Manifest.ImageSets[0].BackupIndexPath, "损坏", Encoding.Default);
            if (damaged.Recovery.TryRollbackManifest(damaged.ManifestPath, Path.GetDirectoryName(Path.GetDirectoryName(damaged.Manifest.LogDirectory)), out error))
                throw new InvalidOperationException("损坏的index备份仍被用于自动恢复。");

            RecoveryFixture operationsChanged = CreateFixture(Path.Combine(workRoot, "recovery_changed_operations"));
            operationsChanged.Manifest.TransactionStatus = TransactionStatuses.InProgress;
            operationsChanged.Manifest.CurrentPhase = "MovingImagesToTemporary";
            operationsChanged.Recovery.WriteManifest(operationsChanged.ManifestPath, operationsChanged.Manifest);
            File.AppendAllText(operationsChanged.Manifest.ImageSets[0].OperationDetailPath, "未知修改", Encoding.UTF8);
            if (operationsChanged.Recovery.TryRollbackManifest(
                operationsChanged.ManifestPath,
                Path.GetDirectoryName(Path.GetDirectoryName(operationsChanged.Manifest.LogDirectory)),
                out error))
                throw new InvalidOperationException("被修改的操作明细仍被用于自动恢复。");
        }

        private static void TestMissingImageCategoryNeedsConfirmation(string workRoot)
        {
            string root = Path.Combine(workRoot, "missing_image_category");
            foreach (string projectName in new[] { "Q401A", "Q402A" })
            {
                string projectPath = Path.Combine(root, projectName);
                string time = projectName == "Q401A" ? "20260821050000" : "20260821051000";
                Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
                File.WriteAllText(Path.Combine(projectPath, "DR", projectName + "-DR-0.010-0.020-" + time + ".txt"), "fixture");
                CreateImageSet(projectPath, "Images", time, 2, 10, 2);
                Directory.Delete(Path.Combine(projectPath, projectName == "Q401A" ? "ViewImages" : "Images"), true);
            }

            List<ProjectScanResult> projects = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (projects.Count != 2 || projects.Any(t => t.Status != RepairStatus.NeedConfirm || !t.Summary.Contains("完全缺少")))
                throw new InvalidOperationException("整类路面或景观缺失时仍允许自动修复。");
        }

        private static void TestMaterialDrGapNeedsConfirmation(string workRoot)
        {
            string root = Path.Combine(workRoot, "material_dr_gap");
            string projectPath = Path.Combine(root, "Q501A");
            string time = "20260821060000";
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "Q501A-DR-0.010-0.020-" + time + ".txt"), "fixture");
            File.WriteAllText(Path.Combine(projectPath, "DR", "Q501A-DR-0.030-0.040-" + time + ".txt"), "fixture");
            CreateImageSet(projectPath, "Images", time, 2, 30, 2);

            ProjectScanResult project = new ProjectScanService().ScanRoot(root, null, CancellationToken.None).Single();
            if (project.Status != RepairStatus.NeedConfirm || !project.Summary.Contains("缺口"))
                throw new InvalidOperationException("存在缺口的DR材质分段仍允许自动修复。");
        }

        private static void TestCandidateWithMissingSideIsReported(string workRoot)
        {
            string root = Path.Combine(workRoot, "candidate_missing_side");
            string mileOnly = Path.Combine(root, "Z601A");
            Directory.CreateDirectory(Path.Combine(mileOnly, "DR"));
            Directory.CreateDirectory(Path.Combine(mileOnly, "IRI"));
            File.WriteAllText(Path.Combine(mileOnly, "DR", "Z601A-DR-0.010-0.020-20260821070000.txt"), "fixture");
            File.WriteAllText(Path.Combine(mileOnly, "IRI", "Z601A-IRI-0.010-20260821070000.txt"), "fixture");

            string imagesOnly = Path.Combine(root, "Z602A");
            Directory.CreateDirectory(Path.Combine(imagesOnly, "DR"));
            CreateImageSet(imagesOnly, "Images", "20260821071000", 2, 10, 2);
            Directory.Delete(Path.Combine(imagesOnly, "DR"), true);
            Directory.Delete(Path.Combine(imagesOnly, "IRI"), true);

            string emptyImages = Path.Combine(root, "Z603A");
            Directory.CreateDirectory(Path.Combine(emptyImages, "Images"));
            Directory.CreateDirectory(Path.Combine(emptyImages, "ViewImages"));

            List<ProjectScanResult> projects = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            if (projects.Count != 3 || projects.Any(t => t.Status != RepairStatus.NeedConfirm))
                throw new InvalidOperationException("图片侧或里程侧全缺的候选工程未进入报告。");
        }

        private static void TestCancellationIsNotSwallowed(string workRoot)
        {
            string root = Path.Combine(workRoot, "cancellation");
            string projectPath = Path.Combine(root, "Z701A");
            Directory.CreateDirectory(Path.Combine(projectPath, "DR"));
            File.WriteAllText(Path.Combine(projectPath, "DR", "Z701A-DR-0.010-0.020-20260821080000.txt"), "fixture");
            CreateImageSet(projectPath, "Images", "20260821080000", 2, 10, 2);

            using (var source = new CancellationTokenSource())
            {
                bool cancelled = false;
                try
                {
                    new ProjectScanService().ScanRoot(root, new CancelOnMessageProgress(source, "正在检测"), source.Token);
                }
                catch (OperationCanceledException)
                {
                    cancelled = true;
                }
                if (!cancelled)
                    throw new InvalidOperationException("单工程扫描取消被转换为扫描失败。");
            }

            List<ProjectScanResult> confirmed = new ProjectScanService().ScanRoot(root, null, CancellationToken.None);
            using (var source = new CancellationTokenSource())
            {
                RepairBatchResult result = new RepairExecutionService().RepairProjects(
                    confirmed,
                    root,
                    new CancelOnMessageProgress(source, "正在生成工程修复计划"),
                    source.Token);
                if (!result.IsCancelled || result.SuccessCount != 0 || Directory.Exists(Path.Combine(projectPath, "RepairLogs")))
                    throw new InvalidOperationException("最终计划重扫取消后仍执行了工程修复。");
            }
        }

        private static RecoveryFixture CreateFixture(string projectPath)
        {
            string imageDirectory = Path.Combine(projectPath, "Images", "20260820120000", "Pack1");
            string indexDirectory = Path.GetDirectoryName(imageDirectory);
            string logDirectory = Path.Combine(projectPath, "RepairLogs", "fixture");
            Directory.CreateDirectory(imageDirectory);
            Directory.CreateDirectory(logDirectory);

            string oldPath = Path.Combine(imageDirectory, "Project_1.000.jpg");
            string newPath = Path.Combine(imageDirectory, "Project_2.000.jpg");
            string tempPath = Path.Combine(imageDirectory, ".Project_1.000.jpg.gjrepair.fixture.tmp");
            string oldLine = "Project->1.000->Pack1->Project_1.000.jpg";
            string newLine = "Project->2.000->Pack1->Project_2.000.jpg";
            string indexPath = Path.Combine(indexDirectory, "fileindex.txt");
            string backupPath = Path.Combine(logDirectory, "fileindex_backup.txt");
            string detailPath = Path.Combine(logDirectory, "operations.csv");
            File.WriteAllBytes(oldPath, new byte[] { 1, 2, 3, 4 });
            File.WriteAllLines(indexPath, new[] { oldLine }, Encoding.Default);
            File.Copy(indexPath, backupPath);

            var operation = new ImageRepairOperation
            {
                Kind = "Road",
                SegmentTime = "20260820120000",
                LineNumber = 1,
                OldMileText = "1.000",
                NewMileText = "2.000",
                OldMileMeters = 1000,
                NewMileMeters = 2000,
                OldFileName = Path.GetFileName(oldPath),
                NewFileName = Path.GetFileName(newPath),
                OldFullPath = oldPath,
                NewFullPath = newPath,
                TemporaryFullPath = tempPath,
                OldIndexLine = oldLine,
                NewIndexLine = newLine
            };
            new OperationDetailService().WriteOperations(detailPath, new[] { operation });

            var manifest = new ProjectRepairManifest
            {
                SchemaVersion = 3,
                ToolVersion = "self-test",
                TransactionId = Guid.NewGuid().ToString("N"),
                TransactionStatus = TransactionStatuses.Prepared,
                CurrentPhase = "Prepared",
                StartedAt = DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss.fff"),
                ProjectName = "ProjectA",
                ProjectPath = projectPath,
                LogDirectory = logDirectory
            };
            manifest.ImageSets.Add(new ImageSetRepairManifest
            {
                Kind = "Road",
                SegmentTime = operation.SegmentTime,
                IndexFilePath = indexPath,
                BackupIndexPath = backupPath,
                OperationDetailPath = detailPath,
                OperationCount = 1,
                OperationDetailSha256 = AtomicFileService.ComputeSha256(detailPath),
                OriginalIndexSha256 = AtomicFileService.ComputeSha256(indexPath),
                BackupIndexSha256 = AtomicFileService.ComputeSha256(backupPath),
                UpdatedIndexSha256 = ComputeExpectedIndexHash(indexPath, new[] { newLine })
            });

            return new RecoveryFixture
            {
                Recovery = new RecoveryService(),
                Manifest = manifest,
                ManifestPath = Path.Combine(logDirectory, "repair_manifest.json"),
                Operation = operation,
                IndexPath = indexPath
            };
        }

        private static void WriteResult(string resultPath, IEnumerable<string> messages)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(resultPath));
            File.WriteAllLines(resultPath, messages, new UTF8Encoding(true));
        }

        private static string ComputeExpectedIndexHash(string sourcePath, IEnumerable<string> lines)
        {
            string tempPath = AtomicFileService.CreateTempPath(sourcePath + ".expected");
            try
            {
                TextFileSnapshot format = TextFileFormatService.Read(sourcePath);
                TextFileFormatService.Write(tempPath, format, lines);
                return AtomicFileService.ComputeSha256(tempPath);
            }
            finally
            {
                if (File.Exists(tempPath))
                    File.Delete(tempPath);
            }
        }

        private static void AssertEqual(string expected, string actual, string name)
        {
            if (!string.Equals(expected, actual, StringComparison.Ordinal))
                throw new InvalidOperationException(name + " 不一致。预期：" + expected + "；实际：" + actual);
        }

        private sealed class RecoveryFixture
        {
            public RecoveryService Recovery { get; set; }
            public ProjectRepairManifest Manifest { get; set; }
            public string ManifestPath { get; set; }
            public ImageRepairOperation Operation { get; set; }
            public string IndexPath { get; set; }
        }

        private sealed class BatchManifestLockProgress : IProgress<RepairProgress>, IDisposable
        {
            private readonly string root;
            private FileStream lockedManifest;

            public BatchManifestLockProgress(string root)
            {
                this.root = root;
            }

            public void Report(RepairProgress value)
            {
                if (lockedManifest != null || value.CurrentProjectIndex != 1 ||
                    value.CurrentProjectTotalItems <= 0 || value.CurrentProjectDoneItems != value.CurrentProjectTotalItems)
                    return;

                string logRoot = Path.Combine(root, "GJImageIndexRepairLogs");
                string manifest = Directory.GetFiles(logRoot, "batch_manifest.json", SearchOption.AllDirectories).Single();
                lockedManifest = new FileStream(manifest, FileMode.Open, FileAccess.Read, FileShare.Read);
            }

            public void Dispose()
            {
                if (lockedManifest != null)
                    lockedManifest.Dispose();
            }
        }

        private sealed class CancelOnMessageProgress : IProgress<RepairProgress>
        {
            private readonly CancellationTokenSource source;
            private readonly string messagePrefix;

            public CancelOnMessageProgress(CancellationTokenSource source, string messagePrefix)
            {
                this.source = source;
                this.messagePrefix = messagePrefix;
            }

            public void Report(RepairProgress value)
            {
                if (value != null && value.Message != null && value.Message.StartsWith(messagePrefix, StringComparison.Ordinal))
                    source.Cancel();
            }
        }
    }
}
