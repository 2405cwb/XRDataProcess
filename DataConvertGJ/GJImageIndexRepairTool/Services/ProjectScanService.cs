using GJImageIndexRepairTool.Models;
using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;

namespace GJImageIndexRepairTool.Services
{
    public sealed class ProjectScanService
    {
        private static readonly Regex DrFileRegex = new Regex(@"-DR-(?<start>\d+(?:\.\d+)?)-(?<end>\d+(?:\.\d+)?)-(?<time>\d{8,14})", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex IriFileRegex = new Regex(@"-IRI-(?<start>\d+(?:\.\d+)?)-(?<time>\d{8,14})", RegexOptions.Compiled | RegexOptions.IgnoreCase);
        private static readonly Regex TimeKeyRegex = new Regex(@"^\d{8,14}$", RegexOptions.Compiled);
        private readonly IndexFileService indexFileService = new IndexFileService();
        private readonly RecoveryService recoveryService = new RecoveryService();

        public List<ProjectScanResult> ScanRoot(string rootPath, IProgress<RepairProgress> progress, CancellationToken cancellationToken)
        {
            return ScanRoot(rootPath, progress, cancellationToken, false);
        }

        public List<ProjectScanResult> ScanRoot(
            string rootPath,
            IProgress<RepairProgress> progress,
            CancellationToken cancellationToken,
            bool retainRepairPlans)
        {
            PathSafetyService.EnsureNoReparsePointInAncestors(rootPath, "选择目录");
            var discoveryFailures = new List<ProjectScanResult>();
            List<DirectoryInfo> projects = FindProjectDirectories(rootPath, discoveryFailures, cancellationToken);
            var results = new List<ProjectScanResult>(discoveryFailures);
            int total = projects.Count + discoveryFailures.Count;

            for (int i = 0; i < projects.Count; i++)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DirectoryInfo projectDirectory = projects[i];
                Report(progress, "正在检测：" + projectDirectory.Name, total, discoveryFailures.Count + i + 1, 0, 0);
                try
                {
                    results.Add(ScanProject(projectDirectory, retainRepairPlans, cancellationToken));
                }
                catch (OperationCanceledException)
                {
                    throw;
                }
                catch (Exception ex)
                {
                    results.Add(CreateScanFailure(projectDirectory.FullName, ex.Message));
                }
            }

            Report(progress, "检测完成", total, total, 0, 0);
            return results;
        }

        public ProjectScanResult ScanProject(DirectoryInfo projectDirectory)
        {
            return ScanProject(projectDirectory, true);
        }

        public ProjectScanResult ScanProject(DirectoryInfo projectDirectory, bool retainRepairPlan)
        {
            return ScanProject(projectDirectory, retainRepairPlan, CancellationToken.None);
        }

        public ProjectScanResult ScanProject(DirectoryInfo projectDirectory, bool retainRepairPlan, CancellationToken cancellationToken)
        {
            ProjectTransactionState transactionState = recoveryService.InspectProject(projectDirectory.FullName, cancellationToken);
            var result = new ProjectScanResult
            {
                ProjectName = projectDirectory.Name,
                ProjectPath = projectDirectory.FullName,
                Direction = GetDirection(projectDirectory.Name),
                HasRepairManifest = transactionState.HasHistoricalCompleted,
                HasRecoverableTransaction = transactionState.HasRecoverableTransaction,
                HasRecoveryConflict = transactionState.RequiresManualConfirmation,
                TransactionSummary = transactionState.Summary
            };
            result.CompletedIndexPaths.AddRange(transactionState.CompletedIndexPaths);

            List<SegmentMileInfo> segments = ResolveProjectMiles(projectDirectory, result, cancellationToken);

            ScanImageSet(projectDirectory, new[] { "Images" }, ImageSetKind.Road, result, segments, cancellationToken);
            ScanImageSet(projectDirectory, new[] { "ViewImages", "ViewImage" }, ImageSetKind.Street, result, segments, cancellationToken);
            ValidateSegmentMappings(result, segments);

            DetermineProjectStatus(result);
            ApplyTransactionState(result);
            result.PlanSignature = BuildPlanSignature(result);
            foreach (ImageSetScanResult set in result.ImageSets)
            {
                set.PlannedOperationCount = set.Operations.Count;
                if (!retainRepairPlan)
                {
                    set.IndexLines.Clear();
                    set.Operations.Clear();
                }
            }
            return result;
        }

        private List<DirectoryInfo> FindProjectDirectories(string rootPath, IList<ProjectScanResult> failures, CancellationToken cancellationToken)
        {
            var root = new DirectoryInfo(rootPath);
            if (IsResultProject(root))
                return new List<DirectoryInfo> { root };

            var result = new List<DirectoryInfo>();
            var pending = new Stack<DirectoryInfo>();
            PushChildren(root, pending, failures, cancellationToken);
            while (pending.Count > 0)
            {
                cancellationToken.ThrowIfCancellationRequested();
                DirectoryInfo directory = pending.Pop();
                if (ShouldSkipDirectory(directory.Name))
                    continue;

                if (IsResultProject(directory))
                {
                    result.Add(directory);
                    continue;
                }

                PushChildren(directory, pending, failures, cancellationToken);
            }
            return result;
        }

        private static void PushChildren(DirectoryInfo directory, Stack<DirectoryInfo> pending, IList<ProjectScanResult> failures, CancellationToken cancellationToken)
        {
            try
            {
                foreach (DirectoryInfo child in directory.GetDirectories().OrderByDescending(t => t.Name, StringComparer.OrdinalIgnoreCase))
                {
                    cancellationToken.ThrowIfCancellationRequested();
                    if ((child.Attributes & FileAttributes.ReparsePoint) != 0)
                    {
                        failures.Add(CreateScanFailure(child.FullName, "目录联接或符号链接不允许进入。"));
                        continue;
                    }
                    pending.Push(child);
                }
            }
            catch (OperationCanceledException)
            {
                throw;
            }
            catch (Exception ex)
            {
                failures.Add(CreateScanFailure(directory.FullName, "目录无法访问：" + ex.Message));
            }
        }

        private static ProjectScanResult CreateScanFailure(string path, string message)
        {
            var result = new ProjectScanResult
            {
                ProjectName = Path.GetFileName(path),
                ProjectPath = path,
                Direction = ProjectDirection.Unknown,
                Status = RepairStatus.CannotRepair,
                Summary = "扫描失败：" + message
            };
            result.Issues.Add(result.Summary);
            return result;
        }

        private bool IsResultProject(DirectoryInfo directory)
        {
            bool hasImages = Directory.Exists(Path.Combine(directory.FullName, "Images")) ||
                             Directory.Exists(Path.Combine(directory.FullName, "ViewImages")) ||
                             Directory.Exists(Path.Combine(directory.FullName, "ViewImage"));
            bool hasMileSource = Directory.Exists(Path.Combine(directory.FullName, "IRI")) ||
                                 Directory.Exists(Path.Combine(directory.FullName, "DR"));
            return GetDirection(directory.Name) != ProjectDirection.Unknown && (hasImages || hasMileSource);
        }

        private static bool ShouldSkipDirectory(string name)
        {
            return string.Equals(name, "ConverSource", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(name, "RepairLogs", StringComparison.OrdinalIgnoreCase) ||
                   string.Equals(name, "GJImageIndexRepairLogs", StringComparison.OrdinalIgnoreCase);
        }

        private ProjectDirection GetDirection(string projectName)
        {
            if (string.IsNullOrWhiteSpace(projectName))
                return ProjectDirection.Unknown;

            char last = char.ToUpperInvariant(projectName[projectName.Length - 1]);
            if (last == 'A')
                return ProjectDirection.Up;
            if (last == 'B')
                return ProjectDirection.Down;
            return ProjectDirection.Unknown;
        }

        private List<SegmentMileInfo> ResolveProjectMiles(DirectoryInfo projectDirectory, ProjectScanResult result, CancellationToken cancellationToken)
        {
            var segments = new List<SegmentMileInfo>();
            var rawDrSegments = new List<SegmentMileInfo>();
            string drDirectory = Path.Combine(projectDirectory.FullName, "DR");
            if (Directory.Exists(drDirectory))
            {
                PathSafetyService.EnsurePathInsideRoot(drDirectory, projectDirectory.FullName, "DR目录", false);
                foreach (string file in PathSafetyService.EnumerateFilesSafe(drDirectory, "*-DR-*.txt", false, cancellationToken))
                {
                    Match match = DrFileRegex.Match(Path.GetFileName(file));
                    int start;
                    int end;
                    if (match.Success &&
                        MileFormatService.TryParseKmText(match.Groups["start"].Value, out start) &&
                        MileFormatService.TryParseKmText(match.Groups["end"].Value, out end))
                    {
                        rawDrSegments.Add(new SegmentMileInfo
                        {
                            TimeKey = match.Groups["time"].Value,
                            StartMileMeters = start,
                            EndMileMeters = end,
                            Source = "DR文件名"
                        });
                    }
                    else
                    {
                        result.Issues.Add("DR文件名无法解析：" + Path.GetFileName(file));
                    }
                }
            }

            foreach (IGrouping<string, SegmentMileInfo> group in rawDrSegments.GroupBy(t => t.TimeKey, StringComparer.OrdinalIgnoreCase))
            {
                string materialError = ValidateDrMaterialGroup(group.ToList(), result.Direction);
                if (!string.IsNullOrEmpty(materialError))
                    result.Issues.Add(group.Key + "的DR材质分段不连续或方向冲突：" + materialError);
                List<int> endpoints = group.SelectMany(t => new[] { t.StartMileMeters, t.EndMileMeters }).ToList();
                int min = endpoints.Min();
                int max = endpoints.Max();
                segments.Add(new SegmentMileInfo
                {
                    TimeKey = group.Key,
                    StartMileMeters = result.Direction == ProjectDirection.Down ? max : min,
                    EndMileMeters = result.Direction == ProjectDirection.Down ? min : max,
                    Source = group.Count() == 1 ? "DR文件名" : "DR文件名（材质分段" + group.Count() + "个）"
                });
            }

            List<SegmentMileInfo> iriSegments = ReadIriSegments(projectDirectory, result, cancellationToken);

            if (segments.Count > 0)
            {
                if (iriSegments.Count == 0)
                {
                    result.Issues.Add("未找到与DR分段对应的IRI文件。");
                }
                else
                {
                    if (iriSegments.GroupBy(t => t.TimeKey, StringComparer.OrdinalIgnoreCase).Any(t => t.Count() > 1))
                        result.Issues.Add("存在重复时间的IRI文件，不能唯一匹配图片目录。");

                    var drTimes = new HashSet<string>(segments.Select(t => t.TimeKey), StringComparer.OrdinalIgnoreCase);
                    var iriTimes = new HashSet<string>(iriSegments.Select(t => t.TimeKey), StringComparer.OrdinalIgnoreCase);
                    if (!drTimes.SetEquals(iriTimes))
                        result.Issues.Add("DR与IRI的分段时间不完整对应。");

                    foreach (SegmentMileInfo segment in segments)
                    {
                        SegmentMileInfo iri = iriSegments.FirstOrDefault(t => string.Equals(t.TimeKey, segment.TimeKey, StringComparison.OrdinalIgnoreCase));
                        if (iri != null && iri.StartMileMeters != segment.StartMileMeters)
                            result.Issues.Add("DR与IRI起点不一致：" + segment.TimeKey);
                    }
                }

                var endpoints = segments.SelectMany(t => new[] { t.StartMileMeters, t.EndMileMeters }).ToList();
                int min = endpoints.Min();
                int max = endpoints.Max();
                result.StartMileMeters = result.Direction == ProjectDirection.Down ? max : min;
                result.EndMileMeters = result.Direction == ProjectDirection.Down ? min : max;
                result.SegmentCount = segments.Count;
                result.MileSource = segments.Count == 1 ? "DR文件名" : "DR文件名（分段" + segments.Count + "个）";
                return segments;
            }

            if (iriSegments.Count > 0)
            {
                result.StartMileMeters = iriSegments[0].StartMileMeters;
                result.SegmentCount = iriSegments.Count;
                result.MileSource = "IRI文件名（缺少终点，不能自动修复）";
                result.Issues.Add("未找到可靠DR起终点，只能从IRI读取起点。");
            }
            else
            {
                result.Issues.Add("DR和IRI均缺失或没有有效分段，不能自动修复。");
            }

            return segments;
        }

        private static string ValidateDrMaterialGroup(IList<SegmentMileInfo> segments, ProjectDirection direction)
        {
            if (segments.Any(t => direction == ProjectDirection.Up && t.EndMileMeters < t.StartMileMeters) ||
                segments.Any(t => direction == ProjectDirection.Down && t.EndMileMeters > t.StartMileMeters))
                return "分段方向与工程方向不一致";

            var ranges = segments.Select(t => new
                {
                    Min = Math.Min(t.StartMileMeters, t.EndMileMeters),
                    Max = Math.Max(t.StartMileMeters, t.EndMileMeters)
                })
                .OrderBy(t => t.Min)
                .ThenBy(t => t.Max)
                .ToList();
            if (ranges.Count <= 1)
                return null;

            int coveredEnd = ranges[0].Max;
            for (int i = 1; i < ranges.Count; i++)
            {
                if (ranges[i].Min > coveredEnd)
                    return "分段之间存在" + (ranges[i].Min - coveredEnd) + "米缺口";
                coveredEnd = Math.Max(coveredEnd, ranges[i].Max);
            }
            return null;
        }

        private List<SegmentMileInfo> ReadIriSegments(DirectoryInfo projectDirectory, ProjectScanResult result, CancellationToken cancellationToken)
        {
            var iriSegments = new List<SegmentMileInfo>();
            string iriDirectory = Path.Combine(projectDirectory.FullName, "IRI");
            if (!Directory.Exists(iriDirectory))
                return iriSegments;

            PathSafetyService.EnsurePathInsideRoot(iriDirectory, projectDirectory.FullName, "IRI目录", false);
            foreach (string file in PathSafetyService.EnumerateFilesSafe(iriDirectory, "*-IRI-*.txt", false, cancellationToken))
            {
                Match match = IriFileRegex.Match(Path.GetFileName(file));
                int start;
                if (match.Success && MileFormatService.TryParseKmText(match.Groups["start"].Value, out start))
                {
                    iriSegments.Add(new SegmentMileInfo
                    {
                        TimeKey = match.Groups["time"].Value,
                        StartMileMeters = start,
                        Source = "IRI文件名"
                    });
                }
                else
                {
                    result.Issues.Add("IRI文件名无法解析：" + Path.GetFileName(file));
                }
            }
            return iriSegments;
        }

        private void ScanImageSet(DirectoryInfo projectDirectory, string[] folderNames, ImageSetKind kind, ProjectScanResult project, List<SegmentMileInfo> segments, CancellationToken cancellationToken)
        {
            string setRoot = folderNames.Select(t => Path.Combine(projectDirectory.FullName, t))
                .FirstOrDefault(Directory.Exists);
            if (!Directory.Exists(setRoot))
                return;

            PathSafetyService.EnsurePathInsideRoot(setRoot, projectDirectory.FullName, "图像集", false);
            string[] indexPaths = FindSafeFiles(setRoot, "fileindex.txt", cancellationToken).ToArray();
            if (indexPaths.Length == 0)
            {
                var skipped = CreateImageSetResult(kind, setRoot, null);
                skipped.Status = RepairStatus.Skipped;
                skipped.Summary = "未找到fileindex.txt，已跳过";
                skipped.Issues.Add("未找到fileindex.txt。");
                project.ImageSets.Add(skipped);
                return;
            }

            foreach (string indexPath in indexPaths.OrderBy(t => t, StringComparer.OrdinalIgnoreCase))
            {
                cancellationToken.ThrowIfCancellationRequested();
                var setResult = CreateImageSetResult(kind, setRoot, indexPath);
                ResolveSegmentForImageSet(project, setResult, segments);
                setResult.IndexLines.AddRange(indexFileService.ReadIndexLines(indexPath));
                setResult.IndexSha256 = AtomicFileService.ComputeSha256(indexPath);
                setResult.IndexRowCount = setResult.IndexLines.Count;
                setResult.ImageFileCount = FindSafeFiles(Path.GetDirectoryName(indexPath), "*.jpg", cancellationToken).Count();
                setResult.MissingImageCount = setResult.IndexLines.Count(t => t.IsValid && !File.Exists(t.FullImagePath));
                setResult.DuplicateMileCount = CountDuplicates(setResult.IndexLines.Where(t => t.IsValid).Select(t => t.MileText));
                setResult.DuplicateFileCount = CountDuplicates(setResult.IndexLines.Where(t => t.IsValid).Select(t => t.FileName));
                setResult.FileNameMileMismatchCount = CountFileNameMileMismatches(setResult.IndexLines);
                setResult.IntervalMeters = kind == ImageSetKind.Road ? 2 : indexFileService.GuessIntervalMeters(setResult.IndexLines);

                BuildImageSetStatus(project, setResult);
                project.ImageSets.Add(setResult);
            }
        }

        private ImageSetScanResult CreateImageSetResult(ImageSetKind kind, string setRoot, string indexPath)
        {
            string segmentTime = string.IsNullOrEmpty(indexPath) ? "" : ExtractTimeKey(setRoot, indexPath);
            string baseName = kind == ImageSetKind.Road ? "路面图像" : "景观图像";
            return new ImageSetScanResult
            {
                Kind = kind,
                DisplayName = string.IsNullOrEmpty(segmentTime) ? baseName : baseName + " " + segmentTime,
                RootPath = setRoot,
                IndexFilePath = indexPath,
                SegmentTime = segmentTime
            };
        }

        private void ResolveSegmentForImageSet(ProjectScanResult project, ImageSetScanResult setResult, List<SegmentMileInfo> segments)
        {
            SegmentMileInfo matched = null;
            if (!string.IsNullOrEmpty(setResult.SegmentTime))
                matched = segments.FirstOrDefault(t => string.Equals(t.TimeKey, setResult.SegmentTime, StringComparison.OrdinalIgnoreCase));

            if (matched == null && segments.Count == 1)
                matched = segments[0];

            if (matched != null)
            {
                setResult.SegmentStartMileMeters = matched.StartMileMeters;
                setResult.SegmentEndMileMeters = matched.EndMileMeters;
                setResult.MileSource = matched.Source + " " + matched.TimeKey;
                return;
            }

            if (segments.Count > 1)
            {
                setResult.MileSource = "未匹配到对应时间的DR分段";
                setResult.Issues.Add("未匹配到对应时间的DR分段，不能自动修复。");
                return;
            }

            setResult.SegmentStartMileMeters = project.StartMileMeters;
            setResult.SegmentEndMileMeters = project.EndMileMeters;
            setResult.MileSource = project.MileSource;
        }

        private void BuildImageSetStatus(ProjectScanResult project, ImageSetScanResult setResult)
        {
            if (setResult.IndexLines.Any(t => !t.IsValid))
                setResult.Issues.Add("存在无法解析的索引行。");
            if (setResult.IndexLines.Any(t => t.IsValid && !string.Equals(t.ProjectName, project.ProjectName, StringComparison.OrdinalIgnoreCase)))
                setResult.Issues.Add("index中的工程名与工程目录不一致。");
            if (setResult.ImageFileCount != setResult.IndexRowCount)
                setResult.Issues.Add("图片数量与index行数不一致。");
            if (setResult.MissingImageCount > 0)
                setResult.Issues.Add("index中引用的图片不存在。");
            setResult.DuplicateMileCount = setResult.IndexLines.Where(t => t.IsValid)
                .GroupBy(t => t.MileMeters)
                .Count(t => t.Count() > 1);
            if (setResult.DuplicateMileCount > 0)
                setResult.Issues.Add("index中存在重复桩号。");
            if (setResult.DuplicateFileCount > 0)
                setResult.Issues.Add("index中存在重复图片文件名。");
            if (setResult.IntervalMeters <= 0)
                setResult.Issues.Add("无法判断图片采集间隔。");

            if (!setResult.SegmentStartMileMeters.HasValue || !setResult.SegmentEndMileMeters.HasValue || project.Direction == ProjectDirection.Unknown)
            {
                setResult.Status = RepairStatus.NeedConfirm;
                setResult.Summary = "缺少可信起终点或方向";
                return;
            }

            if (setResult.Issues.Count > 0)
            {
                setResult.Status = RepairStatus.CannotRepair;
                setResult.Summary = string.Join("；", setResult.Issues);
                return;
            }

            List<IndexLineInfo> validLines = setResult.IndexLines.Where(t => t.IsValid).ToList();
            if (validLines.Count == 0)
            {
                setResult.Status = RepairStatus.CannotRepair;
                setResult.Summary = "index没有有效行";
                return;
            }

            bool isActualSequence;
            string sequenceError = ValidateSequence(project, setResult, validLines, out isActualSequence);
            if (!string.IsNullOrEmpty(sequenceError))
            {
                setResult.Status = RepairStatus.CannotRepair;
                setResult.Summary = sequenceError;
                setResult.Issues.Add(sequenceError);
                return;
            }

            if (isActualSequence)
            {
                if (setResult.FileNameMileMismatchCount > 0)
                {
                    BuildFileNameOnlyOperations(setResult);
                    string fileNameConflict = ValidateOperations(setResult);
                    if (!string.IsNullOrEmpty(fileNameConflict))
                    {
                        setResult.Status = RepairStatus.CannotRepair;
                        setResult.Summary = fileNameConflict;
                        setResult.Issues.Add(fileNameConflict);
                        return;
                    }

                    setResult.Status = RepairStatus.Repairable;
                    setResult.Summary = "index桩号正常，图片文件名桩号不一致，可自动修复";
                    return;
                }

                bool repaired = project.CompletedIndexPaths.Any(t => string.Equals(Path.GetFullPath(t), Path.GetFullPath(setResult.IndexFilePath), StringComparison.OrdinalIgnoreCase));
                setResult.Status = repaired ? RepairStatus.Repaired : RepairStatus.Normal;
                setResult.Summary = repaired ? "已修复，复检正常" : "正常";
                return;
            }

            if (setResult.FileNameMileMismatchCount > 0)
            {
                setResult.Status = RepairStatus.NeedConfirm;
                setResult.Summary = "相对桩号模式下index与图片文件名冲突，需人工确认";
                setResult.Issues.Add(setResult.Summary);
                return;
            }

            BuildOperations(project, setResult);
            if (setResult.Operations.Count != validLines.Count)
            {
                setResult.Status = RepairStatus.CannotRepair;
                setResult.Summary = "无法生成完整修复计划";
                return;
            }

            string conflict = ValidateOperations(setResult);
            if (!string.IsNullOrEmpty(conflict))
            {
                setResult.Status = RepairStatus.CannotRepair;
                setResult.Summary = conflict;
                setResult.Issues.Add(conflict);
                return;
            }

            setResult.Status = RepairStatus.Repairable;
            setResult.Summary = "旧相对桩号算法，可自动修复";
        }

        private static string ValidateSequence(
            ProjectScanResult project,
            ImageSetScanResult setResult,
            IList<IndexLineInfo> lines,
            out bool isActualSequence)
        {
            isActualSequence = false;
            int start = setResult.SegmentStartMileMeters.Value;
            int end = setResult.SegmentEndMileMeters.Value;
            int interval = setResult.IntervalMeters;
            if (interval <= 0)
                return "无法判断图片采集间隔。";
            if ((project.Direction == ProjectDirection.Up && end < start) ||
                (project.Direction == ProjectDirection.Down && end > start))
                return "DR起终点与工程方向不一致。";

            List<int> actual = lines.Select(t => t.MileMeters).ToList();
            List<List<int>> expectedActualSequences = BuildExpectedSequences(start, end, interval);
            if (expectedActualSequences.Any(actual.SequenceEqual))
            {
                isActualSequence = true;
                return null;
            }

            bool matchesRelative = expectedActualSequences.Any(expectedActual =>
            {
                IEnumerable<int> expectedRelative = project.Direction == ProjectDirection.Down
                    ? expectedActual.Select(t => t - end)
                    : expectedActual.Select(t => t - start);
                return actual.SequenceEqual(expectedRelative);
            });
            if (matchesRelative)
                return null;

            return "桩号序列存在缺失、乱序、断档或首尾不完整，不能自动修复。";
        }

        private static List<List<int>> BuildExpectedSequences(int start, int end, int interval)
        {
            var regularSequence = new List<int>();
            int direction = end >= start ? 1 : -1;
            int current = start;
            while (Math.Abs(end - current) >= interval)
            {
                current += direction * interval;
                regularSequence.Add(current);
            }

            var result = new List<List<int>> { regularSequence };
            if (current != end)
            {
                // 转换软件只有在确实存在下一张原图时，才把越界桩号钳制到终点。
                var clampedSequence = new List<int>(regularSequence) { end };
                result.Add(clampedSequence);
            }

            return result;
        }

        private void BuildOperations(ProjectScanResult project, ImageSetScanResult setResult)
        {
            foreach (IndexLineInfo line in setResult.IndexLines.Where(t => t.IsValid))
            {
                int baseMile = project.Direction == ProjectDirection.Down
                    ? setResult.SegmentEndMileMeters.Value
                    : setResult.SegmentStartMileMeters.Value;
                int newMile = baseMile + line.MileMeters;
                setResult.Operations.Add(indexFileService.BuildOperation(line, newMile));
            }
        }

        private void BuildFileNameOnlyOperations(ImageSetScanResult setResult)
        {
            foreach (IndexLineInfo line in setResult.IndexLines.Where(t => t.IsValid))
            {
                int fileMile;
                if (!indexFileService.TryParseFileNameMile(line.FileName, out fileMile) || fileMile != line.MileMeters)
                    setResult.Operations.Add(indexFileService.BuildOperation(line, line.MileMeters));
            }
        }

        private string ValidateOperations(ImageSetScanResult setResult)
        {
            var duplicateTarget = setResult.Operations
                .GroupBy(t => t.NewFullPath, StringComparer.OrdinalIgnoreCase)
                .FirstOrDefault(t => t.Count() > 1);
            if (duplicateTarget != null)
                return "修复后目标文件名重复：" + Path.GetFileName(duplicateTarget.Key);

            var oldPaths = new HashSet<string>(setResult.Operations.Select(t => t.OldFullPath), StringComparer.OrdinalIgnoreCase);

            foreach (ImageRepairOperation operation in setResult.Operations)
            {
                if (setResult.SegmentStartMileMeters.HasValue && setResult.SegmentEndMileMeters.HasValue)
                {
                    int minActual = Math.Min(setResult.SegmentStartMileMeters.Value, setResult.SegmentEndMileMeters.Value);
                    int maxActual = Math.Max(setResult.SegmentStartMileMeters.Value, setResult.SegmentEndMileMeters.Value);
                    if (operation.NewMileMeters < minActual || operation.NewMileMeters > maxActual)
                        return "修复后桩号超出DR范围：" + operation.NewMileText;
                }

                if (string.Equals(operation.OldFileName, operation.NewFileName, StringComparison.OrdinalIgnoreCase))
                    return "修复前后文件名没有变化，请人工确认。";

                if (!File.Exists(operation.OldFullPath))
                    return "待修复图片不存在：" + operation.OldFullPath;

                if (File.Exists(operation.NewFullPath) && !oldPaths.Contains(operation.NewFullPath))
                    return "目标文件已存在：" + operation.NewFullPath;
            }

            return null;
        }

        private static void ApplyTransactionState(ProjectScanResult result)
        {
            if (result.HasRecoveryConflict)
            {
                result.Status = RepairStatus.NeedConfirm;
                result.Summary = string.IsNullOrEmpty(result.TransactionSummary)
                    ? "存在回滚冲突，需人工确认"
                    : result.TransactionSummary + "；" + result.Summary;
                result.Issues.Add(result.TransactionSummary ?? "存在回滚冲突，需人工确认。");
                return;
            }

            if (result.HasRecoverableTransaction)
            {
                result.Status = RepairStatus.NeedConfirm;
                result.Summary = string.IsNullOrEmpty(result.TransactionSummary)
                    ? "存在未完成事务，可安全恢复"
                    : result.TransactionSummary + "；" + result.Summary;
                result.Issues.Add(result.TransactionSummary ?? "存在未完成事务，可由一键修复先安全恢复。");
            }
        }

        private int CountFileNameMileMismatches(IEnumerable<IndexLineInfo> lines)
        {
            int count = 0;
            foreach (IndexLineInfo line in lines.Where(t => t.IsValid))
            {
                int fileMile;
                if (!indexFileService.TryParseFileNameMile(line.FileName, out fileMile))
                {
                    count++;
                    continue;
                }

                if (fileMile != line.MileMeters)
                    count++;
            }

            return count;
        }

        private static void ValidateSegmentMappings(ProjectScanResult result, IList<SegmentMileInfo> segments)
        {
            if (segments.Count > 0)
            {
                var expectedTimes = new HashSet<string>(segments.Select(t => t.TimeKey), StringComparer.OrdinalIgnoreCase);
                foreach (ImageSetKind kind in new[] { ImageSetKind.Road, ImageSetKind.Street })
                {
                    List<ImageSetScanResult> sets = result.ImageSets.Where(t => t.Kind == kind).ToList();
                    if (sets.Count == 0)
                    {
                        string missingName = kind == ImageSetKind.Road ? "路面图像" : "景观图像";
                        AddIssue(result, "完全缺少" + missingName + "，不能确认工程数据完整。");
                        continue;
                    }

                    List<ImageSetScanResult> indexedSets = sets.Where(t => !string.IsNullOrWhiteSpace(t.IndexFilePath)).ToList();
                    bool hasDuplicate = indexedSets.GroupBy(t => t.SegmentTime ?? "", StringComparer.OrdinalIgnoreCase).Any(t => t.Count() > 1);
                    var actualTimes = new HashSet<string>(indexedSets.Select(t => t.SegmentTime ?? ""), StringComparer.OrdinalIgnoreCase);
                    if (hasDuplicate || !expectedTimes.SetEquals(actualTimes))
                    {
                        string name = kind == ImageSetKind.Road ? "路面图像" : "景观图像";
                        AddIssue(result, name + "与DR分段时间不是完整的一一对应。");
                    }
                }
            }

            if (result.Issues.Count == 0)
                return;

            string mappingSummary = string.Join("；", result.Issues);
            foreach (ImageSetScanResult set in result.ImageSets.Where(t => t.Status != RepairStatus.CannotRepair))
            {
                set.Status = RepairStatus.NeedConfirm;
                set.Summary = mappingSummary;
                foreach (string issue in result.Issues)
                {
                    if (!set.Issues.Contains(issue))
                        set.Issues.Add(issue);
                }
            }
        }

        private static void AddIssue(ProjectScanResult result, string issue)
        {
            if (!result.Issues.Contains(issue))
                result.Issues.Add(issue);
        }

        private static IEnumerable<string> FindSafeFiles(string rootPath, string pattern, CancellationToken cancellationToken)
        {
            return PathSafetyService.EnumerateFilesSafe(rootPath, pattern, true, cancellationToken);
        }

        private int CountDuplicates(IEnumerable<string> values)
        {
            return values.Where(t => !string.IsNullOrWhiteSpace(t))
                .GroupBy(t => t, StringComparer.OrdinalIgnoreCase)
                .Count(t => t.Count() > 1);
        }

        private void DetermineProjectStatus(ProjectScanResult result)
        {
            if (result.ImageSets.Count == 0)
            {
                if (result.Issues.Count > 0)
                {
                    result.Status = RepairStatus.NeedConfirm;
                    result.Summary = string.Join("；", result.Issues);
                }
                else
                {
                    result.Status = RepairStatus.Skipped;
                    result.Summary = "未找到Images或ViewImages";
                }
                return;
            }

            if (result.ImageSets.Any(t => t.Status == RepairStatus.CannotRepair))
                result.Status = RepairStatus.CannotRepair;
            else if (result.ImageSets.Any(t => t.Status == RepairStatus.NeedConfirm))
                result.Status = RepairStatus.NeedConfirm;
            else if (result.ImageSets.Any(t => t.Status == RepairStatus.Repairable))
                result.Status = RepairStatus.Repairable;
            else if (result.ImageSets.Any(t => t.Status == RepairStatus.Repaired))
                result.Status = RepairStatus.Repaired;
            else if (result.ImageSets.All(t => t.Status == RepairStatus.Skipped))
                result.Status = RepairStatus.Skipped;
            else
                result.Status = RepairStatus.Normal;

            result.Summary = string.Join("；", result.ImageSets.Select(t => t.DisplayName + "：" + t.Summary));
        }

        private static string BuildPlanSignature(ProjectScanResult project)
        {
            var text = new StringBuilder();
            text.AppendLine(Path.GetFullPath(project.ProjectPath));
            text.AppendLine(project.Direction.ToString());
            text.AppendLine(project.Status.ToString());
            foreach (ImageSetScanResult set in project.ImageSets.OrderBy(t => t.IndexFilePath ?? t.RootPath, StringComparer.OrdinalIgnoreCase))
            {
                text.AppendLine(string.Join("|", new[]
                {
                    set.Kind.ToString(),
                    set.SegmentTime ?? "",
                    set.IndexFilePath == null ? "" : Path.GetFullPath(set.IndexFilePath),
                    set.IndexSha256 ?? "",
                    set.SegmentStartMileMeters.HasValue ? set.SegmentStartMileMeters.Value.ToString() : "",
                    set.SegmentEndMileMeters.HasValue ? set.SegmentEndMileMeters.Value.ToString() : "",
                    set.IntervalMeters.ToString(),
                    set.Status.ToString()
                }));
                foreach (ImageRepairOperation operation in set.Operations.OrderBy(t => t.LineNumber))
                {
                    text.AppendLine(string.Join("|", new[]
                    {
                        operation.LineNumber.ToString(),
                        operation.OldIndexLine ?? "",
                        operation.NewIndexLine ?? "",
                        operation.OldFullPath == null ? "" : Path.GetFullPath(operation.OldFullPath),
                        operation.NewFullPath == null ? "" : Path.GetFullPath(operation.NewFullPath)
                    }));
                }
            }

            using (SHA256 hash = SHA256.Create())
                return Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(text.ToString())));
        }

        private void Report(IProgress<RepairProgress> progress, string message, int total, int current, int itemDone, int itemTotal)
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

        private string ExtractTimeKey(string setRoot, string indexPath)
        {
            DirectoryInfo root = new DirectoryInfo(setRoot);
            DirectoryInfo current = new FileInfo(indexPath).Directory;

            while (current != null && !string.Equals(current.FullName, root.FullName, StringComparison.OrdinalIgnoreCase))
            {
                if (TimeKeyRegex.IsMatch(current.Name))
                    return current.Name;

                current = current.Parent;
            }

            return "";
        }

        private sealed class SegmentMileInfo
        {
            public string TimeKey { get; set; }
            public int StartMileMeters { get; set; }
            public int EndMileMeters { get; set; }
            public string Source { get; set; }
        }
    }
}
