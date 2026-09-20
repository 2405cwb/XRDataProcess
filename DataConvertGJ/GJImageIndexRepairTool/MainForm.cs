using GJImageIndexRepairTool.Models;
using GJImageIndexRepairTool.Services;
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace GJImageIndexRepairTool
{
    public sealed class MainForm : Form
    {
        private readonly ProjectScanService scanService = new ProjectScanService();
        private readonly RepairExecutionService repairService = new RepairExecutionService();
        private readonly ReportService reportService = new ReportService();
        private readonly RecoveryService recoveryService = new RecoveryService();

        private readonly TextBox txtRoot = new TextBox();
        private readonly Button btnBrowse = new Button();
        private readonly Button btnScan = new Button();
        private readonly Button btnRepair = new Button();
        private readonly Button btnStop = new Button();
        private readonly Button btnExport = new Button();
        private readonly DataGridView gridProjects = new DataGridView();
        private readonly RichTextBox txtDetails = new RichTextBox();
        private readonly ProgressBar progressTotal = new ProgressBar();
        private readonly ProgressBar progressCurrent = new ProgressBar();
        private readonly Label lblProgress = new Label();
        private readonly Label lblStats = new Label();

        private List<ProjectScanResult> currentProjects = new List<ProjectScanResult>();
        private CancellationTokenSource cancellationTokenSource;
        private bool busy;
        private string scannedRootPath;

        public MainForm()
        {
            InitializeComponent();
        }

        private void InitializeComponent()
        {
            Text = "国检图片索引检测修复工具";
            StartPosition = FormStartPosition.CenterScreen;
            MinimumSize = new Size(1180, 760);
            Size = new Size(1320, 820);
            Font = new Font("Microsoft YaHei UI", 9F);

            var main = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 4,
                Padding = new Padding(12)
            };
            main.RowStyles.Add(new RowStyle(SizeType.Absolute, 96));
            main.RowStyles.Add(new RowStyle(SizeType.Percent, 62));
            main.RowStyles.Add(new RowStyle(SizeType.Percent, 38));
            main.RowStyles.Add(new RowStyle(SizeType.Absolute, 54));
            Controls.Add(main);

            main.Controls.Add(BuildTopPanel(), 0, 0);
            main.Controls.Add(BuildGrid(), 0, 1);
            main.Controls.Add(BuildDetails(), 0, 2);
            main.Controls.Add(BuildProgressPanel(), 0, 3);

            UpdateStats();
            SetBusy(false);
        }

        private Control BuildTopPanel()
        {
            var panel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 1,
                RowCount = 2
            };
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 42));

            var actions = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 7
            };
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 88));
            actions.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 96));

            var lblRoot = new Label
            {
                Text = "结果目录",
                Dock = DockStyle.Fill,
                TextAlign = ContentAlignment.MiddleLeft
            };

            txtRoot.Dock = DockStyle.Fill;
            txtRoot.Margin = new Padding(0, 7, 8, 7);
            txtRoot.TextChanged += TxtRootTextChanged;

            ConfigureButton(btnBrowse, "选择目录", BtnBrowseClick);
            ConfigureButton(btnScan, "开始检测", BtnScanClick);
            ConfigureButton(btnRepair, "一键修复", BtnRepairClick);
            ConfigureButton(btnStop, "停止", BtnStopClick);
            ConfigureButton(btnExport, "导出报告", BtnExportClick);

            actions.Controls.Add(lblRoot, 0, 0);
            actions.Controls.Add(txtRoot, 1, 0);
            actions.Controls.Add(btnBrowse, 2, 0);
            actions.Controls.Add(btnScan, 3, 0);
            actions.Controls.Add(btnRepair, 4, 0);
            actions.Controls.Add(btnStop, 5, 0);
            actions.Controls.Add(btnExport, 6, 0);

            lblStats.Dock = DockStyle.Fill;
            lblStats.TextAlign = ContentAlignment.MiddleLeft;
            lblStats.Font = new Font(Font, FontStyle.Bold);
            lblStats.ForeColor = Color.FromArgb(45, 55, 72);

            panel.Controls.Add(actions, 0, 0);
            panel.Controls.Add(lblStats, 0, 1);
            return panel;
        }

        private Control BuildGrid()
        {
            gridProjects.Dock = DockStyle.Fill;
            gridProjects.AllowUserToAddRows = false;
            gridProjects.AllowUserToDeleteRows = false;
            gridProjects.AllowUserToResizeRows = false;
            gridProjects.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            gridProjects.BackgroundColor = Color.White;
            gridProjects.BorderStyle = BorderStyle.FixedSingle;
            gridProjects.MultiSelect = false;
            gridProjects.ReadOnly = true;
            gridProjects.RowHeadersVisible = false;
            gridProjects.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            gridProjects.CellFormatting += GridProjectsCellFormatting;
            gridProjects.SelectionChanged += GridProjectsSelectionChanged;

            AddColumn("ProjectName", "工程名", 170);
            AddColumn("Direction", "方向", 64);
            AddColumn("StartMile", "起点", 82);
            AddColumn("EndMile", "终点", 82);
            AddColumn("ProjectStatus", "工程状态", 82);
            AddColumn("RoadStatus", "路面状态", 82);
            AddColumn("RoadCount", "路面图片", 76);
            AddColumn("RoadInterval", "路面间隔", 76);
            AddColumn("StreetStatus", "景观状态", 82);
            AddColumn("StreetCount", "景观图片", 76);
            AddColumn("StreetInterval", "景观间隔", 76);
            AddColumn("Summary", "问题摘要", 260);

            return gridProjects;
        }

        private Control BuildDetails()
        {
            var group = new GroupBox
            {
                Dock = DockStyle.Fill,
                Text = "工程详情 / 修复预览"
            };

            txtDetails.Dock = DockStyle.Fill;
            txtDetails.ReadOnly = true;
            txtDetails.BackColor = Color.White;
            txtDetails.BorderStyle = BorderStyle.None;
            txtDetails.Font = new Font("Consolas", 9F);
            txtDetails.WordWrap = false;
            group.Controls.Add(txtDetails);
            return group;
        }

        private Control BuildProgressPanel()
        {
            var panel = new TableLayoutPanel
            {
                Dock = DockStyle.Fill,
                ColumnCount = 3,
                RowCount = 2
            };
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            panel.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 50));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            panel.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));

            var lblTotal = new Label { Text = "总进度", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            var lblCurrent = new Label { Text = "当前工程", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            lblProgress.Dock = DockStyle.Fill;
            lblProgress.TextAlign = ContentAlignment.MiddleLeft;

            progressTotal.Dock = DockStyle.Fill;
            progressCurrent.Dock = DockStyle.Fill;

            panel.Controls.Add(lblTotal, 0, 0);
            panel.Controls.Add(progressTotal, 1, 0);
            panel.Controls.Add(lblProgress, 2, 0);
            panel.Controls.Add(lblCurrent, 0, 1);
            panel.Controls.Add(progressCurrent, 1, 1);
            panel.SetColumnSpan(progressCurrent, 2);
            return panel;
        }

        private void ConfigureButton(Button button, string text, EventHandler handler)
        {
            button.Text = text;
            button.Dock = DockStyle.Fill;
            button.Margin = new Padding(4, 6, 4, 6);
            button.Click += handler;
        }

        private void AddColumn(string name, string headerText, int minWidth)
        {
            gridProjects.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = name,
                HeaderText = headerText,
                DataPropertyName = name,
                MinimumWidth = minWidth,
                FillWeight = minWidth
            });
        }

        private async void BtnScanClick(object sender, EventArgs e)
        {
            string rootPath = txtRoot.Text.Trim();
            if (!Directory.Exists(rootPath))
            {
                MessageBox.Show("请选择有效的国检结果目录。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            await RunScanAsync(rootPath);
        }

        private void BtnBrowseClick(object sender, EventArgs e)
        {
            using (var dialog = new FolderBrowserDialog())
            {
                dialog.Description = "请选择国检结果根目录";
                if (Directory.Exists(txtRoot.Text))
                    dialog.SelectedPath = txtRoot.Text;

                if (dialog.ShowDialog(this) == DialogResult.OK)
                    txtRoot.Text = dialog.SelectedPath;
            }
        }

        private async void BtnRepairClick(object sender, EventArgs e)
        {
            string rootPath = txtRoot.Text.Trim();
            if (!IsSamePath(rootPath, scannedRootPath))
            {
                MessageBox.Show("当前目录与最近一次检测目录不一致，请重新检测后再修复。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Warning);
                InvalidateScanResults();
                return;
            }

            if (currentProjects.All(t => t.Status != RepairStatus.Repairable && !t.HasRecoverableTransaction))
            {
                MessageBox.Show("当前没有可自动修复或可安全恢复的工程。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            int projectCount = currentProjects.Count(t => t.Status == RepairStatus.Repairable);
            int imageCount = currentProjects.Where(t => t.Status == RepairStatus.Repairable)
                .SelectMany(t => t.ImageSets)
                .Where(t => t.Status == RepairStatus.Repairable)
                .Sum(t => t.PlannedOperationCount);
            int recoveryCount = currentProjects.Count(t => t.HasRecoverableTransaction);

            string message = string.Format("即将先安全恢复 {0} 个未完成事务，再重新扫描并原地修复约 {1} 个工程、{2} 张图片。\r\n\r\n工具会在每个工程下生成 RepairLogs 备份、操作明细和事务清单。是否继续？", recoveryCount, projectCount, imageCount);
            if (MessageBox.Show(message, "确认修复", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                return;

            await RunRepairAsync(scannedRootPath);
        }

        private void BtnStopClick(object sender, EventArgs e)
        {
            if (cancellationTokenSource != null)
                cancellationTokenSource.Cancel();
        }

        private void BtnExportClick(object sender, EventArgs e)
        {
            if (currentProjects.Count == 0)
            {
                MessageBox.Show("请先检测工程。", "提示", MessageBoxButtons.OK, MessageBoxIcon.Information);
                return;
            }

            using (var dialog = new SaveFileDialog())
            {
                dialog.Title = "导出检测报告";
                dialog.Filter = "CSV文件|*.csv";
                dialog.FileName = "国检图片索引检测报告_" + DateTime.Now.ToString("yyyyMMddHHmmss") + ".csv";
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;

                reportService.ExportProjectReport(dialog.FileName, currentProjects);
                MessageBox.Show("报告已导出。", "完成", MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
        }

        private async Task RunScanAsync(string rootPath)
        {
            SetBusy(true);
            cancellationTokenSource = new CancellationTokenSource();

            try
            {
                var progress = new Progress<RepairProgress>(UpdateProgress);
                currentProjects = await Task.Run(() => scanService.ScanRoot(rootPath, progress, cancellationTokenSource.Token));
                scannedRootPath = PathSafetyService.NormalizeDirectory(rootPath);
                RefreshGrid();
                UpdateStats();
            }
            catch (OperationCanceledException)
            {
                lblProgress.Text = "操作已停止";
            }
            catch (Exception ex)
            {
                MessageBox.Show("检测失败：" + ex.Message, "错误", MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
            finally
            {
                SetBusy(false);
                cancellationTokenSource.Dispose();
                cancellationTokenSource = null;
            }
        }

        private async Task RunRepairAsync(string rootPath)
        {
            SetBusy(true);
            cancellationTokenSource = new CancellationTokenSource();
            RepairBatchResult batchResult = null;
            RecoveryBatchResult recoveryResult = null;
            string processError = null;
            string refreshError = null;
            bool cancelled = false;

            try
            {
                var progress = new Progress<RepairProgress>(UpdateProgress);
                recoveryResult = await Task.Run(() => recoveryService.RecoverPendingTransactions(rootPath, progress, cancellationTokenSource.Token));
                List<ProjectScanResult> freshProjects = await Task.Run(() => scanService.ScanRoot(rootPath, progress, cancellationTokenSource.Token));
                currentProjects = freshProjects;
                scannedRootPath = PathSafetyService.NormalizeDirectory(rootPath);
                RefreshGrid();
                UpdateStats();

                int finalProjectCount = freshProjects.Count(t => t.Status == RepairStatus.Repairable);
                int finalImageCount = freshProjects.Where(t => t.Status == RepairStatus.Repairable)
                    .SelectMany(t => t.ImageSets)
                    .Where(t => t.Status == RepairStatus.Repairable)
                    .Sum(t => t.PlannedOperationCount);
                if (finalProjectCount > 0)
                {
                    string finalMessage = string.Format(
                        "安全恢复和重新检测已完成。最终将原地修复 {0} 个工程、{1} 张图片。\r\n\r\n请确认列表中的最终状态后继续。",
                        finalProjectCount,
                        finalImageCount);
                    if (MessageBox.Show(finalMessage, "确认最终修复计划", MessageBoxButtons.YesNo, MessageBoxIcon.Warning) != DialogResult.Yes)
                        cancelled = true;
                }

                if (cancelled)
                {
                    using (var declinedToken = new CancellationTokenSource())
                    {
                        declinedToken.Cancel();
                        batchResult = await Task.Run(() => repairService.RepairProjects(freshProjects, rootPath, progress, declinedToken.Token));
                    }
                }
                else
                {
                    batchResult = await Task.Run(() => repairService.RepairProjects(freshProjects, rootPath, progress, cancellationTokenSource.Token));
                }
                foreach (string warning in recoveryResult.Warnings)
                    batchResult.Warnings.Add(warning);
                repairService.RefreshBatchArtifacts(batchResult);
                cancelled = cancelled || batchResult.IsCancelled;
            }
            catch (OperationCanceledException)
            {
                cancelled = true;
            }
            catch (Exception ex)
            {
                processError = ex.Message;
            }
            finally
            {
                try
                {
                    var refreshProgress = new Progress<RepairProgress>(UpdateProgress);
                    currentProjects = await Task.Run(() => scanService.ScanRoot(rootPath, refreshProgress, CancellationToken.None));
                    scannedRootPath = PathSafetyService.NormalizeDirectory(rootPath);
                    RefreshGrid();
                    UpdateStats();
                }
                catch (Exception ex)
                {
                    refreshError = ex.Message;
                }

                cancellationTokenSource.Dispose();
                cancellationTokenSource = null;
                SetBusy(false);
            }

            ShowRepairSummary(batchResult, recoveryResult, cancelled, processError, refreshError);
        }

        private void ShowRepairSummary(
            RepairBatchResult batchResult,
            RecoveryBatchResult recoveryResult,
            bool cancelled,
            string processError,
            string refreshError)
        {
            var message = new StringBuilder();
            if (cancelled)
            {
                if (batchResult != null && batchResult.NeedConfirmCount > 0)
                    message.AppendLine("操作已取消；存在回滚失败或冲突工程，禁止继续处理，请按报告人工确认。");
                else if (batchResult != null && batchResult.RolledBackCount > 0)
                    message.AppendLine("操作已取消；正在处理的工程已回滚，并重新扫描磁盘。");
                else
                    message.AppendLine("操作已取消；取消发生在工程修改前，并已重新扫描磁盘。");
            }
            else if (!string.IsNullOrEmpty(processError))
                message.AppendLine("修复过程发生异常：" + processError);
            else
                message.AppendLine("修复批次已结束，并已重新扫描磁盘。");

            if (recoveryResult != null && recoveryResult.RecoveredCount > 0)
                message.AppendLine("启动前安全恢复：" + recoveryResult.RecoveredCount + " 个事务");
            if (batchResult != null)
            {
                message.AppendLine(string.Format("成功：{0}    失败：{1}    已回滚：{2}    需人工确认：{3}    警告：{4}",
                    batchResult.SuccessCount,
                    batchResult.FailedCount,
                    batchResult.RolledBackCount,
                    batchResult.NeedConfirmCount,
                    batchResult.Warnings.Count));
                if (!string.IsNullOrEmpty(batchResult.ReportPath))
                    message.AppendLine("修复报告：" + batchResult.ReportPath);
                foreach (string warning in batchResult.Warnings.Take(5))
                    message.AppendLine("警告：" + warning);
                if (batchResult.Warnings.Count > 5)
                    message.AppendLine("其余警告请查看修复报告和日志。");
            }

            if (!string.IsNullOrEmpty(refreshError))
                message.AppendLine("重新扫描失败：" + refreshError);

            lblProgress.Text = cancelled ? "操作已取消，已重新扫描" : "修复批次结束，已重新扫描";
            MessageBoxIcon icon = !string.IsNullOrEmpty(processError) || !string.IsNullOrEmpty(refreshError)
                ? MessageBoxIcon.Error
                : (cancelled || (batchResult != null && (batchResult.FailedCount > 0 || batchResult.NeedConfirmCount > 0))
                    ? MessageBoxIcon.Warning
                    : MessageBoxIcon.Information);
            MessageBox.Show(message.ToString().TrimEnd(), "修复结果", MessageBoxButtons.OK, icon);
        }

        private void RefreshGrid()
        {
            gridProjects.Rows.Clear();

            foreach (ProjectScanResult project in currentProjects)
            {
                var roadSets = project.ImageSets.Where(t => t.Kind == ImageSetKind.Road).ToList();
                var streetSets = project.ImageSets.Where(t => t.Kind == ImageSetKind.Street).ToList();
                int rowIndex = gridProjects.Rows.Add(
                    project.ProjectName,
                    reportService.GetDirectionText(project.Direction),
                    MileFormatService.FormatDisplay(project.StartMileMeters),
                    MileFormatService.FormatDisplay(project.EndMileMeters),
                    reportService.GetStatusText(project.Status),
                    GetAggregateStatusText(roadSets),
                    roadSets.Sum(t => t.ImageFileCount).ToString(),
                    GetIntervalsText(roadSets),
                    GetAggregateStatusText(streetSets),
                    streetSets.Sum(t => t.ImageFileCount).ToString(),
                    GetIntervalsText(streetSets),
                    project.Summary);
                gridProjects.Rows[rowIndex].Tag = project;
            }

            if (gridProjects.Rows.Count > 0)
                gridProjects.Rows[0].Selected = true;
        }

        private void UpdateStats()
        {
            int total = currentProjects.Count;
            int normal = currentProjects.Count(t => t.Status == RepairStatus.Normal);
            int repairable = currentProjects.Count(t => t.Status == RepairStatus.Repairable);
            int repaired = currentProjects.Count(t => t.Status == RepairStatus.Repaired);
            int needConfirm = currentProjects.Count(t => t.Status == RepairStatus.NeedConfirm);
            int cannotRepair = currentProjects.Count(t => t.Status == RepairStatus.CannotRepair);
            int skipped = currentProjects.Count(t => t.Status == RepairStatus.Skipped);

            lblStats.Text = string.Format(
                "总工程：{0}    正常：{1}    可修复：{2}    已修复：{3}    需人工确认：{4}    无法修复：{5}    已跳过：{6}",
                total, normal, repairable, repaired, needConfirm, cannotRepair, skipped);
        }

        private void UpdateProgress(RepairProgress progress)
        {
            if (progress.TotalProjects > 0)
            {
                progressTotal.Maximum = progress.TotalProjects;
                progressTotal.Value = Math.Min(progress.TotalProjects, Math.Max(0, progress.CurrentProjectIndex));
            }
            else
            {
                progressTotal.Value = 0;
            }

            if (progress.CurrentProjectTotalItems > 0)
            {
                progressCurrent.Maximum = progress.CurrentProjectTotalItems;
                progressCurrent.Value = Math.Min(progress.CurrentProjectTotalItems, Math.Max(0, progress.CurrentProjectDoneItems));
            }
            else
            {
                progressCurrent.Value = 0;
            }

            lblProgress.Text = progress.Message;
        }

        private void SetBusy(bool value)
        {
            busy = value;
            txtRoot.ReadOnly = busy;
            btnBrowse.Enabled = !busy;
            btnScan.Enabled = !busy;
            btnRepair.Enabled = !busy && currentProjects.Any(t => t.Status == RepairStatus.Repairable || t.HasRecoverableTransaction);
            btnExport.Enabled = !busy && currentProjects.Count > 0;
            btnStop.Enabled = busy;
        }

        private void TxtRootTextChanged(object sender, EventArgs e)
        {
            if (!busy && !string.IsNullOrEmpty(scannedRootPath) && !IsSamePath(txtRoot.Text.Trim(), scannedRootPath))
                InvalidateScanResults();
        }

        private void InvalidateScanResults()
        {
            currentProjects.Clear();
            scannedRootPath = null;
            gridProjects.Rows.Clear();
            txtDetails.Clear();
            UpdateStats();
            SetBusy(false);
            lblProgress.Text = "目录已变化，请重新检测";
        }

        private static bool IsSamePath(string left, string right)
        {
            if (string.IsNullOrWhiteSpace(left) || string.IsNullOrWhiteSpace(right))
                return false;
            try
            {
                return string.Equals(PathSafetyService.NormalizeDirectory(left), PathSafetyService.NormalizeDirectory(right), StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private void GridProjectsCellFormatting(object sender, DataGridViewCellFormattingEventArgs e)
        {
            if (e.RowIndex < 0 || e.ColumnIndex < 0)
                return;

            ProjectScanResult project = gridProjects.Rows[e.RowIndex].Tag as ProjectScanResult;
            if (project == null)
                return;

            DataGridViewRow row = gridProjects.Rows[e.RowIndex];
            row.DefaultCellStyle.BackColor = GetStatusBackColor(project.Status);
            row.DefaultCellStyle.SelectionBackColor = Color.FromArgb(73, 119, 201);
            row.DefaultCellStyle.SelectionForeColor = Color.White;
        }

        private Color GetStatusBackColor(RepairStatus status)
        {
            switch (status)
            {
                case RepairStatus.Normal:
                    return Color.FromArgb(232, 247, 239);
                case RepairStatus.Repairable:
                    return Color.FromArgb(255, 245, 224);
                case RepairStatus.Repaired:
                    return Color.FromArgb(231, 240, 255);
                case RepairStatus.NeedConfirm:
                    return Color.FromArgb(255, 250, 205);
                case RepairStatus.CannotRepair:
                    return Color.FromArgb(255, 235, 238);
                case RepairStatus.Skipped:
                    return Color.FromArgb(242, 242, 242);
                default:
                    return Color.White;
            }
        }

        private void GridProjectsSelectionChanged(object sender, EventArgs e)
        {
            if (gridProjects.SelectedRows.Count == 0)
            {
                txtDetails.Clear();
                return;
            }

            ProjectScanResult project = gridProjects.SelectedRows[0].Tag as ProjectScanResult;
            txtDetails.Text = BuildDetailText(project);
        }

        private string BuildDetailText(ProjectScanResult project)
        {
            if (project == null)
                return "";

            var lines = new List<string>();
            lines.Add("工程：" + project.ProjectName);
            lines.Add("目录：" + project.ProjectPath);
            lines.Add("方向：" + reportService.GetDirectionText(project.Direction));
            lines.Add("起点：" + MileFormatService.FormatDisplay(project.StartMileMeters) + "    终点：" + MileFormatService.FormatDisplay(project.EndMileMeters) + "    来源：" + project.MileSource);
            lines.Add("分段数：" + project.SegmentCount);
            lines.Add("状态：" + reportService.GetStatusText(project.Status));
            lines.Add("");

            foreach (string issue in project.Issues)
                lines.Add("工程问题：" + issue);

            foreach (ImageSetScanResult set in project.ImageSets)
            {
                lines.Add("------------------------------------------------------------");
                lines.Add(set.DisplayName + "：" + reportService.GetStatusText(set.Status));
                lines.Add("时间：" + set.SegmentTime + "    分段起点：" + MileFormatService.FormatDisplay(set.SegmentStartMileMeters) + "    分段终点：" + MileFormatService.FormatDisplay(set.SegmentEndMileMeters) + "    来源：" + set.MileSource);
                lines.Add("index：" + set.IndexFilePath);
                lines.Add(string.Format("图片：{0}    index行：{1}    缺图：{2}    重复桩号：{3}    重复文件：{4}    文件名桩号不一致：{5}    间隔：{6}m",
                    set.ImageFileCount,
                    set.IndexRowCount,
                    set.MissingImageCount,
                    set.DuplicateMileCount,
                    set.DuplicateFileCount,
                    set.FileNameMileMismatchCount,
                    set.IntervalMeters));
                lines.Add("摘要：" + set.Summary);

                foreach (string issue in set.Issues)
                    lines.Add("问题：" + issue);

                if (set.Operations.Count > 0)
                {
                    lines.Add("");
                    lines.Add("修复预览（前5条）：");
                    foreach (ImageRepairOperation op in set.Operations.Take(5))
                        lines.Add(string.Format("#{0}: {1} / {2}  ->  {3} / {4}", op.LineNumber, op.OldMileText, op.OldFileName, op.NewMileText, op.NewFileName));

                    if (set.Operations.Count > 10)
                        lines.Add("...");

                    lines.Add("修复预览（后5条）：");
                    foreach (ImageRepairOperation op in set.Operations.Skip(Math.Max(0, set.Operations.Count - 5)))
                        lines.Add(string.Format("#{0}: {1} / {2}  ->  {3} / {4}", op.LineNumber, op.OldMileText, op.OldFileName, op.NewMileText, op.NewFileName));
                }
            }

            return string.Join(Environment.NewLine, lines);
        }

        private string GetAggregateStatusText(IList<ImageSetScanResult> sets)
        {
            if (sets == null || sets.Count == 0)
                return "";

            return reportService.GetStatusText(reportService.GetAggregateStatus(sets));
        }

        private string GetIntervalsText(IList<ImageSetScanResult> sets)
        {
            if (sets == null || sets.Count == 0)
                return "";

            return string.Join("/", sets.Select(t => t.IntervalMeters).Where(t => t > 0).Distinct().OrderBy(t => t).Select(t => t + "m"));
        }
    }
}
