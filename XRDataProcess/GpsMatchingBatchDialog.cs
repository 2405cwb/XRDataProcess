using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace XRDataProcess
{
    internal sealed class GpsMatchingRound
    {
        public string Source;
        public string Path;
        public bool SyncReady;
        public readonly List<string> Notes = new List<string>();
        public readonly List<GpsMatchingAttempt> Attempts = new List<GpsMatchingAttempt>();
    }

    internal sealed class GpsMatchingAttempt
    {
        public string Source;
        public bool HasEmergencyCandidate;
        public readonly List<string> Notes = new List<string>();
    }

    internal sealed class GpsExceptionTrack
    {
        public string[] Rows;
        public bool Partial;
        public bool Interrupted;
        public string Sync, Gps;
        public string Note;

        public string WriteToProject(string projectPath)
        {
            string project = Path.GetFullPath(projectPath);
            if (!Directory.Exists(project)) throw new DirectoryNotFoundException("工程目录不存在。");
            string track = Path.Combine(project, "GPS2Mile.txt");
            string note = Path.Combine(project, "GenerateGPSMessage.txt");
            string high = Path.Combine(project, "HighGps2Mile.txt");
            var originals = new[] { track, note, high }.Where(File.Exists).ToArray();
            string backup = null;
            if (originals.Length > 0)
            {
                backup = Path.Combine(project, "GPS匹配备份", "异常写入-" + Guid.NewGuid().ToString("N"));
                Directory.CreateDirectory(backup);
                foreach (string file in originals) File.Copy(file, Path.Combine(backup, Path.GetFileName(file)));
            }
            string pending = Path.Combine(project, ".gps-write-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(pending);
            string stagedTrack = Path.Combine(pending, "GPS2Mile.txt");
            string stagedNote = Path.Combine(pending, "GenerateGPSMessage.txt");
            bool noteWritten = false, highRemoved = false;
            try
            {
                File.WriteAllLines(stagedTrack, Rows, new UTF8Encoding(false));
                File.WriteAllText(stagedNote, "用户确认使用异常 GPS 轨迹（预检未通过）。" + Environment.NewLine + Note +
                    (backup == null ? "" : Environment.NewLine + "原成果备份：" + backup), new UTF8Encoding(true));
                // 轨迹最后发布。若替换失败，恢复先写的说明和停用的旧高精度成果。
                ReplaceOrMove(stagedNote, note);
                noteWritten = true;
                if (originals.Contains(high))
                {
                    File.Delete(high);
                    highRemoved = true;
                }
                ReplaceOrMove(stagedTrack, track);
                return backup;
            }
            catch (Exception ex)
            {
                var errors = new List<string>();
                if (noteWritten) Restore(note, backup, originals.Contains(note), errors);
                if (highRemoved) Restore(high, backup, true, errors);
                if (errors.Count > 0)
                    throw new IOException(ex.Message + "；恢复失败：" + string.Join("；", errors) + "；备份：" + backup, ex);
                throw;
            }
            finally
            {
                try
                {
                    File.Delete(stagedTrack);
                    File.Delete(stagedNote);
                    Directory.Delete(pending);
                }
                catch (IOException) { /* 清理失败不改变已经提交或回退的结果。 */ }
                catch (UnauthorizedAccessException) { }
            }
        }

        private static void ReplaceOrMove(string source, string destination)
        {
            if (File.Exists(destination)) File.Replace(source, destination, null);
            else File.Move(source, destination);
        }

        private static void Restore(string path, string backup, bool existed, List<string> errors)
        {
            try
            {
                if (existed) File.Copy(Path.Combine(backup, Path.GetFileName(path)), path, true);
                else File.Delete(path);
            }
            catch (Exception ex) { errors.Add(Path.GetFileName(path) + "：" + ex.Message); }
        }
    }

    public sealed class GpsMatchingResult
    {
        public string ProjectPath { get; set; }
        public bool Success { get; set; }
        public bool NotStarted { get; set; }
        public string SyncSource { get; set; }
        public string GpsSource { get; set; }
        internal bool Segmented;
        internal GpsEmergencyPlan EmergencyPlan { get; set; }
        internal GpsExceptionTrack ExceptionTrack;
        internal List<GpsCoverageMark> Coverage;
        internal HashSet<double> PauseStarts;
        internal void OfferExceptionTrack(string[] rows, double projectDmi, bool partial, string reason, List<GpsCoverageMark> coverage, HashSet<double> pauseStarts, bool interrupted = false)
        {
            if (rows.Length < 2 || !(projectDmi > 0) || double.IsInfinity(projectDmi) ||
                (ExceptionTrack != null && (partial || !ExceptionTrack.Partial))) return;

            double first = 0, last = 0, firstLon = 0, firstLat = 0;
            bool hasMovement = false;
            for (int i = 0; i < rows.Length; i++)
            {
                var fields = rows[i].Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
                if (fields.Length < 6 || !TrackValue(fields[1], out double lon) || !TrackValue(fields[2], out double lat) ||
                    !TrackValue(fields[4], out double dmi) || Math.Abs(lon) > 180 || Math.Abs(lat) > 90 ||
                    dmi < 0 || dmi > projectDmi + 0.001 || (i > 0 && dmi <= last)) return;
                if (i == 0) { first = dmi; firstLon = lon; firstLat = lat; }
                else hasMovement |= lon != firstLon || lat != firstLat;
                last = dmi;
            }
            if (!hasMovement) return;
            string risk = partial
                ? "这是部分轨迹，不代表工程全程；提交可能被退回。"
                : interrupted ? "中间定位异常，提交可能被退回。" : "轨迹长度偏差超过 ±5%，提交可能被退回。";
            Coverage = coverage;
            PauseStarts = pauseStarts;
            ExceptionTrack = new GpsExceptionTrack
            {
                Sync = SyncSource, Gps = GpsSource,
                Rows = rows,
                Partial = partial,
                Interrupted = interrupted,
                Note = $"{reason}{Environment.NewLine}工程行驶里程 {projectDmi:F2} 米；轨迹覆盖累计里程 {first:F2} 至 {last:F2} 米（{last - first:F2} 米），共 {rows.Length} 条。{Environment.NewLine}同步来源：{SyncSource}；GPS 来源：{GpsSource}。{Environment.NewLine}{risk}{Environment.NewLine}确认后将写入工程 GPS2Mile.txt，原成果先备份；旧高精度结果将停用。写入不代表预检通过。"
            };
        }

        private static bool TrackValue(string value, out double number)
        {
            return double.TryParse(value, out number) && !double.IsInfinity(number) && !double.IsNaN(number);
        }
        internal bool TimeMismatchDetected { get; set; }
        public bool EmergencyUsed { get; set; }
        public List<string> Details { get; private set; } = new List<string>();
        internal readonly List<GpsMatchingRound> Rounds = new List<GpsMatchingRound>();
        internal List<string> AttemptNotes;
        internal GpsMatchingAttempt SelectedAttempt;
        internal int MatchedRows;
        internal string LengthCheck;
        internal string LengthScope;
        internal int SelectedRound => Rounds.FindIndex(round => round.Attempts.Contains(SelectedAttempt)) + 1;
        internal bool NeedsAttention => !Success || EmergencyUsed || Details.Count > 0;

        public string Status => NotStarted ? "未处理" : EmergencyUsed && Success ? "成功（应急估算）" : EmergencyPlan != null ? "待确认应急恢复" : Success ? (Details.Count > 0 ? "成功（有提示）" : "成功") : "失败";
        public string Summary => NotStarted ? "用户停止批处理，该工程未开始。" :
            Success || EmergencyPlan != null ? string.Format("{0}同步：{1}；GPS：{2}",
                SelectedRound > 0 ? string.Format("第 {0} 轮 · ", SelectedRound) : "", SyncSource, GpsSource) :
            Details.Count > 0 ? Details[Details.Count - 1] : "匹配未成功，请检查工程数据。";

        public void AddDetail(string text)
        {
            var notes = AttemptNotes ?? Details;
            if (!string.IsNullOrWhiteSpace(text) && !notes.Contains(text)) notes.Add(text);
        }

        internal IEnumerable<string> ProcessLines()
        {
            string selectedState = Success ? (EmergencyUsed ? "已采用（应急估算）" : "已采用") :
                EmergencyPlan != null ? "待确认应急恢复" :
                SelectedAttempt != null && SelectedAttempt.HasEmergencyCandidate ? "应急候选，未采用" : "未采用";
            for (int i = 0; i < Rounds.Count; i++)
            {
                var round = Rounds[i];
                yield return string.Format("第 {0} 轮 · {1} · {2}", i + 1, round.Source,
                    round.Attempts.Contains(SelectedAttempt) ? selectedState : round.SyncReady ? "未采用" : "同步读取失败");
                yield return "  同步记录：" + round.Path;
                foreach (string note in round.Notes) yield return "  " + note;
                for (int j = 0; j < round.Attempts.Count; j++)
                {
                    var attempt = round.Attempts[j];
                    yield return string.Format("  GPS {0}：{1} · {2}", j + 1, attempt.Source,
                        attempt == SelectedAttempt ? selectedState :
                        attempt.HasEmergencyCandidate ? "应急候选，未采用" : "未通过");
                    foreach (string note in attempt.Notes) yield return "    " + note;
                    if (Success && !EmergencyUsed && attempt == SelectedAttempt && LengthCheck != null)
                    {
                        yield return "    长度校验：" + LengthCheck;
                        if (LengthScope != null) yield return "    " + LengthScope;
                    }
                }
                yield return "";
            }
        }

        internal string Format(bool includeProcess)
        {
            var lines = new List<string> { "[" + Status + "] " + ProjectPath };
            if (Success || EmergencyPlan != null || Details.Count == 0) lines.Add(Summary);
            if (Success && MatchedRows > 0) lines.Add(string.Format("匹配记录：{0} 条", MatchedRows));
            if (Success && LengthCheck != null) lines.Add("长度校验：" + LengthCheck);
            lines.AddRange(Details);
            if (includeProcess && Rounds.Count > 0)
            {
                lines.Add("");
                lines.Add("匹配过程");
                lines.AddRange(ProcessLines());
            }
            return string.Join("\r\n", lines).TrimEnd();
        }
    }

    // 同一窗口显示进度和最终结果，工程级错误只进入列表，不打断整个批次。
    internal sealed class GpsMatchingBatchDialog : Form
    {
        private readonly List<SingleProject> projects;
        private readonly List<GpsMatchingResult> results = new List<GpsMatchingResult>();
        private readonly Label summary = new Label();
        private readonly ProgressBar progress = new ProgressBar();
        private readonly DataGridView grid = new DataGridView();
        private readonly TextBox details = new TextBox();
        private readonly CheckBox showProcess = new CheckBox { Text = "显示匹配过程", AutoSize = true, Enabled = false };
        private readonly CheckBox problemsOnly = new CheckBox();
        private readonly Button stop = new Button();
        private readonly Button export = new Button();
        private readonly Button copy = new Button();
        private readonly Button exceptionExport = new Button { Text = "写入异常轨迹", AutoSize = true, Enabled = false };
        private readonly Button start = new Button { Text = "开始匹配", AutoSize = true };
        private readonly Button diagnostics = new Button { Text = "轨迹诊断", AutoSize = true };
        private bool running;
        private bool stopRequested;

        public GpsMatchingBatchDialog(IEnumerable<SingleProject> source, SingleProject selectedProject)
        {
            projects = source.ToList();
            Text = "GPS 桩号批量匹配";
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimumSize = new Size(850, 580);
            Size = new Size(1100, 760);
            Font = new Font("Microsoft YaHei UI", 9F);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(12) };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 48));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 48));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 52));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 44));
            summary.Dock = DockStyle.Fill;
            summary.AutoEllipsis = true;
            progress.Dock = DockStyle.Fill;
            progress.Maximum = Math.Max(1, projects.Count);
            grid.Dock = DockStyle.Fill;
            grid.ReadOnly = true;
            grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false;
            grid.RowHeadersVisible = false;
            grid.MultiSelect = false;
            grid.SelectionMode = DataGridViewSelectionMode.FullRowSelect;
            grid.AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill;
            grid.Columns.Add("Status", "结果");
            grid.Columns.Add("Project", "工程");
            grid.Columns.Add("Summary", "处理说明");
            grid.Columns[0].FillWeight = 15;
            grid.Columns[1].FillWeight = 40;
            grid.Columns[2].FillWeight = 60;
            details.Dock = DockStyle.Fill;
            details.Multiline = true;
            details.ReadOnly = true;
            details.ScrollBars = ScrollBars.Vertical;
            details.WordWrap = true;
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            stop.Text = "关闭";
            stop.AutoSize = true;
            stop.Click += StopClick;
            export.Text = "导出全部结果";
            export.AutoSize = true;
            export.Enabled = false;
            export.Click += ExportClick;
            exceptionExport.Click += ExportExceptionTrack;
            copy.Text = "复制全部结果";
            copy.AutoSize = true;
            copy.Enabled = false;
            copy.Click += CopyClick;
            problemsOnly.Text = "仅显示异常 / 未处理";
            problemsOnly.AutoSize = true;
            problemsOnly.Margin = new Padding(12, 7, 12, 0);
            problemsOnly.CheckedChanged += FilterChanged;
            start.Click += RunBatch;
            diagnostics.Click += (_, __) =>
            {
                if (running || !(grid.CurrentRow?.Tag is GpsMatchingResult selected)) return;
                var project = projects.First(p => p._DataDir.FullName == selected.ProjectPath);
                try
                {
                    using (var dialog = new GpsDiagnosticsDialog(project)) dialog.ShowDialog(this);
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, "无法打开轨迹诊断：" + ex.Message, "GPS 轨迹诊断");
                }
            };
            buttons.Controls.Add(stop);
            buttons.Controls.Add(start);
            buttons.Controls.Add(diagnostics);
            buttons.Controls.Add(export);
            buttons.Controls.Add(exceptionExport);
            buttons.Controls.Add(copy);
            buttons.Controls.Add(problemsOnly);
            layout.Controls.Add(summary, 0, 0);
            layout.Controls.Add(progress, 0, 1);
            layout.Controls.Add(grid, 0, 2);
            var resultPanel = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 2, Margin = Padding.Empty };
            resultPanel.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            resultPanel.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            resultPanel.Controls.Add(showProcess, 0, 0);
            resultPanel.Controls.Add(details, 0, 1);
            showProcess.CheckedChanged += (_, __) => ShowSelectedResult();
            layout.Controls.Add(resultPanel, 0, 3);
            layout.Controls.Add(buttons, 0, 4);
            Controls.Add(layout);
            grid.SelectionChanged += SelectionChanged;
            foreach (var project in projects)
            {
                AddRow(new GpsMatchingResult { ProjectPath = project._DataDir.FullName, NotStarted = true });
                if (project == selectedProject)
                    grid.CurrentCell = grid.Rows[grid.Rows.Count - 1].Cells[0];
            }
            UpdateSummary(0, "请选择工程或开始匹配。");
            FormClosing += ClosingBatch;
        }

        private async void RunBatch(object sender, EventArgs e)
        {
            if (running) return;
            running = true;
            exceptionExport.Enabled = false;
            start.Enabled = false;
            diagnostics.Enabled = false;
            problemsOnly.Enabled = false;
            stop.Text = "停止后续工程";
            grid.Rows.Clear();
            int completed = 0;
            try
            {
                for (int i = 0; i < projects.Count; i++)
                {
                    if (stopRequested)
                    {
                        AddResult(new GpsMatchingResult { ProjectPath = projects[i]._DataDir.FullName, NotStarted = true });
                        continue;
                    }
                    UpdateSummary(completed, string.Format("正在处理 {0}/{1}：{2}", i + 1, projects.Count, projects[i]._DataDir.Name));
                    await System.Threading.Tasks.Task.Yield();
                    if (stopRequested)
                    {
                        i--;
                        continue;
                    }
                    // 匹配计算在后台顺序执行，窗口保持可操作；不并行修改全局设备配置。
                    GpsMatchingResult result;
                    try { result = await projects[i].MappingGPS2MileAsync(); }
                    catch (Exception ex)
                    {
                        result = new GpsMatchingResult { ProjectPath = projects[i]._DataDir.FullName };
                        result.AddDetail("工程处理异常：" + ex.Message);
                    }
                    AddResult(result);
                    completed++;
                    progress.Value = completed;
                    UpdateSummary(completed, stopRequested ? "正在停止：当前工程已结束。" : "继续处理下一条工程……");
                }
                var candidates = results.Where(r => r.EmergencyPlan != null).ToList();
                if (candidates.Count > 0 && !stopRequested)
                {
                    string names = string.Join("\r\n", candidates.Take(8).Select(r => Path.GetFileName(r.ProjectPath)));
                    if (candidates.Count > 8) names += "\r\n另 " + (candidates.Count - 8) + " 个工程（见结果列表）。";
                    // 本批次全部检测结束后仅确认一次；默认不执行，授权不跨批次保存。
                    bool approved = MessageBox.Show(this, "本批次 " + candidates.Count + " 个工程的同步时间与 GPS 时间不重合。\r\n"
                        + names + "\r\n\r\n是否对以上工程执行应急估算恢复？\r\n"
                        + "这是应急方案，定位存在估算误差。完成后请核对图像与轨迹，并联系售后检查设备授时模块。\r\n原始 trigger 和 GPS 文件不修改。",
                        "确认应急恢复", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes;
                    // 应急阶段结果已显示在表格中，暂禁用选择/筛选，避免后台更新详情时并发枚举。
                    if (approved)
                    {
                        grid.Enabled = false;
                        problemsOnly.Enabled = false;
                        showProcess.Enabled = false;
                    }
                    foreach (var candidate in candidates)
                    {
                        if (!approved || stopRequested)
                        {
                            candidate.AddDetail(stopRequested ? "已停止应急恢复，原匹配文件保持不变。" : "未同意应急估算恢复，原匹配文件保持不变。");
                            candidate.EmergencyPlan = null;
                            continue;
                        }
                        UpdateSummary(completed, "正在应急恢复：" + Path.GetFileName(candidate.ProjectPath));
                        var project = projects.First(p => p._DataDir.FullName == candidate.ProjectPath);
                        await project.ApplyEmergencyGpsRecoveryAsync(candidate, true);
                    }
                }
                else foreach (var pending in candidates) { pending.AddDetail("批次已停止，未执行应急恢复。"); pending.EmergencyPlan = null; }
                FilterChanged(this, EventArgs.Empty);
            }
            finally
            {
                running = false;
                diagnostics.Enabled = true;
                grid.Enabled = true;
                problemsOnly.Enabled = true;
                ShowSelectedResult();
                stop.Text = "关闭";
                stop.Enabled = true;
                export.Enabled = true;
                copy.Enabled = true;
                Text = "GPS 桩号匹配结果";
                UpdateSummary(completed, stopRequested ? "批处理已停止。" : "批处理结束。");
                problemsOnly.Checked = false;
            }
        }

        private void AddResult(GpsMatchingResult result)
        {
            results.Add(result);
            if (!problemsOnly.Checked || result.NeedsAttention) AddRow(result);
        }

        private void AddRow(GpsMatchingResult result)
        {
            int index = grid.Rows.Add(result.Status, Path.GetFileName(result.ProjectPath), result.Summary);
            grid.Rows[index].Tag = result;
            grid.Rows[index].DefaultCellStyle.ForeColor = result.NotStarted ? Color.Gray :
                result.EmergencyPlan != null ? Color.DarkOrange :
                !result.Success ? Color.Firebrick : result.NeedsAttention ? Color.DarkOrange : Color.DarkGreen;
            if (grid.CurrentRow == grid.Rows[index]) SelectionChanged(this, EventArgs.Empty);
        }

        private void UpdateSummary(int completed, string phase)
        {
            summary.Text = string.Format("{0}\r\n已处理 {1}/{2}；成功 {3}（其中有提示 {4}）；失败 {5}；未处理 {6}。",
                phase, completed, projects.Count, results.Count(r => r.Success), results.Count(r => r.Success && r.NeedsAttention),
                results.Count(r => !r.Success && !r.NotStarted), projects.Count - completed);
        }

        private void FilterChanged(object sender, EventArgs e)
        {
            if (!running && results.Count == 0) return;
            grid.Rows.Clear();
            details.Clear();
            foreach (var result in results)
                if (!problemsOnly.Checked || result.NeedsAttention) AddRow(result);
        }

        private void SelectionChanged(object sender, EventArgs e)
        {
            showProcess.Checked = false;
            ShowSelectedResult();
        }

        private void ShowSelectedResult()
        {
            var result = grid.CurrentRow?.Tag as GpsMatchingResult;
            exceptionExport.Enabled = !running && result != null && !result.Success && result.ExceptionTrack != null;
            showProcess.Enabled = grid.Enabled && result != null && result.Rounds.Count > 0;
            details.Text = result == null ? "" : result.Format(showProcess.Checked);
            details.SelectionStart = 0;
            details.ScrollToCaret();
        }

        private string ReportText()
        {
            return summary.Text + "\r\n导出时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n\r\n" +
                string.Join("\r\n\r\n", results.Select(result => result.Format(true)));
        }

        private void CopyClick(object sender, EventArgs e)
        {
            try { Clipboard.SetText(ReportText()); }
            catch (Exception ex) { MessageBox.Show(this, "复制结果失败：" + ex.Message, "GPS 匹配结果"); }
        }

        private void ExportExceptionTrack(object sender, EventArgs e)
        {
            var result = grid.CurrentRow?.Tag as GpsMatchingResult;
            if (running || result == null || result.Success || result.ExceptionTrack == null) return;
            var track = result.ExceptionTrack;
            string problem = track.Partial ? "GPS 轨迹不完整。" : track.Interrupted ? "GPS 中间定位异常，轨迹含估算坐标。" : "GPS 轨迹长度和工程里程差得太多。";
            using (var confirm = new Form { Text = "确认写入异常轨迹", StartPosition = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.FixedDialog, ClientSize = new Size(420, 151),
                MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false, Font = Font, Padding = new Padding(12) })
            {
                var warning = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft,
                    Text = problem + "\r\n\r\n继续会替换工程里的 GPS 轨迹。\r\n提交可能被退回，相关后果由您自行承担。" };
                var actions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 32, FlowDirection = FlowDirection.RightToLeft };
                var cancel = new Button { Text = "取消", AutoSize = true, DialogResult = DialogResult.Cancel };
                var accept = new Button { Text = "确认写入", AutoSize = true, DialogResult = DialogResult.OK };
                actions.Controls.Add(accept);
                actions.Controls.Add(cancel);
                confirm.Controls.Add(warning);
                confirm.Controls.Add(actions);
                confirm.CancelButton = cancel;
                confirm.AcceptButton = cancel;
                confirm.ActiveControl = cancel;
                if (confirm.ShowDialog(this) != DialogResult.OK) return;
            }
            try
            {
                string backup = track.WriteToProject(result.ProjectPath);
                result.ExceptionTrack = null;
                result.AddDetail("用户已确认写入 GPS2Mile.txt，预检仍未通过。");
                grid.CurrentRow.Cells[2].Value = result.Summary;
                ShowSelectedResult();
                string text = "已写入工程 GPS2Mile.txt，并在 GenerateGPSMessage.txt 中记录异常。";
                if (backup != null) text += Environment.NewLine + "原成果备份：" + backup;
                MessageBox.Show(this, text, "GPS 轨迹写入");
            }
            catch (Exception ex) { MessageBox.Show(this, "写入失败：" + ex.Message, "GPS 轨迹写入"); }
        }

        private void ExportClick(object sender, EventArgs e)
        {
            using (var dialog = new SaveFileDialog { Filter = "文本文件 (*.txt)|*.txt", FileName = "GPS桩号匹配结果_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".txt" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { File.WriteAllText(dialog.FileName, ReportText(), new UTF8Encoding(true)); }
                catch (Exception ex) { MessageBox.Show(this, "导出结果失败：" + ex.Message, "GPS 匹配结果"); }
            }
        }

        private void StopClick(object sender, EventArgs e)
        {
            if (!running) { Close(); return; }
            stopRequested = true;
            stop.Enabled = false;
            stop.Text = "等待当前工程结束";
        }

        private void ClosingBatch(object sender, FormClosingEventArgs e)
        {
            if (!running) return;
            e.Cancel = true;
            StopClick(sender, EventArgs.Empty);
        }
    }
}
