using System;
using System.Collections.Generic;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace XRDataProcess
{
    internal sealed class GpsDiagnosticsDialog : Form
    {
        private readonly SingleProject project;
        private readonly string root;
        private readonly List<GpsDiagnosticSource> sources;
        private readonly List<GpsDiagnosticTrack> tracks = new List<GpsDiagnosticTrack>();
        private readonly List<GpsDiagnosticRun> runs = new List<GpsDiagnosticRun>();
        private readonly TrackList layers = new TrackList { Dock = DockStyle.Fill, CheckOnClick = true, HorizontalScrollbar = true };
        private readonly GpsDiagnosticMap onlineMap = new GpsDiagnosticMap { Dock = DockStyle.Fill };
        private readonly GpsDiagnosticPlot plot = new GpsDiagnosticPlot { Dock = DockStyle.Fill };
        private readonly ComboBox sync = new ComboBox { Width = 170, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly ComboBox gps = new ComboBox { Width = 185, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly ComboBox view = new ComboBox { Width = 150, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly TextBox station = new TextBox { Width = 90 };
        private readonly CheckBox warningsOnly = new CheckBox { Text = "仅异常", AutoSize = true, Checked = true };
        private readonly ComboBox reference = new ComboBox { Width = 185, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly ComboBox alignment = new ComboBox { Width = 115, DropDownStyle = ComboBoxStyle.DropDownList };
        private readonly DataGridView stats = Grid("轨迹", "起始 UTC", "结束 UTC", "有效 / 总记录", "时长 / 采样中位间隔", "全程 (m)", "连续 (m)", "编码器跨度 (m)", "起终桩号", "文件");
        private readonly DataGridView issues = Grid("级别", "轨迹", "异常", "区段", "数量", "详情");
        private readonly DataGridView comparisons = Grid("对比轨迹", "重合范围", "对齐点", "中位偏差 (m)", "P95 (m)", "最大 (m)", "最大偏差位置", "时间差 P95 (s)", "里程差 P95 (m)", "覆盖长度差 (m)");
        private readonly TextBox pointDetails = new TextBox { Dock = DockStyle.Fill, Multiline = true, ReadOnly = true, ScrollBars = ScrollBars.Vertical };
        private readonly Label status = new Label { Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
        private readonly CheckBox interpolation = new CheckBox { Text = "显示插值轨迹", AutoSize = true, Margin = new Padding(7, 6, 3, 0) };
        private readonly FlowLayoutPanel actions = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = true };
        private bool busy, refreshing, updatingIssues;
        private List<GpsDiagnosticIssue> visibleIssues = new List<GpsDiagnosticIssue>();
        private readonly string projectSummary;
        private string comparisonDescription;

        public GpsDiagnosticsDialog(SingleProject project)
        {
            this.project = project;
            root = project._DataDir.FullName;
            sources = GpsDiagnosticSource.Discover(root);
            Text = "GPS 轨迹诊断";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(1320, 850);
            MinimumSize = new Size(960, 680);
            Font = new Font("Microsoft YaHei UI", 9F);
            projectSummary = project.GpsDiagnosticProjectSummary;
            status.Text = projectSummary;

            sync.Items.Add("按二维规则");
            foreach (var source in sources.Where(s => s.HasSync)) sync.Items.Add(source);
            gps.Items.Add(new GpsChoice { Label = "默认 GPS" });
            foreach (string path in sources.Select(s => s.GpsPath).Concat(new[]
            {
                Path.Combine(root, "GPSModel", "gps.txt"), Path.Combine(root, "gps.dat"),
                Path.Combine(root, "camera0", "gps.txt"), Path.Combine(root, "camera1", "gps.txt")
            }).Distinct(StringComparer.OrdinalIgnoreCase).Where(File.Exists))
                gps.Items.Add(new GpsChoice { Path = path, Label = Relative(path) });
            view.Items.AddRange(new object[] { "天地图", "离线轨迹", "时间–距离", "里程–距离差", "时间–采样间隔", "时间–速度" });
            alignment.Items.AddRange(new object[] { "UTC 时间", "编码器里程", "校准桩号" });
            sync.SelectedIndex = gps.SelectedIndex = view.SelectedIndex = alignment.SelectedIndex = 0;
            AddAction("同步来源", sync);
            AddAction("GPS 来源", gps);
            AddButton("试算", async () => await Calculate(false));
            AddButton("逐模块试算", async () => await Calculate(true));
            AddAction("视图", view);
            AddButton("全图", () =>
            {
                if (view.SelectedIndex == 0) onlineMap.Fit();
                else plot.Fit();
            });
            AddAction("桩号", station);
            AddButton("定位", LocateStation);
            station.KeyDown += (_, e) => { if (e.KeyCode == Keys.Enter) { LocateStation(); e.SuppressKeyPress = true; } };
            AddButton("导出", Export);
            actions.Controls.Add(interpolation);
            interpolation.CheckedChanged += (_, __) =>
            {
                onlineMap.SetInterpolation(interpolation.Checked);
                plot.SetInterpolation(interpolation.Checked);
            };

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(10), ColumnCount = 1, RowCount = 3 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 29));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 65));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            var split = new SplitContainer { Dock = DockStyle.Fill, Orientation = Orientation.Horizontal };
            var map = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1 };
            map.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 226));
            map.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            map.Controls.Add(layers, 0, 0);
            var viewport = new Panel { Dock = DockStyle.Fill };
            viewport.Controls.Add(plot);
            viewport.Controls.Add(onlineMap);
            onlineMap.BringToFront();
            map.Controls.Add(viewport, 1, 0);
            split.Panel1.Controls.Add(map);
            var tabs = new TabControl { Dock = DockStyle.Fill };
            AddTab(tabs, "轨迹统计", stats);
            var issueLayout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2, ColumnCount = 1 };
            issueLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            issueLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            issueLayout.Controls.Add(warningsOnly, 0, 0);
            issueLayout.Controls.Add(issues, 0, 1);
            warningsOnly.CheckedChanged += (_, __) => UpdateIssues();
            AddTab(tabs, "异常", issueLayout);
            var compareLayout = new TableLayoutPanel { Dock = DockStyle.Fill, RowCount = 2, ColumnCount = 1 };
            compareLayout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            compareLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            var compareBar = new FlowLayoutPanel { Dock = DockStyle.Fill, WrapContents = false };
            compareBar.Controls.Add(new Label { Text = "参考轨迹", AutoSize = true, Margin = new Padding(5, 8, 3, 0) });
            compareBar.Controls.Add(reference);
            compareBar.Controls.Add(alignment);
            var compareButton = new Button { Text = "计算对比", AutoSize = true };
            compareButton.Click += async (_, __) => await CompareAsync();
            compareBar.Controls.Add(compareButton);
            compareLayout.Controls.Add(compareBar, 0, 0);
            compareLayout.Controls.Add(comparisons, 0, 1);
            AddTab(tabs, "模块对比", compareLayout);
            AddTab(tabs, "点位与记录", pointDetails);
            split.Panel2.Controls.Add(tabs);
            layout.Controls.Add(status, 0, 0);
            layout.Controls.Add(actions, 0, 1);
            layout.Controls.Add(split, 0, 2);
            Controls.Add(layout);

            layers.ItemCheck += (_, __) => { if (!refreshing && IsHandleCreated) BeginInvoke((Action)RefreshPlot); };
            layers.SelectedIndexChanged += (_, __) => { if (!refreshing) RefreshPlot(); };
            view.SelectedIndexChanged += (_, __) => RefreshPlot();
            void SelectPoint(GpsDiagnosticTrack track, GpsDiagnosticPoint point)
            {
                ShowPoint(track, point);
                tabs.SelectedTab = (TabPage)pointDetails.Parent;
            }
            plot.PointSelected += SelectPoint;
            onlineMap.PointSelected += SelectPoint;
            issues.VirtualMode = true;
            issues.CellValueNeeded += (_, e) =>
            {
                if (e.RowIndex < visibleIssues.Count)
                    e.Value = IssueCell(visibleIssues[e.RowIndex], e.ColumnIndex);
            };
            void SelectIssue()
            {
                if (updatingIssues) return;
                int index = issues.CurrentCell?.RowIndex ?? -1;
                if (index >= 0 && index < visibleIssues.Count && visibleIssues[index].Point != null)
                {
                    var issue = visibleIssues[index];
                    if (issue.Point.HasPosition) Locate(issue.Track, issue.Point);
                    ShowPoint(issue.Track, issue.Point);
                }
            }
            issues.SelectionChanged += (_, __) => SelectIssue();
            issues.CellClick += (_, e) => { if (e.RowIndex >= 0) SelectIssue(); };
            comparisons.SelectionChanged += (_, __) =>
            {
                if (comparisons.CurrentRow?.Tag is Comparison item && item.Worst != null)
                    Locate(item.Track, item.Worst);
            };
            stats.CellDoubleClick += (_, e) =>
            {
                if (e.RowIndex >= 0 && stats.Rows[e.RowIndex].Tag is GpsDiagnosticTrack track && track.Start != null)
                    Locate(track, track.Start);
            };
            FormClosing += (_, e) => e.Cancel = busy;
            Shown += async (_, __) =>
            {
                split.SplitterDistance = Math.Max(100, split.Height * 56 / 100);
                await Perform("读取 GPS 数据…", async () =>
                {
                    tracks.AddRange(await Task.Run(LoadTracks));
                    UpdateTracks();
                });
                if (!IsDisposed && sources.Any(s => s.HasSync)) await Calculate(false);
            };
        }

        private sealed class GpsChoice
        {
            public string Label, Path;
            public override string ToString() => Label;
        }

        private string Relative(string path) => path != null && path.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
            ? path.Substring(root.Length + 1) : path ?? "";

        private static DataGridView Grid(params string[] columns)
        {
            var grid = new DataGridView { Dock = DockStyle.Fill, ReadOnly = true, RowHeadersVisible = false,
                AllowUserToAddRows = false, AllowUserToDeleteRows = false, MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect, AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.DisplayedCells };
            foreach (string name in columns)
                grid.Columns.Add(new DataGridViewTextBoxColumn { Name = name, HeaderText = name, SortMode = DataGridViewColumnSortMode.NotSortable });
            grid.Columns[columns.Length - 1].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            return grid;
        }

        private static void AddTab(TabControl tabs, string name, Control content)
        {
            var tab = new TabPage(name);
            tab.Controls.Add(content);
            tabs.TabPages.Add(tab);
        }

        private void AddAction(string label, Control control)
        {
            actions.Controls.Add(new Label { Text = label, AutoSize = true, Margin = new Padding(5, 8, 0, 0) });
            actions.Controls.Add(control);
        }

        private void AddButton(string label, Action click)
        {
            var button = new Button { Text = label, AutoSize = true };
            button.Click += (_, __) => click();
            actions.Controls.Add(button);
        }

        private sealed class TrackList : CheckedListBox
        {
            protected override void OnDrawItem(DrawItemEventArgs e)
            {
                base.OnDrawItem(e);
                if (e.Index < 0 || !(Items[e.Index] is GpsDiagnosticTrack track)) return;
                using (var brush = new SolidBrush(track.DisplayColor))
                    e.Graphics.FillRectangle(brush, e.Bounds.Right - 12, e.Bounds.Y + 4, 8, 8);
            }
        }

        private List<GpsDiagnosticTrack> LoadTracks()
        {
            var data = new List<GpsDiagnosticTrack>();
            foreach (var group in sources.GroupBy(s => s.GpsPath, StringComparer.OrdinalIgnoreCase))
            {
                var source = group.First();
                var track = GpsDiagnosticTrack.Read(source.Name + " · 原始 GPS", source.GpsPath, project.GpsDiagnosticDate);
                foreach (var channel in group)
                    track.InspectSync(channel);
                if (source.Name.EndsWith("_ERROR", StringComparison.Ordinal))
                    track.Issue("提示", "旧同步目录", Relative(Path.GetDirectoryName(source.GpsPath)));
                data.Add(track);
            }
            foreach (GpsChoice choice in gpsPathsForRead)
                if (!sources.Any(s => string.Equals(s.GpsPath, choice.Path, StringComparison.OrdinalIgnoreCase)))
                    data.Add(GpsDiagnosticTrack.Read(choice.Label + " · 原始 GPS", choice.Path, project.GpsDiagnosticDate));
            foreach (string file in new[] { "GPS2Mile.txt", "HighGps2Mile.txt" })
            {
                string path = Path.Combine(root, file);
                if (!File.Exists(path)) continue;
                var track = GpsDiagnosticTrack.Read("已有 " + file, path, project.GpsDiagnosticDate, true,
                    highAccuracy: file == "HighGps2Mile.txt");
                string log = Path.Combine(root, "GenerateGPSMessage.txt");
                if (file == "GPS2Mile.txt")
                {
                    if (File.Exists(log)) track.Issue("提示", "已有匹配记录", File.ReadAllText(log));
                    string clock = Path.Combine(root, "GPSTime2Dmi.txt");
                    if (File.Exists(clock)) AddSyncStats(track, File.ReadAllLines(clock), null);
                }
                data.Add(track);
            }
            return data;
        }

        private List<GpsChoice> gpsPathsForRead;

        private async Task Perform(string message, Func<Task> work)
        {
            if (busy) return;
            gpsPathsForRead = gps.Items.OfType<GpsChoice>().Where(c => c.Path != null).ToList();
            busy = true;
            actions.Enabled = false;
            status.Text = message;
            UseWaitCursor = true;
            try { await work(); status.Text = projectSummary; }
            catch (Exception ex) { status.Text = "操作失败：" + ex.Message; }
            finally { busy = false; actions.Enabled = true; UseWaitCursor = false; }
        }

        private async Task Calculate(bool all)
        {
            var chosen = sync.SelectedItem as GpsDiagnosticSource;
            string gpsPath = (gps.SelectedItem as GpsChoice)?.Path;
            await Perform("匹配试算…", async () =>
            {
                IEnumerable<GpsDiagnosticSource> queue = all ? sources.Where(s => s.HasSync) : new[] { chosen };
                int count = 0;
                foreach (var source in queue)
                {
                    var run = await project.PreviewGpsMatchAsync(source, gpsPath ?? source?.GpsPath);
                    string name = $"#{runs.Count + 1} {run.Name}";
                    runs.Add(run);
                    var rawTracks = tracks.ToArray();
                    var resultTracks = await Task.Run(() => ReadRun(run, name, rawTracks));
                    tracks.AddRange(resultTracks);
                    count++;
                }
                if (count == 0) MessageBox.Show(this, "未发现可用的触发或 DAQ 文件。", Text);
                UpdateTracks();
            });
        }

        private List<GpsDiagnosticTrack> ReadRun(GpsDiagnosticRun run, string name, GpsDiagnosticTrack[] originals)
        {
            var result = run.Result;
            var output = new List<GpsDiagnosticTrack>();
            // 失败时取与异常候选同一轮的轨迹和标注，最后尝试的来源可能没有数据。
            var candidate = result.EmergencyPlan == null ? result.ExceptionTrack : null;
            string gpsName = candidate?.Gps ?? result.GpsSource;
            bool merged = candidate == null && result.Segmented;
            string gpsPath = merged || candidate != null ? gpsName : gpsName == null ? run.RequestedGps : Path.Combine(root, gpsName);
            if (candidate != null)
                output.Add(GpsDiagnosticTrack.Read(name + (candidate.Partial ? " · 部分轨迹" : " · 校验未通过"),
                    "异常候选", project.GpsDiagnosticDate, true, candidate.Rows));
            else if (run.Outputs.TryGetValue("GPS2Mile.txt", out var lines))
                output.Add(GpsDiagnosticTrack.Read(name + (result.Success ? " · GPS2Mile" : " · 校验未通过"),
                    "GPS2Mile.txt", project.GpsDiagnosticDate, true, lines));
            if (run.EmergencyOutputs.TryGetValue("GPS2Mile.txt", out var estimated))
                output.Add(GpsDiagnosticTrack.Read(name + " · 应急估算", "GPS2Mile.txt", project.GpsDiagnosticDate, true, estimated));
            if (output.Count == 0) output.Add(new GpsDiagnosticTrack { Name = name + " · 无成果" });
            var raw = originals.FirstOrDefault(t => !t.Mapped && string.Equals(t.Source, gpsPath, StringComparison.OrdinalIgnoreCase));
            if (merged && run.Outputs.TryGetValue("GPSInfo.txt", out var fixes))
                raw = GpsDiagnosticTrack.Read("分段定位", "GPSInfo.txt", project.GpsDiagnosticDate, lines: fixes, normalizedGps: true);
            if (raw != null)
                foreach (var track in output.Where(t => t.Mapped && !t.Name.EndsWith("应急估算", StringComparison.Ordinal)))
                    track.CheckCoverage(raw);
            var primary = output[0];
            if (result.Success || candidate != null)
            {
                primary.SetCoverage(result.Coverage);
                primary.BuildBands(result.PauseStarts);
            }
            primary.Source = "GPS " + Relative(gpsPath) + "  /  " + (candidate?.Sync ?? string.Join(", ", run.SyncInputs.Select(Relative)));
            primary.Issue(result.Success ? "提示" : "警告", result.Status,
                "同步 " + (candidate?.Sync ?? result.SyncSource) + "  /  GPS " + Relative(gpsPath));
            foreach (string detail in result.Details.Concat(result.ProcessLines()).Where(line => !string.IsNullOrWhiteSpace(line)))
                primary.Issue(result.Success ? "提示" : "警告", "匹配记录", detail);
            if (candidate == null && run.Outputs.TryGetValue("GPSTime2Dmi.txt", out var clocks))
                AddSyncStats(primary, clocks, raw);
            return output;
        }

        private static void AddSyncStats(GpsDiagnosticTrack track, string[] clocks, GpsDiagnosticTrack raw)
        {
            var times = new List<DateTime>();
            int invalid = 0;
            DateTime day = raw?.Start?.Time.Date ?? track.Start?.Time.Date ?? DateTime.MinValue;
            foreach (string row in clocks)
            {
                string token = row.Split(' ')[0];
                if (!GpsDiagnosticTrack.TryClock(token, out var time)) { invalid++; continue; }
                time = day.Add(time.TimeOfDay);
                if (times.Count > 0 && (time - times[times.Count - 1]).TotalHours < -20)
                {
                    day = day.AddDays(1);
                    time = time.AddDays(1);
                }
                times.Add(time);
            }
            if (times.Count == 0) return;
            string summary = $"同步点 {times.Count}，UTC {times.Min():yyyy-MM-dd HH:mm:ss.fff} → {times.Max():yyyy-MM-dd HH:mm:ss.fff}，无法解析 {invalid} 条";
            if (raw?.Start != null && raw.End != null)
            {
                DateTime start = times.Min() > raw.Start.Time ? times.Min() : raw.Start.Time;
                DateTime end = times.Max() < raw.End.Time ? times.Max() : raw.End.Time;
                summary += end < start ? "；GPS 与同步时间无重合" : $"；时间重合 {(end - start).TotalSeconds:F3} s";
                int covered = track.Points.Count(p => !p.OutsideGps && !p.AcrossGap);
                double coveredLength = raw.Points.Zip(raw.Points.Skip(1), (a, b) =>
                {
                    if (b.BreakBefore || b.Time <= a.Time || b.Time < start || a.Time > end) return 0;
                    var from = a.Time > start ? a.Time : start;
                    var to = b.Time < end ? b.Time : end;
                    return Math.Max(0, (to - from).TotalSeconds) / (b.Time - a.Time).TotalSeconds * GpsDiagnosticTrack.Between(a, b);
                }).Sum();
                summary += $"；重合区段原始 GPS 连续长度 {coveredLength:F2} m";
                summary += $"；有效覆盖 {covered}/{times.Count} ({100.0 * covered / times.Count:F1}%)";
            }
            track.Issue("提示", "同步覆盖", summary);
        }

        private void UpdateTracks()
        {
            var checkedBefore = new HashSet<GpsDiagnosticTrack>(layers.CheckedItems.Cast<GpsDiagnosticTrack>());
            int oldCount = layers.Items.Count;
            refreshing = true;
            layers.BeginUpdate();
            try
            {
                layers.Items.Clear();
                stats.Rows.Clear();
                comparisons.Rows.Clear();
                comparisonDescription = null;
                var previous = reference.SelectedItem;
                reference.Items.Clear();
                for (int i = 0; i < tracks.Count; i++)
                {
                    var t = tracks[i];
                    t.DisplayColor = GpsDiagnosticPlot.TrackColor(i);
                    layers.Items.Add(t, checkedBefore.Contains(t) || (i >= oldCount && t.Points.Count > 0));
                    if (t.Points.Count > 0) reference.Items.Add(t);
                    string stations = t.Start?.Mile.HasValue == true ? $"{t.Start.Mile:F1} → {t.End.Mile:F1}" : "";
                    stats.Rows[stats.Rows.Add(t.Name, Clock(t.Start), Clock(t.End), $"{t.Points.Count} / {t.RecordCount}",
                        t.Sampling, t.Length.ToString("F2"), t.ContinuousLength.ToString("F2"),
                        (t.End?.Dmi - t.Start?.Dmi)?.ToString("F2"), stations, Relative(t.Source))].Tag = t;
                }
                if (previous != null && reference.Items.Contains(previous)) reference.SelectedItem = previous;
                else if (reference.Items.Count > 0) reference.SelectedIndex = 0;
            }
            finally { layers.EndUpdate(); refreshing = false; }
            UpdateIssues();
            RefreshPlot();
        }

        private void UpdateIssues()
        {
            updatingIssues = true;
            try
            {
                issues.RowCount = 0;
                visibleIssues = tracks.SelectMany(track => track.Issues)
                    .Where(issue => !warningsOnly.Checked || issue.Severity != "提示").ToList();
                issues.RowCount = visibleIssues.Count;
                issues.ClearSelection();
            }
            finally { updatingIssues = false; }
        }

        private static object IssueCell(GpsDiagnosticIssue issue, int column)
        {
            switch (column)
            {
                case 0: return issue.Severity;
                case 1: return issue.Track.Name;
                case 2: return issue.Type;
                case 3: return issue.Range;
                case 4: return issue.Count;
                default: return issue.Detail;
            }
        }

        private void LocateStation()
        {
            string text = station.Text.Trim().TrimStart('K', 'k');
            string[] parts = text.Split('+');
            bool valid = double.TryParse(parts[0], out double value);
            if (parts.Length == 2 && double.TryParse(parts[1], out double meters)) value = value * 1000 + meters;
            else if (parts.Length != 1) valid = false;
            if (!valid || double.IsNaN(value) || double.IsInfinity(value))
            {
                status.Text = "请输入桩号，例如 K12+350。";
                return;
            }
            var checkedTracks = layers.CheckedItems.Cast<GpsDiagnosticTrack>().ToList();
            var selected = layers.SelectedItem as GpsDiagnosticTrack;
            if (selected != null && checkedTracks.Remove(selected)) checkedTracks.Insert(0, selected);
            foreach (var track in checkedTracks)
            {
                if (track.Start?.Mile.HasValue != true) continue;
                var nearest = track.Points.Aggregate((a, b) =>
                    Math.Abs(a.Mile.Value - value) <= Math.Abs(b.Mile.Value - value) ? a : b);
                if (value < track.Points.Min(p => p.Mile) || value > track.Points.Max(p => p.Mile)) continue;
                Locate(track, nearest);
                ShowPoint(track, nearest);
                if (pointDetails.Parent is TabPage page && page.Parent is TabControl tabs) tabs.SelectedTab = page;
                status.Text = projectSummary;
                return;
            }
            status.Text = "可见轨迹没有覆盖该桩号。";
        }

        private static string Clock(GpsDiagnosticPoint p) => p?.HasTime == true ? p.Time.ToString("MM-dd HH:mm:ss.fff") : "";
        private void RefreshPlot()
        {
            var visible = layers.CheckedItems.Cast<GpsDiagnosticTrack>().ToList();
            var selected = layers.SelectedItem as GpsDiagnosticTrack;
            var marks = selected != null && visible.Contains(selected) ? selected.Marks : null;
            marks = marks ?? visible.LastOrDefault(t => t.Marks != null)?.Marks;
            interpolation.Enabled = view.SelectedIndex <= 1 && marks?.Any(m => m.HasInterpolation) == true;
            bool showMap = view.SelectedIndex == 0;
            onlineMap.Visible = showMap;
            plot.Visible = !showMap;
            if (showMap)
            {
                onlineMap.SetTracks(visible, marks);
                _ = onlineMap.OpenAsync();
            }
            else plot.SetTracks(visible, view.SelectedIndex - 1, marks);
        }

        private void Locate(GpsDiagnosticTrack track, GpsDiagnosticPoint point)
        {
            int index = layers.Items.IndexOf(track);
            if (index < 0) return;
            if (!layers.GetItemChecked(index))
            {
                refreshing = true;
                try { layers.SetItemChecked(index, true); }
                finally { refreshing = false; }
                RefreshPlot();
            }
            if (view.SelectedIndex == 0) onlineMap.Locate(point);
            else plot.Locate(point);
        }

        private void ShowPoint(GpsDiagnosticTrack track, GpsDiagnosticPoint point)
        {
            pointDetails.Text = (point.Band == null ? "" : point.BandDetail + Environment.NewLine) + track.Name + "\r\n" + Relative(track.Source) + "\r\n" +
                (point.HasPosition ? point.ToString() : $"第 {point.Line} 行\r\n{point.Origin}");
        }

        private async Task CompareAsync()
        {
            var basis = reference.SelectedItem as GpsDiagnosticTrack;
            if (basis == null || busy) return;
            var visible = layers.CheckedItems.Cast<GpsDiagnosticTrack>().Where(t => t != basis).ToArray();
            int mode = alignment.SelectedIndex;
            await Perform("计算轨迹偏差…", async () =>
            {
                var rows = await Task.Run(() => visible.Select(t => Comparison.Measure(basis, t, mode)).ToList());
                comparisons.Rows.Clear();
                comparisonDescription = basis.Name + " / " + alignment.Items[mode];
                foreach (var row in rows)
                    comparisons.Rows[comparisons.Rows.Add(row.Values)].Tag = row;
            });
        }

        private sealed class Comparison
        {
            public GpsDiagnosticTrack Track;
            public GpsDiagnosticPoint Worst;
            public object[] Values;

            public static Comparison Measure(GpsDiagnosticTrack basis, GpsDiagnosticTrack other, int mode)
            {
                var result = new Comparison { Track = other };
                double Key(GpsDiagnosticPoint p) => mode == 1 ? p.Dmi ?? double.NaN :
                    mode == 2 ? p.Mile ?? double.NaN : p.HasTime ? p.Time.Ticks / (double)TimeSpan.TicksPerSecond : double.NaN;
                var points = basis.Points;
                bool descending = points.Count > 1 && Key(points[0]) > Key(points[points.Count - 1]);
                double OrderedKey(GpsDiagnosticPoint p) => (descending ? -1 : 1) * Key(p);
                var keys = points.Select(OrderedKey).ToArray();
                if (keys.Length < 2 || keys.Any(double.IsNaN) ||
                    Enumerable.Range(1, keys.Length - 1).Any(i => keys[i] < keys[i - 1]) ||
                    (mode != 0 && keys.Distinct().Count() != keys.Length))
                {
                    result.Values = new object[] { other.Name, "参考轨迹缺少对齐字段或存在重复区段" };
                    return result;
                }
                var distances = new List<double>();
                var timeDeltas = new List<double>();
                var dmiDeltas = new List<double>();
                GpsDiagnosticPoint first = null;
                GpsDiagnosticPoint last = null;
                double firstDistance = 0, lastDistance = 0, worst = -1;
                double previousKey = double.NaN;
                bool reversed = false;
                foreach (var p in other.Points)
                {
                    double k = OrderedKey(p);
                    if (double.IsNaN(k) || p.Quality == "0" || k < keys[0] || k > keys[keys.Length - 1]) continue;
                    if (!double.IsNaN(previousKey) && k < previousKey) reversed = true;
                    previousKey = k;
                    int i = Array.BinarySearch(keys, k);
                    if (i < 0) i = ~i;
                    var right = points[i];
                    bool exact = k == keys[i];
                    var left = exact ? right : points[i - 1];
                    if (right.Quality == "0" || left.Quality == "0" || (!exact && right.BreakBefore)) continue;
                    double f = exact ? 0 : (k - keys[i - 1]) / (keys[i] - keys[i - 1]);
                    double Blend(double a, double b) => a + (b - a) * f;
                    double offset = SingleProject.CalculateHaversineDistance(p.Lat, p.Lon, Blend(left.Lat, right.Lat), Blend(left.Lon, right.Lon));
                    distances.Add(offset);
                    if (p.HasTime && left.HasTime && right.HasTime)
                        timeDeltas.Add(Math.Abs((p.Time - left.Time).TotalSeconds - (right.Time - left.Time).TotalSeconds * f));
                    if (p.Dmi.HasValue && left.Dmi.HasValue && right.Dmi.HasValue)
                        dmiDeltas.Add(Math.Abs(p.Dmi.Value - Blend(left.Dmi.Value, right.Dmi.Value)));
                    if (offset > worst) { worst = offset; result.Worst = p; }
                    if (first == null) { first = p; firstDistance = Blend(left.Distance, right.Distance); }
                    last = p;
                    lastDistance = Blend(left.Distance, right.Distance);
                }
                if (distances.Count == 0 || (mode != 0 && reversed))
                {
                    result.Worst = null;
                    result.Values = new object[] { other.Name, reversed ? "对比轨迹存在反向或重复区段" : "无有效重合" };
                    return result;
                }
                string FormatKey(GpsDiagnosticPoint p) => mode == 0 ? Clock(p) : Key(p).ToString("F1");
                result.Values = new object[] { other.Name, $"{FormatKey(first)} → {FormatKey(last)}", distances.Count,
                    Percentile(distances, 0.5), Percentile(distances, 0.95), worst.ToString("F2"),
                    FormatKey(result.Worst), Percentile(timeDeltas, 0.95), Percentile(dmiDeltas, 0.95),
                    reversed ? "" : ((last.Distance - first.Distance) - (lastDistance - firstDistance)).ToString("F2") };
                return result;
            }

            private static string Percentile(List<double> data, double p)
            {
                if (data.Count == 0) return "";
                data.Sort();
                return data[(int)Math.Ceiling((data.Count - 1) * p)].ToString("F2");
            }
        }

        private void Export()
        {
            using (var dialog = new FolderBrowserDialog { Description = "选择诊断报告导出位置" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string folder = Path.Combine(dialog.SelectedPath, "GPS诊断_" + DateTime.Now.ToString("yyyyMMdd_HHmmss_fff"));
                try
                {
                    Directory.CreateDirectory(folder);
                    File.WriteAllText(Path.Combine(folder, "工程.txt"), projectSummary + Environment.NewLine + root + Environment.NewLine + "版本 " + Application.ProductVersion, Encoding.UTF8);
                    WriteGrid(stats, Path.Combine(folder, "轨迹统计.csv"));
                    using (var writer = new StreamWriter(Path.Combine(folder, "异常.csv"), false, Encoding.UTF8))
                    {
                        writer.WriteLine(Csv(issues.Columns.Cast<DataGridViewColumn>().Select(c => (object)c.HeaderText)));
                        foreach (var track in tracks)
                            foreach (var issue in track.Issues)
                                writer.WriteLine(Csv(new object[] { issue.Severity, track.Name, issue.Type, issue.Range, issue.Count, issue.Detail }));
                    }
                    if (comparisonDescription != null)
                    {
                        WriteGrid(comparisons, Path.Combine(folder, "模块对比.csv"));
                        File.WriteAllText(Path.Combine(folder, "对比口径.txt"), comparisonDescription, Encoding.UTF8);
                    }
                    for (int i = 0; i < tracks.Count; i++)
                    {
                        var track = tracks[i];
                        using (var writer = new StreamWriter(Path.Combine(folder, $"轨迹_{i + 1:D2}.csv"), false, Encoding.UTF8))
                        {
                            writer.WriteLine(Csv(new object[] { "轨迹", "UTC", "经度", "纬度", "高程", "连续累计距离", "编码器里程", "桩号", "文件行号", "定位质量", "卫星数", "区段起点", "采样间隔 (s)", "速度 (km/h)" }));
                            foreach (var p in track.Points)
                                writer.WriteLine(Csv(new object[] { track.Name, p.HasTime ? p.Time.ToString("yyyy-MM-dd HH:mm:ss.ffffff") : "",
                                    p.Lon, p.Lat, p.Height, p.Distance, p.Dmi, p.Mile, p.Line, p.Quality, p.Satellites, p.BreakBefore, p.Interval, p.Speed }));
                        }
                    }
                    for (int i = 0; i < runs.Count; i++)
                    {
                        var run = runs[i];
                        string runFolder = Directory.CreateDirectory(Path.Combine(folder, $"试算_{i + 1:D2}")).FullName;
                        WriteOutputs(runFolder, run.Outputs);
                        if (run.EmergencyOutputs.Count > 0)
                            WriteOutputs(Directory.CreateDirectory(Path.Combine(runFolder, "应急估算")).FullName, run.EmergencyOutputs);
                        File.WriteAllLines(Path.Combine(runFolder, "来源.txt"), new[] { run.Name, run.Result.Status,
                            "GPS " + run.Result.GpsSource, "同步 " + string.Join(", ", run.SyncInputs) }.Concat(run.Result.Details).Concat(run.Result.ProcessLines()), Encoding.UTF8);
                    }
                    status.Text = "已导出 " + folder;
                }
                catch (Exception ex) { status.Text = "导出失败：" + ex.Message; }
            }
        }

        private static void WriteOutputs(string folder, Dictionary<string, string[]> outputs)
        {
            foreach (var item in outputs) File.WriteAllLines(Path.Combine(folder, item.Key), item.Value);
        }

        private static void WriteGrid(DataGridView grid, string path)
        {
            using (var writer = new StreamWriter(path, false, Encoding.UTF8))
            {
                writer.WriteLine(Csv(grid.Columns.Cast<DataGridViewColumn>().Select(c => (object)c.HeaderText)));
                foreach (DataGridViewRow row in grid.Rows)
                    writer.WriteLine(Csv(row.Cells.Cast<DataGridViewCell>().Select(c => c.Value)));
            }
        }

        private static string Csv(IEnumerable<object> cells) => string.Join(",", cells.Select(c =>
            "\"" + (Convert.ToString(c, CultureInfo.InvariantCulture) ?? "").Replace("\"", "\"\"") + "\""));
    }
}
