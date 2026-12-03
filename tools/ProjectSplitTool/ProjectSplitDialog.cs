using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Windows.Forms;

namespace ProjectSplitTool
{
    public sealed class ProjectSplitDialog : Form
    {
        private readonly Label projectPath = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft, AutoEllipsis = true };
        private readonly Label projectSummary = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        private readonly Label validation = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        private readonly DataGridView cuts = CreateGrid(false);
        private readonly DataGridView preview = CreateGrid(true);
        private readonly Button add = new Button { Text = "添加切点", Enabled = false, Dock = DockStyle.Fill };
        private readonly Button remove = new Button { Text = "删除", Enabled = false };
        private readonly Button export = new Button { Text = "开始拆分", Enabled = false, Dock = DockStyle.Fill };
        private readonly TextBox stationInput = new TextBox { Dock = DockStyle.Fill, Enabled = false, AccessibleName = "切分桩号" };
        private readonly TextBox outputPath = new TextBox { Dock = DockStyle.Fill, ReadOnly = true, AccessibleName = "输出目录" };
        private readonly Button outputBrowse = new Button { Text = "浏览…", Dock = DockStyle.Fill };
        private readonly Button openOutput = new Button { Text = "打开输出目录", Dock = DockStyle.Fill, Enabled = false };
        private readonly ProgressBar progressBar = new ProgressBar { Dock = DockStyle.Fill, AccessibleName = "拆分进度" };
        private readonly ComboBox material = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Enabled = false, AccessibleName = "默认路面材质" };
        private readonly ComboBox roadGrade = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Dock = DockStyle.Fill, Enabled = false, AccessibleName = "默认道路等级" };
        private readonly ToolTip toolTip = new ToolTip();
        private ProjectSplitPlan plan;
        private ProjectSplitExport previewData;
        private readonly TextBox segmentDetails = new TextBox { Dock = DockStyle.Bottom, Height = 68,
            ReadOnly = true, Multiline = true, ScrollBars = ScrollBars.Vertical, AccessibleName = "子工程详情" };
        private readonly Button batch = new Button { Text = "批量设置…", AutoSize = true, Enabled = false };
        private bool exporting;
        private const string UseDefault = "使用默认";
        private readonly Dictionary<Tuple<decimal, decimal>, Tuple<string, string>> segmentDefaults =
            new Dictionary<Tuple<decimal, decimal>, Tuple<string, string>>();

        public ProjectSplitDialog()
        {
            Text = "夕睿公路原始数据分段工具";
            StartPosition = FormStartPosition.CenterParent;
            MinimumSize = new Size(1030, 490);
            ClientSize = new Size(1170, 570);
            ShowIcon = false;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.Font;

            BackColor = SystemColors.Control;
            projectSummary.ForeColor = Color.FromArgb(36, 74, 119);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18), ColumnCount = 1, RowCount = 7 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 33));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 39));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 40));
            Controls.Add(layout);

            var browse = new Button { Text = "浏览…", Dock = DockStyle.Fill };
            var source = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = Padding.Empty };
            source.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
            source.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            source.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 85));
            source.Controls.Add(new Label { Text = "工程目录", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            source.Controls.Add(projectPath, 1, 0);
            source.Controls.Add(browse, 2, 0);
            layout.Controls.Add(source, 0, 0);
            layout.Controls.Add(projectSummary, 0, 1);
            material.Items.AddRange(new object[] { "沥青", "水泥", "砂石" });
            roadGrade.Items.AddRange(new object[] { "快速路", "主干路", "次干路", "支路", "高速公路", "一级公路", "二级公路", "三级公路", "四级公路" });
            var defaults = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 5, RowCount = 1, Margin = Padding.Empty };
            defaults.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 98));
            defaults.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
            defaults.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 98));
            defaults.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 130));
            defaults.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            defaults.Controls.Add(new Label { Text = "默认路面材质", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            defaults.Controls.Add(material, 1, 0);
            defaults.Controls.Add(new Label { Text = "默认道路等级", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 2, 0);
            defaults.Controls.Add(roadGrade, 3, 0);
            layout.Controls.Add(defaults, 0, 2);

            cuts.Columns.Add("Station", "桩号");
            cuts.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            preview.Columns.Add("Segment", "子工程");
            preview.Columns.Add("Start", "起桩号");
            preview.Columns.Add("End", "终桩号");
            preview.Columns.Add("Length", "采集长度 (m)");
            preview.Columns.Add(CreateSegmentChoice("Material", "路面材质", material));
            preview.Columns.Add(CreateSegmentChoice("RoadGrade", "道路等级", roadGrade));
            preview.Columns.Add("Status", "状态");
            preview.Columns.Add("Folder", "目录名");
            preview.ReadOnly = false;
            preview.MultiSelect = true;
            preview.EditMode = DataGridViewEditMode.EditOnEnter;
            foreach (string column in new[] { "Segment", "Start", "End", "Length", "Status", "Folder" })
            {
                preview.Columns[column].ReadOnly = true;
                preview.Columns[column].SortMode = DataGridViewColumnSortMode.NotSortable;
            }
            preview.Columns["Segment"].Width = 62;
            preview.Columns["Start"].Width = 88;
            preview.Columns["End"].Width = 88;
            preview.Columns["Length"].Width = 93;
            preview.Columns["Status"].Width = 83;
            preview.Columns["Length"].DefaultCellStyle.Alignment = DataGridViewContentAlignment.MiddleRight;
            preview.Columns["Folder"].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;

            var tables = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 2, RowCount = 1, Margin = Padding.Empty };
            tables.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 238));
            tables.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            var cutGroup = new GroupBox { Text = "切分点", Dock = DockStyle.Fill, Padding = new Padding(8) };
            var previewGroup = new GroupBox { Text = "子工程预览", Dock = DockStyle.Fill, Padding = new Padding(8) };
            var cutActions = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = 35, WrapContents = false };
            cutActions.Controls.Add(remove);
            var entry = new TableLayoutPanel { Dock = DockStyle.Top, Height = 36, ColumnCount = 2, RowCount = 1 };
            entry.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            entry.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 84));
            entry.Controls.Add(stationInput, 0, 0);
            entry.Controls.Add(add, 1, 0);
            stationInput.Margin = new Padding(3, 7, 3, 3);
            toolTip.SetToolTip(stationInput, "例如 K7+005");
            cutGroup.Controls.Add(cuts);
            cutGroup.Controls.Add(entry);
            cutGroup.Controls.Add(cutActions);
            previewGroup.Controls.Add(preview);
            previewGroup.Controls.Add(segmentDetails);
            var segmentActions = new FlowLayoutPanel { Dock = DockStyle.Top, Height = 36, WrapContents = false };
            segmentActions.Controls.Add(batch);
            previewGroup.Controls.Add(segmentActions);
            tables.Controls.Add(cutGroup, 0, 0);
            tables.Controls.Add(previewGroup, 1, 0);
            layout.Controls.Add(tables, 0, 3);
            var output = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = Padding.Empty };
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 85));
            output.Controls.Add(new Label { Text = "输出目录", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            outputPath.Margin = new Padding(3, 8, 3, 3);
            output.Controls.Add(outputPath, 1, 0);
            output.Controls.Add(outputBrowse, 2, 0);
            layout.Controls.Add(output, 0, 4);
            progressBar.Margin = new Padding(3, 4, 3, 4);
            layout.Controls.Add(progressBar, 0, 5);
            var footer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Margin = Padding.Empty };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
            footer.Controls.Add(validation, 0, 0);
            footer.Controls.Add(openOutput, 1, 0);
            footer.Controls.Add(export, 2, 0);
            layout.Controls.Add(footer, 0, 6);

            browse.Click += (sender, args) => SelectProject();
            material.SelectedIndexChanged += (sender, args) => UpdatePreview();
            roadGrade.SelectedIndexChanged += (sender, args) => UpdatePreview();
            preview.SelectionChanged += (sender, args) => ShowSegmentDetails();
            batch.Click += (sender, args) => ApplyBatch();
            preview.CurrentCellDirtyStateChanged += (sender, args) =>
            {
                if (preview.IsCurrentCellDirty && preview.CurrentCell is DataGridViewComboBoxCell)
                    preview.CommitEdit(DataGridViewDataErrorContexts.Commit);
            };
            preview.CellValueChanged += (sender, args) =>
            {
                if (args.RowIndex < 0 || args.ColumnIndex < 0 || !(preview.Columns[args.ColumnIndex] is DataGridViewComboBoxColumn))
                    return;
                var row = preview.Rows[args.RowIndex];
                if (row.Tag is Tuple<decimal, decimal> range)
                    segmentDefaults[range] = Tuple.Create(SegmentChoice(row, "Material"), SegmentChoice(row, "RoadGrade"));
                ShowSegmentDetails();
            };
            add.Click += (sender, args) => AddCut();
            stationInput.KeyDown += (sender, args) =>
            {
                if (args.KeyCode != Keys.Enter)
                    return;
                args.SuppressKeyPress = true;
                AddCut();
            };
            remove.Click += (sender, args) =>
            {
                if (cuts.CurrentRow == null)
                    return;
                cuts.CancelEdit();
                cuts.Rows.RemoveAt(cuts.CurrentRow.Index);
                UpdatePreview();
            };
            cuts.SelectionChanged += (sender, args) => remove.Enabled = cuts.CurrentRow != null;
            cuts.CellEndEdit += (sender, args) => UpdatePreview();
            outputBrowse.Click += (sender, args) =>
            {
                using (var picker = new FolderBrowserDialog { Description = "选择输出目录", SelectedPath = outputPath.Text })
                {
                    if (picker.ShowDialog(this) != DialogResult.OK)
                        return;
                    InspectInterruptedTasks(picker.SelectedPath);
                    outputPath.Text = picker.SelectedPath;
                    UpdatePreview();
                }
            };
            openOutput.Click += (sender, args) =>
            {
                try
                {
                    System.Diagnostics.Process.Start(new System.Diagnostics.ProcessStartInfo(outputPath.Text) { UseShellExecute = true });
                }
                catch (Exception ex)
                {
                    MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
            };
            export.Click += async (sender, args) =>
            {
                cuts.EndEdit();
                preview.EndEdit();
                UpdatePreview();
                if (!export.Enabled)
                    return;

                var stations = new List<decimal>();
                foreach (DataGridViewRow row in cuts.Rows)
                {
                    if (!ProjectSplitPlan.TryReadStation(Convert.ToString(row.Cells[0].Value), out var station))
                        return;
                    stations.Add(station);
                }
                string sourcePath = projectPath.Text;
                string destination = outputPath.Text;
                string selectedMaterial = (string)material.SelectedItem;
                string selectedGrade = (string)roadGrade.SelectedItem;
                var overrides = new Dictionary<Tuple<decimal, decimal>, Tuple<string, string>>(segmentDefaults);
                exporting = true;
                material.Enabled = roadGrade.Enabled = false;
                preview.Enabled = false;
                batch.Enabled = false;
                browse.Enabled = outputBrowse.Enabled = stationInput.Enabled =
                    add.Enabled = remove.Enabled = cuts.Enabled = export.Enabled = false;
                validation.Text = "正在检查工程…";
                progressBar.Style = ProgressBarStyle.Marquee;
                string stage = "";
                var progress = new Progress<string>(message => stage = message);
                var completion = new Progress<int>(percent =>
                {
                    if (!exporting)
                        return;
                    progressBar.Style = ProgressBarStyle.Continuous;
                    progressBar.Value = percent;
                    validation.Text = stage + "   " + percent + "%";
                });
                try
                {
                    await System.Threading.Tasks.Task.Run(() =>
                        ProjectSplitExport.Write(sourcePath, destination, stations.ToArray(), progress, completion,
                            selectedMaterial, selectedGrade, overrides));
                    progressBar.Style = ProgressBarStyle.Continuous;
                    progressBar.Value = 100;
                    validation.Text = "拆分完成 · " + (stations.Count + 1) + " 个子工程";
                    openOutput.Enabled = true;
                }
                catch (Exception ex)
                {
                    progressBar.Style = ProgressBarStyle.Continuous;
                    validation.ForeColor = Color.Firebrick;
                    validation.Text = "拆分失败";
                    MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    exporting = false;
                    material.Enabled = roadGrade.Enabled = true;
                    preview.Enabled = true;
                    ShowSegmentDetails();
                    browse.Enabled = outputBrowse.Enabled = stationInput.Enabled = add.Enabled = cuts.Enabled = export.Enabled = true;
                    remove.Enabled = cuts.CurrentRow != null;
                }
            };
            FormClosing += (sender, args) => args.Cancel = exporting;
        }

        private static DataGridViewComboBoxColumn CreateSegmentChoice(string name, string title, ComboBox defaults)
        {
            var column = new DataGridViewComboBoxColumn { Name = name, HeaderText = title, Width = 100 };
            column.Items.Add(UseDefault);
            foreach (var item in defaults.Items)
                column.Items.Add(item);
            return column;
        }

        private static string SegmentChoice(DataGridViewRow row, string column)
        {
            string choice = row.Cells[column].Value as string;
            return choice == UseDefault || (choice != null && choice.EndsWith("（默认）", StringComparison.Ordinal)) ? null : choice;
        }

        private static string DefaultLabel(ComboBox control) => control.SelectedItem == null
            ? UseDefault : control.SelectedItem + "（默认）";

        private void ShowSegmentDetails()
        {
            batch.Enabled = !exporting && preview.SelectedRows.Count > 0;
            var row = preview.CurrentRow;
            if (row == null || !(row.Tag is Tuple<decimal, decimal> range) || previewData == null)
            {
                segmentDetails.Clear();
                return;
            }
            decimal from = decimal.Round(plan.GetDistance(range.Item1), 0, MidpointRounding.AwayFromZero);
            decimal to = decimal.Round(plan.GetDistance(range.Item2), 0, MidpointRounding.AwayFromZero);
            segmentDetails.Text = "初始材质：" + (SegmentChoice(row, "Material") ?? DefaultLabel(material))
                + "    道路等级：" + (SegmentChoice(row, "RoadGrade") ?? DefaultLabel(roadGrade))
                + Environment.NewLine + (Equals(row.Cells["Status"].Value, "需处理")
                    ? "无法保留路口打标配对。" + Environment.NewLine : "") + previewData.DescribeSegment(from, to);
        }

        private void ApplyBatch()
        {
            preview.EndEdit();
            var rows = new List<DataGridViewRow>();
            foreach (DataGridViewRow row in preview.SelectedRows)
                rows.Add(row);
            if (rows.Count == 0)
                return;
            using (var dialog = new Form { Text = "批量设置（" + rows.Count + " 段）", ClientSize = new Size(355, 126),
                StartPosition = FormStartPosition.CenterParent, FormBorderStyle = FormBorderStyle.FixedDialog,
                MinimizeBox = false, MaximizeBox = false, ShowInTaskbar = false })
            {
                var m = CreateBatchChoice(dialog, "路面材质", material, 12);
                var g = CreateBatchChoice(dialog, "道路等级", roadGrade, 46);
                var ok = new Button { Text = "应用", DialogResult = DialogResult.OK, Location = new Point(175, 88) };
                var cancel = new Button { Text = "取消", DialogResult = DialogResult.Cancel, Location = new Point(258, 88) };
                dialog.Controls.AddRange(new Control[] { ok, cancel });
                dialog.AcceptButton = ok;
                dialog.CancelButton = cancel;
                if (dialog.ShowDialog(this) != DialogResult.OK)
                    return;
                foreach (var row in rows)
                {
                    if (m.SelectedIndex > 0)
                        row.Cells["Material"].Value = m.SelectedIndex == 1 ? DefaultLabel(material) : m.SelectedItem;
                    if (g.SelectedIndex > 0)
                        row.Cells["RoadGrade"].Value = g.SelectedIndex == 1 ? DefaultLabel(roadGrade) : g.SelectedItem;
                }
                ShowSegmentDetails();
            }
        }

        private static ComboBox CreateBatchChoice(Form dialog, string label, ComboBox source, int top)
        {
            var choice = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList, Location = new Point(116, top), Width = 217 };
            choice.Items.AddRange(new object[] { "保持原值", "恢复默认" });
            foreach (var item in source.Items)
                choice.Items.Add(item);
            choice.SelectedIndex = 0;
            dialog.Controls.Add(new Label { Text = label, Location = new Point(15, top + 3), Width = 95 });
            dialog.Controls.Add(choice);
            return choice;
        }

        private void InspectInterruptedTasks(string output)
        {
            try
            {
                foreach (var task in ProjectSplitRecovery.Find(output))
                {
                    if (!task.CanClean)
                    {
                        MessageBox.Show(this, "发现无法确认归属的临时目录，已保留。\r\n" + task.Description,
                            "未完成任务", MessageBoxButtons.OK, MessageBoxIcon.Information);
                    }
                    else if (MessageBox.Show(this, task.Description + "\r\n\r\n清理此任务的残留文件？",
                        "未完成任务", MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2) == DialogResult.Yes)
                        task.Clean();
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                MessageBox.Show(this, ex.Message, "未完成任务", MessageBoxButtons.OK, MessageBoxIcon.Warning);
            }
        }

        private static DataGridView CreateGrid(bool readOnly)
        {
            return new DataGridView
            {
                Dock = DockStyle.Fill,
                ReadOnly = readOnly,
                AllowUserToAddRows = false,
                AllowUserToDeleteRows = false,
                AllowUserToResizeRows = false,
                RowHeadersVisible = !readOnly,
                MultiSelect = false,
                SelectionMode = DataGridViewSelectionMode.FullRowSelect,
                BackgroundColor = SystemColors.Window,
                BorderStyle = BorderStyle.FixedSingle,
                GridColor = Color.FromArgb(224, 230, 236),
                EnableHeadersVisualStyles = false,
                ColumnHeadersDefaultCellStyle = { BackColor = Color.FromArgb(231, 238, 247), ForeColor = Color.FromArgb(36, 62, 92) },
                AlternatingRowsDefaultCellStyle = { BackColor = Color.FromArgb(247, 249, 252) },
                RowTemplate = { Height = 32 }
            };
        }

        private void AddCut()
        {
            string value = stationInput.Text.Trim();
            if (value.Length == 0)
            {
                validation.ForeColor = Color.Firebrick;
                validation.Text = "请输入切分桩号。";
                stationInput.Focus();
                return;
            }

            cuts.CurrentCell = cuts.Rows[cuts.Rows.Add(value)].Cells[0];
            stationInput.Clear();
            UpdatePreview();
            stationInput.Focus();
        }

        private void SelectProject()
        {
            using (var picker = new FolderBrowserDialog { Description = "选择工程目录", ShowNewFolderButton = false })
            {
                if (picker.ShowDialog(this) != DialogResult.OK)
                    return;

                try
                {
                    var selectedPlan = ProjectSplitPlan.Read(picker.SelectedPath);
                    var selectedData = ProjectSplitExport.ReadPreview(picker.SelectedPath, selectedPlan);
                    plan = selectedPlan;
                    previewData = selectedData;
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is InvalidDataException)
                {
                    MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                cuts.Rows.Clear();
                segmentDefaults.Clear();
                projectPath.Text = picker.SelectedPath;
                toolTip.SetToolTip(projectPath, picker.SelectedPath);
                projectSummary.Text = string.Format("{0}  {1}    {2} → {3}    采集长度 {4:0.###} m",
                    plan.RoadName, plan.Direction, ProjectSplitPlan.FormatStation(plan.Start),
                    ProjectSplitPlan.FormatStation(plan.End), plan.Length);
                add.Enabled = stationInput.Enabled = true;
                material.Enabled = roadGrade.Enabled = true;
                material.SelectedIndex = material.Items.IndexOf(plan.Material ?? "");
                roadGrade.SelectedIndex = roadGrade.Items.IndexOf(plan.RoadGrade ?? "");
                stationInput.Clear();
                UpdatePreview();
            }
        }

        private void UpdatePreview()
        {
            preview.Rows.Clear();
            ((DataGridViewComboBoxColumn)preview.Columns["Material"]).Items[0] = DefaultLabel(material);
            ((DataGridViewComboBoxColumn)preview.Columns["RoadGrade"]).Items[0] = DefaultLabel(roadGrade);
            ShowSegmentDetails();
            progressBar.Value = 0;
            openOutput.Enabled = false;
            if (plan == null)
                return;

            var boundaries = new SortedDictionary<decimal, decimal>();
            boundaries.Add(0, plan.Start);
            boundaries.Add(plan.Length, plan.End);
            bool invalid = false;
            var roundedBoundaries = new HashSet<decimal> { 0, plan.Length };

            foreach (DataGridViewRow row in cuts.Rows)
            {
                row.ErrorText = "";
                if (!ProjectSplitPlan.TryReadStation(Convert.ToString(row.Cells[0].Value), out var station))
                    row.ErrorText = "请输入有效桩号。";
                else if (station != decimal.Truncate(station))
                    row.ErrorText = "请输入整米桩号。";
                else if (station <= Math.Min(plan.Start, plan.End) || station >= Math.Max(plan.Start, plan.End))
                    row.ErrorText = "切点须位于工程起终点之间。";
                else
                {
                    row.Cells[0].Value = ProjectSplitPlan.FormatStation(station);
                    decimal distance = plan.GetDistance(station);
                    if (!roundedBoundaries.Add(decimal.Round(distance, 0, MidpointRounding.AwayFromZero)))
                        row.ErrorText = "切点里程重复。";
                    else
                        boundaries.Add(distance, station);
                }

                invalid |= row.ErrorText.Length > 0;
            }

            validation.ForeColor = invalid ? Color.Firebrick : SystemColors.ControlText;
            bool hasDefaults = material.SelectedIndex >= 0 && roadGrade.SelectedIndex >= 0;
            roundedBoundaries.Remove(0);
            roundedBoundaries.Remove(plan.Length);
            bool crossing = !invalid && cuts.Rows.Count > 0 && previewData != null && previewData.HasCrossingCut(roundedBoundaries);
            if (crossing)
                validation.ForeColor = Color.Firebrick;
            validation.Text = invalid ? "请检查切分点。" : cuts.Rows.Count == 0 ? "请添加切分点。"
                : crossing ? "无法保留路口打标配对，请调整切点。"
                : !hasDefaults ? "请选择默认路面材质和道路等级。"
                : string.IsNullOrEmpty(outputPath.Text) ? "请选择输出目录。" : "共 " + (cuts.Rows.Count + 1) + " 个子工程";
            export.Enabled = !invalid && !crossing && hasDefaults && cuts.Rows.Count > 0 && !string.IsNullOrEmpty(outputPath.Text);
            if (invalid || cuts.Rows.Count == 0)
                return;

            decimal lastDistance = 0;
            decimal lastStation = plan.Start;
            int index = 0;
            foreach (var boundary in boundaries)
            {
                if (boundary.Key == 0)
                    continue;
                string segment = "S" + (++index).ToString("00");
                string start = ProjectSplitPlan.FormatStation(lastStation);
                string end = ProjectSplitPlan.FormatStation(boundary.Value);
                string directory = ProjectSplitExport.DirectoryName(plan, index - 1, lastStation, boundary.Value);
                decimal distance = decimal.Round(boundary.Key, 0, MidpointRounding.AwayFromZero);
                var range = Tuple.Create(lastStation, boundary.Value);
                segmentDefaults.TryGetValue(range, out var settings);
                var adjacentCuts = new List<decimal>();
                if (lastDistance > 0)
                    adjacentCuts.Add(lastDistance);
                if (distance < plan.Length)
                    adjacentCuts.Add(distance);
                bool affected = crossing && previewData.HasCrossingCut(adjacentCuts);
                bool missing = previewData != null && previewData.HasMissingData(lastDistance, distance);
                string status = affected ? "需处理" : missing ? "有缺测" : "可拆分";
                int row = preview.Rows.Add(segment, start, end, (distance - lastDistance).ToString("0.###"),
                    settings?.Item1 ?? DefaultLabel(material), settings?.Item2 ?? DefaultLabel(roadGrade), status, directory);
                preview.Rows[row].Tag = range;
                preview.Rows[row].Cells["Folder"].ToolTipText = directory;
                if (affected)
                    preview.Rows[row].Cells["Status"].Style.ForeColor = Color.Firebrick;
                else if (missing)
                    preview.Rows[row].Cells["Status"].Style.ForeColor = Color.SaddleBrown;
                lastDistance = distance;
                lastStation = boundary.Value;
            }
            ShowSegmentDetails();
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                toolTip.Dispose();
            base.Dispose(disposing);
        }
    }
}
