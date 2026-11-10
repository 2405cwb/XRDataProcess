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
        private readonly ToolTip toolTip = new ToolTip();
        private ProjectSplitPlan plan;
        private bool exporting;

        public ProjectSplitDialog()
        {
            Text = "工程拆分";
            StartPosition = FormStartPosition.CenterParent;
            MinimumSize = new Size(880, 490);
            ClientSize = new Size(1060, 570);
            ShowIcon = false;
            ShowInTaskbar = false;
            AutoScaleMode = AutoScaleMode.Font;

            BackColor = SystemColors.Control;
            projectSummary.ForeColor = Color.FromArgb(36, 74, 119);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(18), ColumnCount = 1, RowCount = 6 };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 36));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 33));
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

            cuts.Columns.Add("Station", "桩号");
            cuts.Columns[0].AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill;
            preview.Columns.Add("Segment", "子工程");
            preview.Columns.Add("Start", "起桩号");
            preview.Columns.Add("End", "终桩号");
            preview.Columns.Add("Length", "采集长度 (m)");
            preview.Columns.Add("Folder", "目录名");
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
            tables.Controls.Add(cutGroup, 0, 0);
            tables.Controls.Add(previewGroup, 1, 0);
            layout.Controls.Add(tables, 0, 2);
            var output = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 1, Margin = Padding.Empty };
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 80));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            output.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 85));
            output.Controls.Add(new Label { Text = "输出目录", Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft }, 0, 0);
            outputPath.Margin = new Padding(3, 8, 3, 3);
            output.Controls.Add(outputPath, 1, 0);
            output.Controls.Add(outputBrowse, 2, 0);
            layout.Controls.Add(output, 0, 3);
            progressBar.Margin = new Padding(3, 4, 3, 4);
            layout.Controls.Add(progressBar, 0, 4);
            var footer = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, Margin = Padding.Empty };
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 116));
            footer.ColumnStyles.Add(new ColumnStyle(SizeType.Absolute, 110));
            footer.Controls.Add(validation, 0, 0);
            footer.Controls.Add(openOutput, 1, 0);
            footer.Controls.Add(export, 2, 0);
            layout.Controls.Add(footer, 0, 5);

            browse.Click += (sender, args) => SelectProject();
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
                exporting = true;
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
                        ProjectSplitExport.Write(sourcePath, destination, stations.ToArray(), progress, completion));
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
                    browse.Enabled = outputBrowse.Enabled = stationInput.Enabled = add.Enabled = cuts.Enabled = export.Enabled = true;
                    remove.Enabled = cuts.CurrentRow != null;
                }
            };
            FormClosing += (sender, args) => args.Cancel = exporting;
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
                    plan = ProjectSplitPlan.Read(picker.SelectedPath);
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is InvalidDataException)
                {
                    MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                    return;
                }

                cuts.Rows.Clear();
                projectPath.Text = picker.SelectedPath;
                toolTip.SetToolTip(projectPath, picker.SelectedPath);
                projectSummary.Text = string.Format("{0}  {1}    {2} → {3}    采集长度 {4:0.###} m",
                    plan.RoadName, plan.Direction, ProjectSplitPlan.FormatStation(plan.Start),
                    ProjectSplitPlan.FormatStation(plan.End), plan.Length);
                add.Enabled = stationInput.Enabled = true;
                stationInput.Clear();
                UpdatePreview();
            }
        }

        private void UpdatePreview()
        {
            preview.Rows.Clear();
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
            validation.Text = invalid ? "请检查切分点。" : cuts.Rows.Count == 0 ? "请添加切分点。"
                : string.IsNullOrEmpty(outputPath.Text) ? "请选择输出目录。" : "共 " + (cuts.Rows.Count + 1) + " 个子工程";
            export.Enabled = !invalid && cuts.Rows.Count > 0 && !string.IsNullOrEmpty(outputPath.Text);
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
                int row = preview.Rows.Add(segment, start, end, (distance - lastDistance).ToString("0.###"), directory);
                preview.Rows[row].Cells["Folder"].ToolTipText = directory;
                lastDistance = distance;
                lastStation = boundary.Value;
            }
        }

        protected override void Dispose(bool disposing)
        {
            if (disposing)
                toolTip.Dispose();
            base.Dispose(disposing);
        }
    }
}
