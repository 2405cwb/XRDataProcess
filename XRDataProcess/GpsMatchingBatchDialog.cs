using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Text;
using System.Windows.Forms;

namespace XRDataProcess
{
    public sealed class GpsMatchingResult
    {
        public string ProjectPath { get; set; }
        public bool Success { get; set; }
        public bool NotStarted { get; set; }
        public string SyncSource { get; set; }
        public string GpsSource { get; set; }
        public List<string> Details { get; private set; } = new List<string>();
        public string Status => NotStarted ? "未处理" : Success ? (Details.Count > 0 ? "成功（有提示）" : "成功") : "失败";
        public string Summary => NotStarted ? "用户停止批处理，该工程未开始。" :
            Success ? string.Format("同步来源：{0}；GPS 来源：{1}{2}", SyncSource, GpsSource,
                Details.Count > 0 ? "。请查看详情中的提示。" : "。") :
            Details.Count > 0 ? Details[Details.Count - 1] : "匹配未成功，请检查工程数据。";

        public void AddDetail(string text)
        {
            if (!string.IsNullOrWhiteSpace(text) && !Details.Contains(text)) Details.Add(text);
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
        private readonly CheckBox problemsOnly = new CheckBox();
        private readonly Button stop = new Button();
        private readonly Button export = new Button();
        private readonly Button copy = new Button();
        private bool running = true;
        private bool stopRequested;

        public GpsMatchingBatchDialog(IEnumerable<SingleProject> source)
        {
            projects = source.ToList();
            Text = "GPS 桩号批量匹配";
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            MinimumSize = new Size(850, 580);
            Size = new Size(1100, 760);
            Font = new Font("Microsoft YaHei UI", 9F);
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 5, Padding = new Padding(12) };
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 62));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 24));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 60));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 40));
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
            details.ScrollBars = ScrollBars.Both;
            details.WordWrap = false;
            var buttons = new FlowLayoutPanel { Dock = DockStyle.Fill, FlowDirection = FlowDirection.RightToLeft };
            stop.Text = "停止后续工程";
            stop.AutoSize = true;
            stop.Click += StopClick;
            export.Text = "导出全部结果";
            export.AutoSize = true;
            export.Enabled = false;
            export.Click += ExportClick;
            copy.Text = "复制全部结果";
            copy.AutoSize = true;
            copy.Enabled = false;
            copy.Click += CopyClick;
            problemsOnly.Text = "仅显示异常 / 未处理";
            problemsOnly.AutoSize = true;
            problemsOnly.Margin = new Padding(12, 7, 12, 0);
            problemsOnly.CheckedChanged += FilterChanged;
            buttons.Controls.Add(stop);
            buttons.Controls.Add(export);
            buttons.Controls.Add(copy);
            buttons.Controls.Add(problemsOnly);
            layout.Controls.Add(summary, 0, 0);
            layout.Controls.Add(progress, 0, 1);
            layout.Controls.Add(grid, 0, 2);
            layout.Controls.Add(details, 0, 3);
            layout.Controls.Add(buttons, 0, 4);
            Controls.Add(layout);
            grid.SelectionChanged += SelectionChanged;
            Shown += RunBatch;
            FormClosing += ClosingBatch;
        }

        private async void RunBatch(object sender, EventArgs e)
        {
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
            }
            finally
            {
                running = false;
                stop.Text = "关闭";
                stop.Enabled = true;
                export.Enabled = true;
                copy.Enabled = true;
                Text = "GPS 桩号匹配结果";
                UpdateSummary(completed, stopRequested ? "批处理已停止。" : "批处理结束。");
                problemsOnly.Checked = results.Any(r => !r.Success || r.Details.Count > 0);
            }
        }

        private void AddResult(GpsMatchingResult result)
        {
            results.Add(result);
            if (!problemsOnly.Checked || !result.Success || result.Details.Count > 0) AddRow(result);
        }

        private void AddRow(GpsMatchingResult result)
        {
            int index = grid.Rows.Add(result.Status, Path.GetFileName(result.ProjectPath), result.Summary);
            grid.Rows[index].Tag = result;
            grid.Rows[index].DefaultCellStyle.ForeColor = result.NotStarted ? Color.Gray :
                !result.Success ? Color.Firebrick : result.Details.Count > 0 ? Color.DarkOrange : Color.DarkGreen;
            if (grid.CurrentRow == grid.Rows[index]) SelectionChanged(this, EventArgs.Empty);
        }

        private void UpdateSummary(int completed, string phase)
        {
            summary.Text = string.Format("{0}\r\n已处理 {1}/{2}；成功 {3}（其中有提示 {4}）；失败 {5}；未处理 {6}。",
                phase, completed, projects.Count, results.Count(r => r.Success), results.Count(r => r.Success && r.Details.Count > 0),
                results.Count(r => !r.Success && !r.NotStarted), projects.Count - completed);
        }

        private void FilterChanged(object sender, EventArgs e)
        {
            grid.Rows.Clear();
            details.Clear();
            foreach (var result in results)
                if (!problemsOnly.Checked || !result.Success || result.Details.Count > 0) AddRow(result);
        }

        private static string FormatResult(GpsMatchingResult result)
        {
            return string.Format("[{0}] {1}\r\n{2}\r\n{3}", result.Status, result.ProjectPath, result.Summary,
                string.Join("\r\n", result.Details.Select((text, i) => (i + 1) + ". " + text)));
        }

        private void SelectionChanged(object sender, EventArgs e)
        {
            var result = grid.CurrentRow?.Tag as GpsMatchingResult;
            details.Text = result == null ? "" : FormatResult(result);
        }

        private string ReportText()
        {
            return summary.Text + "\r\n导出时间：" + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "\r\n\r\n" +
                string.Join("\r\n\r\n", results.Select(FormatResult));
        }

        private void CopyClick(object sender, EventArgs e)
        {
            try { Clipboard.SetText(ReportText()); }
            catch (Exception ex) { MessageBox.Show(this, "复制结果失败：" + ex.Message, "GPS 匹配结果"); }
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
