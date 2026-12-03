using System;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraBars;

namespace XRDataProcess
{
    public partial class MainForm
    {
        private void A8TotalButtonClick(object sender, ItemClickEventArgs e)
        {
            using (var dialog = new A8TotalDialog())
                dialog.ShowDialog(this);
        }
    }

    internal sealed class A8TotalDialog : Form
    {
        private readonly Button add = new Button { Text = "导入报表", AutoSize = true };
        private readonly Button remove = new Button { Text = "移除所选", AutoSize = true, Enabled = false };
        private readonly Button process = new Button { Text = "批量处理并另存", AutoSize = true, Enabled = false };
        private readonly Label summary = new Label { AutoSize = true, Anchor = AnchorStyles.Left };
        private readonly DataGridView files = new DataGridView
        {
            Dock = DockStyle.Fill, ReadOnly = true, RowHeadersVisible = false,
            AllowUserToAddRows = false, AllowUserToDeleteRows = false,
            BackgroundColor = SystemColors.Window, BorderStyle = BorderStyle.FixedSingle,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect
        };
        private bool busy;

        internal A8TotalDialog()
        {
            Text = "A8表合计处理";
            Font = new Font("Microsoft YaHei UI", 9F);
            AutoScaleMode = AutoScaleMode.Font;
            StartPosition = FormStartPosition.CenterParent;
            ShowInTaskbar = false;
            ClientSize = new Size(940, 440);
            MinimumSize = new Size(660, 320);

            files.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Source", HeaderText = "报表文件", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, FillWeight = 53,
                SortMode = DataGridViewColumnSortMode.NotSortable
            });
            files.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Status", HeaderText = "状态", Width = 82, SortMode = DataGridViewColumnSortMode.NotSortable
            });
            files.Columns.Add(new DataGridViewTextBoxColumn
            {
                Name = "Result", HeaderText = "处理结果", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, FillWeight = 47,
                SortMode = DataGridViewColumnSortMode.NotSortable
            });
            var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false };
            tools.Controls.AddRange(new Control[] { add, remove, process });
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(12), ColumnCount = 1, RowCount = 3 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            layout.Controls.Add(tools, 0, 0);
            layout.Controls.Add(files, 0, 1);
            layout.Controls.Add(summary, 0, 2);
            Controls.Add(layout);

            add.Click += (s, e) => ImportFiles();
            remove.Click += (s, e) =>
            {
                foreach (var row in files.SelectedRows.Cast<DataGridViewRow>().ToArray())
                    files.Rows.Remove(row);
                UpdateActions();
            };
            process.Click += async (s, e) => await ProcessFilesAsync();
            files.SelectionChanged += (s, e) => UpdateActions();
            FormClosing += (s, e) => { if (busy) e.Cancel = true; };
            UpdateActions();
        }

        private void ImportFiles()
        {
            using (var dialog = new OpenFileDialog
            {
                Title = "导入 A8 报表", Filter = "Excel 工作簿 (*.xlsx)|*.xlsx", Multiselect = true
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                var existing = files.Rows.Cast<DataGridViewRow>().Select(row => (string)row.Tag).ToList();
                foreach (string path in dialog.FileNames.Except(existing, StringComparer.OrdinalIgnoreCase))
                {
                    var row = files.Rows[files.Rows.Add(Path.GetFileName(path), "待处理", "")];
                    row.Tag = path;
                    row.Cells[0].ToolTipText = path;
                }
                UpdateActions();
            }
        }

        private async Task ProcessFilesAsync()
        {
            using (var dialog = new FolderBrowserDialog { Description = "选择输出目录", ShowNewFolderButton = true })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                string folder = dialog.SelectedPath;
                busy = true;
                UpdateActions();
                try
                {
                    foreach (DataGridViewRow row in files.Rows)
                    {
                        string source = (string)row.Tag;
                        row.Cells[1].Value = "处理中";
                        SetResult(row, "");
                        try
                        {
                            string path = await Task.Run(() => A8TotalProcessor.SaveCopy(source, folder));
                            row.Cells[1].Value = "已另存";
                            SetResult(row, path);
                        }
                        catch (Exception ex)
                        {
                            row.Cells[1].Value = "失败";
                            SetResult(row, ex.Message);
                        }
                    }
                }
                finally
                {
                    busy = false;
                    UpdateActions();
                }
            }
        }

        private static void SetResult(DataGridViewRow row, string value)
        {
            row.Cells[2].Value = value;
            row.Cells[2].ToolTipText = value;
        }

        private void UpdateActions()
        {
            add.Enabled = !busy;
            remove.Enabled = !busy && files.SelectedRows.Count > 0;
            process.Enabled = !busy && files.Rows.Count > 0;
            int done = files.Rows.Cast<DataGridViewRow>().Count(r => Equals(r.Cells[1].Value, "已另存"));
            int failed = files.Rows.Cast<DataGridViewRow>().Count(r => Equals(r.Cells[1].Value, "失败"));
            summary.Text = string.Format("{0} 份报表    已另存 {1}    失败 {2}", files.Rows.Count, done, failed);
        }
    }
}
