using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeRepairTool
{
    public sealed class MainForm : Form
    {
        private readonly Button start = new Button { Text = "开始检测并修复", AutoSize = true };
        private readonly Button export = new Button { Text = "导出结果", AutoSize = true, Enabled = false };
        private readonly Label status = new Label { Text = "请先保存文件并关闭 Excel 和 WPS。", AutoSize = true, MaximumSize = new Size(770, 0) };
        private readonly Button chooseTemplate = new Button { Text = "选择报表模板…", AutoSize = true };
        private string templatePath = "";
        private readonly DataGridView grid = new DataGridView();
        private readonly Dictionary<string, int> rows = new Dictionary<string, int>();
        private readonly StringBuilder log = new StringBuilder();
        private bool busy;

        public MainForm()
        {
            Text = "报表环境检测修复工具";
            Font = new Font("Microsoft YaHei UI", 10);
            ClientSize = new Size(820, 460); MinimumSize = new Size(700, 440);
            AutoScaleMode = AutoScaleMode.Dpi; StartPosition = FormStartPosition.CenterScreen;
            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, Padding = new Padding(16), ColumnCount = 1, RowCount = 4 };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            var target = new Label { Text = "检测对象：" + (Environment.Is64BitProcess ? "64 位" : "32 位") + "内业软件    当前用户：" + Environment.UserName,
                AutoSize = true, Margin = new Padding(0, 0, 0, 12) };
            layout.Controls.Add(target);
            status.Margin = new Padding(0, 0, 0, 12); layout.Controls.Add(status);
            grid.Dock = DockStyle.Fill; grid.ReadOnly = true; grid.AllowUserToAddRows = false;
            grid.AllowUserToDeleteRows = false; grid.RowHeadersVisible = false; grid.AllowUserToResizeRows = false;
            grid.BackgroundColor = Color.White; grid.BorderStyle = BorderStyle.FixedSingle;
            grid.AutoSizeRowsMode = DataGridViewAutoSizeRowsMode.AllCells;
            grid.DefaultCellStyle.WrapMode = DataGridViewTriState.True;
            grid.DefaultCellStyle.Padding = new Padding(5); grid.ColumnHeadersHeightSizeMode = DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "检查项目", Width = 130, SortMode = DataGridViewColumnSortMode.NotSortable });
            grid.Columns.Add(new DataGridViewTextBoxColumn { HeaderText = "结果", AutoSizeMode = DataGridViewAutoSizeColumnMode.Fill, SortMode = DataGridViewColumnSortMode.NotSortable });
            layout.Controls.Add(grid);
            var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.LeftToRight, Dock = DockStyle.Fill, Margin = new Padding(0, 12, 0, 0) };
            start.Padding = new Padding(9, 5, 9, 5); export.Padding = new Padding(9, 5, 9, 5);
            buttons.Controls.Add(start); buttons.Controls.Add(chooseTemplate); buttons.Controls.Add(export); layout.Controls.Add(buttons); Controls.Add(layout);
            start.Click += async delegate { await StartCheck(); };
            chooseTemplate.Click += delegate
            {
                using (var dialog = new OpenFileDialog { Title = "选择报表模板", Filter = "Excel 工作簿|*.xlsx", FileName = templatePath })
                    if (dialog.ShowDialog(this) == DialogResult.OK)
                    {
                        templatePath = dialog.FileName;
                        status.Text = "报表模板：" + Path.GetFileName(templatePath);
                    }
            };
            export.Click += delegate { ExportLog(); };
            FormClosing += delegate(object sender, FormClosingEventArgs e) {
                if (busy) { e.Cancel = true; MessageBox.Show(this, "检测修复正在进行，请等待完成。", Text, MessageBoxButtons.OK, MessageBoxIcon.Information); }
            };
        }
        private void LogDetail(string name, string message)
        {
            if (InvokeRequired) { Invoke(new Action<string, string>(LogDetail), name, message); return; }
            log.AppendLine(DateTime.Now.ToString("HH:mm:ss") + " [" + name + "] " + message);
        }
        private void Report(string name, string message)
        {
            if (InvokeRequired) { Invoke(new Action<string, string>(Report), name, message); return; }
            LogDetail(name, message);
            int row;
            if (!rows.TryGetValue(name, out row)) { row = grid.Rows.Add(name, message); rows.Add(name, row); }
            else grid.Rows[row].Cells[1].Value = message;
        }
        private async Task StartCheck()
        {
            busy = true; start.Enabled = false; chooseTemplate.Enabled = false; export.Enabled = false;
            rows.Clear(); grid.Rows.Clear(); log.Clear(); status.Text = "正在检测，请稍候……";
            log.AppendLine("报表环境检测修复工具 1.9 | " + DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));
            log.AppendLine("位数：" + (Environment.Is64BitProcess ? "64" : "32"));
            try
            {
                var outcome = await Task.Run(() => {
                    if (!string.IsNullOrWhiteSpace(templatePath)) LogDetail("报表模板路径", templatePath);
                    var platform = new WindowsPlatform(templatePath);
                    var info = platform.Inspect();
                    Report("Office 安装", info.Installs.Count == 0 ? "未找到 Microsoft Excel" : "找到 " + info.Installs.Count + " 个 Excel 安装位置");
                    foreach (var install in info.Installs) Report("Excel 位置", install.Path + "（" + install.Version + "）");
                    Report("用户调用路径", string.IsNullOrEmpty(info.UserCommand) ? "无覆盖记录" : info.UserCommand);
                    Report("系统调用路径", string.IsNullOrEmpty(info.MachineCommand) ? "未注册" : info.MachineCommand);
                    Report("实际调用路径", string.IsNullOrEmpty(info.EffectiveCommand) ? "未注册" : info.EffectiveCommand);
                    Report("Office 激活", "正在读取授权状态");
                    try { LicenseInspector.Check(info); }
                    catch { info.License = LicenseState.Unknown; info.LicenseNote = "无法自动确认授权，请在 Excel“文件 → 账户”中核实"; }
                    Report("Office 激活", info.LicenseNote);
                    string backupDir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XRDataProcess", "OfficeRepair", "Backups");
                    var result = new RepairService(platform).Run(info, backupDir, Report, LogDetail);
                    Report("判断分支", result.RuleId);
                    if (!string.IsNullOrEmpty(result.Backup) && File.Exists(result.Backup))
                        Report("备份文件", result.Backup +
                            (result.AdditionalBackups.Count == 0 ? "" : Environment.NewLine + string.Join(Environment.NewLine, result.AdditionalBackups)));
                    Report("处理结果", result.Message);
                    return result;
                });
                status.Text = outcome.Message;
            }
            catch (Exception ex) { Report("处理结果", ex.Message); status.Text = "检测未完成，请导出结果交给技术人员。"; }
            finally
            {
                busy = false; start.Enabled = true; chooseTemplate.Enabled = true; export.Enabled = true;
                // 自动保存诊断记录，售后无需手动复制命令或整理返回文本。
                try
                {
                    string folder = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "XRDataProcess", "OfficeRepair", "Logs");
                    Directory.CreateDirectory(folder);
                    File.WriteAllText(Path.Combine(folder, "check-" + DateTime.Now.ToString("yyyyMMdd-HHmmss") + "-" + Guid.NewGuid().ToString("N").Substring(0, 6) + ".txt"), log.ToString(), Encoding.UTF8);
                }
                catch { /* 保存日志失败不改变实际检测/修复结论，仍可使用“导出结果”。 */ }
            }
        }
        private void ExportLog()
        {
            using (var dialog = new SaveFileDialog { Filter = "文本文件|*.txt", FileName = "报表环境检测结果.txt" })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                try { File.WriteAllText(dialog.FileName, log.ToString(), Encoding.UTF8); }
                catch (Exception ex) { MessageBox.Show(this, "导出失败：" + ex.Message, Text); }
            }
        }
    }
}
