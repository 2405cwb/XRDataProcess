using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Threading.Tasks;
using System.Text.RegularExpressions;
using System.Windows.Forms;

namespace XRDataProcess
{
    internal sealed class InertialIriDialog : Form
    {
        private readonly CheckBox export = new CheckBox { Text = "直接导出惯导加速度和国检 IRI 文件", AutoSize = true };
        private readonly TextBox source = new TextBox { ReadOnly = true, Dock = DockStyle.Fill };
        private readonly TextBox acceleration = new TextBox { ReadOnly = true };
        private readonly Label summary = new Label { AutoSize = true, Padding = new Padding(0, 5, 0, 5) };
        private readonly ProgressBar calculationProgress = new ProgressBar { Dock = DockStyle.Fill, Visible = false };
        private readonly DataGridView comparison = new DataGridView
        {
            Dock = DockStyle.Fill, ReadOnly = true, AllowUserToAddRows = false,
            AllowUserToDeleteRows = false, RowHeadersVisible = false,
            AutoSizeColumnsMode = DataGridViewAutoSizeColumnsMode.Fill,
            SelectionMode = DataGridViewSelectionMode.FullRowSelect
        };
        private readonly TextBox route = new TextBox { MaxLength = 4, CharacterCasing = CharacterCasing.Upper };
        private readonly TextBox county = new TextBox { MaxLength = 6 };
        private readonly TextBox start = new TextBox { Text = "0" };
        private readonly RadioButton up = new RadioButton { Text = "上行", AutoSize = true };
        private readonly RadioButton down = new RadioButton { Text = "下行", AutoSize = true };
        private readonly RadioButton left = new RadioButton { Text = "左轮", AutoSize = true };
        private readonly RadioButton right = new RadioButton { Text = "右轮", AutoSize = true };
        private readonly string preferencesPath;
        private readonly DateTimePicker time = new DateTimePicker
        {
            Format = DateTimePickerFormat.Custom,
            CustomFormat = "yyyy-MM-dd HH:mm:ss",
            ShowCheckBox = true,
            Checked = false
        };

        private bool ExportFromFile => export.Checked;
        public string DaqPath => source.Text;
        public string Route => route.Text.Trim();
        public string County => county.Text.Trim();
        public int StartMetres { get; private set; }
        public bool Descending => down.Checked;
        public bool RightWheel => right.Checked;
        public DateTime SurveyTime => time.Value;

        public InertialIriDialog() : this(Path.Combine(
            Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
            "夕睿光电", "内业数据处理软件", "inertial-iri-export.txt"))
        {
        }

        internal InertialIriDialog(string preferencesPath)
        {
            this.preferencesPath = preferencesPath;
            Text = "惯导IRI计算";
            StartPosition = FormStartPosition.CenterParent;
            FormBorderStyle = FormBorderStyle.Sizable;
            MinimizeBox = MaximizeBox = ShowInTaskbar = false;
            ClientSize = new Size(800, 640);
            MinimumSize = new Size(665, 535);

            var layout = new TableLayoutPanel { ColumnCount = 3, RowCount = 13, Padding = new Padding(12), Dock = DockStyle.Fill };
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            layout.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            for (int row = 0; row < 13; row++)
                layout.RowStyles.Add(row == 11 ? new RowStyle(SizeType.Percent, 100) : new RowStyle(SizeType.AutoSize));
            Controls.Add(layout);
            export.Text = "从文件计算与核验";
            layout.Controls.Add(export, 0, 0);
            layout.SetColumnSpan(export, 3);

            var browseDaq = new Button { Text = "浏览 DAQ…", AutoSize = true };
            var browseAcceleration = new Button { Text = "浏览 TXT…", AutoSize = true };
            layout.Controls.Add(browseDaq, 2, 1);
            layout.Controls.Add(browseAcceleration, 2, 2);
            AddField(layout, 1, "DAQ 文件", source);
            AddField(layout, 2, "加速度 TXT", acceleration);
            AddField(layout, 3, "路线编号", route);
            AddField(layout, 4, "县区代码", county);
            AddField(layout, 5, "起点桩号（km）", start);
            AddField(layout, 6, "行车方向", RadioGroup(up, down));
            AddField(layout, 7, "采集轮迹", RadioGroup(left, right));
            AddField(layout, 8, "检测时间", time);
            LoadPreferences();

            layout.Controls.Add(summary, 0, 9);
            layout.SetColumnSpan(summary, 3);
            layout.Controls.Add(calculationProgress, 0, 10);
            layout.SetColumnSpan(calculationProgress, 3);
            layout.Controls.Add(comparison, 0, 11);
            layout.SetColumnSpan(comparison, 3);
            comparison.Columns.Add("segment", "采集段号");
            comparison.Columns.Add("mile", "起点桩号 (km)");
            comparison.Columns.Add("daq", "DAQ 标定 IRI");
            comparison.Columns.Add("acceleration", "TXT 复算 IRI");
            comparison.Columns.Add("difference", "差值 (m/km)");
            comparison.Columns.Add("relative", "相对差");

            var buttons = new FlowLayoutPanel { AutoSize = true, FlowDirection = FlowDirection.RightToLeft, Dock = DockStyle.Fill };
            var cancel = new Button { Text = "关闭", DialogResult = DialogResult.Cancel };
            var run = new Button { Text = "计算", AutoSize = true };
            var clear = new Button { Text = "清除文件", AutoSize = true };
            buttons.Controls.Add(cancel);
            buttons.Controls.Add(run);
            buttons.Controls.Add(clear);
            layout.Controls.Add(buttons, 0, 12);
            layout.SetColumnSpan(buttons, 3);
            AcceptButton = run;
            CancelButton = cancel;

            Action refresh = () =>
            {
                foreach (Control control in layout.Controls)
                    if (layout.GetRow(control) >= 1 && layout.GetRow(control) <= 8) control.Enabled = ExportFromFile;
                clear.Enabled = ExportFromFile;
                run.Text = !ExportFromFile ? "计算工程" : acceleration.Text.Length == 0 ? "导出 DAQ 成果"
                    : source.Text.Length == 0 ? "复算 TXT" : "对比并导出复算 IRI";
            };
            export.CheckedChanged += (sender, args) => refresh();
            source.TextChanged += (sender, args) => refresh();
            acceleration.TextChanged += (sender, args) => refresh();
            browseDaq.Click += (sender, args) => Browse(false);
            browseAcceleration.Click += (sender, args) => Browse(true);
            clear.Click += (sender, args) => { source.Clear(); acceleration.Clear(); comparison.Rows.Clear(); summary.Text = ""; };
            run.Click += async (sender, args) =>
            {
                if (!ExportFromFile)
                {
                    DialogResult = DialogResult.OK;
                    return;
                }
                layout.Enabled = false;
                UseWaitCursor = true;
                try { await RunFileCalculation(); }
                catch (Exception ex)
                {
                    summary.Text = "计算失败";
                    MessageBox.Show(this, ex.Message, "计算失败");
                }
                finally
                {
                    calculationProgress.Visible = false;
                    UseWaitCursor = false;
                    layout.Enabled = true;
                }
            };
            FormClosing += (sender, args) => { if (UseWaitCursor) args.Cancel = true; };
            refresh();
        }

        private static Control RadioGroup(RadioButton first, RadioButton second)
        {
            var panel = new FlowLayoutPanel { AutoSize = true, WrapContents = false };
            panel.Controls.Add(first);
            panel.Controls.Add(second);
            return panel;
        }

        private void LoadPreferences()
        {
            try
            {
                if (!File.Exists(preferencesPath)) return;
                string[] values = File.ReadAllLines(preferencesPath);
                if (values.Length != 4) return;

                if (Regex.IsMatch(values[0], @"^[0-9]{6}$")) county.Text = values[0];
                up.Checked = values[1] == "A";
                down.Checked = values[1] == "B";
                left.Checked = values[2] == "L";
                right.Checked = values[2] == "R";
                if (DateTime.TryParseExact(values[3], "yyyyMMddHHmmss", CultureInfo.InvariantCulture,
                    DateTimeStyles.None, out DateTime date) && date >= time.MinDate && date <= time.MaxDate)
                {
                    time.Value = date;
                    time.Checked = true;
                }
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private void SavePreferences()
        {
            try
            {
                Directory.CreateDirectory(Path.GetDirectoryName(preferencesPath));
                File.WriteAllLines(preferencesPath, new[]
                {
                    County, Descending ? "B" : "A", RightWheel ? "R" : "L",
                    SurveyTime.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture)
                });
            }
            catch (IOException) { }
            catch (UnauthorizedAccessException) { }
        }

        private static void AddField(TableLayoutPanel layout, int row, string label, Control value)
        {
            layout.Controls.Add(new Label { Text = label, AutoSize = true, Anchor = AnchorStyles.Left }, 0, row);
            value.Dock = DockStyle.Fill;
            layout.Controls.Add(value, 1, row);
        }

        private void Browse(bool isAcceleration)
        {
            using (var dialog = new OpenFileDialog
            {
                Filter = isAcceleration ? "加速度文件 (*.txt)|*.txt" : "惯导数据 (*.daq)|*.daq",
                CheckFileExists = true
            })
            {
                if (dialog.ShowDialog(this) != DialogResult.OK) return;
                comparison.Rows.Clear();
                summary.Text = "";
                string name = Path.GetFileNameWithoutExtension(dialog.FileName);
                if (isAcceleration)
                {
                    acceleration.Text = dialog.FileName;
                    Match match = Regex.Match(name, @"^([A-Za-z][0-9]{3})([0-9]{6})([AB])[-_]a[-_]([0-9]+(?:\.[0-9]+)?)[-_]([0-9]{14})$",
                        RegexOptions.IgnoreCase);
                    if (!match.Success) return;
                    if (source.Text.Length == 0)
                    {
                        route.Text = match.Groups[1].Value;
                        county.Text = match.Groups[2].Value;
                        up.Checked = match.Groups[3].Value.ToUpperInvariant() == "A";
                        down.Checked = !up.Checked;
                        start.Text = match.Groups[4].Value;
                        SetSurveyTime(match.Groups[5].Value);
                    }
                    return;
                }

                source.Text = dialog.FileName;
                string[] fields = name.Split('_');
                if (fields.Length > 1 && Regex.IsMatch(fields[1], @"^[A-Za-z][0-9]{3}$")) route.Text = fields[1];
                if (!time.Checked && fields.Length > 4) SetSurveyTime(fields[3] + fields[4]);
            }
        }

        private void SetSurveyTime(string text)
        {
            if (DateTime.TryParseExact(text, "yyyyMMddHHmmss", CultureInfo.InvariantCulture,
                DateTimeStyles.None, out DateTime date) && date >= time.MinDate && date <= time.MaxDate)
            {
                time.Value = date;
                time.Checked = true;
            }
        }

        private async Task RunFileCalculation()
        {
            decimal km = 0;
            string error = !File.Exists(DaqPath) && !File.Exists(acceleration.Text) ? "请选择 DAQ 或加速度 TXT。"
                : !Regex.IsMatch(Route, @"^[A-Z][0-9]{3}$") ? "请输入四位路线编号。"
                : !Regex.IsMatch(County, @"^[0-9]{6}$") ? "请输入六位县区代码。"
                : !decimal.TryParse(start.Text.Trim(), NumberStyles.AllowDecimalPoint, CultureInfo.InvariantCulture, out km)
                    || km < 0 || km > int.MaxValue / 1000m || km * 1000 != decimal.Truncate(km * 1000)
                    ? "请输入有效的起点桩号，最多三位小数。"
                : !up.Checked && !down.Checked ? "请选择行车方向。"
                : !left.Checked && !right.Checked ? "请选择采集轮迹。"
                : !time.Checked ? "请填写检测时间。" : null;
            if (error != null)
            {
                MessageBox.Show(this, error, Text);
                return;
            }

            comparison.Rows.Clear();
            summary.Text = "";
            StartMetres = (int)(km * 1000);
            string daq = DaqPath;
            string txt = acceleration.Text;
            string routeCode = Route;
            string countyCode = County;
            int startMetres = StartMetres;
            bool descending = Descending;
            bool rightWheel = RightWheel;
            DateTime surveyTime = SurveyTime;
            if (txt.Length == 0)
            {
                string[] paths = SingleProject.InertialExportPaths(daq, routeCode, countyCode, startMetres, descending, surveyTime);
                if (!ConfirmOverwrite(paths)) return;
                SavePreferences();
                var progress = BeginCalculationProgress("读取 DAQ");
                var result = await Task.Run(() =>
                {
                    string[] pathsWritten = SingleProject.ExportInertialDaqWithProgress(
                        daq, routeCode, countyCode, startMetres, descending, rightWheel, surveyTime, null,
                        (value, stage) => progress.Report((value, stage)), out var calculated);
                    return (Path: pathsWritten[0], Comparison: calculated);
                });
                acceleration.Text = result.Path;
                calculationProgress.Visible = false;
                ShowComparison(result.Comparison, startMetres, descending, "加速度与国检 IRI 已导出");
            }
            else
            {
                string iri = SingleProject.InertialExportPaths(txt, routeCode, countyCode, startMetres, descending, surveyTime)[1];
                string output = Path.Combine(Path.GetDirectoryName(iri), "复算", Path.GetFileName(iri));
                if (!ConfirmOverwrite(new[] { output })) return;
                SavePreferences();
                var progress = BeginCalculationProgress("读取加速度 TXT");
                var result = await Task.Run(() =>
                {
                    var calculated = SingleProject.CompareInertialSourcesWithProgress(daq, txt, startMetres,
                        descending, rightWheel, (value, stage) => progress.Report((value, stage)));
                    progress.Report((95, "保存成果"));
                    Directory.CreateDirectory(Path.GetDirectoryName(output));
                    File.WriteAllLines(output, calculated.AccelerationReport);
                    return calculated;
                });
                calculationProgress.Visible = false;
                ShowComparison(result, startMetres, descending, "国检 IRI 已导出到复算目录");
            }
        }

        private IProgress<(int Value, string Stage)> BeginCalculationProgress(string stage)
        {
            calculationProgress.Value = 0;
            calculationProgress.Visible = true;
            summary.Text = stage + "　0%";
            return new Progress<(int Value, string Stage)>(update =>
            {
                if (!calculationProgress.Visible) return;
                calculationProgress.Value = update.Value;
                summary.Text = $"{update.Stage}　{update.Value}%";
            });
        }

        private bool ConfirmOverwrite(string[] paths)
        {
            foreach (string path in paths)
                if (File.Exists(path))
                    return MessageBox.Show(this, "同名成果已存在，是否覆盖？", Text, MessageBoxButtons.YesNo) == DialogResult.Yes;
            return true;
        }

        private void ShowComparison(SingleProject.InertialComparison result, int startMetres, bool descending, string status)
        {
            comparison.Rows.Clear();
            double[] daq = result.DaqIri ?? Array.Empty<double>();
            double[] txt = result.AccelerationIri;
            int over = 0;
            int onlyOne = 0;
            int compared = Math.Min(daq.Length, txt.Length);
            for (int i = 0; i < Math.Max(daq.Length, txt.Length); i++)
            {
                bool matched = i < compared;
                double difference = matched ? txt[i] - daq[i] : 0;
                double relative = matched && daq[i] > 0 ? Math.Abs(difference) / daq[i] : 0;
                bool noBaseline = matched && daq[i] <= 0 && difference != 0;
                bool exceeds = matched && (noBaseline || relative >= 0.05);
                if (exceeds) over++;
                if (!matched && daq.Length > 0) onlyOne++;
                int row = comparison.Rows.Add(i + 1, ((startMetres + (descending ? -1 : 1) * i * 10L) / 1000m).ToString("F3"),
                    i < daq.Length ? daq[i].ToString("F3") : "", i < txt.Length ? txt[i].ToString("F3") : "",
                    matched ? difference.ToString("+0.000;-0.000;0.000") : "",
                    noBaseline ? "基准为 0" : matched ? relative.ToString("P2") : "");
                if (exceeds || (!matched && daq.Length > 0))
                    comparison.Rows[row].DefaultCellStyle.BackColor = Color.MistyRose;
            }
            summary.Text = daq.Length == 0 ? $"{status}　TXT {txt.Length} 段"
                : $"{status}　对比 {compared} 段　≥5% 或基准为零 {over} 段　缺段 {onlyOne}";
        }
    }
}
