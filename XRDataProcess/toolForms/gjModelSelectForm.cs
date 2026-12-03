using DevExpress.XtraEditors;
using Farmework.Other.enumTools;
using Framework.Other;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace XRDataProcess.toolForms
{

    
    public partial class gjModelSelectForm : DevExpress.XtraEditors.XtraForm
    {
        XRSetting _Setting = XRSetting.GetInstance();
        private readonly Dictionary<string, CheckEdit> outputChecks = new Dictionary<string, CheckEdit>();
        private TableLayoutPanel outputLayout;
        private readonly ToolTip outputTips = new ToolTip();
        public HashSet<string> SelectedOutputs { get; private set; }
        public bool UsesOutputSelection { get; private set; }
        public gjModelSelectForm()
        {
            this.StartPosition = FormStartPosition.CenterParent;
            InitializeComponent();
            BuildOutputOptions();
        }

        private void simpleButton1_Click(object sender, EventArgs e)
        {
            hnEnumTools.CityModelItem mode;
            if (!Enum.TryParse(comboBoxEdit1.Text, out mode)) return;
            SelectedOutputs = new HashSet<string>(outputChecks.Where(p => p.Value.Visible && p.Value.Checked).Select(p => p.Key));
            UsesOutputSelection = mode == hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程
                || mode == hnEnumTools.CityModelItem.河南省单位一农村路定制
                || mode == hnEnumTools.CityModelItem.农养国省道路况检测数据提交格式_2026年;
            if (UsesOutputSelection && SelectedOutputs.Count == 0)
            {
                XtraMessageBox.Show(this, "请至少选择一项输出内容。", "国检转换");
                return;
            }
            try { SavePreferences(XRSetting.OpenGjExportPreferences(), mode); }
            catch (Exception)
            {
                XtraMessageBox.Show(this, "无法保存国检转换设置。本次导出将继续。", "国检转换");
            }
            _Setting.gjStandardNew = mode;
            this.DialogResult = DialogResult.OK;
           
            this.Close();
        }

        private void BuildOutputOptions()
        {
            Text = "国检转换 - 输出设置";
            AutoScaleMode = AutoScaleMode.None;
            Font = new Font("Microsoft YaHei UI", 10F);
            BackColor = Color.White;
            ClientSize = new Size(840, 460);
            MinimumSize = Size;
            MaximizeBox = false;
            int line = Math.Max(36, Font.Height + 16);
            var inputs = new TableLayoutPanel { Dock = DockStyle.Top, Height = line * 2 + 22, ColumnCount = 2, RowCount = 2, Padding = new Padding(20, 12, 20, 8), BackColor = Color.FromArgb(237, 244, 246) };
            inputs.ColumnStyles.Add(new ColumnStyle(SizeType.AutoSize));
            inputs.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100));
            for (int row = 0; row < 2; row++) inputs.RowStyles.Add(new RowStyle(SizeType.Percent, 50F));
            Controls.Remove(labelControl1); Controls.Remove(comboBoxEdit1);
            labelControl1.Dock = DockStyle.Fill; labelControl1.AutoSizeMode = LabelAutoSizeMode.Default;
            labelControl1.MinimumSize = new Size(TextRenderer.MeasureText(labelControl1.Text, Font).Width + 16, 0);
            comboBoxEdit1.Dock = DockStyle.Fill;
            comboBoxEdit1.Properties.Appearance.Font = Font;
            labelControl1.Appearance.Font = Font;
            inputs.Controls.Add(labelControl1, 0, 0); inputs.Controls.Add(comboBoxEdit1, 1, 0);
            var segmentLabel = new Label { Text = "分段依据", AutoSize = true, Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
            inputs.Controls.Add(segmentLabel, 0, 1);
            var segmentValue = new Label
            {
                Name = "segmentationBasis", Text = "国检规定区间",
                Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft
            };
            inputs.Controls.Add(segmentValue, 1, 1);
            Controls.Add(inputs);
            comboBoxEdit1.Properties.TextEditStyle = DevExpress.XtraEditors.Controls.TextEditStyles.DisableTextEditor;
            var group = new GroupControl { Text = "输出内容", Dock = DockStyle.Fill };
            group.AppearanceCaption.Font = Font;
            var body = new Panel { Dock = DockStyle.Fill, Padding = new Padding(20, 4, 20, 8) }; body.Controls.Add(group);
            outputLayout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 3, RowCount = 3, Padding = new Padding(12) };
            for (int i = 0; i < 3; i++) outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 33.333F));
            for (int i = 0; i < 3; i++) outputLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 33.333F));
            string[] keys = { "DR", "IRI", "RD", "PB", "MPD", "LBIFile", "RIFile", "RDFile", "TTFile" };
            string[] labels = { "DR（病害）", "IRI（平整度）", "RD（车辙）", "PB（跳车）", "MPD（构造深度）", "LBIFile（空间定位）", "RIFile（纵断面高程）", "RDFile（原始横断面）", "TTFile（纹理高程）" };
            for (int i = 0; i < keys.Length; i++)
            {
                var box = new CheckEdit { Text = labels[i], Checked = true, Dock = DockStyle.Fill };
                box.Properties.Appearance.Font = Font;
                outputChecks.Add(keys[i], box);
                outputTips.SetToolTip(box, "仅加载并生成勾选的成果；未勾选项不检查其专属数据，也不创建对应目录。");
                outputLayout.Controls.Add(box, i % 3, i / 3);
            }
            group.Controls.Add(outputLayout);
            Controls.Add(body);
            Controls.Remove(simpleButton1); Controls.Remove(simpleButton2);
            var commands = new FlowLayoutPanel { Dock = DockStyle.Bottom, Height = line + 16, FlowDirection = FlowDirection.RightToLeft, Padding = new Padding(16, 6, 16, 6) };
            simpleButton1.Size = simpleButton2.Size = new Size(Math.Max(110, Font.Height * 6), line);
            simpleButton1.Appearance.Font = simpleButton2.Appearance.Font = Font;
            commands.Controls.Add(simpleButton2); commands.Controls.Add(simpleButton1); Controls.Add(commands);
            Controls.SetChildIndex(body, 0); Controls.SetChildIndex(inputs, 1); Controls.SetChildIndex(commands, 2);
            simpleButton1.Text = "开始导出";
            AcceptButton = simpleButton1;
            CancelButton = simpleButton2;
            comboBoxEdit1.SelectedIndexChanged += (s, e) => RefreshOutputOptions();
            Disposed += (s, e) => { outputTips.Dispose(); foreach (var box in outputChecks.Values) box.Dispose(); };
        }

        private void RefreshOutputOptions()
        {
            bool standard = comboBoxEdit1.Text == hnEnumTools.CityModelItem.公路路面技术状况自动化检测规程.ToString()
                || comboBoxEdit1.Text == hnEnumTools.CityModelItem.河南省单位一农村路定制.ToString();
            bool national = comboBoxEdit1.Text == hnEnumTools.CityModelItem.农养国省道路况检测数据提交格式_2026年.ToString();
            bool rural = _Setting.ParmStyle == StandardParmType.RuralRoadlowLevel;
            outputLayout.SuspendLayout();
            outputLayout.Controls.Clear();
            outputLayout.ColumnCount = rural || national ? 2 : 3;
            outputLayout.RowCount = rural || national ? 2 : 3;
            outputLayout.ColumnStyles.Clear();
            outputLayout.RowStyles.Clear();
            for (int i = 0; i < outputLayout.ColumnCount; i++)
                outputLayout.ColumnStyles.Add(new ColumnStyle(SizeType.Percent, 100F / outputLayout.ColumnCount));
            for (int i = 0; i < outputLayout.RowCount; i++)
                outputLayout.RowStyles.Add(new RowStyle(SizeType.Percent, 100F / outputLayout.RowCount));
            int index = 0;
            foreach (var pair in outputChecks)
            {
                bool available = standard ? (!rural || new[] { "DR", "IRI", "LBIFile", "RIFile" }.Contains(pair.Key))
                    : national && new[] { "IRI", "RD", "PB", "LBIFile" }.Contains(pair.Key);
                pair.Value.Visible = available;
                if (available)
                {
                    outputLayout.Controls.Add(pair.Value, index % outputLayout.ColumnCount, index / outputLayout.ColumnCount);
                    index++;
                }
            }
            outputChecks["LBIFile"].Text = national ? "GPS（空间定位）" : "LBIFile（空间定位）";
            outputChecks["RD"].Text = national ? "RDFile（车辙结果）" : "RD（车辙）";
            outputChecks["PB"].Text = national ? "BUMP（跳车）" : "PB（跳车）";
            outputLayout.Parent.Visible = standard || national;
            outputLayout.ResumeLayout();
        }

        private void simpleButton2_Click(object sender, EventArgs e)
        {
            this.DialogResult = DialogResult.Cancel;
        }

        private void SavePreferences(IniFiles preferences, hnEnumTools.CityModelItem mode)
        {
            string uncheckedOutputs = string.Join(",", outputChecks.Where(pair => !pair.Value.Checked).Select(pair => pair.Key));
            string value = string.Join("|", ((int)mode).ToString(), "0", uncheckedOutputs);
            preferences.WriteString("GjExport", _Setting.ParmStyle.ToString(), value);
        }

        private void RestorePreferences(IniFiles preferences)
        {
            string[] value = preferences.ReadString("GjExport", _Setting.ParmStyle.ToString(), "").Split('|');
            int mode;
            if (value.Length != 3 || !int.TryParse(value[0], out mode) || (value[1] != "0" && value[1] != "1"))
                return;

            int index = comboBoxEdit1.Properties.Items.IndexOf(((hnEnumTools.CityModelItem)mode).ToString());
            if (index < 0) return;

            comboBoxEdit1.SelectedIndex = index;
            var uncheckedOutputs = new HashSet<string>(value[2].Split(','));
            foreach (var pair in outputChecks)
                pair.Value.Checked = !uncheckedOutputs.Contains(pair.Key);
        }

        private void gjModelSelectForm_Load(object sender, EventArgs e)
        {
            this.comboBoxEdit1.Properties.Items.Clear();
            this.comboBoxEdit1.Properties.Items.Add("公路路面技术状况自动化检测规程"); 
            //this.comboBoxEdit1.Properties.Items.Add("交通部2024规范");
            if (_Setting.ParmStyle == StandardParmType.RuralRoadlowLevel)
                this.comboBoxEdit1.Properties.Items.Add("河南省单位一农村路定制");
            if (_Setting.ParmStyle != StandardParmType.RuralRoadlowLevel)
                this.comboBoxEdit1.Properties.Items.Add("农养国省道路况检测数据提交格式_2026年");
             // this.comboBoxEdit1.Properties.Items.Add("湖南省单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("重庆市单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("甘肃省单位一定制");
             // this.comboBoxEdit1.Properties.Items.Add("河北省单位一定制");
             // this.comboBoxEdit1.Properties.Items.Add("河北省单位二定制"); 
             //this.comboBoxEdit1.Properties.Items.Add("安徽省单位一定制");
             //this.comboBoxEdit1.Properties.Items.Add("广东省单位一定制");
            for (int i = 0; i < this.comboBoxEdit1.Properties.Items.Count; i++)
            {
                string curStr = this.comboBoxEdit1.Properties.Items[i].ToString();
                if (curStr == _Setting.gjStandardNew.ToString())
                {
                    this.comboBoxEdit1.SelectedIndex = i;
                    break;
                }
            }
            if (comboBoxEdit1.SelectedIndex < 0) comboBoxEdit1.SelectedIndex = 0;
            try { RestorePreferences(XRSetting.OpenGjExportPreferences()); }
            catch (Exception ex) { System.Diagnostics.Debug.WriteLine("读取国检转换设置失败：" + ex.Message); }
            RefreshOutputOptions();
        }
    }
}
