using Framework;
using Framework.Log;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms; // WebView2 
using Ookii.Dialogs.WinForms;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.InteropServices;
using System.Threading.Tasks; // 新增: IObjectForScripting
using System.Windows.Forms;
namespace XRDataProcess
{
    [System.Runtime.InteropServices.ComVisibleAttribute(true)]
    [ClassInterface(ClassInterfaceType.AutoDual)]  // 新增：暴露公共成员为 COM 接口，支持 JS 调用
    public partial class WinMap : Form
    {

        // Win32 API：设置透明样式
        private const int WS_EX_TRANSPARENT = 0x00000020;
        private const int GWL_EXSTYLE = -20;

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern int GetWindowLong(IntPtr hWnd, int nIndex);

        [System.Runtime.InteropServices.DllImport("user32.dll")]
        private static extern int SetWindowLong(IntPtr hWnd, int nIndex, int dwNewLong);

        private void SetPanelTransparent(Panel panel)
        {
            var style = GetWindowLong(panel.Handle, GWL_EXSTYLE);
            SetWindowLong(panel.Handle, GWL_EXSTYLE, style | WS_EX_TRANSPARENT);
        }



        public static double Lat = 30.541093;
        public static double Log = 114.360734;
        public static string MileStr = null;
        public static int _stopflag = 1;
        public static int _PointNum = 0;
        private int _PointCnt = 0;
        MyLogger log = new MyLogger(typeof(WinMap));
        public static int _PointMileNum = 0;
        private int _PointMileCnt = 0;
        /// <summary>外部通过pMap调用UpdateGPS</summary>
        private List<MyGPS> _GPS;
        public ProjectInfo _ProjInfo;
        public string _ProjPath;
        private List<MyGPS> _GPSMile;
        private double _curlat;
        private double _curlng;
        public WinMap(ProjectInfo prjinfo, string ppath)
        {
            InitializeComponent();
            _ProjInfo = prjinfo;
            _ProjPath = ppath;
            _GPS = new List<MyGPS>();
            _GPSMile = new List<MyGPS>();
            ReloadMatchedTrack();
            _stopflag = 1;
            button_ShowStart.BringToFront();
            //SetPanelTransparent(panel2);
           // BringAllButtonsToFront();
        }
        private void BringAllButtonsToFront()
        {
            foreach (Control ctrl in this.Controls)
            {
                if (ctrl is Button || ctrl is Label || ctrl is ComboBox) // 你想要的控件类型
                {
                    ctrl.BringToFront();
                }
            }
        }

        

      

      

        

        // 向 JavaScript 发送消息的 C# 方法
        public void SendMessageToJavaScript(string message)
        {
            if (webView2_map?.CoreWebView2 != null)
            {
                webView2_map.CoreWebView2.PostWebMessageAsString(message);
            }
        }
        public void SaveProgress(string str)
        {
            Console.WriteLine("SaveProgress 调用成功: " + str); 
        }

        /// <summary>
        /// 将当前工程的 GPS 轨迹打包成 JSON 格式的字符串返回给 JS
        /// </summary>
        public string GetTrajectoryJson()
        {
            if (_GPS == null || _GPS.Count == 0) return "[]";

            // 格式化为 JS 数组：[[lng, lat], [lng, lat], ...]
            var points = _GPS
                .Select(p => FormattableString.Invariant($"[{p._Long},{p._Lat}]"));

            return "[" + string.Join(",", points) + "]";
        }



        internal async Task RefreshMatchedTrackAsync()
        {
            try
            {
                bool showRoad = !button_ShowRoad.Enabled;
                bool showMile = !button_ShowMile.Enabled;
                ReloadMatchedTrack();
                var map = webView2_map.CoreWebView2;
                if (map == null || (!showRoad && !showMile)) return;
                await map.ExecuteScriptAsync(showRoad ? $"LoadNewProjectTrajectory({GetTrajectoryJson()});" : "ClearAll();");
                if (showMile && _PointMileNum >= 2 && !IsDisposed)
                    await map.ExecuteScriptAsync("ShowMile();");
            }
            catch (Exception ex)
            {
                log.Error("刷新匹配轨迹失败：" + ex);
            }
        }

        private void ReloadMatchedTrack()
        {
            _GPS.Clear();
            _GPSMile.Clear();
            _PointCnt = _PointMileCnt = 0;
            _PointNum = _PointMileNum = 0;
            try
            {
                _GPS.AddRange(ReadMatchedTrack(_ProjPath, _ProjInfo._EndDmi));
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
            {
                log.Error("读取匹配轨迹失败：" + ex);
                return;
            }
            _PointNum = _GPS.Count;
            if (_GPS.Count < 2) return;

            Lat = _GPS[0]._Lat;
            Log = _GPS[0]._Long;
            for (int index = 0; index < _GPS.Count; index++)
            {
                MyGPS point = _GPS[index];
                int mile = point.Station;
                string label;
                if (index == 0)
                    label = string.Format("起点 K{0}+{1:D3}", mile / 1000, mile % 1000);
                else if (index == _GPS.Count - 1)
                    label = string.Format("终点 K{0}+{1:D3}", mile / 1000, mile % 1000);
                else
                {
                    int previous = _GPS[index - 1].Station;
                    int kilometer = (previous + 500) / 1000 * 1000;
                    bool crossed = _ProjInfo._Direction > 0
                        ? previous < kilometer && mile >= kilometer
                        : previous > kilometer && mile <= kilometer;
                    if (!crossed) continue;
                    label = "K" + (kilometer / 1000).ToString();
                }
                _GPSMile.Add(new MyGPS { _Lat = point._Lat, _Long = point._Long, _Mile = label });
            }
            _PointMileNum = _GPSMile.Count;
        }

        internal static List<MyGPS> ReadMatchedTrack(string projectPath, int endDmi)
        {
            string path = Path.Combine(projectPath, "GPS2Mile.txt");
            var points = new List<MyGPS>();
            if (!File.Exists(path)) return points;
            foreach (string line in File.ReadLines(path))
            {
                string[] fields = line.Split((char[])null, StringSplitOptions.RemoveEmptyEntries);
                if (fields.Length != 6
                    || !double.TryParse(fields[1], NumberStyles.Float, CultureInfo.InvariantCulture, out double longitude)
                    || !double.TryParse(fields[2], NumberStyles.Float, CultureInfo.InvariantCulture, out double latitude)
                    || !double.TryParse(fields[4], NumberStyles.Float, CultureInfo.InvariantCulture, out double dmi)
                    || !int.TryParse(fields[5], NumberStyles.Integer, CultureInfo.InvariantCulture, out int mile)
                    || !(latitude >= -90 && latitude <= 90 && longitude >= -180 && longitude <= 180)
                    || (latitude == 0 && longitude == 0)
                    || !(dmi >= 0 && dmi <= (endDmi > 0 ? endDmi : double.MaxValue)))
                    continue;
                points.Add(new MyGPS { _Lat = latitude, _Long = longitude, Station = mile });
            }
            return points;
        }

        /// <summary>
        /// 地图API获取纬度接口函数
        /// </summary>
        /// <returns>解析的纬度</returns>
        public double GetLat()
        {
            if (_PointCnt < _GPS.Count)
            {
                Lat = _GPS[_PointCnt]._Lat;
                ++_PointCnt;
            }
            return (Lat);
        }
        /// <summary>
        /// 地图API获取经度接口函数
        /// </summary>
        /// <returns>解析的经度</returns>
        public double GetLog()
        {

            if (_PointCnt < _GPS.Count)
            {
                Log = _GPS[_PointCnt]._Long;
            }
            return (Log);
        }
        public double StopFlag()
        {
            return (_stopflag);
        }
        public int GPSPointNum()
        {
            return _PointNum;
        }
        public double GetMileLat()
        {
            if (_PointMileCnt < _PointMileNum)
            {
                Lat = _GPSMile[_PointMileCnt]._Lat;
            }
            return (Lat);
        }
        public double GetMileLog()
        {
            if (_PointMileCnt < _PointMileNum)
            {
                Log = _GPSMile[_PointMileCnt]._Long;
            }
            return (Log);
        }
        public string GetMileStr()
        {
            if (_PointMileCnt < _PointMileNum)
            {
                MileStr = _GPSMile[_PointMileCnt]._Mile;
                ++_PointMileCnt;
            }
            return (MileStr);
        }
        public int GetMilePointNum()
        {
            return _PointMileNum;
        }
        public void SetCurPoint(double lat, double lng)
        {
            _curlat = lat;
            _curlng = lng;
            textBox1.Text = string.Format("{0:0.0000000},{1:0.0000000}", _curlng, _curlat);
        }
        public class MyGPS
        {
            internal int Station;
            public double _UTC;//utc时间
            public double _Lat;//纬度
            public double _Long;//经度
            public string _Mile;//桩号
            public MyGPS()
            {
                _UTC = 0;
                _Lat = 0;
                _Long = 0;
                _Mile = null;
            }
        }
        private void timer_update_Tick(object sender, EventArgs e)
        {
            if (_PointCnt < _PointNum)
            {
                Lat = _GPS[_PointCnt]._Lat;
                Log = _GPS[_PointCnt]._Long;
                _PointCnt++;
            }
            else
            {
                timer_update.Stop();
                _stopflag = 0;
            }
        }
        //private void button_ShowRoad_Click(object sender, EventArgs e)
        //{
        //    this.Cursor = Cursors.WaitCursor;
        //     button_Clear.Enabled = true; // 根据需要调整按钮状态
        //     button_ShowRoad.Enabled = false;
        //    _PointCnt = 1;
        //    webView2_map.CoreWebView2.ExecuteScriptAsync("ShowRoad();");
        //    this.Cursor = Cursors.Default;
        //}

        private void button_ShowRoad_Click(object sender, EventArgs e)
        {
            ReloadMatchedTrack();
            if (_PointNum < 2)
            {
                MessageBox.Show(this, "暂无匹配轨迹，请先进行 GPS 桩号匹配。", "地图");
                return;
            }
            this.Cursor = Cursors.WaitCursor;
            button_Clear.Enabled = true;
            button_ShowRoad.Enabled = false;

            // 1. 拿到全量 JSON 数据
            string trajectoryData = GetTrajectoryJson();

            // 2. 将数据推给 JS，让 JS 瞬间完成渲染
            string script = $"LoadNewProjectTrajectory({trajectoryData});";
            webView2_map.CoreWebView2.ExecuteScriptAsync(script);

            this.Cursor = Cursors.Default;
        }
        private void button_ShowMile_Click(object sender, EventArgs e)
        {
            ReloadMatchedTrack();
            if (_PointMileNum < 2)
            {
                MessageBox.Show(this, "暂无匹配轨迹，请先进行 GPS 桩号匹配。", "地图");
                return;
            }
            this.Cursor = Cursors.WaitCursor;
             button_Clear.Enabled = true;
             button_ShowMile.Enabled = false;
            webView2_map.CoreWebView2.ExecuteScriptAsync("ShowMile();");
            this.Cursor = Cursors.Default;
        }
        private void button_Clear_Click(object sender, EventArgs e)
        {
            this.Cursor = Cursors.WaitCursor;
             button_ShowRoad.Enabled = true;
             button_ShowMile.Enabled = true;
            webView2_map.CoreWebView2.ExecuteScriptAsync("ClearAll();");
            this.Cursor = Cursors.Default;
        }
        private void button_add_Click(object sender, EventArgs e)
        {
            if (textBox2.Text == null || string.IsNullOrWhiteSpace(textBox2.Text))
            {
                MessageBox.Show("请输入标签内容！");
                return;
            }
            // 使用当前点击点或默认点添加标记
            string script = $"AddMark({_curlat}, {_curlng}, '{textBox2.Text.Replace("'", "\\'")}');";
            webView2_map.CoreWebView2.ExecuteScriptAsync(script);
        }
        private void button_delete_Click(object sender, EventArgs e)
        {
            if (textBox2.Text == null || string.IsNullOrWhiteSpace(textBox2.Text))
            {
                MessageBox.Show("请输入要删除的标签内容！");
                return;
            }
            string script = $"DeleteMark('{textBox2.Text.Replace("'", "\\'")}');";
            webView2_map.CoreWebView2.ExecuteScriptAsync(script);
        }
        private void button_ShowStart_Click(object sender, EventArgs e)
        {
            ReloadMatchedTrack();
            if (_PointMileNum < 2)
            {
                MessageBox.Show(this, "暂无匹配轨迹，请先进行 GPS 桩号匹配。", "地图");
                return;
            }
            string script = $"ShowStart({Lat}, {Log});";
            webView2_map.CoreWebView2.ExecuteScriptAsync(script);
        }
   

        private async Task InitializeWebView2Safely()
        {
            try
            {
                if (webView2_map.CoreWebView2 != null) return;


                // ✅ 替换为固定路径：WebView2 用户数据目录，避免在程序安装目录旁生成 *.exe.WebView2
                string appDataPath = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
                string userDataFolder = Path.Combine(   appDataPath, "夕睿光电", "内业数据处理软件", "WebView2");

                // 如果文件夹不存在，自动创建
                if (!Directory.Exists(userDataFolder))
                {
                    Directory.CreateDirectory(userDataFolder);
                }

                var environment = await CoreWebView2Environment.CreateAsync(null, userDataFolder, null);
                await webView2_map.EnsureCoreWebView2Async(environment);

            
               webView2_map.CoreWebView2.AddHostObjectToScript("external", this);

                // 加载地图页面
                // string str_url = Application.StartupPath + "\\Map\\BaiduMap.html";
                string str_url = Application.StartupPath + "\\Map\\tianditu\\tianditu.html";
                webView2_map.Source = new Uri(str_url);

                Console.WriteLine("WebView2 初始化成功");
            }
            catch (Exception ex)
            {
                log.Error($"WebView2初始化异常: {ex}");
            }
        }
        private async void WinMap_Shown(object sender, EventArgs e)
        {
            await InitializeWebView2Safely();
           
        }
        private string GetUniqueFilePath(string filePath)
        {
            if (!File.Exists(filePath))
                return filePath;

            string directory = Path.GetDirectoryName(filePath);
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
            string extension = Path.GetExtension(filePath);

            int count = 1;
            string newPath;
            do
            {
                string numberedName = string.Format("{0}_{1}{2}", fileNameWithoutExt, count++, extension);
                newPath = Path.Combine(directory, numberedName);
            } while (File.Exists(newPath));

            return newPath;
        }
        private string ShowImageFormatDialog()
        {
            Form form = null;
            ComboBox combo = null;
            Button btnOk = null;
            Button btnCancel = null;

            try
            {
                form = new Form
                {
                    Text = "选择图片格式",
                    Width = 280,
                    Height = 140,
                    FormBorderStyle = FormBorderStyle.FixedDialog,
                    StartPosition = FormStartPosition.CenterParent,
                    MaximizeBox = false,
                    MinimizeBox = false
                };

                combo = new ComboBox
                {
                    DropDownStyle = ComboBoxStyle.DropDownList,
                    Left = 20,
                    Top = 20,
                    Width = 220
                };
                combo.Items.AddRange(new object[] { "PNG", "JPEG", "BMP" });
                combo.SelectedIndex = 0;

                btnOk = new Button
                {
                    Text = "确定",
                    DialogResult = DialogResult.OK,
                    Left = 100,
                    Top = 60,
                    Width = 75
                };

                btnCancel = new Button
                {
                    Text = "取消",
                    DialogResult = DialogResult.Cancel,
                    Left = 180,
                    Top = 60,
                    Width = 75
                };

                form.Controls.Add(combo);
                form.Controls.Add(btnOk);
                form.Controls.Add(btnCancel);

                form.AcceptButton = btnOk;
                form.CancelButton = btnCancel;

                return form.ShowDialog(this) == DialogResult.OK ? combo.SelectedItem.ToString() : null;
            }
            finally
            {
                form?.Dispose();
                combo?.Dispose();
                btnOk?.Dispose();
                btnCancel?.Dispose();
            }
        }
        private async void button1_Click(object sender, EventArgs e)
        {
            VistaFolderBrowserDialog fd = null;
            try
            {
                fd = new VistaFolderBrowserDialog
                {
                    Description = "选择保存地图截图的文件夹",
                    ShowNewFolderButton = true
                };

                if (fd.ShowDialog(this) != DialogResult.OK || string.IsNullOrEmpty(fd.SelectedPath))
                    return;

                string selectedFormat = ShowImageFormatDialog();
                if (string.IsNullOrEmpty(selectedFormat))
                    return;

                string extension = selectedFormat.ToLower();

                //获取工程文件名称
                string projectName = Path.GetFileName(_ProjInfo._PrjPath);


                string fileName = projectName+"_MapImage." + extension;
                string savePath = Path.Combine(fd.SelectedPath, fileName);
                savePath = GetUniqueFilePath(savePath); // 防重名

                this.Cursor = Cursors.WaitCursor;

                // 格式映射
                CoreWebView2CapturePreviewImageFormat imageFormat;
                if (selectedFormat == "PNG")
                    imageFormat = CoreWebView2CapturePreviewImageFormat.Png;
                else if (selectedFormat == "JPEG")
                    imageFormat = CoreWebView2CapturePreviewImageFormat.Jpeg;
                else
                    imageFormat = CoreWebView2CapturePreviewImageFormat.Png;

                // 关键：使用 Stream 重载（兼容旧版）
                using (FileStream fs = new FileStream(savePath, FileMode.Create, FileAccess.Write))
                {
                    await webView2_map.CoreWebView2.CapturePreviewAsync(imageFormat, fs);
                }

                MessageBox.Show("地图截图已保存：\n" + savePath, "保存成功",
                    MessageBoxButtons.OK, MessageBoxIcon.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show("保存失败：" + ex.Message, "错误",
                    MessageBoxButtons.OK, MessageBoxIcon.Error);
                if (log != null)
                    log.Error("地图截图保存失败", ex);
            }
            finally
            {
                this.Cursor = Cursors.Default;
                if (fd != null)
                    fd.Dispose();
            }
        }
    }
}
