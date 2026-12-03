using System;
using System.Drawing;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using DevExpress.XtraBars;

namespace XRDataProcess
{
    public partial class MainForm
    {
        private void LbiTrackButtonClick(object sender, ItemClickEventArgs e)
        {
            using (var dialog = new LbiTrackDialog())
                dialog.ShowDialog(this);
        }
    }

    internal sealed class LbiTrackDialog : Form
    {
        private readonly GpsDiagnosticMap map = new GpsDiagnosticMap { Dock = DockStyle.Fill };
        private readonly GpsDiagnosticPlot plot = new GpsDiagnosticPlot { Dock = DockStyle.Fill };
        private readonly Label fileSummary = new Label { Dock = DockStyle.Fill, AutoEllipsis = true, TextAlign = ContentAlignment.MiddleLeft };
        private readonly Label pointSummary = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleLeft };
        private readonly TabControl views = new TabControl { Dock = DockStyle.Fill };
        private readonly Button open = new Button { AutoSize = true, Text = "打开 LBI 文件" };
        private GpsDiagnosticTrack currentTrack;
        private string lastDirectory;

        public LbiTrackDialog()
        {
            Text = "LBI 轨迹查看";
            StartPosition = FormStartPosition.CenterParent;
            Size = new Size(1120, 760);
            MinimumSize = new Size(680, 460);
            Font = new Font("Microsoft YaHei UI", 9F);

            var layout = new TableLayoutPanel { Dock = DockStyle.Fill, ColumnCount = 1, RowCount = 4, Padding = new Padding(8) };
            layout.RowStyles.Add(new RowStyle(SizeType.AutoSize));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 26));
            layout.RowStyles.Add(new RowStyle(SizeType.Percent, 100));
            layout.RowStyles.Add(new RowStyle(SizeType.Absolute, 28));
            var tools = new FlowLayoutPanel { Dock = DockStyle.Fill, AutoSize = true, WrapContents = false };
            var fit = new Button { AutoSize = true, Text = "全图" };
            tools.Controls.Add(open);
            tools.Controls.Add(fit);
            var online = new TabPage("天地图");
            online.Controls.Add(map);
            var offline = new TabPage("离线轨迹");
            offline.Controls.Add(plot);
            views.TabPages.Add(online);
            views.TabPages.Add(offline);
            layout.Controls.Add(tools, 0, 0);
            layout.Controls.Add(fileSummary, 0, 1);
            layout.Controls.Add(views, 0, 2);
            layout.Controls.Add(pointSummary, 0, 3);
            Controls.Add(layout);

            Shown += async (_, e) => await map.OpenAsync();
            open.Click += async (_, e) => await OpenFileAsync();
            fit.Click += (_, e) =>
            {
                if (views.SelectedTab == online) map.Fit();
                else plot.Fit();
            };
            views.SelectedIndexChanged += (_, e) => { if (views.SelectedTab == offline) plot.Fit(); };
            map.PointSelected += (_, point) => ShowPoint(point);
            plot.PointSelected += (_, point) => ShowPoint(point);
        }

        private async Task OpenFileAsync()
        {
            using (var picker = new OpenFileDialog
            {
                Title = "打开 LBI 文件",
                Filter = "LBI 数据文件 (*.txt;*.csv)|*.txt;*.csv|所有文件 (*.*)|*.*",
                InitialDirectory = lastDirectory,
                CheckFileExists = true
            })
            {
                if (picker.ShowDialog(this) != DialogResult.OK) return;
                string path = picker.FileName;
                open.Enabled = false;
                try
                {
                    var track = await Task.Run(() => LbiTrackReader.Read(path));
                    if (IsDisposed) return;
                    currentTrack = track;
                    lastDirectory = Path.GetDirectoryName(path);
                    var tracks = new[] { track };
                    map.Locate(null);
                    map.SetTracks(tracks);
                    map.Fit();
                    plot.Locate(null);
                    plot.SetTracks(tracks, 0);
                    int skipped = track.RecordCount - track.Points.Count;
                    string warning = skipped == 0 ? "" : $"    跳过无效记录 {skipped:N0} 条";
                    if (track.Issues.Count > 0) warning += $"    坐标跳变 {track.Issues.Count:N0} 处";
                    fileSummary.Text = $"有效点 {track.Points.Count:N0}    桩号 {track.Start.Mile:0.000} → {track.End.Mile:0.000} km{warning}    {track.Name}";
                    pointSummary.Text = track.Issues.FirstOrDefault()?.Detail ?? "";
                }
                catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException)
                {
                    if (!IsDisposed)
                        MessageBox.Show(this, ex.Message, Text, MessageBoxButtons.OK, MessageBoxIcon.Warning);
                }
                finally
                {
                    if (!IsDisposed) open.Enabled = true;
                }
            }
        }

        private void ShowPoint(GpsDiagnosticPoint point)
        {
            var jump = currentTrack?.Issues.Find(issue => issue.Point == point || issue.End == point);
            pointSummary.Text = jump?.Detail ??
                $"桩号 {point.Mile:0.000} km    经度 {point.Lon:F6}    纬度 {point.Lat:F6}    第 {point.Line} 行";
        }
    }

    internal static class LbiTrackReader
    {
        internal static GpsDiagnosticTrack Read(string path)
        {
            try { return Read(path, new UTF8Encoding(false, true)); }
            catch (DecoderFallbackException) { return Read(path, Encoding.GetEncoding(936)); }
        }

        private static GpsDiagnosticTrack Read(string path, Encoding encoding)
        {
            var track = new GpsDiagnosticTrack { Name = Path.GetFileName(path), DisplayColor = Color.RoyalBlue };
            using (var reader = new StreamReader(path, encoding))
            {
                string header = reader.ReadLine() ?? "";
                char separator = header.Contains('\t') ? '\t' : ',';
                string[] columns = header.Split(separator).Select(Cell).ToArray();
                int station = Array.FindIndex(columns, name => name.Contains("桩号") && name != "桩号核对");
                int longitude = Array.FindIndex(columns, name => name.StartsWith("经度", StringComparison.Ordinal) || name.Equals("X", StringComparison.OrdinalIgnoreCase));
                int latitude = Array.FindIndex(columns, name => name.StartsWith("纬度", StringComparison.Ordinal) || name.Equals("Y", StringComparison.OrdinalIgnoreCase));
                int quality = Array.IndexOf(columns, "有效性");
                if (station < 0 || longitude < 0 || latitude < 0)
                    throw new IOException("LBI 文件缺少桩号、经度或纬度列。");

                bool stationInMeters = columns[longitude].Equals("X", StringComparison.OrdinalIgnoreCase) &&
                    columns[station].IndexOf("km", StringComparison.OrdinalIgnoreCase) < 0;
                int lastColumn = Math.Max(station, Math.Max(longitude, latitude));
                bool gap = false;
                GpsDiagnosticPoint previous = null;
                int lineNumber = 1;
                string line;
                while ((line = reader.ReadLine()) != null)
                {
                    lineNumber++;
                    if (string.IsNullOrWhiteSpace(line)) continue;
                    track.RecordCount++;
                    string[] row = line.Split(separator);
                    if (row.Length <= lastColumn ||
                        !Number(row[station], out double mile) ||
                        !Number(row[longitude], out double lon) || Math.Abs(lon) > 180 ||
                        !Number(row[latitude], out double lat) || Math.Abs(lat) > 90 ||
                        (lon == 0 && lat == 0) ||
                        (quality >= 0 && quality < row.Length && Cell(row[quality]).Equals("V", StringComparison.OrdinalIgnoreCase)))
                    {
                        gap = true;
                        continue;
                    }
                    var point = new GpsDiagnosticPoint
                    {
                        Lon = lon, Lat = lat, Mile = stationInMeters ? mile / 1000 : mile,
                        HasTime = false, Line = lineNumber, BreakBefore = gap
                    };
                    if (!gap && previous != null)
                    {
                        double distance = SingleProject.CalculateHaversineDistance(previous.Lat, previous.Lon, point.Lat, point.Lon);
                        double stationDelta = Math.Abs(point.Mile.Value - previous.Mile.Value) * 1000;
                        // 允许正常采样误差及较疏的桩号间距，只断开明显失配的相邻点。
                        if (distance > Math.Max(200, stationDelta * 5))
                        {
                            point.BreakBefore = true;
                            track.Issues.Add(new GpsDiagnosticIssue
                            {
                                Point = previous,
                                End = point,
                                Detail = $"坐标跳变    {previous.Mile:0.000} → {point.Mile:0.000} km    直线距离 {distance / 1000:N2} km    第 {previous.Line}–{point.Line} 行"
                            });
                        }
                    }
                    track.Points.Add(point);
                    previous = point;
                    gap = false;
                }
            }
            if (track.Points.Count == 0) throw new IOException("LBI 文件没有有效轨迹点。");
            return track;
        }

        private static string Cell(string value) => value.Trim().Trim('"').Trim();

        private static bool Number(string value, out double number) =>
            double.TryParse(Cell(value), NumberStyles.Float, CultureInfo.InvariantCulture, out number) &&
            !double.IsNaN(number) && !double.IsInfinity(number);
    }
}
