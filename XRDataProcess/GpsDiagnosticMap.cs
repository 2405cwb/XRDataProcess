using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows.Forms;
using Microsoft.Web.WebView2.Core;
using Microsoft.Web.WebView2.WinForms;
using Newtonsoft.Json;
using Newtonsoft.Json.Linq;

namespace XRDataProcess
{
    internal sealed class GpsDiagnosticMap : UserControl
    {
        private const string PageUrl = "https://gps-diagnostics.invalid/";
        private readonly Label state = new Label { Dock = DockStyle.Fill, TextAlign = ContentAlignment.MiddleCenter };
        private WebView2 browser;
        private List<GpsCoverageMark> marks;
        private GpsDiagnosticTrack active;
        private IList<GpsDiagnosticTrack> tracks = Array.Empty<GpsDiagnosticTrack>();
        private GpsDiagnosticPoint selection;
        private bool ready, attempted, fitRequested;
        public event Action<GpsDiagnosticTrack, GpsDiagnosticPoint> PointSelected;

        public GpsDiagnosticMap()
        {
            BackColor = Color.FromArgb(247, 250, 253);
            Controls.Add(state);
        }

        public async Task OpenAsync()
        {
            if (attempted || IsDisposed) return;
            attempted = true;
            state.Text = "正在加载天地图…";
            try
            {
                string config = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Map", "tianditu", "tianditu.html");
                if (!File.Exists(config))
                {
                    state.Text = "缺少天地图配置，可切换到离线轨迹。";
                    return;
                }
                string token = Regex.Match(File.ReadAllText(config),
                    @"https?://api\.tianditu\.gov\.cn/api\?v=4\.0(?:&|&amp;)tk=(?<tk>[a-zA-Z0-9]+)").Groups["tk"].Value;
                if (token.Length == 0)
                {
                    state.Text = "天地图密钥未配置，可切换到离线轨迹。";
                    return;
                }
                using (var stream = Assembly.GetExecutingAssembly().GetManifestResourceStream("XRDataProcess.GpsDiagnosticMap.html"))
                using (var reader = new StreamReader(stream))
                {
                    string page = reader.ReadToEnd().Replace("__TIANDITU_API__", "https://api.tianditu.gov.cn/api?v=4.0&tk=" + token);
                    string profile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
                        "夕睿光电", "内业数据处理软件", "GpsDiagnosticsWebView2");
                    var environment = await CoreWebView2Environment.CreateAsync(null, profile);
                    if (IsDisposed) return;
                    browser = new WebView2 { Dock = DockStyle.Fill };
                    Controls.Add(browser);
                    await browser.EnsureCoreWebView2Async(environment);
                    if (IsDisposed) return;
                    var core = browser.CoreWebView2;
                    core.Settings.AreHostObjectsAllowed = false;
                    core.Settings.AreDefaultContextMenusEnabled = false;
                    core.Settings.IsStatusBarEnabled = false;
                    core.AddWebResourceRequestedFilter(PageUrl, CoreWebView2WebResourceContext.Document);
                    core.WebResourceRequested += (_, e) =>
                    {
                        if (e.Request.Uri == PageUrl)
                            e.Response = environment.CreateWebResourceResponse(
                                new MemoryStream(Encoding.UTF8.GetBytes(page)), 200, "OK", "Content-Type: text/html; charset=utf-8");
                    };
                    core.NavigationStarting += (_, e) => e.Cancel = e.Uri != PageUrl;
                    core.NewWindowRequested += (_, e) => e.Handled = true;
                    core.NavigationCompleted += (_, e) => { if (!e.IsSuccess) ShowFailure(); };
                    core.WebMessageReceived += Receive;
                    core.Navigate(PageUrl);
                    await Task.Delay(TimeSpan.FromSeconds(20));
                    if (!ready && !IsDisposed) ShowFailure();
                }
            }
            catch (Exception ex)
            {
                System.Diagnostics.Trace.TraceWarning("天地图初始化失败 ({0}, 0x{1:X8})", ex.GetType().Name, ex.HResult);
                if (!IsDisposed) ShowFailure();
            }
        }

        private void ShowFailure()
        {
            ready = false;
            state.Text = "天地图加载失败，可切换到离线轨迹。";
            state.BringToFront();
        }

        private bool showInterpolated;

        public void SetInterpolation(bool show)
        {
            showInterpolated = show;
            if (!show && selection?.Interpolated == true) selection = null;
            SendTracks();
        }

        public void SetTracks(IList<GpsDiagnosticTrack> visible, List<GpsCoverageMark> coverage = null)
        {
            tracks = visible;
            marks = coverage;
            active = coverage == null ? null : visible.FirstOrDefault(t => t.Marks == coverage);
            selection = null;
            SendTracks();
        }

        public void Fit()
        {
            if (!ready) { fitRequested = true; return; }
            Post(new { type = "fit" });
        }

        public void Locate(GpsDiagnosticPoint point)
        {
            selection = point;
            SendSelection(true);
        }

        private void SendSelection(bool center)
        {
            if (selection?.HasPosition == true)
                Post(new { type = "locate", lng = selection.Lon, lat = selection.Lat, center, detail = selection.BandDetail, color = selection.Band?.Color });
        }

        private void SendTracks()
        {
            if (!ready) return;
            var data = tracks.Select(track => new
            {
                color = ColorTranslator.ToHtml(track.DisplayColor),
                segments = DisplaySegments(track)
            }).ToArray();
            var bands = active?.Bands.Select(b => new { color = b.Color, paths = b.PathsFor(showInterpolated).ToArray() }).ToArray();
            Post(new { type = "tracks", tracks = data, marks, showInterpolated, bands, summary = active?.BandSummary });
            SendSelection(false);
        }

        private static List<List<double[]>> DisplaySegments(GpsDiagnosticTrack track)
        {
            // 长轨迹按显示密度抽样，保留每段首尾与缺测断点。
            int stride = Math.Max(1, (track.Points.Count + 11999) / 12000);
            var segments = new List<List<double[]>>();
            List<double[]> segment = null;
            for (int i = 0; i < track.Points.Count; i++)
            {
                var point = track.Points[i];
                if (point.HiddenOnMap) continue;
                if (segment == null || point.BreakBefore || point.BreakMapBefore)
                {
                    segment = new List<double[]>();
                    segments.Add(segment);
                }
                if (segment.Count == 0 || i % stride == 0 || i == track.Points.Count - 1 || track.Points[i + 1].BreakBefore || track.Points[i + 1].HiddenOnMap || track.Points[i + 1].BreakMapBefore)
                    segment.Add(new[] { Math.Round(point.Lon, 7), Math.Round(point.Lat, 7) });
            }
            return segments;
        }

        private void Post(object message)
        {
            if (ready && !IsDisposed)
                browser.CoreWebView2.PostWebMessageAsJson(JsonConvert.SerializeObject(message));
        }

        private void Receive(object sender, CoreWebView2WebMessageReceivedEventArgs e)
        {
            if (e.Source != PageUrl || IsDisposed) return;
            JObject message;
            try { message = JObject.Parse(e.WebMessageAsJson); }
            catch (JsonException) { return; }
            switch ((string)message["type"])
            {
                case "ready":
                    ready = true;
                    browser.BringToFront();
                    SendTracks();
                    if (fitRequested) { fitRequested = false; Fit(); }
                    SendSelection(true);
                    break;
                case "failed":
                    ShowFailure();
                    break;
                case "pick":
                    if (message["lng"]?.Type != JTokenType.Float && message["lng"]?.Type != JTokenType.Integer) break;
                    if (message["lat"]?.Type != JTokenType.Float && message["lat"]?.Type != JTokenType.Integer) break;
                    if (message["zoom"]?.Type != JTokenType.Float && message["zoom"]?.Type != JTokenType.Integer) break;
                    Pick((double)message["lng"], (double)message["lat"], (double)message["zoom"]);
                    break;
            }
        }

        private void Pick(double lon, double lat, double zoom)
        {
            double radius = 12 * 360.0 / (256 * Math.Pow(2, zoom));
            double best = radius * radius;
            double scale = Math.Cos(lat * Math.PI / 180);
            GpsDiagnosticTrack selectedTrack = null;
            GpsDiagnosticPoint selectedPoint = null;
            foreach (var track in tracks)
                foreach (var point in track.Points)
                {
                    if (point.HiddenOnMap && !(showInterpolated && track == active && point.Interpolated)) continue;
                    double dx = (lon - point.Lon) * scale;
                    double dy = lat - point.Lat;
                    double squared = dx * dx + dy * dy;
                    // 同一位置叠有原始点时，优先选中上层的百米段。
                    if (track == active && squared <= radius * radius / 4) squared -= radius * radius;
                    if (squared >= best) continue;
                    best = squared;
                    selectedTrack = track;
                    selectedPoint = point;
                }
            if (selectedPoint == null) return;
            selection = selectedPoint;
            SendSelection(false);
            PointSelected?.Invoke(selectedTrack, selectedPoint);
        }
    }
}
