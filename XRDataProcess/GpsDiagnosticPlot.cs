using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Drawing2D;
using System.Linq;
using System.Windows.Forms;

namespace XRDataProcess
{
    internal sealed class GpsDiagnosticPlot : Control
    {
        private static readonly Color[] Colors = { Color.RoyalBlue, Color.SeaGreen, Color.DarkOrange,
            Color.MediumVioletRed, Color.DarkCyan, Color.MediumPurple, Color.Brown, Color.SlateGray };
        private IList<GpsDiagnosticTrack> tracks = Array.Empty<GpsDiagnosticTrack>();
        private double centerX, centerY, scaleX = 1, scaleY = 1, longitudeScale = 1;
        private int mode;
        private List<GpsCoverageMark> marks;
        private GpsDiagnosticTrack active;
        private RectangleF legend;
        private DateTime origin;
        private Point down, last;
        private GpsDiagnosticPoint selection;
        public event Action<GpsDiagnosticTrack, GpsDiagnosticPoint> PointSelected;

        public GpsDiagnosticPlot()
        {
            DoubleBuffered = true;
            BackColor = Color.FromArgb(247, 250, 253);
        }

        public static Color TrackColor(int index) => Colors[index % Colors.Length];

        private bool showInterpolated;

        public void SetInterpolation(bool show)
        {
            showInterpolated = show;
            if (!show && selection?.Interpolated == true) selection = null;
            Invalidate();
        }

        public void SetTracks(IList<GpsDiagnosticTrack> visible, int view, List<GpsCoverageMark> coverage = null)
        {
            tracks = visible;
            mode = view;
            marks = coverage;
            active = mode == 0 && coverage != null ? visible.FirstOrDefault(t => t.Marks == coverage) : null;
            selection = null;
            Fit();
        }

        public void Fit()
        {
            var starts = tracks.Where(t => t.Start?.HasTime == true).Select(t => t.Start).ToList();
            origin = starts.Count == 0 ? DateTime.MinValue : starts.Min(p => p.Time);
            longitudeScale = starts.Count == 0 ? 1 : Math.Max(0.01, Math.Cos(starts[0].Lat * Math.PI / 180));
            double minX = double.PositiveInfinity, minY = double.PositiveInfinity;
            double maxX = double.NegativeInfinity, maxY = double.NegativeInfinity;
            foreach (var track in tracks)
                foreach (var p in track.Points)
                {
                    if (!Coordinates(p, out double x, out double y)) continue;
                    minX = Math.Min(x, minX);
                    maxX = Math.Max(x, maxX);
                    minY = Math.Min(y, minY);
                    maxY = Math.Max(y, maxY);
                }
            if (!double.IsInfinity(minX))
            {
                centerX = (minX + maxX) / 2;
                centerY = (minY + maxY) / 2;
                double pad = mode == 0 ? 0.00005 : 1;
                scaleX = Math.Max(1, Width - 80) / Math.Max(pad, maxX - minX);
                scaleY = Math.Max(1, Height - 80) / Math.Max(pad, maxY - minY);
                if (mode == 0) scaleX = scaleY = Math.Min(scaleX, scaleY);
            }
            Invalidate();
        }

        public void Locate(GpsDiagnosticPoint point)
        {
            selection = point;
            if (point != null && point.HasPosition && Coordinates(point, out double x, out double y, true))
            {
                centerX = x;
                centerY = y;
            }
            Invalidate();
        }

        private bool Coordinates(GpsDiagnosticPoint point, out double x, out double y, bool allowEstimate = false)
        {
            if (mode == 0 && point.HiddenOnMap && !(allowEstimate && showInterpolated && point.Interpolated)) { x = y = 0; return false; }
            switch (mode)
            {
                case 1: x = (point.Time - origin).TotalSeconds; y = point.Distance; return point.HasTime;
                case 2: x = point.Dmi ?? 0; y = point.Distance - x; return point.Dmi.HasValue;
                case 3: x = (point.Time - origin).TotalSeconds; y = point.Interval ?? 0; return point.Interval.HasValue;
                case 4: x = (point.Time - origin).TotalSeconds; y = point.Speed ?? 0; return point.Speed.HasValue;
                default: x = point.Lon * longitudeScale; y = point.Lat; return true;
            }
        }

        private PointF Screen(double x, double y) => new PointF(
            (float)((x - centerX) * scaleX + Width / 2.0), (float)(Height / 2.0 - (y - centerY) * scaleY));

        protected override void OnPaint(PaintEventArgs e)
        {
            base.OnPaint(e);
            e.Graphics.SmoothingMode = SmoothingMode.AntiAlias;
            using (var grid = new Pen(Color.FromArgb(222, 230, 238)))
            {
                for (int i = 1; i < 8; i++)
                {
                    int x = Width * i / 8;
                    int y = Height * i / 8;
                    e.Graphics.DrawLine(grid, x, 0, x, Height);
                    e.Graphics.DrawLine(grid, 0, y, Width, y);
                }
            }
            for (int t = 0; t < tracks.Count; t++)
            {
                var track = tracks[t];
                Color color = track.DisplayColor;
                using (var pen = new Pen(color, 2))
                using (var brush = new SolidBrush(color))
                {
                    PointF? previous = null;
                    PointF? lastPainted = null;
                    foreach (var point in track.Points)
                    {
                        if (!Coordinates(point, out double x, out double y)) continue;
                        PointF next = Screen(x, y);
                        if (!previous.HasValue || point.BreakBefore || (mode == 0 && point.BreakMapBefore))
                        {
                            e.Graphics.FillEllipse(brush, next.X - 2, next.Y - 2, 4, 4);
                            lastPainted = next;
                        }
                        else if (Math.Abs(next.X - lastPainted.Value.X) + Math.Abs(next.Y - lastPainted.Value.Y) >= 1 || point == track.End)
                        {
                            e.Graphics.DrawLine(pen, lastPainted.Value, next);
                            lastPainted = next;
                        }
                        previous = next;
                    }
                    if (track.End != null && previous.HasValue)
                        e.Graphics.DrawRectangle(pen, previous.Value.X - 3, previous.Value.Y - 3, 6, 6);
                }
            }
            if (mode == 0 && marks != null)
            {
                DrawBands(e.Graphics);
                DrawCoverage(e.Graphics);
            }
            if (selection != null && selection.HasPosition && Coordinates(selection, out double sx, out double sy, true))
            {
                PointF p = Screen(sx, sy);
                using (var pen = new Pen(Color.Firebrick, 2))
                    e.Graphics.DrawEllipse(pen, p.X - 6, p.Y - 6, 12, 12);
            }
            string label = mode switch
            {
                1 => "UTC 相对时间 (s) / 连续累计距离 (m)",
                2 => "编码器里程 (m) / 累计距离差 (m)",
                3 => "UTC 相对时间 (s) / 采样间隔 (s)",
                4 => "UTC 相对时间 (s) / 相邻定位速度 (km/h)",
                _ => "经纬度轨迹  ·  北 ↑"
            };
            e.Graphics.DrawString(label, Font, Brushes.DimGray, 8, 8);
        }

        private void DrawBands(Graphics g)
        {
            legend = RectangleF.Empty;
            if (active?.BandSummary == null) return;
            foreach (var band in active.Bands)
            {
                using (var pen = new Pen(ColorTranslator.FromHtml(band.Color), 5) { LineJoin = LineJoin.Round })
                    foreach (var path in band.PathsFor(showInterpolated))
                        g.DrawLines(pen, path.Select(p => Screen(p[0] * longitudeScale, p[1])).ToArray());
            }
            foreach (var band in active.Bands.Skip(1))
            {
                var first = band.PathsFor(showInterpolated).FirstOrDefault()?.FirstOrDefault();
                if (first == null) continue;
                var p = Screen(first[0] * longitudeScale, first[1]);
                g.FillEllipse(Brushes.White, p.X - 3, p.Y - 3, 6, 6);
                g.DrawEllipse(Pens.DarkSlateGray, p.X - 3, p.Y - 3, 6, 6);
            }
            string detail = selection?.BandDetail ?? active.BandSummary;
            float width = Math.Max(g.MeasureString(detail, Font).Width, g.MeasureString("100 米偏差    ● ≤5%    ● >5% 至 10%    ● >10%", Font).Width) + 36;
            legend = new RectangleF(Width - width - 12, 12, width, Font.Height * 2 + 24);
            if (marks.Any(m => legend.Contains(Screen(m.Lon * longitudeScale, m.Lat))))
                legend.X = Math.Max(10, (Width - width) / 2);
            g.FillRectangle(Brushes.White, legend);
            g.DrawRectangle(Pens.LightSlateGray, legend.X, legend.Y, width, legend.Height);
            float x = legend.Left + 12;
            void Key(string title, string color)
            {
                using (var brush = new SolidBrush(ColorTranslator.FromHtml(color)))
                    g.DrawString(title, Font, brush, x, legend.Top + 8);
                x += g.MeasureString(title, Font).Width + 8;
            }
            Key("100 米偏差", "#263b50");
            Key("● ≤5%", "#087F76");
            Key("● >5% 至 10%", "#C36A00");
            Key("● >10%", "#D12C37");
            g.DrawString(detail, Font, Brushes.DarkSlateGray, legend.Left + 12, legend.Top + Font.Height + 14);
        }

        private void DrawCoverage(Graphics g)
        {
            var occupied = new List<RectangleF>();
            using (var font = new Font(Font, FontStyle.Bold))
            using (var dash = new Pen(Color.Firebrick, 3) { DashStyle = DashStyle.Dash })
            using (var halo = new Pen(Color.White, 6))
            foreach (var mark in marks)
            {
                var a = Screen(mark.Lon * longitudeScale, mark.Lat);
                var b = mark.Link ? Screen(mark.EndLon * longitudeScale, mark.EndLat) : a;
                if (mark.Link && !(showInterpolated && mark.HasInterpolation))
                {
                    g.DrawLine(halo, a, b);
                    g.DrawLine(dash, a, b);
                }
                var pen = mark.Alert ? Pens.Firebrick : Pens.Teal;
                var brush = mark.Alert ? Brushes.Firebrick : Brushes.Teal;
                foreach (var p in mark.Link ? new[] { a, b } : new[] { a })
                {
                    g.FillEllipse(Brushes.White, p.X - 7, p.Y - 7, 14, 14);
                    g.FillEllipse(brush, p.X - 5, p.Y - 5, 10, 10);
                }
                float x = (a.X + b.X) / 2, y = (a.Y + b.Y) / 2;
                if (x < 0 || x > Width || y < 0 || y > Height) continue;
                string text = mark.Title + (string.IsNullOrEmpty(mark.Detail) ? "" : Environment.NewLine + mark.Detail);
                var size = g.MeasureString(text, font);
                float w = size.Width + 16, h = size.Height + 10;
                foreach (var pos in new[] { new PointF(x+15,y-h/2), new PointF(x-15-w,y-h/2),
                    new PointF(x-w/2,y+15), new PointF(x-w/2,y-15-h), new PointF(x+15,y+15), new PointF(x-w-15,y-15-h) })
                {
                    var box = new RectangleF(pos.X, pos.Y, w, h);
                    if (box.Left < 3 || box.Top < 3 || box.Right > Width - 3 || box.Bottom > Height - 3 ||
                        legend.IntersectsWith(box) || occupied.Any(r => r.IntersectsWith(box))) continue;
                    g.DrawLine(pen, x, y, pos.X + w / 2, pos.Y + h / 2);
                    g.FillRectangle(Brushes.White, box);
                    g.DrawRectangle(pen, pos.X, pos.Y, w, h);
                    g.DrawString(text, font, brush, pos.X + 8, pos.Y + 5);
                    occupied.Add(box);
                    break;
                }
            }
        }

        protected override void OnMouseDown(MouseEventArgs e)
        {
            base.OnMouseDown(e);
            Focus();
            down = last = e.Location;
            Capture = e.Button == MouseButtons.Left;
        }

        protected override void OnMouseMove(MouseEventArgs e)
        {
            base.OnMouseMove(e);
            if (!Capture || e.Button != MouseButtons.Left) return;
            centerX -= (e.X - last.X) / scaleX;
            centerY += (e.Y - last.Y) / scaleY;
            last = e.Location;
            Invalidate();
        }

        protected override void OnMouseUp(MouseEventArgs e)
        {
            base.OnMouseUp(e);
            Capture = false;
            if (e.Button != MouseButtons.Left || Math.Abs(down.X - e.X) + Math.Abs(down.Y - e.Y) > 4) return;
            double best = 100;
            GpsDiagnosticTrack selectedTrack = null;
            GpsDiagnosticPoint selected = null;
            foreach (var track in tracks)
                foreach (var point in track.Points)
                {
                    if (!Coordinates(point, out double x, out double y, track == active)) continue;
                    PointF p = Screen(x, y);
                    double distance = (p.X - e.X) * (p.X - e.X) + (p.Y - e.Y) * (p.Y - e.Y);
                    if (track == active && distance <= 36) distance -= 100;
                    if (distance >= best) continue;
                    best = distance;
                    selectedTrack = track;
                    selected = point;
                }
            selection = selected;
            Invalidate();
            if (selected != null) PointSelected?.Invoke(selectedTrack, selected);
        }

        protected override void OnMouseWheel(MouseEventArgs e)
        {
            base.OnMouseWheel(e);
            double factor = Math.Pow(1.2, e.Delta / 120.0);
            if (scaleX * factor < 0.000001 || scaleX * factor > 1e10 || scaleY * factor < 0.000001 || scaleY * factor > 1e10) return;
            double dx = e.X - Width / 2.0, dy = Height / 2.0 - e.Y;
            centerX += dx / scaleX * (1 - 1 / factor);
            centerY += dy / scaleY * (1 - 1 / factor);
            scaleX *= factor;
            scaleY *= factor;
            Invalidate();
        }
    }
}
