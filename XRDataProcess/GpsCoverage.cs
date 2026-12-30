using System;

namespace XRDataProcess
{
    // 位置由匹配时的有效坐标确定；距离沿用同步里程，不能用两端直线距离或桩号差代替。
    internal sealed class GpsCoverageMark
    {
        public double Lon, Lat, EndLon, EndLat, From, To, Meters;
        public string Title, Detail;
        public bool Link, HasInterpolation;
        public bool Alert => Link || Meters > 0.001;

        public static GpsCoverageMark Endpoint(bool start, double lon, double lat, double dmi, double station, double project)
        {
            double missing = start ? dmi : project - dmi;
            string side = start ? "起点" : "终点";
            long value = (long)Math.Round(Math.Abs(station));
            return new GpsCoverageMark
            {
                Lon = lon, Lat = lat, From = dmi, To = dmi, Meters = missing,
                Title = $"GPS {side}  {(station < 0 ? "-" : "")}K{value / 1000}+{value % 1000:000}",
                Detail = missing > 0.001 && project > 0 ? $"{side}缺失 {missing:0.##} 米（{missing * 100 / project:F2}%）" : ""
            };
        }
    }
}
