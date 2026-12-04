using System;
using System.Drawing;
using System.IO;
using System.Linq;
using Newtonsoft.Json;
using Framework.Other;

namespace XRDataProcess
{
    internal static class SlimProjectGeometry
    {
        internal const string FileName = "SlimProjectGeometry.json";
        internal static readonly string[] CalibrationFiles = { "u_d.bin", "u_d2.bin", "v_d.bin", "v_d2.bin" };

        private sealed class Geometry
        {
            public int Version;
            public int ImageWidth, ImageHeight, PartWidthNum, PartHeightNum, PartImgWidth, PartImgHeight;
            public double RealWidth, RealHeight, DetectWidth, WidthScale, HeightScale;
            public bool NeedsMatrix;
            [JsonIgnore]
            public bool HasCameraCalibration;
        }

        internal static bool IsPackage(string path) => File.Exists(Path.Combine(path, FileName));

        // 导出只解析用于出表的几何参数；无需将大矩阵读入内存。
        internal static void Write(string source, string target, RoadConfig batch, bool smallCells)
        {
            var geometry = Resolve(source, batch, smallCells);
            // 未单独调整检测宽度时，各工程默认按自身拍摄幅宽打包。
            if (geometry.HasCameraCalibration && batch.DetectWidth == batch.RealWidth)
                geometry.DetectWidth = geometry.RealWidth;
            if (geometry.NeedsMatrix) VillageHandleCoord.ValidateFiles(target);
            File.WriteAllText(Path.Combine(target, FileName), JsonConvert.SerializeObject(geometry, Formatting.Indented));
        }

        internal static RoadConfig Read(string source, RoadConfig batch, bool smallCells)
        {
            var geometry = Resolve(source, batch, smallCells);
            var output = batch.Copy();
            ApplyGeometry(output, geometry);
            output.IsSlimPackage = IsPackage(source);
            output.CoordinateTransform = geometry.NeedsMatrix ? VillageHandleCoord.LoadMatrix(source) : null;
            return output;
        }

        internal static RoadConfig ReadPackageDisplay(string source, RoadConfig defaults)
        {
            if (!IsPackage(source)) return null;
            var display = defaults.Copy();
            ApplyGeometry(display, Resolve(source, defaults, false));
            display.IsSlimPackage = true;
            return display;
        }

        internal static RoadConfig ReadForReport(string source, RoadConfig batch, bool smallCells, double? detectionWidth)
        {
            var report = Read(source, batch, smallCells);
            if (detectionWidth.HasValue)
            {
                if (!Positive(detectionWidth.Value)) throw new IOException("检测路面宽度必须大于 0。");
                report.DetectWidth = detectionWidth.Value;
            }
            return report;
        }

        internal static bool TryApplyFullProjectDefaults(string source, RoadConfig defaults, bool smallCells)
        {
            if (IsPackage(source) || !Directory.Exists(Path.Combine(source, "RoadImg", "Camera0"))) return false;
            var geometry = Resolve(source, defaults, smallCells);
            // 恢复完整工程导入时的检测宽度默认值，报表窗口仍可统一设置本批宽度。
            if (geometry.HasCameraCalibration) geometry.DetectWidth = geometry.RealWidth;
            ApplyGeometry(defaults, geometry);
            return true;
        }

        private static void ApplyGeometry(RoadConfig output, Geometry geometry)
        {
            output.ImageWidth = geometry.ImageWidth;
            output.ImageHeight = geometry.ImageHeight;
            output.RealWidth = geometry.RealWidth;
            output.RealHeight = geometry.RealHeight;
            output.DetectWidth = geometry.DetectWidth;
            output.WidthScale = geometry.WidthScale;
            output.HeightScale = geometry.HeightScale;
            output.PartWidthNum = geometry.PartWidthNum;
            output.PartHeightNum = geometry.PartHeightNum;
            output.PartImgWidth = geometry.PartImgWidth;
            output.PartImgHeight = geometry.PartImgHeight;
        }

        private static Geometry Resolve(string source, RoadConfig batch, bool smallCells)
        {
            if (IsPackage(source))
            {
                Geometry saved;
                try { saved = JsonConvert.DeserializeObject<Geometry>(File.ReadAllText(Path.Combine(source, FileName))); }
                catch (JsonException ex) { throw new IOException("简易工程尺寸配置损坏，请从原始工程重新导出。", ex); }
                if (saved == null || saved.Version != 1 || !Valid(saved))
                    throw new IOException("简易工程尺寸配置无效，请从原始工程重新导出。");
                if (saved.ImageWidth == 0 && Directory.Exists(Path.Combine(source, "RoadImg", "Camera0")))
                    throw new IOException("简易工程缺少路面图像尺寸，请从原始工程重新导出。");
                return saved;
            }

            string camera = Path.Combine(source, "RoadImg", "Camera0");
            var size = GetImageSize(camera);
            if (size.IsEmpty && Directory.Exists(camera))
                throw new IOException("无法确认本工程的路面图像尺寸，请从原始工程重新导出简易工程。");

            double width = batch.RealWidth, height = batch.RealHeight;
            bool matrix = false;
            bool hasCameraCalibration = false;
            string calibration = Path.Combine(source, "CamSetting.ini");
            if (File.Exists(calibration) && !size.IsEmpty)
            {
                var ini = new IniFiles(calibration);
                int mode = ini.ReadInteger("RoadConfig", "jzorcj", 0);
                double calibratedWidth = ini.ReadDouble("RoadConfig", "width", 0);
                double calibratedHeight = ini.ReadDouble("RoadConfig", "height", 0);
                double originalWidth = ini.ReadDouble("RoadConfig", "OriImgWidth", 0);
                if (mode != -1 && Positive(calibratedWidth) && Positive(calibratedHeight)
                    && (smallCells || originalWidth != size.Width))
                {
                    double cutWidth = ini.ReadDouble("RoadConfig", "qxCutImgWidth", 0);
                    double correctedWidth = ini.ReadDouble("RoadConfig", "jz_with", 0);
                    if (!Positive(correctedWidth) && !Positive(cutWidth))
                        throw new IOException("CamSetting.ini 的裁剪幅宽无效。");
                    width = Positive(correctedWidth) ? correctedWidth : Math.Round(size.Width * calibratedWidth / cutWidth, 2);
                    height = calibratedHeight;
                    matrix = mode != 0;
                    hasCameraCalibration = true;
                }
            }
            var geometry = new Geometry
            {
                Version = 1, ImageWidth = size.Width, ImageHeight = size.Height,
                RealWidth = width, RealHeight = height, DetectWidth = batch.DetectWidth,
                NeedsMatrix = matrix, HasCameraCalibration = hasCameraCalibration
            };
            if (Positive(width) && Positive(height) && width < int.MaxValue / 10.0 && height < int.MaxValue / 10.0)
            {
                geometry.PartWidthNum = (int)(width * 10);
                geometry.PartHeightNum = (int)(height * 10);
                if (!size.IsEmpty && geometry.PartWidthNum > 0 && geometry.PartHeightNum > 0)
                {
                    geometry.WidthScale = width / size.Width;
                    geometry.HeightScale = height / size.Height;
                    geometry.PartImgWidth = size.Width / geometry.PartWidthNum;
                    geometry.PartImgHeight = size.Height / geometry.PartHeightNum;
                }
            }
            if (!Valid(geometry)) throw new IOException("工程尺寸无效，请检查软件设置和相机标定。");
            return geometry;
        }

        private static Size GetImageSize(string camera)
        {
            if (!Directory.Exists(camera)) return Size.Empty;
            string index = Path.Combine(camera, "Road2Mile.txt");
            string image = null;
            if (File.Exists(index))
            {
                foreach (string line in File.ReadLines(index))
                {
                    int split = line.IndexOf(' ');
                    if (split < 0) continue;
                    string relative = line.Substring(split + 1).Trim().TrimStart('\\', '/');
                    if (relative.Length == 0) continue;
                    string candidate = Path.GetFullPath(Path.Combine(camera, relative));
                    if (candidate.StartsWith(camera + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase)
                        && File.Exists(candidate)) { image = candidate; break; }
                }
            }
            if (image == null)
                image = Directory.EnumerateDirectories(camera, "Image_*").OrderBy(p => p, StringComparer.OrdinalIgnoreCase)
                    .SelectMany(p => Directory.EnumerateFiles(p, "*.jpg").OrderBy(f => f, StringComparer.OrdinalIgnoreCase))
                    .FirstOrDefault();
            if (image == null) return Size.Empty;
            try
            {
                using (var stream = File.OpenRead(image))
                using (var bitmap = Image.FromStream(stream)) return bitmap.Size;
            }
            catch (ArgumentException ex) { throw new IOException("无法读取路面图像尺寸：" + Path.GetFileName(image), ex); }
        }

        private static bool Positive(double value) => value > 0 && !double.IsInfinity(value);

        private static bool Valid(Geometry geometry)
        {
            if (!Positive(geometry.RealWidth) || !Positive(geometry.RealHeight) || !Positive(geometry.DetectWidth)
                || geometry.RealWidth >= int.MaxValue / 10.0 || geometry.RealHeight >= int.MaxValue / 10.0
                || geometry.PartWidthNum <= 0 || geometry.PartHeightNum <= 0
                || geometry.PartWidthNum != (int)(geometry.RealWidth * 10) || geometry.PartHeightNum != (int)(geometry.RealHeight * 10))
                return false;
            if (geometry.ImageWidth == 0 && geometry.ImageHeight == 0)
                return !geometry.NeedsMatrix && geometry.WidthScale == 0 && geometry.HeightScale == 0
                    && geometry.PartImgWidth == 0 && geometry.PartImgHeight == 0;
            return geometry.ImageWidth > 0 && geometry.ImageHeight > 0 && Positive(geometry.WidthScale) && Positive(geometry.HeightScale)
                && geometry.WidthScale == geometry.RealWidth / geometry.ImageWidth
                && geometry.HeightScale == geometry.RealHeight / geometry.ImageHeight
                && geometry.PartImgWidth == geometry.ImageWidth / geometry.PartWidthNum
                && geometry.PartImgHeight == geometry.ImageHeight / geometry.PartHeightNum
                && geometry.PartImgWidth > 0 && geometry.PartImgHeight > 0;
        }
    }
}
