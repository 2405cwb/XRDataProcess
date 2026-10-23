using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

namespace HNRoadFormatConverter.Services.ImageProcessing
{
    /// <summary>一次导出任务的线阵有效区域快照，坐标与二三维软件的原图坐标一致。</summary>
    public sealed class RoadImageCropOptions
    {
        private RoadImageCropOptions(string projectRoot, int left, int right, int imageWidth)
        {
            ProjectRoot = projectRoot;
            LeftPixel = left;
            RightPixel = right;
            ImageWidth = imageWidth;
        }

        public string ProjectRoot { get; }
        public int LeftPixel { get; }
        public int RightPixel { get; }
        public int ImageWidth { get; }
        public int Width => RightPixel - LeftPixel;

        /// <summary>普通工程返回 null；已识别的线阵工程配置异常时明确报错，不回退到全幅导出。</summary>
        public static RoadImageCropOptions LoadForProject(string projectRoot)
        {
            string root = Path.GetFullPath(projectRoot);
            string cameraConfig = Path.Combine(root, "RoadImg", "Camera0", "LineCamSetting.ini");
            if (!File.Exists(cameraConfig)) return null;

            string areaPath = Path.Combine(root, "RoadImg", "LineCamValidArea.ini");
            if (!File.Exists(areaPath))
                throw ConfigurationError(root, "缺少 RoadImg/LineCamValidArea.ini，请先在二三维软件中设置并保存有效区域。");

            // 不使用会自动创建文件的 IniFiles，导出检查只读取原工程。
            var values = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            bool inArea = false;
            foreach (string raw in File.ReadAllLines(areaPath))
            {
                string line = raw.Trim();
                if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#")) continue;
                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    inArea = string.Equals(line, "[ValidArea]", StringComparison.OrdinalIgnoreCase);
                    continue;
                }
                int separator = line.IndexOf('=');
                if (!inArea || separator < 1) continue;
                string value = line.Substring(separator + 1).Split(';')[0].Trim();
                values[line.Substring(0, separator).Trim()] = value;
            }

            int version = ReadInteger(values, "Version", root);
            int left = ReadInteger(values, "LeftPixel", root);
            int right = ReadInteger(values, "RightPixel", root);
            int width = ReadInteger(values, "ImageWidth", root);
            if ((version != 1 && version != 2) || width <= 0 || left < 0 || right <= left || right > width)
                throw ConfigurationError(root, "有效区域配置无效，要求版本为 1 或 2，且 0 ≤ 左边界 < 右边界 ≤ 原图宽度。");
            return new RoadImageCropOptions(root, left, right, width);
        }

        public void ValidateImageWidth(string imagePath, int actualWidth)
        {
            if (actualWidth != ImageWidth)
                throw ConfigurationError(ProjectRoot,
                    $"图片宽度与有效区域配置不一致：配置 {ImageWidth} 像素，实际 {actualWidth} 像素。\n图片：{imagePath}");
        }

        private static int ReadInteger(Dictionary<string, string> values, string key, string root)
        {
            if (!values.TryGetValue(key, out string text)
                || !int.TryParse(text, NumberStyles.Integer, CultureInfo.InvariantCulture, out int value))
                throw ConfigurationError(root, $"有效区域配置缺少或无法解析 {key}。");
            return value;
        }

        private static InvalidDataException ConfigurationError(string root, string reason)
        {
            return new InvalidDataException($"线阵工程图片导出检查失败：{root}\n{reason}");
        }
    }
}
