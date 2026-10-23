using System.IO;

namespace HNRoadFormatConverter.Services.ImageProcessing
{
    /// <summary>二三维工程路面图镜像设置快照；只读配置，不创建缺失文件。</summary>
    public sealed class RoadImageMirrorOptions
    {
        private RoadImageMirrorOptions(bool horizontal, bool vertical)
        {
            Horizontal = horizontal;
            Vertical = vertical;
        }

        public bool Horizontal { get; }
        public bool Vertical { get; }

        public static RoadImageMirrorOptions LoadForProject(string projectRoot)
        {
            string path = Path.Combine(projectRoot, "mirroredSetting.ini");
            if (!File.Exists(path)) return null;
            bool inConfig = false, horizontal = false, vertical = false;
            foreach (string raw in File.ReadAllLines(path))
            {
                string line = raw.Trim();
                if (line.Length == 0 || line.StartsWith(";") || line.StartsWith("#")) continue;
                if (line.StartsWith("[") && line.EndsWith("]"))
                {
                    inConfig = line == "[CONFIG]";
                    continue;
                }
                int separator = line.IndexOf('=');
                if (!inConfig || separator < 1) continue;
                string key = line.Substring(0, separator).Trim();
                string value = line.Substring(separator + 1).Split(';')[0].Trim().Trim('"');
                // 与 Qt 工程读取逻辑一致，仅字符串 true 表示开启；缺失项默认关闭。
                if (key == "HMirrored") horizontal = value == "true";
                if (key == "VMirrored") vertical = value == "true";
            }
            return horizontal || vertical ? new RoadImageMirrorOptions(horizontal, vertical) : null;
        }
    }
}
