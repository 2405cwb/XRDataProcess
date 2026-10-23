using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Runtime.CompilerServices;
using System.Drawing;

namespace XRDataProcess
{
    public sealed class RuralAreaAssessment
    {
        public double ContinuousArea { get; internal set; }
        public bool Included { get { return ContinuousArea >= RuralDiseaseAreaRule.MinimumArea - 1e-8; } }
        public bool Complete { get; internal set; } = true;
    }

    internal static class RuralDiseaseAreaRule
    {
        internal const double MinimumArea = 20;
        internal sealed class Entry
        {
            internal object Source;
            internal string Material, Kind;
            internal int Mile;
            internal double Area;
        }

        internal static bool Applies(string name)
        {
            var style = XRSetting.GetInstance().ParmStyle;
            return (style == StandardParmType.RuralRoadlowLevel || style == StandardParmType.RuralRoadHunan)
                && !string.IsNullOrEmpty(name) && (name.Contains("露骨") || name.Contains("松散"));
        }

        internal static Entry From(Disease d)
        {
            return new Entry { Source = d, Material = d.RoadType, Kind = d.RoadDisType, Mile = d.m_mile, Area = d.Area };
        }

        internal static Entry From(SmalRectDisease d)
        {
            return new Entry { Source = d, Material = d.RoadType, Kind = d.RoadDisType, Mile = d.m_mile, Area = d.Area };
        }

        internal static int Gap(bool small)
        {
            var settings = XRSetting.GetInstance();
            if (settings.ParmStyle == StandardParmType.RuralRoadlowLevel) return settings.RuralDiseaseGroupingGap;
            return small && settings.ParmStyle == StandardParmType.RuralRoadHunan ? 2 : 3;
        }

        internal static Dictionary<object, RuralAreaAssessment> Evaluate(IEnumerable<Entry> entries, bool small)
        {
            var result = new Dictionary<object, RuralAreaAssessment>();
            // 连续性只在同一路面材质、同一种病害内判断，不混算露骨与松散。
            foreach (var category in entries.Where(e => Applies(e.Kind)).GroupBy(e => new { e.Material, Kind = e.Kind.Contains("露骨") ? "露骨" : "松散" }))
            {
                var sorted = category.OrderBy(e => e.Mile).ToList();
                int start = 0;
                while (start < sorted.Count)
                {
                    int end = start + 1;
                    double area = sorted[start].Area;
                    while (end < sorted.Count && (long)sorted[end].Mile - sorted[end - 1].Mile <= Gap(small))
                        area += sorted[end++].Area;
                    var assessment = new RuralAreaAssessment { ContinuousArea = area };
                    for (int i = start; i < end; i++) result[sorted[i].Source] = assessment;
                    start = end;
                }
            }
            return result;
        }

        internal static List<Disease> Filter(List<Disease> diseases)
        {
            var states = Evaluate(diseases.Select(From), false);
            foreach (var d in diseases) d.AreaAssessment = states.ContainsKey(d) ? states[d] : null;
            return diseases.Where(d => d.AreaAssessment == null || d.AreaAssessment.Included).ToList();
        }

        internal static List<SmalRectDisease> Filter(List<SmalRectDisease> diseases)
        {
            var states = Evaluate(diseases.Select(From), true);
            foreach (var d in diseases) d.AreaAssessment = states.ContainsKey(d) ? states[d] : null;
            return diseases.Where(d => d.AreaAssessment == null || d.AreaAssessment.Included).ToList();
        }

        internal static string AreaText(string material, string name, double area, RuralAreaAssessment state)
        {
            int road, index;
            RoadDiseaseType type = null;
            string lookupName = name;
            if (XRSetting.GetInstance().Qufen_dis_degree == 1 && name != null)
                lookupName = name.Replace(".轻", ".重").Replace(".中", ".重");
            if (material != null && RoadDiseaseTypes.roaddis != null && RoadDiseaseTypes.DiseaseTypeDict != null
                && RoadDiseaseTypes.roadtypedict.TryGetValue(material, out road)
                && road < RoadDiseaseTypes.DiseaseTypeDict.Length && RoadDiseaseTypes.DiseaseTypeDict[road] != null
                && RoadDiseaseTypes.DiseaseTypeDict[road].TryGetValue(material + "." + lookupName, out index)
                && road < RoadDiseaseTypes.roaddis.Length && RoadDiseaseTypes.roaddis[road] != null
                && index >= 0 && index < RoadDiseaseTypes.roaddis[road].Length)
                type = RoadDiseaseTypes.roaddis[road][index];
            if (type == null) return "计算面积:待核对（病害参数缺失）";
            if (Applies(name) && (state == null || (!state.Complete && !state.Included)))
                return "计算面积:待核对\n连续面积须达到20.00㎡";
            double calculated = state != null && !state.Included ? 0 : area * type.weight;
            string text = string.Format("计算面积:{0:0.00#}㎡", calculated);
            if (state != null)
                text += string.Format("\n连续面积{0}{1:0.00#}㎡\n{2}", state.Complete ? ":" : "≥", state.ContinuousArea,
                    state.Included ? "已达20㎡，计入评价" : "未达20㎡，暂不计入评价/出表");
            else if (type.weight == 0) text += "\n权重为0，不计入DR";
            return text;
        }

        internal static void DrawLabel(Graphics graphics, string text, Point origin, Size viewport, Brush brush)
        {
            if (viewport.Width <= 0 || viewport.Height <= 0) return;
            float size = 10;
            while (true)
            {
                using (var font = new Font("宋体", size, FontStyle.Regular))
                {
                    SizeF measure = graphics.MeasureString(text, font);
                    if ((measure.Width <= viewport.Width && measure.Height <= viewport.Height) || size <= 5)
                    {
                        float x = Math.Max(0, Math.Min(origin.X, viewport.Width - measure.Width));
                        float y = Math.Max(0, Math.Min(origin.Y, viewport.Height - measure.Height));
                        graphics.DrawString(text, font, brush, x, y);
                        return;
                    }
                }
                size -= 0.5F;
            }
        }
    }

    // 只读取目标病害附近的 TXT，不解码图像；同一帧未修改时直接复用判断。
    internal sealed class RuralDiseaseAreaPreview
    {
        private readonly Dictionary<int, List<RuralDiseaseAreaRule.Entry>> cache = new Dictionary<int, List<RuralDiseaseAreaRule.Entry>>();
        private readonly HashSet<int> failed = new HashSet<int>();
        private List<MyImgMile> imageSource;
        private int[] sortedFrames;
        private string lastSignature;
        private int lastFrame = -1;
        private string configuration;

        internal void Update(string project, List<MyImgMile> images, int frame, int direction, List<Disease> current)
        {
            UpdateCore(project, images, frame, direction, false, current.Select(RuralDiseaseAreaRule.From).ToList());
        }

        internal void Update(string project, List<MyImgMile> images, int frame, int direction, List<SmalRectDisease> current)
        {
            UpdateCore(project, images, frame, direction, true, current.Select(RuralDiseaseAreaRule.From).ToList());
        }

        private void UpdateCore(string project, List<MyImgMile> images, int frame, int direction, bool small, List<RuralDiseaseAreaRule.Entry> current)
        {
            if (images == null || frame < 0 || frame >= images.Count) return;
            var targets = current.Where(e => RuralDiseaseAreaRule.Applies(e.Kind)).ToList();
            foreach (var entry in current.Where(e => !RuralDiseaseAreaRule.Applies(e.Kind)))
            {
                var big = entry.Source as Disease;
                if (big != null) big.AreaAssessment = null;
                else ((SmalRectDisease)entry.Source).AreaAssessment = null;
            }
            if (targets.Count == 0)
            {
                cache.Remove(frame); failed.Remove(frame); lastSignature = null;
                return;
            }
            var config = RoadConfig.GetInstance();
            string configKey = string.Join("|", project, direction, small, XRSetting.GetInstance().ParmStyle, RuralDiseaseAreaRule.Gap(small), config.WidthScale, config.HeightScale, config.DetectWidth, config.ImageWidth, config.ImageHeight, config.PartWidthNum, config.PartHeightNum);
            if (configuration != configKey || imageSource != images || sortedFrames == null || sortedFrames.Length != images.Count)
            {
                configuration = configKey;
                imageSource = images;
                sortedFrames = Enumerable.Range(0, images.Count).OrderBy(i => images[i].imgmile).ToArray();
                cache.Clear(); failed.Clear(); lastSignature = null;
            }
            string signature = string.Join("|", targets.Select(e => RuntimeHelpers.GetHashCode(e.Source) + ":" + e.Material + ":" + e.Kind + ":" + e.Mile + ":" + e.Area.ToString("R", CultureInfo.InvariantCulture)));
            if (frame == lastFrame && signature == lastSignature) return;
            lastFrame = frame; lastSignature = signature;
            cache.Remove(frame); failed.Remove(frame);
            foreach (var seed in targets)
            {
                var collected = new List<RuralDiseaseAreaRule.Entry>(targets);
                var visited = new HashSet<int> { frame };
                RuralAreaAssessment assessment;
                while (true)
                {
                    var states = RuralDiseaseAreaRule.Evaluate(collected, small);
                    assessment = states[seed.Source];
                    var connected = collected.Where(e => states.ContainsKey(e.Source) && states[e.Source] == assessment).ToList();
                    int min = connected.Min(e => e.Mile), max = connected.Max(e => e.Mile);
                    if (assessment.Included) { assessment.Complete = false; break; }
                    bool added = false;
                    double lower = (double)min - RuralDiseaseAreaRule.Gap(small) - 2;
                    double upper = (double)max + RuralDiseaseAreaRule.Gap(small) + 2;
                    int pos = LowerBound(images, lower);
                    for (; pos < sortedFrames.Length && images[sortedFrames[pos]].imgmile <= upper; pos++)
                    {
                        int index = sortedFrames[pos];
                        if (!visited.Add(index)) continue;
                        added = true;
                        collected.AddRange(ReadFrame(project, images, index, direction, small));
                    }
                    if (!added)
                    {
                        assessment.Complete = !visited.Any(i => failed.Contains(i));
                        break;
                    }
                }
                var big = seed.Source as Disease;
                if (big != null) big.AreaAssessment = assessment;
                else ((SmalRectDisease)seed.Source).AreaAssessment = assessment;
            }
        }

        private int LowerBound(List<MyImgMile> images, double mile)
        {
            int lo = 0, hi = sortedFrames.Length;
            while (lo < hi)
            {
                int mid = lo + (hi - lo) / 2;
                if (images[sortedFrames[mid]].imgmile < mile) lo = mid + 1;
                else hi = mid;
            }
            return lo;
        }

        private List<RuralDiseaseAreaRule.Entry> ReadFrame(string project, List<MyImgMile> images, int index, int direction, bool small)
        {
            List<RuralDiseaseAreaRule.Entry> entries;
            if (cache.TryGetValue(index, out entries)) return entries;
            entries = new List<RuralDiseaseAreaRule.Entry>();
            try
            {
                string file = project + "\\RoadImg\\Camera0" + images[index].imgpath + (small ? "_PartClass.txt" : ".txt");
                if (File.Exists(file))
                {
                    var config = RoadConfig.GetInstance();
                    foreach (string line in File.ReadLines(file))
                    {
                        if (!line.Contains("露骨") && !line.Contains("松散")) continue;
                        int mile = (int)Math.Round(images[index].imgmile);
                        if (small)
                        {
                            var d = new SmalRectDisease(line, mile);
                            if (!d.isDiseaseOK) continue;
                            if (d.FirstRectNum > config.PartWidthNum * config.PartHeightNum / 2) d.m_mile += direction;
                            entries.Add(RuralDiseaseAreaRule.From(d));
                        }
                        else
                        {
                            var d = new Disease(line, mile);
                            if (d.Area <= config.DetectWidth * 2 * 2 / 3 && d.rect.Y > (config.ImageHeight - d.rect.Height) / 2) d.m_mile += direction;
                            entries.Add(RuralDiseaseAreaRule.From(d));
                        }
                    }
                }
            }
            catch (Exception ex) when (ex is IOException || ex is UnauthorizedAccessException || ex is FormatException || ex is ArgumentException || ex is IndexOutOfRangeException || ex is KeyNotFoundException || ex is VillageIndexException)
            {
                failed.Add(index);
            }
            cache[index] = entries;
            return entries;
        }
    }
}
