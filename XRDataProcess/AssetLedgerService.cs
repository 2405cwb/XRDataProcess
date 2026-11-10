using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.RegularExpressions;
using System.Data.SQLite;
using Newtonsoft.Json;
using HNDtos;

namespace XRDataProcess
{
    internal sealed class AssetLedgerException : InvalidOperationException
    {
        internal AssetLedgerException(string message) : base(message) { }
    }

    internal sealed class AssetRecord
    {
        public string RoadCode { get; set; }
        public int Start { get; set; }
        public int End { get; set; }
        public string Grade { get; set; }
        public string Material { get; set; }
        public double Width { get; set; }
        public string Unit { get; set; }
        public bool Shared { get; set; }
        public string District { get; set; }
        public int Direction { get; set; }
        public string Location { get; set; }
        public string Error { get; set; }
    }

    internal sealed class AssetLedger
    {
        public int Version { get; set; } = 1;
        public string Id { get; set; }
        public string Source { get; set; }
        public DateTime ImportedUtc { get; set; }
        public List<AssetRecord> Records { get; set; } = new List<AssetRecord>();
    }

    internal sealed class AssetProjectCheck
    {
        public string Project { get; set; }
        public string RoadCode { get; set; }
        public string Range { get; set; }
        public string Status { get; set; }
        public string Detail { get; set; }
        public bool Valid { get; set; }
    }

    internal static partial class AssetLedgerService
    {
        [ThreadStatic] private static bool assetSegments;
        internal static bool UsesAssetSegments { get { return assetSegments; } }
        internal static IDisposable SegmentationScope(bool useAssets)
        {
            return new SegmentationContext(useAssets);
        }
        private sealed class SegmentationContext : IDisposable
        {
            private readonly bool previous;
            private bool disposed;
            internal SegmentationContext(bool value) { previous = assetSegments; assetSegments = value; }
            public void Dispose() { if (!disposed) { assetSegments = previous; disposed = true; } }
        }
        // 测试使用独立目录，正常运行不改变安装目录和用户原始资产表。
        internal static string StorageOverride;
        internal static string Root { get { return StorageOverride ?? Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData), "夕睿光电", "内业数据处理软件", "asset-ledgers"); } }
        private sealed class Associations
        {
            public string Last { get; set; }
            public Dictionary<string, string> Projects { get; set; } = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        }

        internal static string Code(string value) { return (value ?? "").Trim().ToUpperInvariant(); }
        internal static string Grade(string value)
        {
            string v = (value ?? "").Trim();
            if (v.Contains("高速")) return "高速公路";
            foreach (string n in new[] { "一级", "二级", "三级", "四级" }) if (v.Contains(n)) return n + "公路";
            throw new AssetLedgerException("公路等级无效：" + v);
        }
        internal static string Material(string value)
        {
            string v = (value ?? "").Trim();
            if (v.Contains("沥青")) return "沥青";
            if (v.Contains("水泥") || v.Contains("混凝土")) return "水泥";
            if (v.Contains("砂石") || v.Contains("碎石")) return "砂石";
            throw new AssetLedgerException("路面材质无效：" + v);
        }
        internal static int Mileage(string text, bool kilometres)
        {
            string v = (text ?? "").Trim().Replace("Ｋ", "K");
            double metres;
            var match = Regex.Match(v, @"^K?(\d+)\+(\d+(?:\.\d+)?)$", RegexOptions.IgnoreCase);
            if (match.Success)
            {
                double tail = double.Parse(match.Groups[2].Value, CultureInfo.InvariantCulture);
                if (tail >= 1000) throw new AssetLedgerException("桩号的米数部分必须小于1000：" + v);
                metres = double.Parse(match.Groups[1].Value, CultureInfo.InvariantCulture) * 1000 + tail;
            }
            else
            {
                double value;
                if (!double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out value)) throw new AssetLedgerException("桩号无效：" + v);
                metres = value * (kilometres ? 1000 : 1);
            }
            if (double.IsNaN(metres) || double.IsInfinity(metres) || metres < int.MinValue || metres > int.MaxValue || Math.Abs(metres - Math.Round(metres)) > 0.00001)
                throw new AssetLedgerException("桩号必须能精确到整米：" + v);
            return (int)Math.Round(metres);
        }

        internal static AssetLedger ReadDatabase(string path)
        {
            if (!File.Exists(path)) throw new FileNotFoundException("资产数据库不存在。", path);
            var doc = new AssetLedger { Source = Path.GetFullPath(path) };
            var builder = new SQLiteConnectionStringBuilder { DataSource = path, ReadOnly = true, FailIfMissing = true };
            using (var connection = new SQLiteConnection(builder.ConnectionString))
            {
                connection.Open();
                using (var command = connection.CreateCommand())
                {
                    command.CommandText = "SELECT RoadNum,id,StartMile,EndMile,Grad,Width,RoadType,Unit,IsPub FROM T_hefei2 ORDER BY id";
                    using (var reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            var row = new AssetRecord { RoadCode = Code(Convert.ToString(reader[0])), Location = "数据库记录 ID " + reader[1], Unit = Convert.ToString(reader[7]), Shared = Convert.ToString(reader[8]).Contains("是") };
                            var errors = new List<string>();
                            try { row.Start = Mileage(Convert.ToString(reader[2], CultureInfo.InvariantCulture), true); row.End = Mileage(Convert.ToString(reader[3], CultureInfo.InvariantCulture), true); } catch (Exception e) when (e is AssetLedgerException || e is FormatException) { errors.Add(e.Message); }
                            try { row.Grade = Grade(Convert.ToString(reader[4])); } catch (AssetLedgerException e) { errors.Add(e.Message); }
                            double width;
                            if (!double.TryParse(Convert.ToString(reader[5]), NumberStyles.Float, CultureInfo.InvariantCulture, out width) || width <= 0 || double.IsNaN(width) || double.IsInfinity(width)) errors.Add("道路宽度必须大于0");
                            row.Width = width;
                            try { row.Material = Material(Convert.ToString(reader[6])); } catch (AssetLedgerException e) { errors.Add(e.Message); }
                            if (row.Start >= row.End) errors.Add("资产区间应按小桩号到大桩号填写，起点必须小于终点");
                            if (row.RoadCode.Length == 0) errors.Add("道路编号为空");
                            row.Error = string.Join("；", errors);
                            doc.Records.Add(row);
                        }
                    }
                }
            }
            if (doc.Records.Count == 0) throw new AssetLedgerException("资产表没有记录。");
            return doc;
        }

        private static Associations ReadAssociations()
        {
            string path = Path.Combine(Root, "associations.json");
            if (!File.Exists(path)) return new Associations();
            var data = JsonConvert.DeserializeObject<Associations>(File.ReadAllText(path, Encoding.UTF8));
            if (data == null || data.Projects == null) throw new AssetLedgerException("资产表关联配置损坏，请在资产表管理中重新指定。");
            data.Projects = new Dictionary<string, string>(data.Projects, StringComparer.OrdinalIgnoreCase);
            return data;
        }
        internal static AssetLedger Load(string id)
        {
            Guid guid;
            if (!Guid.TryParseExact(id, "N", out guid)) throw new AssetLedgerException("资产表版本标识无效。");
            var doc = JsonConvert.DeserializeObject<AssetLedger>(File.ReadAllText(Path.Combine(Root, id, "ledger.json"), Encoding.UTF8));
            if (doc == null || doc.Id != id || doc.Version != 1 || doc.Records == null || doc.Records.Count == 0 || doc.Records.Any(r => r == null)) throw new AssetLedgerException("资产表快照无效，请重新导入。");
            return doc;
        }
        internal static AssetLedger ForProject(ProjectInfo project)
        {
            string id;
            if (ReadAssociations().Projects.TryGetValue(Path.GetFullPath(project._PrjPath), out id)) return Load(id);
            // 旧流程继续可用，但无需复制才能使用新导入的资产表。
            string legacy = Path.Combine(System.Windows.Forms.Application.StartupPath, "propertyInfo.db");
            return ReadDatabase(legacy);
        }
        internal static AssetLedger Suggested(IEnumerable<ProjectInfo> projects, bool includeRecent = true)
        {
            var all = projects.ToList();
            var bindings = ReadAssociations();
            // 管理窗口跨任务共用最近导入的记录，不隐式启用任何任务的资产分段。
            if (includeRecent && bindings.Last != null) return Load(bindings.Last);
            var ids = all.Select(p => { string id; return bindings.Projects.TryGetValue(Path.GetFullPath(p._PrjPath), out id) ? id : null; }).Distinct().ToList();
            if (ids.Count == 1 && ids[0] != null) return Load(ids[0]);
            if (all.Count == 0 && bindings.Last != null) return Load(bindings.Last);
            if (all.Count > 0 && ids.Any(id => id != null)) return null; // 多个工程的不同来源不能被默默覆盖。
            string legacy = Path.Combine(System.Windows.Forms.Application.StartupPath, "propertyInfo.db");
            return File.Exists(legacy) ? ReadDatabase(legacy) : null;
        }

        internal static void SaveAndBind(AssetLedger document, IEnumerable<ProjectInfo> projects)
        {
            var data = ReadAssociations();
            if (!string.IsNullOrEmpty(document.Id)) Load(document.Id);
            if (string.IsNullOrEmpty(document.Id))
            {
                string id = Guid.NewGuid().ToString("N");
                var snapshot = new AssetLedger { Id = id, Source = document.Source, ImportedUtc = DateTime.UtcNow, Records = document.Records };
                string folder = Path.Combine(Root, id);
                Directory.CreateDirectory(folder);
                try
                {
                    // 原始文件仅复制留档，不修改、不继续依赖原文件的位置。
                    if (File.Exists(document.Source)) File.Copy(document.Source, Path.Combine(folder, "source" + Path.GetExtension(document.Source)), false);
                    AtomicWrite(Path.Combine(folder, "ledger.json"), snapshot);
                }
                catch
                {
                    // folder 是本次新建的 GUID 子目录，不涉及旧版本或原文件。
                    try { Directory.Delete(folder, true); } catch (IOException) { }
                    throw;
                }
                document.Id = id;
                document.ImportedUtc = snapshot.ImportedUtc;
            }
            foreach (var p in projects) data.Projects[Path.GetFullPath(p._PrjPath)] = document.Id;
            data.Last = document.Id;
            AtomicWrite(Path.Combine(Root, "associations.json"), data);
            PropertyDataManger.AllDatas = null;
            HefeiPropertyDataMange.AllDatas = null;
        }
        private static void AtomicWrite(string path, object value)
        {
            Directory.CreateDirectory(Path.GetDirectoryName(path));
            string temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                File.WriteAllText(temporary, JsonConvert.SerializeObject(value, Formatting.Indented), new UTF8Encoding(false));
                if (File.Exists(path)) File.Replace(temporary, path, path + ".bak");
                else File.Move(temporary, path);
            }
            finally { if (File.Exists(temporary)) File.Delete(temporary); }
        }

        internal static List<AssetRecord> Validate(AssetLedger document, ProjectInfo project)
        {
            if (document == null || document.Records == null) throw new AssetLedgerException("请先选择资产表。");
            int start = Math.Min(project._StartMile, project._EndMile), end = Math.Max(project._StartMile, project._EndMile);
            if (start == end) throw new AssetLedgerException("工程起终点相同，无法分段。");
            var unknown = document.Records.FirstOrDefault(r => string.IsNullOrWhiteSpace(r.RoadCode));
            if (unknown != null) throw new AssetLedgerException(unknown.Location + "：道路编号为空，无法确认所属工程。");
            string code = Code(project._RoadCode);
            var roadRows = document.Records.Where(r => Code(r.RoadCode) == code).ToList();
            if (roadRows.Count == 0) throw new AssetLedgerException("资产表中未匹配到道路编号 " + code + "。");

            string district = (project._District ?? "").Trim();
            var districtRows = roadRows.Where(r => string.IsNullOrWhiteSpace(r.District) || r.District.Trim() == district).ToList();
            if (districtRows.Count == 0)
            {
                string assetDistricts = string.Join("、", roadRows.Select(r => r.District.Trim()).Distinct());
                throw new AssetLedgerException("所属县区不匹配：工程为" + (district.Length == 0 ? "空" : district) + "，资产表为" + assetDistricts + "。");
            }

            var matches = districtRows.Where(r => r.Direction == 0 || r.Direction == project._Direction).ToList();
            if (matches.Count == 0)
            {
                string direction = project._Direction == 1 ? "上行" : project._Direction == -1 ? "下行" : "未指定";
                throw new AssetLedgerException("方向不匹配：工程方向为" + direction + "，资产表无对应方向记录。");
            }
            var invalid = matches.FirstOrDefault(r => !string.IsNullOrEmpty(r.Error) && (r.Start >= r.End || (r.End > start && r.Start < end)));
            if (invalid != null) throw new AssetLedgerException(invalid.Location + "：" + invalid.Error);
            var rows = matches.Where(r => r.End > start && r.Start < end).OrderBy(r => r.Start).ThenBy(r => r.End).ToList();
            int covered = start;
            AssetRecord previous = null;
            foreach (var row in rows)
            {
                if (row.Start >= row.End || row.Width <= 0 || double.IsNaN(row.Width) || double.IsInfinity(row.Width)) throw new AssetLedgerException(row.Location + "：桩号或宽度无效。");
                Grade(row.Grade); Material(row.Material);
                if (previous != null && row.Start < covered)
                    throw new AssetLedgerException("区间重叠：" + previous.Location + "（" + Range(previous) + "）与 " + row.Location + "（" + Range(row) + "）。");
                if (row.Start > covered) throw new AssetLedgerException("资产表未覆盖 " + (covered / 1000.0).ToString("0.###") + "～" + (row.Start / 1000.0).ToString("0.###") + "km。");
                covered = Math.Min(end, row.End);
                previous = row;
            }
            if (covered < end) throw new AssetLedgerException("资产表未覆盖 " + (covered / 1000.0).ToString("0.###") + "～" + (end / 1000.0).ToString("0.###") + "km。");
            return rows;
        }
        internal static string Range(AssetRecord row) { return (row.Start / 1000.0).ToString("0.###") + "～" + (row.End / 1000.0).ToString("0.###") + "km"; }
        internal static Dictionary<AssetRecord, string> RecordIssues(AssetLedger document)
        {
            var issues = document.Records.ToDictionary(r => r, r => string.IsNullOrEmpty(r.Error) ? new List<string>() : new List<string> { r.Error });
            foreach (var group in document.Records.Where(r => r.Start < r.End).GroupBy(r => new { Code = Code(r.RoadCode), District = r.District ?? "", r.Direction }))
            {
                AssetRecord previous = null;
                foreach (var row in group.OrderBy(r => r.Start).ThenBy(r => r.End))
                {
                    if (previous != null && row.Start < previous.End)
                    {
                        issues[row].Add("与 " + previous.Location + "（" + Range(previous) + "）重叠");
                        issues[previous].Add("与 " + row.Location + "（" + Range(row) + "）重叠");
                    }
                    if (previous == null || row.End > previous.End) previous = row;
                }
            }
            return issues.ToDictionary(item => item.Key, item => string.Join("；", item.Value));
        }
        internal static AssetProjectCheck Check(AssetLedger document, ProjectInfo project)
        {
            var result = new AssetProjectCheck { Project = project._RoadName, RoadCode = project._RoadCode, Range = (project._StartMile / 1000.0).ToString("0.###") + "～" + (project._EndMile / 1000.0).ToString("0.###") + "km" };
            try
            {
                var rows = Validate(document, project);
                BuildSegments(project, ToRows(rows), new Dictionary<string, int> { { "沥青", 0 }, { "水泥", 1 }, { "砂石", 2 } },
                    new Dictionary<string, int> { { "高速公路", 0 }, { "一级公路", 1 }, { "二级公路", 2 }, { "三级公路", 3 }, { "四级公路", 4 } });
                result.Valid = true; result.Status = "可出表"; result.Detail = rows.Count + " 条资产记录；范围覆盖完整";
            }
            catch (AssetLedgerException e) { result.Status = "需处理"; result.Detail = e.Message; }
            return result;
        }

        internal static List<RowRoad> Rows(ProjectInfo project)
        {
            return ToRows(Validate(ForProject(project), project));
        }
        internal static void WriteReportAudit(ProjectInfo project, string output)
        {
            var ledger = ForProject(project);
            var records = Validate(ledger, project);
            AtomicWrite(Path.Combine(output, "资产表出表依据.json"), new
            {
                RoadCode = project._RoadCode, Start = project._StartMile, End = project._EndMile,
                LedgerVersion = ledger.Id, Source = ledger.Source, ImportedUtc = ledger.ImportedUtc,
                ExportedUtc = DateTime.UtcNow, Records = records
            });
        }
        private static List<RowRoad> ToRows(IEnumerable<AssetRecord> records)
        {
            return records.Select(r => new RowRoad
            {
                RoadNum = r.RoadCode, StartMile = r.Start, EndMile = r.End, RoadType = Material(r.Material),
                Grad = Array.IndexOf(new[] { "高速公路", "一级公路", "二级公路", "三级公路", "四级公路" }, Grade(r.Grade)),
                RoadWid = r.Width, Unit = r.Unit ?? "", IsPub = r.Shared
            }).ToList();
        }
        internal static List<MilePart> BuildSegments(ProjectInfo project, List<RowRoad> rows, Dictionary<string, int> materials, Dictionary<string, int> grades)
        {
            int min = Math.Min(project._StartMile, project._EndMile), max = Math.Max(project._StartMile, project._EndMile);
            var points = rows.SelectMany(r => new[] { Math.Max(min, r.StartMile), Math.Min(max, r.EndMile) })
                .Concat(new[] { min, max }).Where(m => m >= min && m <= max).Distinct().OrderBy(m => m).ToList();
            if (project._Direction < 0) points.Reverse();
            var result = new List<MilePart>();
            for (int i = 0; i < points.Count; i++)
            {
                double probe = i + 1 < points.Count ? ((double)points[i] + points[i + 1]) / 2 : ((double)points[i - 1] + points[i]) / 2;
                var row = rows.SingleOrDefault(r => probe >= r.StartMile && probe < r.EndMile);
                if (row == null) throw new AssetLedgerException("资产分段未覆盖桩号 " + probe + "m。");
                string grade = new[] { "高速公路", "一级公路", "二级公路", "三级公路", "四级公路" }[row.Grad];
                int material, gradeValue;
                if (!materials.TryGetValue(row.RoadType, out material) || !grades.TryGetValue(grade, out gradeValue)) throw new AssetLedgerException("当前评价标准不支持资产表中的材质或等级。");
                int dmi = project.Mile2Dmi(points[i]);
                // width 只供报表的路面宽度列使用；指标分母仍使用 RoadConfig.DetectWidth。
                var point = new MilePart { mile = points[i], dmi = dmi, roadtype = material, roaddegree = gradeValue, degreestr = grade,
                    width = row.RoadWid, unit = row.Unit, isPub = row.IsPub, isZC = true };
                point.roadtypelist.Add(new RoadTypePart { mile = point.mile, dmi = dmi, roadtype = material });
                result.Add(point);
            }
            if (result.Count < 2 || result.Zip(result.Skip(1), (a, b) => Math.Abs(a.dmi - b.dmi)).Any(length => length == 0))
                throw new AssetLedgerException("资产分段对应的采集里程无效，请检查桩号标定。");
            return result;
        }

        internal static bool MatchesMaterial(List<MilePart> segments, int mile, string material)
        {
            if (segments == null || segments.Count < 2) return false;
            bool ascending = segments[segments.Count - 1].mile > segments[0].mile;
            // 按行进方向采用左闭右开，分界点只计入下一单元，避免重复统计。
            int low = 0, high = segments.Count - 1;
            while (low < high)
            {
                int mid = (low + high + 1) / 2;
                if (ascending ? segments[mid].mile <= mile : segments[mid].mile >= mile) low = mid;
                else high = mid - 1;
            }
            if (low == segments.Count - 1 || (ascending ? mile < segments[0].mile : mile > segments[0].mile)) return false;
            string[] names = { "沥青", "水泥", "砂石" };
            string normalized;
            try { normalized = Material(material); }
            catch (AssetLedgerException) { return false; }
            return segments[low].roadtype >= 0 && segments[low].roadtype < names.Length
                && string.Equals(names[segments[low].roadtype], normalized, StringComparison.Ordinal);
        }

        internal static void WriteSegmentDescriptions(string projectPath, List<MilePart> segments)
        {
            var grades = new List<string>();
            var materials = new List<string>();
            string[] names = { "沥青路面", "水泥混凝土路面", "砂石路面" };
            for (int i = 0; i + 1 < segments.Count; i++)
            {
                string range = string.Format(System.Globalization.CultureInfo.InvariantCulture, "{0:0.000}-{1:0.000}km", segments[i].mile / 1000.0, segments[i + 1].mile / 1000.0);
                grades.Add(range + segments[i].degreestr);
                materials.Add(range + names[segments[i].roadtype]);
            }
            File.WriteAllLines(Path.Combine(projectPath, "DegreeInfo.txt"), grades, Encoding.UTF8);
            File.WriteAllLines(Path.Combine(projectPath, "RoadTypeInfo.txt"), materials, Encoding.UTF8);
        }
    }
}
