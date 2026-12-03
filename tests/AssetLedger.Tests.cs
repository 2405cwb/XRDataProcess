using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.Serialization;
using System.Text;
using System.Windows.Forms;
using Newtonsoft.Json;
using XRDataProcess;

internal static class AssetLedgerTests
{
    private static readonly BindingFlags Flags = BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Static | BindingFlags.Instance;
    private static readonly Assembly App = typeof(ProjectInfo).Assembly;
    private static int count;
    private static void Check(bool pass, string message) { count++; if (!pass) throw new Exception(message); }
    private static void Reject(Action action, string fragment)
    {
        try { action(); } catch (AssetLedgerException ex) { Check(ex.Message.Contains(fragment), ex.Message); return; }
        throw new Exception("Expected rejection: " + fragment);
    }
    private static ProjectInfo Project(string path, int start = 0, int end = 1668)
    {
        var p = (ProjectInfo)FormatterServices.GetUninitializedObject(typeof(ProjectInfo));
        p._PrjPath = path; p._RoadName = "资产分段验证"; p._RoadCode = "CR69"; p._District = "平昌县";
        p._StartMile = start; p._EndMile = end; p._EndDmi = Math.Abs(end - start); p._Direction = end > start ? 1 : -1;
        p._RoadType = 1; p._RoadGrade = "四级公路"; p._IsIRIMTD = true;
        var map = new double[,] { { 0, start }, { p._EndDmi, end } };
        typeof(ProjectInfo).GetField("_DmiMileLen", Flags).SetValue(p, 2);
        typeof(ProjectInfo).GetField("_DmiMile", Flags).SetValue(p, map);
        typeof(ProjectInfo).GetField("_D2MScale", Flags).SetValue(p, new double[] { p._Direction, p._Direction });
        return p;
    }
    private static AssetRecord Row(int start, int end, string location = "测试行")
    {
        return new AssetRecord { RoadCode = "CR69", Start = start, End = end, Width = 3.2, Material = "水泥", Grade = "四级公路", Location = location };
    }
    private static readonly Dictionary<string, int> Materials = new Dictionary<string, int> { { "沥青", 0 }, { "水泥", 1 }, { "砂石", 2 } };
    private static readonly Dictionary<string, int> Grades = new Dictionary<string, int> { { "高速公路", 0 }, { "一级公路", 1 }, { "二级公路", 2 }, { "三级公路", 3 }, { "四级公路", 4 } };

    [STAThread]
    private static int Main()
    {
        Console.OutputEncoding = Encoding.UTF8;
        string root = Path.Combine(Path.GetTempPath(), "AssetLedgerTests-" + Guid.NewGuid().ToString("N"));
        Directory.CreateDirectory(root);
        try
        {
            var settingType = App.GetType("XRDataProcess.XRSetting", true);
            var settings = FormatterServices.GetUninitializedObject(settingType);
            settingType.GetField("singleInstance", Flags).SetValue(null, settings);
            settingType.GetField("ParmStyle", Flags).SetValue(settings, StandardParmType.RuralRoadlowLevel);
            settingType.GetField("ExcelType", Flags).SetValue(settings, 0);
            settingType.GetField("MergeShortRuralSegments", Flags).SetValue(settings, true);
            settingType.GetField("sheetRoundingOffNum", Flags).SetValue(settings, 5);
            AssetLedgerService.StorageOverride = Path.Combine(root, "library");
            App.GetType("XRDataProcess.AssetLedgerService", true).GetField("StorageOverride", Flags).SetValue(null, AssetLedgerService.Root);
            Check(AssetLedgerService.Mileage("K1+668", false) == 1668, "K mileage");
            Check(AssetLedgerService.Mileage("1.668", true) == 1668, "km mileage");
            Check(AssetLedgerService.Mileage("1668", false) == 1668, "m mileage");
            Reject(() => AssetLedgerService.Mileage("1.6685", true), "整米");
            Reject(() => AssetLedgerService.Mileage("K1+1668", true), "小于1000");
            var p = Project(Path.Combine(root, "project"));
            var doc = new AssetLedger { Records = new List<AssetRecord> { Row(0, 1500, "第2行"), Row(1500, 1668, "第3行") } };
            Check(AssetLedgerService.Check(doc, p).Valid, "Adjacent touching ranges must pass");
            doc.Records.Add(Row(0, 572, "第4行"));
            Reject(() => AssetLedgerService.Validate(doc, p), "区间重叠");
            doc.Records.RemoveAt(2);
            doc.Records.Add(Row(1668, 1800, "范围外"));
            Check(AssetLedgerService.Validate(doc, p).Count == 2, "Outside range must not add segments");
            doc.Records.RemoveAt(2);
            var duplicate = new AssetLedger { Records = new List<AssetRecord> { Row(0, 1668), Row(0, 1668) } };
            Reject(() => AssetLedgerService.Validate(duplicate, p), "区间重叠");
            Check(AssetLedgerService.RecordIssues(duplicate).Count(item => item.Value.Contains("重叠")) == 2, "Overlapping records must be highlighted");
            var gap = new AssetLedger { Records = new List<AssetRecord> { Row(0, 1400), Row(1500, 1668) } };
            Reject(() => AssetLedgerService.Validate(gap, p), "未覆盖");
            p._RoadCode = "CR690"; Reject(() => AssetLedgerService.Validate(doc, p), "未匹配"); p._RoadCode = "CR69";
            var otherCounty = Row(0, 1668); otherCounty.District = "其他县";
            Reject(() => AssetLedgerService.Validate(new AssetLedger { Records = new List<AssetRecord> { otherCounty } }, p),
                "所属县区不匹配：工程为" + p._District + "，资产表为其他县");
            doc.Records.Add(otherCounty); Check(AssetLedgerService.Validate(doc, p).Count == 2, "County isolation"); doc.Records.Remove(otherCounty);
            var opposite = Row(0, 1668); opposite.Direction = -1;
            Reject(() => AssetLedgerService.Validate(new AssetLedger { Records = new List<AssetRecord> { opposite } }, p),
                "方向不匹配：工程方向为上行");
            doc.Records.Add(opposite); Check(AssetLedgerService.Validate(doc, p).Count == 2, "Direction isolation"); doc.Records.Remove(opposite);

            string template = Path.Combine(root, "sample.xlsx");
            AssetLedgerExcel.WriteTemplate(template);
            var tables = AssetLedgerExcel.Read(template);
            Check(tables.Count == 1 && tables[0].Rows.Count == 2, "Template round trip");
            var mapping = AssetLedgerExcel.Match(tables[0].Rows[0]);
            Check(mapping.Take(6).All(i => i >= 0), "Header auto mapping");
            var parsed = AssetLedgerExcel.ConvertSheet(template, tables[0], 0, mapping, true);
            Check(parsed.Records[0].Start == 0 && parsed.Records[0].End == 1500 && parsed.Records[0].Error == "", "Excel parsing");
            mapping[0] = -1; Reject(() => AssetLedgerExcel.ConvertSheet(template, tables[0], 0, mapping, true), "必填");
            mapping = AssetLedgerExcel.Match(tables[0].Rows[0]); mapping[0] = mapping[1];
            Reject(() => AssetLedgerExcel.ConvertSheet(template, tables[0], 0, mapping, true), "同一源列");
            var custom = new AssetSheet { Name = "非标资产", Rows = new List<string[]> {
                new[] { "标题" }, new[] { "路线编码", "起点里程(m)", "终点里程(m)", "技术等级", "路面宽度", "路面类型" },
                new[] { "CR69", "0", "1668", "四级", "3.2", "水泥混凝土路面" } } };
            Check(AssetLedgerExcel.HeaderRow(custom) == 1, "Header detection");
            parsed = AssetLedgerExcel.ConvertSheet(template, custom, 1, AssetLedgerExcel.Match(custom.Rows[1]), false);
            Check(parsed.Records[0].End == 1668 && parsed.Records[0].Grade == "四级公路", "Alternate columns and metres");

            string customer = @"C:\Users\cwb\Desktop\新建文件夹\资产表测试\propertyInfo.db";
            if (File.Exists(customer))
            {
                var legacy = AssetLedgerService.ReadDatabase(customer);
                Check(legacy.Records.Count > 0 && legacy.Records.All(r => !string.IsNullOrEmpty(r.Location)), "Read customer database without changing its records");
            }
            doc.Source = template;
            var p2 = Project(Path.Combine(root, "another-project"));
            AssetLedgerService.SaveAndBind(doc, new[] { p });
            string id = doc.Id;
            Check(AssetLedgerService.ForProject(p).Id == id, "Project association persisted");
            var replacement = new AssetLedger { Source = template, Records = new List<AssetRecord> { Row(0, 1668) } };
            AssetLedgerService.SaveAndBind(replacement, new[] { p2 });
            Check(AssetLedgerService.ForProject(p).Id == id && AssetLedgerService.ForProject(p2).Id != id, "Projects must not overwrite each other");
            Check(AssetLedgerService.Suggested(new[] { p, p2 }, false) == null, "Mixed bindings must not be silently unified");
            Check(AssetLedgerService.Suggested(new[] { p }).Id == replacement.Id, "Management must offer the most recent table across tasks, without activating it");
            Check(File.Exists(Path.Combine(AssetLedgerService.Root, id, "source.xlsx")), "Source retained in user library");
            string original = File.ReadAllText(Path.Combine(AssetLedgerService.Root, "associations.json"));
            var failure = new AssetLedger { Source = template, Records = doc.Records };
            using (var locked = new FileStream(template, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
            {
                try { AssetLedgerService.SaveAndBind(failure, new[] { p }); throw new Exception("Expected copy failure"); }
                catch (IOException) { Check(failure.Id == null, "Failed import must not gain a committed ID"); }
            }
            Check(File.ReadAllText(Path.Combine(AssetLedgerService.Root, "associations.json")) == original, "Failed import changed associations");
            AssetLedgerService.SaveAndBind(failure, new[] { p2 });
            Check(failure.Id != null, "Failed import must be retryable");
            // 使用生产程序集的资产管理器，验证完整的桩号和 DMI 节点。
            PropertyDataManger.GetInstance(p);
            var points = new List<MilePart>();
            PropertyDataManger.updateInfo(ref points, Materials, Grades);
            Check(points.Select(x => x.mile).SequenceEqual(new[] { 0, 1500, 1668 }), "Asset boundaries");
            Check(points.Select(x => x.dmi).SequenceEqual(new[] { 0, 1500, 1668 }), "DMI must not remain zero");
            Check(points.All(x => x.width == 3.2 && x.roaddegree == 4 && x.isZC), "Segment attributes");
            var down = Project(p._PrjPath, 1668, 0);
            PropertyDataManger.GetInstance(down); var reverse = new List<MilePart>(); PropertyDataManger.updateInfo(ref reverse, Materials, Grades);
            Check(reverse.Select(x => x.mile).SequenceEqual(new[] { 1668, 1500, 0 }), "Downward order");
            Check(reverse.Select(x => x.dmi).SequenceEqual(new[] { 0, 168, 1668 }), "Downward DMI");
            var clipped = Project(p._PrjPath, 100, 1600);
            PropertyDataManger.GetInstance(clipped); var cut = new List<MilePart>(); PropertyDataManger.updateInfo(ref cut, Materials, Grades);
            Check(cut.Select(x => x.mile).SequenceEqual(new[] { 100, 1500, 1600 }), "Project boundary clipping");
            VerifySegmentationRules(p, settings, root);
            VerifyTaogeProject(root);

            string projectData = @"C:\Users\cwb\Desktop\新建文件夹\资产表测试\9组组道0-1.702_上行__四川省_巴中市_平昌县_20261018_163924";
            if (File.Exists(Path.Combine(projectData, "IRIMTD", "DAQ0", "IRI_10m.txt")))
            {
                var global = App.GetType("XRDataProcess.GlobalExcel", true);
                var method = global.GetMethods(Flags).Single(m => m.Name == "GetIRIMeanVal" && m.GetParameters()[2].ParameterType == typeof(List<MilePart>));
                object[] args = { p, new DirectoryInfo(projectData), points, null, null, true };
                Check((bool)method.Invoke(null, args), "IRI source read");
                var iri = (double[])args[3];
                Check(Math.Abs(iri[0] - 10.16713) < 0.000001 && Math.Abs(iri[1] - 9.71976) < 0.000001, "IRI must use different segment samples");
                Console.WriteLine("Customer IRI: " + string.Join(", ", iri.Select(v => v.ToString("F5"))));
            }
            AssetLedgerService.WriteReportAudit(p, root);
            Check(File.Exists(Path.Combine(root, "资产表出表依据.json")), "Report provenance");
            RenderWindows(p, template);
            RenderStreetWindow(p);
            VerifyHistoryFailures(p, template);
            Console.WriteLine("PASS: " + count + " asset import, validation, persistence, segmentation, DMI, IRI and UI checks");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally
        {
            if (!Path.GetFullPath(root).StartsWith(Path.GetTempPath(), StringComparison.OrdinalIgnoreCase) || !Path.GetFileName(root).StartsWith("AssetLedgerTests-")) throw new Exception("Unsafe test cleanup");
            Directory.Delete(root, true);
        }
    }
    private static List<MilePart> UnitPoints(params int[] miles)
    {
        return miles.Select(m => new MilePart { mile = m, dmi = m, roadtype = 1, roaddegree = 4, degreestr = "四级公路",
            roadtypelist = new List<RoadTypePart> { new RoadTypePart { mile = m, dmi = m, roadtype = 1 } } }).ToList();
    }
    private static IDisposable TaskScope(bool enabled)
    {
        return (IDisposable)App.GetType("XRDataProcess.AssetLedgerService", true).GetMethod("SegmentationScope", Flags).Invoke(null, new object[] { enabled });
    }
    private static void VerifySegmentationRules(ProjectInfo project, object settings, string root)
    {
        var global = App.GetType("XRDataProcess.GlobalExcel", true);
        var merge = global.GetMethod("MergeShortRuralEvaluationUnits", Flags);
        Action<List<MilePart>> apply = points => merge.Invoke(null, new object[] { points, 500.0, 1500.0 });
        var tail = UnitPoints(0, 1000, 1499); apply(tail);
        Check(tail.Select(p => p.mile).SequenceEqual(new[] { 0, 1499 }), "499m tail must merge despite different material-node coordinates");
        var exact = UnitPoints(0, 1000, 1500); apply(exact); Check(exact.Count == 3, "500m must not merge");
        var shortRoad = UnitPoints(0, 240); apply(shortRoad); Check(shortRoad.Count == 2, "Short whole road retained");
        var head = UnitPoints(850, 1000, 2000); apply(head); Check(head.Select(p => p.mile).SequenceEqual(new[] { 850, 2000 }), "Short first interval");
        var reverse = UnitPoints(1499, 1000, 0); apply(reverse); Check(reverse.Select(p => p.mile).SequenceEqual(new[] { 1499, 0 }), "Descending short first interval");
        var material = UnitPoints(0, 1000, 1300); material[1].roadtype = 0; apply(material); Check(material.Count == 3, "Do not cross material change");
        var grade = UnitPoints(0, 1000, 1300); grade[1].roaddegree = 3; apply(grade); Check(grade.Count == 3, "Do not cross grade change");
        var junction = UnitPoints(0, 1000, 1300); junction[1].roadcross = 1; apply(junction); Check(junction.Count == 3, "Do not cross road junction");
        var mixed = UnitPoints(0, 1000, 1300); mixed[0].roadtypelist.Add(new RoadTypePart { mile = 500, roadtype = 0 }); apply(mixed); Check(mixed.Count == 3, "Mixed material unit must retain boundary");
        var chained = UnitPoints(0, 200, 400, 1000, 1400); apply(chained);
        Check(chained[0].mile == 0 && chained.Last().mile == 1400 && chained.Zip(chained.Skip(1), (a,b) => b.mile-a.mile).All(n => n > 0 && n <= 1500), "Merge conserves extent, order and maximum length");
        int[] once = chained.Select(p => p.mile).ToArray(); apply(chained); Check(chained.Select(p => p.mile).SequenceEqual(once), "Merging is idempotent");

        var st = settings.GetType();
        Directory.CreateDirectory(project._PrjPath);
        st.GetField("MergeShortRuralSegments", Flags).SetValue(settings, false);
        st.GetField("zcSplit", Flags).SetValue(settings, false);
        var normal = UnitPoints(0).ToList();
        var method = global.GetMethod("GetAllMilePart", Flags);
        object[] args = { project._PrjPath, project, 1000, 1, Grades.Keys.ToArray(), normal, Materials, Grades };
        // 同一路段验证开关关闭时保留 400m 尾段，打开时合并。
        var small = Project(project._PrjPath, 0, 1400); args[1] = small;
        method.Invoke(null, args);
        Check(((List<MilePart>)args[5]).Select(p => p.mile).SequenceEqual(new[] { 0, 1000, 1400 }), "Turning merge off preserves the short tail");
        st.GetField("MergeShortRuralSegments", Flags).SetValue(settings, true);
        args[5] = UnitPoints(0); method.Invoke(null, args);
        Check(((List<MilePart>)args[5]).Select(p => p.mile).SequenceEqual(new[] { 0, 1400 }), "Turning merge on merges the short tail");
        st.GetField("zcSplit", Flags).SetValue(settings, true);
        args[1] = project; args[2] = 100; args[5] = UnitPoints(0);
        using (TaskScope(true)) method.Invoke(null, args);
        Check(((List<MilePart>)args[5]).Select(p => p.mile).SequenceEqual(new[] { 0, 1500, 1668 }), "Asset export ignores report spacing and short-tail merge");
        Check(File.ReadAllText(Path.Combine(project._PrjPath, "RoadTypeInfo.txt")).Contains("1.500-1.668km水泥"), "Asset descriptions regenerated from actual boundaries");
        st.GetField("zcSplit", Flags).SetValue(settings, false);
        st.GetField("hefeiOutExcel2", Flags).SetValue(settings, true);
        args[5] = UnitPoints(0); method.Invoke(null, args);
        Check(((List<MilePart>)args[5]).Count > 3 && ((List<MilePart>)args[5])[1].mile == 100, "Other outputs must ignore stale global/template asset switches");
        args[5] = UnitPoints(0);
        using (TaskScope(true)) method.Invoke(null, args);
        Check(((List<MilePart>)args[5]).Count == 3, "Explicit task scope retains asset boundaries");
        using (TaskScope(true))
        {
            using (TaskScope(false)) { args[5] = UnitPoints(0); method.Invoke(null, args); Check(((List<MilePart>)args[5]).Count > 3, "Nested independent task must ignore outer asset task"); }
            args[5] = UnitPoints(0); method.Invoke(null, args); Check(((List<MilePart>)args[5]).Count == 3, "Nested task restores previous scope");
        }
        st.GetField("hefeiOutExcel2", Flags).SetValue(settings, false);
        st.GetField("MergeShortRuralSegments", Flags).SetValue(settings, true);

        var rows = new List<HNDtos.RowRoad> {
            new HNDtos.RowRoad { StartMile = 0, EndMile = 800, Grad = 4, RoadType = "沥青", RoadWid = 9.5 },
            new HNDtos.RowRoad { StartMile = 800, EndMile = 1668, Grad = 4, RoadType = "水泥", RoadWid = 2.5 } };
        var configType = App.GetType("XRDataProcess.RoadConfig", true);
        var config = configType.GetMethod("GetInstance", Flags).Invoke(null, null);
        var widthField = configType.GetField("DetectWidth", Flags);
        double detectWidth = (double)widthField.GetValue(config);
        var segmented = AssetLedgerService.BuildSegments(project, rows, Materials, Grades);
        Check(segmented.Select(p => p.mile).SequenceEqual(new[] { 0, 800, 1668 }), "Mixed asset material boundaries");
        Check(segmented[0].width == 9.5 && segmented[1].width == 2.5 && (double)widthField.GetValue(config) == detectWidth, "Asset width retained for reporting only, detection width unchanged");
        Check(AssetLedgerService.MatchesMaterial(segmented, 300, "沥青") && !AssetLedgerService.MatchesMaterial(segmented, 300, "水泥"), "Exclude mismatched disease material");
        Check(!AssetLedgerService.MatchesMaterial(segmented, 800, "沥青") && AssetLedgerService.MatchesMaterial(segmented, 800, "水泥"), "Boundary belongs only to next asset segment");
        Check(!AssetLedgerService.MatchesMaterial(segmented, -1, "沥青") && !AssetLedgerService.MatchesMaterial(segmented, 1668, "水泥"), "Outside asset range excluded");
        var descending = AssetLedgerService.BuildSegments(Project(project._PrjPath, 1668, 0), rows, Materials, Grades);
        Check(AssetLedgerService.MatchesMaterial(descending, 800, "沥青") && !AssetLedgerService.MatchesMaterial(descending, 800, "水泥"), "Descending boundary belongs only to next segment");
        VerifyDiseaseImport(global, settings, configType, config, project, segmented);
    }
    private static void VerifyTaogeProject(string root)
    {
        string customer = @"C:\Users\cwb\Desktop\job\01二维公路软件\资产表排查\X013510403_陶格路_上行_1_四川省_攀枝花市_西区_20261002_165137\资产表样例演示.xlsx";
        if (!File.Exists(customer)) return;
        var sheet = AssetLedgerExcel.Read(customer).Single();
        int header = AssetLedgerExcel.HeaderRow(sheet);
        var ledger = AssetLedgerExcel.ConvertSheet(customer, sheet, header, AssetLedgerExcel.Match(sheet.Rows[header]), true);
        var project = Project(Path.Combine(root, "taoge"), 0, 4414);
        project._RoadCode = "X013510403"; project._RoadName = "陶格路"; project._District = "西区";
        var rows = AssetLedgerService.Validate(ledger, project);
        Check(rows.Count == 5, "Taoge full project must match five asset rows");
        Check(AssetLedgerService.Check(ledger, project).Range == "0～4.414km", "Taoge full project display range");
        var segmentRows = rows.Select(r => new HNDtos.RowRoad { StartMile = r.Start, EndMile = r.End,
            RoadNum = r.RoadCode, RoadWid = r.Width, RoadType = "水泥", Grad = 4 }).ToList();
        var points = AssetLedgerService.BuildSegments(project, segmentRows, Materials, Grades);
        Check(points.Select(p => p.mile).SequenceEqual(new[] { 0, 1000, 2000, 3000, 4000, 4414 }), "Taoge asset segment boundaries clipped to project end");
        project._StartMile = 3020; project._EndMile = 4000;
        Check(AssetLedgerService.Validate(ledger, project).Count == 1, "Stale report range reproduces single matched row");
        Console.WriteLine("Taoge verified: full 0-4.414km = 5 rows; stale 3.02-4km = 1 row.");
    }

    private static void VerifyDiseaseImport(Type global, object settings, Type configType, object config, ProjectInfo project, List<MilePart> segments)
    {
        App.GetType("XRDataProcess.RoadDiseaseTypes", true).GetMethod("LoadAutoDectRoadDisParm", Flags).Invoke(null, null);
        foreach (var pair in new Dictionary<string, object> { { "ImageWidth", 100 }, { "ImageHeight", 100 }, { "PartWidthNum", 50 }, { "PartHeightNum", 20 }, { "WidthScale", 0.032 }, { "HeightScale", 0.02 } })
            configType.GetField(pair.Key, Flags).SetValue(config, pair.Value);
        string camera = Path.Combine(project._PrjPath, "RoadImg", "Camera0"); Directory.CreateDirectory(camera);
        File.WriteAllLines(Path.Combine(camera, "Road2Mile.txt"), new[] { "10 \\10.jpg", "900 \\900.jpg" });
        foreach (int mile in new[] { 10, 900 })
        {
            File.WriteAllLines(Path.Combine(camera, mile + ".jpg.txt"), new[] { "0 0 20 20 纵向裂缝.重 桩号:K0+000 沥青", "0 0 20 20 裂缝.重 桩号:K0+000 水泥" });
            File.WriteAllLines(Path.Combine(camera, mile + ".jpg_PartClass.txt"), new[] { "纵向裂缝.重 桩号:K0+000 沥青 0-1-", "裂缝.重 桩号:K0+000 水泥 0-1-" });
        }
        settings.GetType().GetField("zcSplit", Flags).SetValue(settings, true);
        foreach (string methodName in new[] { "GetAllDis", "GetSmallRectAllDis", "GetSmallRectAllDis_Select" })
        {
            var method = global.GetMethods(Flags).Single(m => m.IsPublic && m.Name == methodName && m.GetParameters().Length == (methodName == "GetAllDis" ? 12 : 10));
            var args = new object[method.GetParameters().Length];
            object[] input = { project._PrjPath, project, 1, Grades, new double[0], new int[0], null, null, new double[0], segments };
            Array.Copy(input, args, input.Length);
            if (args.Length > 10) { args[10] = null; args[11] = false; }
            using (TaskScope(true)) method.Invoke(null, args);
            var diseases = ((System.Collections.IEnumerable)args[6]).Cast<object>().ToList();
            Check(diseases.Count == 2, methodName + " must exclude both wrong-material records");
            Check(diseases.All(d => (int)d.GetType().GetField("m_mile").GetValue(d) < 800
                ? (string)d.GetType().GetField("RoadType").GetValue(d) == "沥青"
                : (string)d.GetType().GetField("RoadType").GetValue(d) == "水泥"), methodName + " material-to-segment association");
        }
        settings.GetType().GetField("zcSplit", Flags).SetValue(settings, false);
    }
    private static void RenderWindows(ProjectInfo p, string template)
    {
        Application.EnableVisualStyles();
        var settingType = App.GetType("XRDataProcess.XRSetting", true);
        var settings = settingType.GetField("singleInstance", Flags).GetValue(null);
        settingType.GetField("zcSplit", Flags).SetValue(settings, true);
        var settingsFormType = App.GetType("XRDataProcess.软件设置", true);
        using (var settingsForm = (Form)Activator.CreateInstance(settingsFormType))
        {
            Check(settingsForm.Controls.Find("checkBox8", true).Length == 0, "The settings dialog must not select asset segmentation");
        }
        var service = App.GetType("XRDataProcess.AssetLedgerService", true);
        var document = service.GetMethod("ForProject", Flags).Invoke(null, new object[] { p });
        var dialogType = App.GetType("XRDataProcess.AssetLedgerDialog", true);
        var list = new List<ProjectInfo> { p };
        using (var dialog = (Form)Activator.CreateInstance(dialogType, Flags, null, new object[] { list, false, document }, null))
        {
            dialog.Show(); Application.DoEvents();
            var grid = (DataGridView)dialogType.GetField("projectGrid", Flags).GetValue(dialog);
            Check(grid.Rows.Count == 1 && Convert.ToString(grid.Rows[0].Cells[3].Value) == "可出表", "Project validation UI");
            using (var bitmap = new Bitmap(dialog.Width, dialog.Height)) { dialog.DrawToBitmap(bitmap, new Rectangle(0, 0, dialog.Width, dialog.Height)); bitmap.Save(Path.Combine(Path.GetTempPath(), "xr-asset-manager.png")); }
            // 通过实际 Excel 读取器和字段对应事件，验证导入窗口，不调起文件选择器。
            var excel = App.GetType("XRDataProcess.AssetLedgerExcel", true);
            object tables = excel.GetMethod("Read", Flags).Invoke(null, new object[] { template });
            dialogType.GetField("tables", Flags).SetValue(dialog, tables);
            dialogType.GetField("changing", Flags).SetValue(dialog, true);
            var sheets = (ComboBox)dialogType.GetField("sheets", Flags).GetValue(dialog);
            sheets.Items.Add("资产表"); sheets.SelectedIndex = 0;
            ((TextBox)dialogType.GetField("source", Flags).GetValue(dialog)).Text = template;
            dialogType.GetField("changing", Flags).SetValue(dialog, false);
            dialogType.GetMethod("SetMappingVisibility", Flags).Invoke(dialog, new object[] { true });
            dialogType.GetMethod("ChangeSheet", Flags).Invoke(dialog, new object[0]);
            Application.DoEvents();
            Check(((GroupBox)dialogType.GetField("mappingGroup", Flags).GetValue(dialog)).Visible, "Excel field correspondence must be shown");
            Check(((ComboBox[])dialogType.GetField("mappings", Flags).GetValue(dialog)).Take(6).All(c => c.SelectedIndex > 0), "Required columns auto selected in UI");
            using (var bitmap = new Bitmap(dialog.Width, dialog.Height)) { dialog.DrawToBitmap(bitmap, new Rectangle(0, 0, dialog.Width, dialog.Height)); bitmap.Save(Path.Combine(Path.GetTempPath(), "xr-asset-import.png")); }
            dialog.Font = new Font("Microsoft YaHei UI", 15F);
            dialogType.GetMethod("SetMappingVisibility", Flags).Invoke(dialog, new object[] { true });
            Application.DoEvents();
            var maps = (ComboBox[])dialogType.GetField("mappings", Flags).GetValue(dialog);
            foreach (var map in maps)
            {
                var label = map.Parent.Controls.OfType<Label>().Single();
                Check(label.Bottom <= map.Top && map.Bottom <= map.Parent.ClientSize.Height, "Large-font field labels and dropdowns must not overlap");
            }
            using (var bitmap = new Bitmap(dialog.Width, dialog.Height)) { dialog.DrawToBitmap(bitmap, new Rectangle(0, 0, dialog.Width, dialog.Height)); bitmap.Save(Path.Combine(Path.GetTempPath(), "xr-asset-import-large.png")); }
            dialog.Close();
        }
        var exportType = App.GetType("XRDataProcess.导出路面报表区间", true);
        using (var dialog = (Form)Activator.CreateInstance(exportType, new object[] { 1, list }))
        {
            dialog.Load -= (EventHandler)Delegate.CreateDelegate(typeof(EventHandler), dialog, exportType.GetMethod("ExcelDis_Load", Flags));
            dialog.Show(); Application.DoEvents();
            var combo = (ComboBox)exportType.GetField("assetMode", Flags).GetValue(dialog);
            Check(combo.Items.Count == 2 && combo.SelectedIndex == 0 && combo.Text == "常规分段", "Rural default must be normal, no optional 500m mode");
            bool oldAsset = (bool)settingType.GetField("zcSplit", Flags).GetValue(settings);
            bool oldMerge = (bool)settingType.GetField("MergeShortRuralSegments", Flags).GetValue(settings);
            Check((bool)exportType.GetMethod("CommitAssetOptions", Flags).Invoke(dialog, null), "Normal report selection can be committed");
            Check((bool)settingType.GetField("zcSplit", Flags).GetValue(settings) == oldAsset && (bool)settingType.GetField("MergeShortRuralSegments", Flags).GetValue(settings) == oldMerge, "Report dialog must not modify global segmentation flags");
            Check(dialog.Controls.Cast<Control>().Any(c => c.Dock == DockStyle.Bottom), "Export commands must remain visible");
            foreach (Control control in dialog.Controls) Console.WriteLine("Export layout: " + control.GetType().Name + " " + control.Dock + " " + control.Bounds);
            Check(dialog.Controls.Cast<Control>().Single(c => c.Dock == DockStyle.Fill).Top >= 70, "Segmentation strip hidden by report contents");
            var strip = dialog.Controls.OfType<TableLayoutPanel>().Single();
            var button = strip.Controls.Cast<Control>().Single(c => c.Text == "选择 / 查看资产表");
            Check(button.Width >= TextRenderer.MeasureText(button.Text, button.Font).Width + 20 && button.Right <= strip.ClientSize.Width, "Asset source command must fit without clipping");
            using (var bitmap = new Bitmap(dialog.Width, dialog.Height)) { dialog.DrawToBitmap(bitmap, new Rectangle(0, 0, dialog.Width, dialog.Height)); bitmap.Save(Path.Combine(Path.GetTempPath(), "xr-asset-report-options.png")); }
            dialog.Close();
        }
        settingType.GetField("zcSplit", Flags).SetValue(settings, false);
    }
    private static void VerifyHistoryFailures(ProjectInfo project, string template)
    {
        var dialogType = App.GetType("XRDataProcess.AssetLedgerDialog", true);
        var projects = new List<ProjectInfo> { project };
        string id = AssetLedgerService.Suggested(projects).Id;
        string snapshot = Path.Combine(AssetLedgerService.Root, id, "ledger.json");
        string content = File.ReadAllText(snapshot);
        File.Move(template, template + ".moved");
        try
        {
            using (var dialog = (Form)Activator.CreateInstance(dialogType, Flags, null, new object[] { projects, true, null }, null))
            {
                dialog.Show(); Application.DoEvents();
                Check(dialogType.GetProperty("Document", Flags).GetValue(dialog) != null, "Missing original source must not discard a valid saved import");
                Check(((Label)dialogType.GetField("status", Flags).GetValue(dialog)).Text.Contains("源文件不存在"), "Missing source warning must be visible");
                dialog.Close();
            }
        }
        finally { File.Move(template + ".moved", template); }
        foreach (bool missing in new[] { true, false })
        {
            if (missing) File.Move(snapshot, snapshot + ".saved"); else File.WriteAllText(snapshot, "{broken-json");
            try
            {
                using (var dialog = (Form)Activator.CreateInstance(dialogType, Flags, null, new object[] { projects, true, null }, null))
                {
                    dialog.Show(); Application.DoEvents();
                    Check(dialogType.GetProperty("Document", Flags).GetValue(dialog) == null, "Broken history must not silently fall back to another asset database");
                    Check(!((Control)dialogType.GetField("accept", Flags).GetValue(dialog)).Enabled, "Broken import must not be confirmable");
                    Check(((Label)dialogType.GetField("status", Flags).GetValue(dialog)).Text.Contains("不可用"), "History error must survive preview refresh");
                    dialog.Close();
                }
            }
            finally { if (missing) File.Move(snapshot + ".saved", snapshot); else File.WriteAllText(snapshot, content); }
        }
    }
    private static void RenderStreetWindow(ProjectInfo project)
    {
        var settingsType = App.GetType("XRDataProcess.XRSetting", true);
        var settings = settingsType.GetField("singleInstance", Flags).GetValue(null);
        settingsType.GetField("StreetIsExcel", Flags).SetValue(settings, new[] { true, false, false, false, false, false, false });
        settingsType.GetField("StreetLenExcel", Flags).SetValue(settings, Enumerable.Repeat("1000", 7).ToArray());
        var type = App.GetType("XRDataProcess.导出景观报表区间", true);
        var projects = new List<ProjectInfo> { project };
        foreach (var style in new[] { StandardParmType.RuralRoadlowLevel, StandardParmType.DegreeRoad2018 })
        {
            settingsType.GetField("ParmStyle", Flags).SetValue(settings, style);
            using (var dialog = (Form)Activator.CreateInstance(type, Flags, null, new object[] { projects }, null))
            {
                dialog.Show(); Application.DoEvents();
                var combo = (ComboBox)type.GetField("assetMode", Flags).GetValue(dialog);
                Check(combo.Items.Count == 2 && combo.SelectedIndex == 0, "TCI/SCI must open in independent normal mode");
                var ledger = type.GetField("pendingLedger", Flags).GetValue(dialog);
                Check(ledger != null && Convert.ToString(ledger.GetType().GetProperty("Id").GetValue(ledger)) == AssetLedgerService.Suggested(projects).Id, "TCI/SCI shares last imported asset history");
                Check((bool)type.GetMethod("CommitAssetOptions", Flags).Invoke(dialog, null), "TCI/SCI normal mode commit");
                combo.SelectedIndex = 1;
                Check((bool)type.GetMethod("CommitAssetOptions", Flags).Invoke(dialog, null), "TCI/SCI explicit asset preflight and binding");
                Check(type.GetField("button_SetExcelMile", Flags) == null, "Removed manual range control must not return");
                Check(!AssetLedgerService.UsesAssetSegments && !(bool)settingsType.GetField("zcSplit", Flags).GetValue(settings), "TCI/SCI dialog must not activate a global asset scope");
                var strip = dialog.Controls.OfType<TableLayoutPanel>().Single();
                var button = strip.Controls.Cast<Control>().Single(c => c.Text == "选择 / 查看资产表");
                Check(button.Width >= TextRenderer.MeasureText(button.Text, button.Font).Width + 20, "TCI/SCI asset command must not clip");
                var commands = dialog.Controls.Cast<Control>().Single(c => c.Dock == DockStyle.Bottom);
                using (var bitmap = new Bitmap(dialog.Width, dialog.Height))
                {
                    dialog.DrawToBitmap(bitmap, new Rectangle(0, 0, dialog.Width, dialog.Height));
                    bitmap.Save(Path.Combine(Path.GetTempPath(), "xr-street-options-" + style + ".png"));
                }
                Check(commands.Bottom <= dialog.ClientSize.Height && commands.Controls.Cast<Control>().All(c => c.Bottom <= commands.ClientSize.Height), "TCI/SCI command strip must remain visible: " + dialog.ClientSize + " / " + commands.Bounds + " / " + string.Join(", ", commands.Controls.Cast<Control>().Select(c => c.Text + c.Bounds)));
                dialog.Close();
            }
        }
        settingsType.GetField("ParmStyle", Flags).SetValue(settings, StandardParmType.RuralRoadlowLevel);
    }
}
