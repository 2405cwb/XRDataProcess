using System;
using System.IO;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.Serialization;
using HNRoadFormatConverter;
using HNRoadFormatConverter.Commons;
using HNRoadFormatConverter.Exporters;
using HNRoadFormatConverter.MyEntitys;

internal static class SelectedMetricsTests
{
    private static int checks;

    [STAThread]
    private static int Main(string[] args)
    {
        string runtime = Path.GetFullPath(args[0]);
        AppDomain.CurrentDomain.AssemblyResolve += (sender, e) =>
        {
            string name = new AssemblyName(e.Name).Name;
            string path = Path.Combine(runtime, name + ".dll");
            if (!File.Exists(path)) path = Path.Combine(runtime, name + ".exe");
            return File.Exists(path) ? Assembly.LoadFrom(path) : null;
        };
        try { Run(args[1]); return 0; }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static void Run(string workspace)
    {
        // 不读取实际工程，构造与“农村路仅选平整度”相同的中间目录。
        ProjectInfo project = (ProjectInfo)FormatterServices.GetUninitializedObject(typeof(ProjectInfo));
        project._DataDate = "20261023";
        project._DataTime = "123456";
        project.ConvertProName = "C078888888A";
        string source = Path.Combine(workspace, "source");
        Directory.CreateDirectory(Path.Combine(source, "IRI"));
        string metric = Path.Combine("IRI", "C078-IRI-0.1-20261023.txt");
        const string content = "桩号,左IRI,右IRI\r\n0.100,1.23,1.45\r\n";
        File.WriteAllText(Path.Combine(source, metric), content);
        project.ConvertPath = new DirectoryInfo(source);
        // 即使原工程含图片，也不能据此强制导出未选中的图片成果。
        project.RoadPicPath = Path.Combine(workspace, "raw", "RoadImg", "Camera0");
        project.StreetPicPath = Path.Combine(workspace, "raw", "StreetImg", "Camera0");
        Directory.CreateDirectory(project.RoadPicPath);
        Directory.CreateDirectory(project.StreetPicPath);

        foreach (string standardName in new[] {
            "公路路面技术状况自动化检测规程", "河南省单位一农村路定制", "湖南省单位一定制",
            "江苏省单位一定制", "河北省单位定制", "辽宁省2025单位定制" })
        {
            CityModelItem standard = (CityModelItem)Enum.Parse(typeof(CityModelItem), standardName);
            DirectoryInfo output = new DirectoryInfo(Path.Combine(workspace, standardName));
            FileHelpter.CopyFileAndDir(source, output.FullName);
            Check(!PictureExportService.HasRoadImageOutput(project, standard), "no road preflight: " + standardName);
            // 勾选图片但本次没有选择图片成果，应安全跳过。
            Check(PictureExportService.FindImageDirectory(output, project, standard, true) == null, "skip road: " + standardName);
            Check(PictureExportService.FindImageDirectory(output, project, standard, false) == null, "skip front: " + standardName);
            // 未勾选图片，缺少图片目录也应正常完成，且允许重复导出。
            PictureExportService.RemoveImageDirectories(output, standard);
            PictureExportService.RemoveImageDirectories(output, standard);

            Form1 form = (Form1)FormatterServices.GetUninitializedObject(typeof(Form1));
            BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
            typeof(Form1).GetField("currentStandard", flags).SetValue(form, standard);
            typeof(Form1).GetMethod("ConvertToCity", flags).Invoke(form, new object[] { output, project });
            Check(File.ReadAllText(Path.Combine(output.FullName, metric)) == content, "IRI retained: " + standardName);

            string frontRoot = standardName == "河南省单位一农村路定制" ? "景观图像"
                : standardName == "湖南省单位一定制" ? "前方图像" : "ViewImages";
            string roadRelative = Layout("Images", standardName, project);
            string frontRelative = Layout(frontRoot, standardName, project);
            Directory.CreateDirectory(Path.Combine(source, roadRelative));
            FileHelpter.CopyFileAndDir(source, output.FullName);
            Check(PictureExportService.HasRoadImageOutput(project, standard), "road preflight selected: " + standardName);
            Check(PictureExportService.FindImageDirectory(output, project, standard, true).FullName
                == Path.Combine(output.FullName, roadRelative), "road only layout: " + standardName);
            Check(PictureExportService.FindImageDirectory(output, project, standard, false) == null, "road only skips front: " + standardName);
            // 删除范围均为本测试独有目录，保留输出旧目录以验证不沿用上次选择。
            Directory.Delete(Path.Combine(source, "Images"), true);
            Check(PictureExportService.FindImageDirectory(output, project, standard, true) == null, "ignore old output road: " + standardName);
            Directory.CreateDirectory(Path.Combine(source, frontRelative));
            FileHelpter.CopyFileAndDir(source, output.FullName);
            Check(PictureExportService.FindImageDirectory(output, project, standard, false).FullName
                == Path.Combine(output.FullName, frontRelative), "front only layout: " + standardName);
            Directory.Delete(Path.Combine(source, frontRoot), true);
            PictureExportService.RemoveImageDirectories(output, standard);
            Check(!Directory.Exists(Path.Combine(output.FullName, "Images"))
                && !Directory.Exists(Path.Combine(output.FullName, frontRoot)), "remove existing image trees: " + standardName);
            Check(File.ReadAllText(Path.Combine(output.FullName, metric)) == content, "cleanup retains IRI: " + standardName);
        }

        CityModelItem common = (CityModelItem)Enum.Parse(typeof(CityModelItem), "公路路面技术状况自动化检测规程");
        Directory.CreateDirectory(Path.Combine(source, "Images"));
        try
        {
            PictureExportService.FindImageDirectory(new DirectoryInfo(source), project, common, true);
            throw new Exception("Malformed selected image layout must fail");
        }
        catch (InvalidOperationException ex)
        {
            Check(ex.Message.Contains(Path.Combine(source, "Images")), "malformed selected layout names directory");
        }
        Console.WriteLine("PASS: " + checks + " checks; fixtures: " + workspace);
    }

    private static string Layout(string root, string standard, ProjectInfo project)
    {
        if (standard == "河南省单位一农村路定制")
            return Path.Combine(root, project._DataDate, project.ConvertProName + "_" + project._DataTime);
        if (standard == "湖南省单位一定制")
            return root == "Images" ? Path.Combine(root, project._DataDate, project.ConvertProName, "0")
                : Path.Combine(root, project._DataDate, project.ConvertProName);
        return Path.Combine(root, project._DataDate + project._DataTime);
    }

    private static void Check(bool result, string message)
    {
        if (!result) throw new Exception(message);
        checks++;
    }
}
