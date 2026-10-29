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
        VerifyProgressBounds();
        Console.WriteLine("PASS: " + checks + " checks; fixtures: " + workspace);
    }

    private static void VerifyProgressBounds()
    {
        Form1 form = (Form1)FormatterServices.GetUninitializedObject(typeof(Form1));
        BindingFlags flags = BindingFlags.Instance | BindingFlags.NonPublic;
        var progressField = typeof(Form1).GetField("Process", flags);
        var update = typeof(Form1).GetMethod("UpdatePictureExportProgress", flags);
        using (var bar = new System.Windows.Forms.ProgressBar())
        using (var label = new System.Windows.Forms.Label())
        {
            typeof(Form1).GetField("progressBar1", flags).SetValue(form, bar);
            typeof(Form1).GetField("label2", flags).SetValue(form, label);
            var reporter = new Progress<int>();
            progressField.SetValue(form, reporter);
            bar.Maximum = 51294;
            object[] args = { reporter, 1, 51294, 51294L };
            update.Invoke(form, args);
            Check(bar.Value == 51294 && label.Text == "100%", "51295 overshoot must saturate without throwing");
            Check((long)args[3] == 51294, "completed counter bounded by total");

            // 控件本身的旧数值不应被当成本次累计进度。
            args = new object[] { reporter, 1, 51294, 0L };
            update.Invoke(form, args);
            Check(bar.Value == 1, "count independent of previous control value");
            args = new object[] { reporter, -10, 51294, 1L };
            update.Invoke(form, args);
            Check(bar.Value == 1 && (long)args[3] == 1, "negative increment ignored");

            bar.Maximum = int.MaxValue;
            args = new object[] { reporter, int.MaxValue, int.MaxValue, (long)int.MaxValue - 1 };
            update.Invoke(form, args);
            Check(bar.Value == int.MaxValue && label.Text == "100%", "counter and percentage avoid int overflow");

            bar.Value = 0; bar.Maximum = 10;
            args = new object[] { reporter, 75, 100, 0L };
            update.Invoke(form, args);
            Check(bar.Value == 10 && label.Text == "75%", "changed control maximum remains safe");

            progressField.SetValue(form, new Progress<int>());
            args = new object[] { reporter, 1, 100, 75L };
            update.Invoke(form, args);
            Check(bar.Value == 10 && (long)args[3] == 75, "previous run callback ignored");
            progressField.SetValue(form, null);
            update.Invoke(form, args);
            Check((long)args[3] == 75, "completed or failed run callback ignored");
            progressField.SetValue(form, reporter);
            args = new object[] { reporter, 1, 0, 0L };
            update.Invoke(form, args);
            Check(bar.Value == 10 && (long)args[3] == 0, "empty export has no division by zero");
        }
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
