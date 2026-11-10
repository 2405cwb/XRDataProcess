using System;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.CompilerServices;
using System.Runtime.Serialization;
using System.Security.Cryptography;
using HNRoadFormatConverter.Entitys;
using HNRoadFormatConverter.Exporters;
using HNRoadFormatConverter.MyEntitys;
using HNRoadFormatConverter.Services.ImageProcessing;

internal static class LineCameraCropTests
{
    private static int checks;
    private static string output;

    [STAThread]
    private static int Main(string[] args)
    {
        string runtime = Path.GetFullPath(args[0]);
        AppDomain.CurrentDomain.AssemblyResolve += (sender, e) =>
        {
            string path = Path.Combine(runtime, new AssemblyName(e.Name).Name + ".dll");
            if (!File.Exists(path)) path = Path.Combine(runtime, new AssemblyName(e.Name).Name + ".exe");
            return File.Exists(path) ? Assembly.LoadFrom(path) : null;
        };
        try { return Run(args); }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }

    [MethodImpl(MethodImplOptions.NoInlining)]
    private static int Run(string[] args)
    {
        output = Path.GetFullPath(args[1]);
        Directory.CreateDirectory(output);
        string ordinary = CreateProject("ordinary", false, 0, 640);
        string line = CreateProject("line", true, 13, 517);
        string other = CreateProject("other", true, 64, 600);
        string full = CreateProject("full", true, 0, 640);
        Check(RoadImageCropOptions.LoadForProject(ordinary) == null, "ordinary project remains a byte copy");
        RoadImageCropOptions options = RoadImageCropOptions.LoadForProject(line);
        Check(options.LeftPixel == 13 && options.RightPixel == 517 && options.Width == 504, "half-open crop bounds");
        Check(RoadImageCropOptions.LoadForProject(other).Width == 536, "per-project options are separate");
        string source = RoadImage(line);
        string sourceHash = Hash(source);
        PicAndMile road = new PicAndMile { PicPath = source, ResultPicName = "road", RoadCrop = options };
        RoadImageExportService.ValidatePictures(new[] { road });
        string croppedPath = Path.Combine(output, "cropped.jpg");
        Check(RoadImageExportService.ExportPicture(road, croppedPath), "cropped picture exported");
        CheckImage(croppedPath, 504, 40);
        CheckPixels(source, croppedPath, 13, 10);
        RoadImageExportService.ExportPicture(road, croppedPath);
        CheckImage(croppedPath, 504, 40);
        Check(!Directory.GetFiles(output, "*.tmp").Any(), "temporary file removed after replacement");
        Expect<IOException>(() => RoadImageExportService.ExportPicture(road, source), "source overwrite rejected");
        Check(Hash(source) == sourceHash, "original bytes unchanged");

        PicAndMile normal = new PicAndMile { PicPath = source, ResultPicName = "normal" };
        string normalPath = Path.Combine(output, "normal.jpg");
        RoadImageExportService.ExportPicture(normal, normalPath);
        Check(Hash(normalPath) == sourceHash, "uncropped picture is byte-identical");
        PicAndMile whole = new PicAndMile { PicPath = RoadImage(full), RoadCrop = RoadImageCropOptions.LoadForProject(full) };
        string wholePath = Path.Combine(output, "full.jpg");
        RoadImageExportService.ExportPicture(whole, wholePath);
        Check(Hash(wholePath) == Hash(whole.PicPath), "full-width crop stays a byte copy");

        var mixed = new List<List<PicAndMile>> { new List<PicAndMile> {
            road,
            new PicAndMile { PicPath = RoadImage(other), ResultPicName = "other", RoadCrop = RoadImageCropOptions.LoadForProject(other) },
            normal } };
        string standardOut = Path.Combine(output, "standard");
        PictureExportService.ExportStandardBatches(new DirectoryInfo(standardOut), mixed,
            CityModelItem.公路路面技术状况自动化检测规程, ".jpeg", null);
        CheckImage(Path.Combine(standardOut, "01", "road.jpeg"), 504, 40);
        CheckImage(Path.Combine(standardOut, "01", "other.jpeg"), 536, 40);
        Check(Hash(Path.Combine(standardOut, "01", "normal.jpeg")) == sourceHash, "mixed ordinary image not cropped");
        string hunanOut = Path.Combine(output, "hunan");
        PictureExportService.ExportHunanBatches(new DirectoryInfo(hunanOut), mixed);
        CheckImage(Path.Combine(hunanOut, "0", "0", "road.jpg"), 504, 40);
        CheckImage(Path.Combine(hunanOut, "0", "0", "other.jpg"), 536, 40);
        string hunanStandardOut = Path.Combine(output, "hunan-standard");
        PictureExportService.ExportStandardBatches(new DirectoryInfo(hunanStandardOut), mixed,
            CityModelItem.湖南省单位一定制, ".jpg", null);
        CheckImage(Path.Combine(hunanStandardOut, "0", "road.jpg"), 504, 40);

        // 真正的 ProjectInfo 图片任务方法验证参数传递、命名和桩号；构造隔离掉原有导入副作用。
        ProjectInfo lineProject = Project(line);
        ProjectInfo ordinaryProject = Project(ordinary);
        CityModelItem standard = CityModelItem.公路路面技术状况自动化检测规程;
        lineProject.PrepareRoadImageExport(standard);
        List<PicAndMile> lineRoad = lineProject.GetPicAndMiles(true, standard);
        List<PicAndMile> ordinaryRoad = ordinaryProject.GetPicAndMiles(true, standard);
        Check(lineRoad.Count == 2 && lineRoad.All(p => p.RoadCrop != null), "road task options propagated");
        Check(lineRoad.Select(p => p.ResultPicName).SequenceEqual(ordinaryRoad.Select(p => p.ResultPicName)), "names unchanged");
        Check(lineRoad.Select(p => p.Mile).SequenceEqual(ordinaryRoad.Select(p => p.Mile)), "mileage unchanged");
        Check(lineProject.GetPicAndMiles(false, standard).All(p => p.RoadCrop == null), "front pictures never inherit crop");
        Check(lineProject.GetPicAndMilesHuNan(true).All(p => p.RoadCrop != null), "Hunan road options propagated");
        Check(lineProject.GetPicAndMilesHuNan(false).All(p => p.RoadCrop == null), "Hunan front options stay null");
        National2026PictureExportTask nationalTask = National2026ExportService.CreatePictureTask(lineProject,
            Path.Combine(output, "national"), true);
        Check(nationalTask.Pictures.Count == 2 && nationalTask.Pictures.All(p => p.RoadCrop != null), "2026 road options propagated");
        National2026ExportService.ExportPictures(nationalTask, null);
        foreach (string file in Directory.GetFiles(nationalTask.TargetDirectory.FullName, "*.jpg", SearchOption.AllDirectories))
            CheckImage(file, 504, 40);
        Check(Directory.GetFiles(nationalTask.TargetDirectory.FullName, "*.jpg", SearchOption.AllDirectories).Length == 2, "2026 picture count unchanged");
        National2026PictureExportTask frontTask = National2026ExportService.CreatePictureTask(lineProject,
            Path.Combine(output, "national-front"), false);
        National2026ExportService.ExportPictures(frontTask, null);
        foreach (string file in Directory.GetFiles(frontTask.TargetDirectory.FullName, "*.jpg")) CheckImage(file, 640, 40);
        Check(Directory.GetFiles(frontTask.TargetDirectory.FullName, "*.jpg").Length == 2, "2026 front watermark branch retained");

        string invalid = CreateProject("invalid", true, 1, 600);
        string areaPath = AreaPath(invalid);
        File.Delete(areaPath);
        Check(RoadImageCropOptions.LoadForProject(invalid) == null, "missing valid area uses full image");
        Check(!File.Exists(areaPath), "reading does not create missing configuration");
        foreach (string config in new[] {
            "[ValidArea]\nVersion=3\nLeftPixel=1\nRightPixel=600\nImageWidth=640\n",
            "[ValidArea]\nVersion=2\nLeftPixel=-1\nRightPixel=600\nImageWidth=640\n",
            "[ValidArea]\nVersion=2\nLeftPixel=600\nRightPixel=600\nImageWidth=640\n",
            "[ValidArea]\nVersion=2\nLeftPixel=10\nRightPixel=641\nImageWidth=640\n",
            "[ValidArea]\nVersion=2\nLeftPixel=10\nRightPixel=600\n",
            "[ValidArea]\nVersion=2\nLeftPixel=NaN\nRightPixel=600\nImageWidth=640\n" })
        {
            File.WriteAllText(areaPath, config);
            Expect<InvalidDataException>(() => RoadImageCropOptions.LoadForProject(invalid), "bad area rejected");
        }
        File.WriteAllText(areaPath, "[ValidArea]\nVersion=1\nLeftPixel=7\nRightPixel=620\nImageWidth=640\n");
        Check(RoadImageCropOptions.LoadForProject(invalid).Width == 613, "version 1 supported");
        WriteArea(line, 20, 530, 640);
        Check(lineProject.GetPicAndMiles(true, standard).First().RoadCrop.Width == 504, "current job uses immutable snapshot");
        lineProject.PrepareRoadImageExport(standard);
        Check(lineProject.GetPicAndMiles(true, standard).First().RoadCrop.Width == 510, "next export reloads changed configuration");

        string mismatch = CreateProject("mismatch", true, 13, 517);
        SaveImage(RoadImage(mismatch), 320, 40);
        PicAndMile bad = new PicAndMile { PicPath = RoadImage(mismatch), RoadCrop = RoadImageCropOptions.LoadForProject(mismatch), ResultPicName = "bad" };
        var invalidBatch = new List<List<PicAndMile>> { new List<PicAndMile> { road, bad } };
        string badOut = Path.Combine(output, "bad-standard");
        Expect<InvalidDataException>(() => PictureExportService.ExportStandardBatches(new DirectoryInfo(badOut), invalidBatch, standard, ".jpg", null), "mixed bad image blocked before any image output");
        Check(!Directory.Exists(badOut), "standard preflight creates no partial image batch");
        string badHunan = Path.Combine(output, "bad-hunan");
        Expect<InvalidDataException>(() => PictureExportService.ExportHunanBatches(new DirectoryInfo(badHunan), invalidBatch), "Hunan validates image width");
        Check(!Directory.Exists(badHunan), "Hunan creates no partial image batch");
        string badNational = Path.Combine(output, "bad-national");
        var invalidTask = new National2026PictureExportTask(new DirectoryInfo(badNational), new List<PicAndMile> { road, bad }, National2026ImageKind.RoadImage);
        Expect<InvalidDataException>(() => National2026ExportService.ExportPictures(invalidTask, null), "2026 validates image width");
        Check(!Directory.Exists(badNational), "2026 creates no partial image batch");
        string protectedTarget = Path.Combine(output, "protected.jpg");
        File.WriteAllText(protectedTarget, "existing result");
        string protectedHash = Hash(protectedTarget);
        Expect<InvalidDataException>(() => RoadImageExportService.ExportPicture(bad, protectedTarget), "per-image width rechecked");
        Check(Hash(protectedTarget) == protectedHash, "bad image does not overwrite existing result");
        Expect<InvalidDataException>(() => Project(mismatch).PrepareRoadImageExport(standard), "project preflight rejects mismatched image");

        // 使用客户真实工程只读加载配置及一张 JPEG，结果写入测试目录。
        TestMirrors(standard);

        string actualRoot = Path.GetFullPath(args[2]);
        string actualImage = Directory.EnumerateFiles(Path.Combine(actualRoot, "RoadImg", "Camera0"), "*.jpg", SearchOption.AllDirectories).OrderBy(p => p).First();
        string actualHash = Hash(actualImage), configHash = Hash(AreaPath(actualRoot));
        RoadImageCropOptions actualOptions = RoadImageCropOptions.LoadForProject(actualRoot);
        Check(actualOptions.ImageWidth == 6365 && actualOptions.LeftPixel == 462 && actualOptions.RightPixel == 5903, "real project configured bounds");
        string actualOutput = Path.Combine(output, "actual-test-project-cropped.jpg");
        PicAndMile actual = new PicAndMile { PicPath = actualImage, RoadCrop = actualOptions, RoadMirror = RoadImageMirrorOptions.LoadForProject(actualRoot), ResultPicName = "actual" };
        RoadImageExportService.ValidatePictures(new[] { actual });
        RoadImageExportService.ExportPicture(actual, actualOutput);
        CheckImage(actualOutput, 5441, 2000);
        CheckPixels(actualImage, actualOutput, 462, 14, actual.RoadMirror);
        Check(Hash(actualImage) == actualHash && Hash(AreaPath(actualRoot)) == configHash, "real original and settings unchanged");
        Console.WriteLine("PASS: " + checks + " checks; ordinary/Hunan/2026 exports, mixed projects, front images, names/mileage, invalid configuration, preflight, atomic replacement and all mirror combinations");
        Console.WriteLine("ACTUAL_OUTPUT=" + actualOutput);
        return 0;
    }

    private static void TestMirrors(CityModelItem standard)
    {
        foreach (int mode in new[] { 0, 1, 2 })
        foreach (int flags in new[] { 0, 1, 2, 3 })
        {
            bool line = mode != 0;
            bool cropped = mode == 1;
            string root = CreateProject("mirror-" + mode + "-" + flags, line, 13, 517);
            if (mode == 2) File.Delete(AreaPath(root));
            string config = Path.Combine(root, "mirroredSetting.ini");
            File.WriteAllText(config, "[CONFIG]\nHMirrored=" + ((flags & 1) != 0 ? "true" : "false")
                + "\nVMirrored=" + ((flags & 2) != 0 ? "true" : "false") + "\n[StreetView]\nBrightness=50\n");
            string configHash = Hash(config), sourceHash = Hash(RoadImage(root));
            ProjectInfo project = Project(root);
            project.PrepareRoadImageExport(standard);
            PicAndMile picture = project.GetPicAndMiles(true, standard).First();
            Check((picture.RoadMirror != null) == (flags != 0), "mirror options propagated for line/ordinary project");
            Check(picture.RoadMirror == null || (picture.RoadMirror.Horizontal == ((flags & 1) != 0)
                && picture.RoadMirror.Vertical == ((flags & 2) != 0)), "mirror directions match Qt keys");
            Check(project.GetPicAndMiles(false, standard).All(p => p.RoadMirror == null)
                && project.GetPicAndMilesHuNan(false).All(p => p.RoadMirror == null), "front images do not inherit mirror");
            Check(project.GetPicAndMilesHuNan(true).All(p => p.RoadMirror == picture.RoadMirror), "Hunan mirror snapshot propagated");
            string standardOut = Path.Combine(root, "export-standard");
            PictureExportService.ExportStandardBatches(new DirectoryInfo(standardOut),
                new List<List<PicAndMile>> { new List<PicAndMile> { picture } }, standard, ".jpg", null);
            string hunanOut = Path.Combine(root, "export-hunan");
            PictureExportService.ExportHunanBatches(new DirectoryInfo(hunanOut),
                new List<List<PicAndMile>> { new List<PicAndMile> { picture } });
            National2026PictureExportTask task = National2026ExportService.CreatePictureTask(project, Path.Combine(root, "export-national"), true);
            National2026ExportService.ExportPictures(task, null);
            foreach (string folder in new[] { standardOut, hunanOut, task.TargetDirectory.FullName })
            {
                string result = Directory.GetFiles(folder, "*.jpg", SearchOption.AllDirectories).First();
                CheckImage(result, cropped ? 504 : 640, 40);
                CheckPixels(picture.PicPath, result, cropped ? 13 : 0, 14, picture.RoadMirror);
                if (!cropped && flags == 0) Check(Hash(result) == sourceHash, "untransformed ordinary result is byte-identical");
            }
            if (mode == 2) Check(!File.Exists(AreaPath(root)), "full image export does not create area configuration");
            Check(Hash(config) == configHash, "export leaves mirror configuration unchanged");
            File.WriteAllText(config, "[CONFIG]\nHMirrored=false\nVMirrored=false\n");
            Check(project.GetPicAndMiles(true, standard).First().RoadMirror == picture.RoadMirror, "active export retains mirror snapshot");
            project.PrepareRoadImageExport(standard);
            Check(project.GetPicAndMiles(true, standard).First().RoadMirror == null, "next export reloads mirror settings");
            Check(Hash(RoadImage(root)) == sourceHash, "mirroring leaves source image unchanged");
        }
        string absent = CreateProject("no-mirror-file", false, 0, 640);
        Check(RoadImageMirrorOptions.LoadForProject(absent) == null
            && !File.Exists(Path.Combine(absent, "mirroredSetting.ini")), "missing mirror configuration remains absent");
        File.WriteAllText(Path.Combine(absent, "mirroredSetting.ini"), "[StreetView]\nHMirrored=true\n[CONFIG]\nVMirrored=false\n");
        Check(RoadImageMirrorOptions.LoadForProject(absent) == null, "other sections never enable road mirror");
        string full = CreateProject("full-area-mirror", true, 0, 640);
        File.WriteAllText(Path.Combine(full, "mirroredSetting.ini"), "[CONFIG]\nHMirrored=true\nVMirrored=true\n");
        var fullPicture = new PicAndMile { PicPath = RoadImage(full), RoadCrop = RoadImageCropOptions.LoadForProject(full), RoadMirror = RoadImageMirrorOptions.LoadForProject(full) };
        string fullOut = Path.Combine(full, "result.jpg");
        RoadImageExportService.ExportPicture(fullPicture, fullOut);
        CheckPixels(fullPicture.PicPath, fullOut, 0, 14, fullPicture.RoadMirror);
    }

    private static ProjectInfo Project(string root)
    {
        var project = (ProjectInfo)FormatterServices.GetUninitializedObject(typeof(ProjectInfo));
        typeof(ProjectInfo).GetField("prj", BindingFlags.NonPublic | BindingFlags.Instance).SetValue(project, root);
        project.ConvertProName = "TestA"; project.DateDay = "20261020"; project._DataDate = "20261020";
        project._DirectionInt = 1; project._StartMile = 1000; project._EndMile = 1004;
        project._RoadImgDis = 2; project._StreetImgDis = 2;
        return project;
    }
    private static string CreateProject(string name, bool line, int left, int right)
    {
        string root = Path.Combine(output, name);
        string road = Path.Combine(root, "RoadImg", "Camera0");
        string front = Path.Combine(root, "StreetImg", "Camera0");
        Directory.CreateDirectory(road); Directory.CreateDirectory(front);
        SaveImage(Path.Combine(road, "one.jpg"), 640, 40);
        SaveImage(Path.Combine(front, "one.jpg"), 640, 40);
        File.WriteAllText(Path.Combine(road, "Road2Mile.txt"), "1002 \\one.jpg\n1004 \\one.jpg\n");
        File.WriteAllText(Path.Combine(front, "Street2Mile.txt"), "1002 \\one.jpg\n1004 \\one.jpg\n");
        if (line)
        {
            File.WriteAllText(Path.Combine(road, "LineCamSetting.ini"), "[Cam]\nMmPerPix_W=0.5\nMmPerPix_H=1\n");
            WriteArea(root, left, right, 640);
        }
        return root;
    }
    private static string RoadImage(string root) { return Path.Combine(root, "RoadImg", "Camera0", "one.jpg"); }
    private static string AreaPath(string root) { return Path.Combine(root, "RoadImg", "LineCamValidArea.ini"); }
    private static void WriteArea(string root, int left, int right, int width)
    { File.WriteAllText(AreaPath(root), $"[ValidArea]\nVersion=2\nLeftPixel={left}\nRightPixel={right}\nImageWidth={width}\nRoadWidthMeters=3.2\n"); }
    private static void SaveImage(string path, int width, int height)
    {
        using (var image = new Bitmap(width, height))
        using (Graphics graphics = Graphics.FromImage(image))
        {
            Color[] colors = { Color.Red, Color.Green, Color.Blue, Color.Yellow, Color.Purple, Color.Orange, Color.Cyan, Color.Gray };
            for (int x = 0; x < width; x += 80)
            {
                using (var brush = new SolidBrush(colors[(x / 80) % colors.Length])) graphics.FillRectangle(brush, x, 0, 80, height / 2);
                using (var brush = new SolidBrush(colors[(x / 80 + 3) % colors.Length])) graphics.FillRectangle(brush, x, height / 2, 80, height - height / 2);
            }
            image.Save(path, ImageFormat.Jpeg);
        }
    }
    private static void CheckImage(string path, int width, int height)
    { using (var image = Image.FromFile(path)) Check(image.Width == width && image.Height == height, "image dimensions: " + Path.GetFileName(path)); }
    private static void CheckPixels(string sourcePath, string resultPath, int left, double tolerance, RoadImageMirrorOptions mirror = null)
    {
        using (var source = new Bitmap(sourcePath))
        using (var result = new Bitmap(resultPath))
        {
            double error = 0; int count = 0;
            for (int y = 8; y < result.Height - 8; y += Math.Max(1, result.Height / 20))
            for (int x = 8; x < result.Width - 8; x += Math.Max(1, result.Width / 40))
            {
                int sourceX = left + (mirror != null && mirror.Horizontal ? result.Width - 1 - x : x);
                int sourceY = mirror != null && mirror.Vertical ? result.Height - 1 - y : y;
                Color a = source.GetPixel(sourceX, sourceY), b = result.GetPixel(x, y);
                error += Math.Abs(a.R - b.R) + Math.Abs(a.G - b.G) + Math.Abs(a.B - b.B); count += 3;
            }
            double mean = error / count;
            Check(mean < tolerance, "crop content and orientation; mean JPEG error=" + mean.ToString("F3"));
        }
    }
    private static string Hash(string path)
    { using (var sha = SHA256.Create()) using (var stream = File.OpenRead(path)) return BitConverter.ToString(sha.ComputeHash(stream)); }
    private static void Check(bool condition, string name)
    { if (!condition) throw new Exception("FAIL: " + name); checks++; }
    private static void Expect<T>(Action action, string name) where T : Exception
    { try { action(); } catch (T) { checks++; return; } throw new Exception("FAIL: " + name); }
}
