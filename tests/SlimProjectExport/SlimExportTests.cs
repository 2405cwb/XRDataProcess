using System;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Collections.Generic;
using System.Drawing;
using System.Drawing.Imaging;
using System.Windows.Forms;
using XRDataProcess;

class SlimExportTests
{
    static int checks;
    static Assembly app;
    static string root;
    static object sharedConfig;
    const string GeometryFile = "SlimProjectGeometry.json";
    const BindingFlags InternalStatic = BindingFlags.NonPublic | BindingFlags.Static;
    static void Check(bool ok, string message) { if (!ok) throw new Exception(message); checks++; }
    static void Reject(Action action, string message)
    {
        try { action(); } catch (IOException ex) { Check(ex.Message.Contains(message), ex.Message); return; }
        throw new Exception("Expected rejection: " + message);
    }
    static string Dir(string path) { Directory.CreateDirectory(path); return path; }
    static object Project(string path)
    {
        Type type = app.GetType("XRDataProcess.SingleProject", true);
        object project = FormatterServices.GetUninitializedObject(type);
        type.GetField("_DataDir").SetValue(project, new DirectoryInfo(path));
        FieldInfo settingField = type.GetField("_Setting", BindingFlags.Instance | BindingFlags.NonPublic);
        object setting = FormatterServices.GetUninitializedObject(settingField.FieldType);
        FieldInfo style = settingField.FieldType.GetField("ParmStyle");
        style.SetValue(setting, Enum.Parse(style.FieldType, "RuralRoadlowLevel"));
        settingField.SetValue(project, setting);
        FieldInfo infoField = type.GetField("_ProjectInfo");
        object info = FormatterServices.GetUninitializedObject(infoField.FieldType);
        infoField.FieldType.GetField("_RoadGrade").SetValue(info, "三级公路");
        infoField.SetValue(project, info);
        return project;
    }
    static string Export(object project, string output)
    {
        try { return (string)project.GetType().GetMethod("CreateSlimProj").Invoke(project, new object[] { output }); }
        catch (TargetInvocationException ex) { throw ex.InnerException; }
    }
    static void Configure(int pixels, double width, double height, double detect)
    {
        Set(sharedConfig, "ImageWidth", pixels);
        Set(sharedConfig, "ImageHeight", pixels);
        Set(sharedConfig, "RealWidth", width);
        Set(sharedConfig, "RealHeight", height);
        Set(sharedConfig, "DetectWidth", detect);
    }
    static void Set(object value, string field, object next) { value.GetType().GetField(field).SetValue(value, next); }
    static object Get(object value, string field)
    {
        return value.GetType().GetField(field, BindingFlags.Public | BindingFlags.NonPublic | BindingFlags.Instance).GetValue(value);
    }
    static object ReadGeometry(string path)
    {
        try { return app.GetType("XRDataProcess.SlimProjectGeometry").GetMethod("Read", InternalStatic).Invoke(null, new[] { path, sharedConfig, (object)true }); }
        catch (TargetInvocationException ex) { throw ex.InnerException; }
    }
    static IDisposable GeometryScope(object value)
    {
        return (IDisposable)sharedConfig.GetType().GetMethod("UseCalculation", InternalStatic).Invoke(null, new[] { value });
    }
    static bool ApplyFullProjectDefaults(string path)
    {
        var method = app.GetType("XRDataProcess.SlimProjectGeometry").GetMethod("TryApplyFullProjectDefaults", InternalStatic);
        Check(method != null, "Full-project import does not refresh report defaults");
        return (bool)method.Invoke(null, new[] { path, sharedConfig, (object)true });
    }
    static void WriteImage(string file, int width, int height)
    {
        using (var image = new Bitmap(width, height)) image.Save(file, ImageFormat.Jpeg);
    }
    static void Matrix(string path, double multiplier)
    {
        File.WriteAllText(Path.Combine(path, "CamSetting.ini"), "[RoadConfig]\r\njzorcj=1\r\nwidth=4\r\nheight=2\r\njz_with=4\r\n"
            + "OriImgWidth=180\r\nBigImgWidth=240\r\nBigImgHeight=160\r\nCutImgX=0\r\nCutImgY=0\r\nqxCutImgWidth=200\r\nqxCutImgHeight=120\r\n");
        foreach (var file in new[] { "u_d.bin", "v_d.bin", "u_d2.bin", "v_d2.bin" })
        using (var data = new BinaryWriter(File.Create(Path.Combine(path, file))))
            for (int y = 0; y < 160; y++)
                for (int x = 0; x < 240; x++)
                    data.Write(file[0] == 'u' ? 1 + multiplier * x : 1 + y);
    }
    static double MappedWidth(object config)
    {
        object transform = Get(config, "CoordinateTransform");
        var args = new object[] { new Rectangle(10, 10, 8, 6), 0.0, 0.0 };
        transform.GetType().GetMethod("getHandelCoordRect").Invoke(transform, args);
        return (double)args[1];
    }

    static void CheckDrawingSizeDisplay(string path, object geometry, string expected, bool render)
    {
        var project = Project(path);
        var info = Get(project, "_ProjectInfo");
        Set(info, "_PrjPath", path);
        Set(info, "_DataDate", "20230424");
        Set(info, "_DataTime", "120000");
        Type panelType = app.GetType("RoadStreet.WinProj", true);
        using (var infoForm = (Form)Activator.CreateInstance(panelType, info))
        {
            var label = (Label)Get(infoForm, "labelDrawingCaptureSize");
            var update = panelType.GetMethod("DisplayDrawingCaptureSize", BindingFlags.NonPublic | BindingFlags.Instance);
            Check(label.Text == "绘制拍摄尺寸：—", "No drawing view must not display local defaults");
            foreach (string viewType in new[] { "WinRoadImg", "WinRoadNew" })
            {
                Form drawing;
                using (GeometryScope(geometry))
                    drawing = (Form)Activator.CreateInstance(app.GetType("XRDataProcess." + viewType, true), info, path);
                using (drawing)
                {
                    update.Invoke(infoForm, new object[] { drawing });
                    Check(label.Text == "绘制拍摄尺寸：" + expected, viewType + " geometry differs from the displayed value");
                }
            }
            if (render)
            {
                infoForm.StartPosition = FormStartPosition.Manual;
                infoForm.Location = new Point(-3000, -3000);
                infoForm.Show();
                Application.DoEvents();
                using (var preview = new Bitmap(infoForm.Width, infoForm.Height))
                {
                    infoForm.DrawToBitmap(preview, new Rectangle(Point.Empty, infoForm.Size));
                    preview.Save(Path.Combine(root, "drawing-size.png"), ImageFormat.Png);
                }
            }
            update.Invoke(infoForm, new object[] { null });
            Check(label.Text == "绘制拍摄尺寸：—", "Closing the drawing view must clear the display");
        }
    }
    [STAThread]
    static int Main(string[] args)
    {
        try
        {
            root = args[0]; string runtime = args[1];
            AppDomain.CurrentDomain.AssemblyResolve += (s, e) => {
                string file = Path.Combine(runtime, new AssemblyName(e.Name).Name + ".dll");
                return File.Exists(file) ? Assembly.LoadFrom(file) : null;
            };
            app = Assembly.LoadFrom(Path.Combine(runtime, "内业数据处理软件.exe"));
            sharedConfig = app.GetType("XRDataProcess.RoadConfig").GetMethod("GetInstance").Invoke(null, null);
            Configure(999, 3.2, 2.0, 3.05);
            Check(app.GetType("XRDataProcess.SingleProject").GetMethod("CreateSlimProj").ReturnType == typeof(string), "Build the updated app before running tests");
            string source = Path.Combine(root, "源数据", "工程A");
            string child = Dir(Path.Combine(source, "子目录"));
            string output = Dir(Path.Combine(root, "独立输出"));
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, Path.GetDirectoryName(source)), "上级目录");
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, source), "上级目录");
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, child), "上级目录");
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, Path.Combine(source, ".", "子目录", "..")), "上级目录");
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, source.ToUpperInvariant()), "上级目录");
            Reject(() => SlimProjectExportPaths.Validate(new[] { source }, Path.Combine(root, "源目录别名")), "上级目录");
            SlimProjectExportPaths.Validate(new[] { source }, output); checks++;
            string prefixSibling = Dir(source + "-输出");
            SlimProjectExportPaths.Validate(new[] { source }, prefixSibling); checks++;
            string second = Dir(Path.Combine(root, "其他", "工程A"));
            Reject(() => SlimProjectExportPaths.Validate(new[] { source, second }, output), "同名工程");
            string other = Dir(Path.Combine(root, "别处", "工程B"));
            Reject(() => SlimProjectExportPaths.Validate(new[] { source, other }, Path.GetDirectoryName(other)), "上级目录");
            Check(Directory.GetFileSystemEntries(output).Length == 0, "batch preflight created output");
            string camera = Dir(Path.Combine(source, "RoadImg", "Camera0", "Image_0000"));
            WriteImage(Path.Combine(camera, "000_fixture.jpg"), 160, 120);
            File.WriteAllText(Path.Combine(camera, "disease.txt"), "disease fixture");
            string street = Dir(Path.Combine(source, "StreetImg", "Camera0", "Image_0000"));
            File.WriteAllText(Path.Combine(street, "disease.rbd"), "front disease");
            string setting = Path.Combine(source, "Setting.ini");
            File.WriteAllText(setting, "source fixture");
            foreach (string channel in new[] { "DAQ0", "DAQ1" })
                File.WriteAllText(Path.Combine(Dir(Path.Combine(source, "IRIMTD", channel)), "Coeff.dat"), channel);
            object project = Project(source);
            Reject(() => Export(project, Path.GetDirectoryName(source)), "上级目录");
            string target = Export(project, output);
            foreach (string channel in new[] { "DAQ0", "DAQ1" })
                Check(File.ReadAllText(Path.Combine(target, "IRIMTD", channel, "Coeff.dat")) == channel, "coefficients missing for " + channel);
            Check(File.ReadAllText(Path.Combine(target, "Setting.ini")) == "source fixture", "setting missing");
            Check(File.Exists(Path.Combine(target, "RoadImg", "Camera0", "Image_0000", "disease.txt")), "road disease missing");
            Check(File.Exists(Path.Combine(target, "StreetImg", "Camera0", "Image_0000", "disease.rbd")), "front disease missing");
            Check(Directory.GetDirectories(output, "*.building-*").Length == 0, "complete export left staging output");
            Reject(() => Export(project, output), "已存在同名工程");
            string failedOut = Dir(Path.Combine(root, "复制失败输出"));
            using (FileStream held = File.Open(setting, FileMode.Open, FileAccess.Read, FileShare.None))
                Reject(() => Export(project, failedOut), "复制文件失败");
            Check(!Directory.Exists(Path.Combine(failedOut, "工程A")), "failed copy committed final result");
            Check(Directory.GetDirectories(failedOut, "*.building-*").Length == 1, "failed staging not identified");
            Check(File.ReadAllText(setting) == "source fixture", "source modified");
            // 景观文件复制失败也必须上报，不能忽略异常后误报成功。
            string streetFailedOut = Dir(Path.Combine(root, "景观失败输出"));
            using (FileStream held = File.Open(Path.Combine(street, "disease.rbd"), FileMode.Open, FileAccess.Read, FileShare.None))
                Reject(() => Export(project, streetFailedOut), "复制景观病害失败");
            Check(!Directory.Exists(Path.Combine(streetFailedOut, "工程A")), "failed street copy committed final result");
            foreach (int imageCount in new[] { 0, 3, 5, 12 })
            {
                string sampledSource = Dir(Path.Combine(root, "sample-source-" + imageCount));
                string sampleCamera = Path.Combine(sampledSource, "RoadImg", "Camera0", "Image_0000");
                if (imageCount > 0) Dir(sampleCamera);
                for (int i = 0; i < imageCount; ++i)
                    WriteImage(Path.Combine(sampleCamera, i.ToString("D3") + "_fixture" + (i % 2 == 0 ? ".jpg" : ".JPG")), 160, 120);
                string sampledOutput = Dir(Path.Combine(root, "sample-output-" + imageCount));
                string sampledTarget = Export(Project(sampledSource), sampledOutput);
                string[] samples = Directory.GetFiles(sampledTarget, "*.jpg", SearchOption.AllDirectories);
                Check(samples.Length == 0, "2D simple export must not copy images");

            }
            Check(File.Exists(Path.Combine(target, GeometryFile)), "Geometry marker not exported");
            var completeA = ReadGeometry(source);
            var capturedA = ReadGeometry(target);
            Check((int)Get(capturedA, "ImageWidth") == 160 && (double)Get(capturedA, "DetectWidth") == 3.05, "A package uses batch width and project pixels");
            Check((double)Get(completeA, "WidthScale") == (double)Get(capturedA, "WidthScale"), "A complete/package scale differs");
            Configure(777, 7, 6, 5);
            Check((double)Get(ReadGeometry(target), "DetectWidth") == 3.05, "Package uses local detection width");
            Type geometryType = app.GetType("XRDataProcess.SlimProjectGeometry");
            var display = geometryType.GetMethod("ReadPackageDisplay", InternalStatic).Invoke(null, new[] { target, sharedConfig });
            Check((int)Get(display, "ImageWidth") == 160 && (double)Get(display, "RealWidth") == 3.2,
                "Settings display did not read the package geometry");
            var overridden = geometryType.GetMethod("ReadForReport", InternalStatic)
                .Invoke(null, new[] { target, sharedConfig, (object)true, (object)2.8 });
            Check((double)Get(overridden, "DetectWidth") == 2.8, "Report cannot override package detection width");
            Check((double)Get(overridden, "RealWidth") == 3.2 && (double)Get(overridden, "WidthScale") == (double)Get(capturedA, "WidthScale"),
                "Detection width changed drawing geometry");
            Check((double)Get(ReadGeometry(target), "DetectWidth") == 3.05 && (double)Get(sharedConfig, "DetectWidth") == 5.0,
                "Report override persisted in the package or local defaults");
            string matrixA = Dir(Path.Combine(root, "matrix-a"));
            string matrixB = Dir(Path.Combine(root, "matrix-b"));
            WriteImage(Path.Combine(Dir(Path.Combine(matrixA, "RoadImg", "Camera0", "Image_0000")), "000_a.jpg"), 200, 120);
            WriteImage(Path.Combine(Dir(Path.Combine(matrixB, "RoadImg", "Camera0", "Image_0000")), "000_b.jpg"), 220, 140);
            Matrix(matrixA, 1); Matrix(matrixB, 2);
            string packageA = Export(Project(matrixA), output);
            string packageB = Export(Project(matrixB), output);
            foreach (string file in new[] { "CamSetting.ini", "u_d.bin", "v_d.bin", "u_d2.bin", "v_d2.bin" })
                Check(File.Exists(Path.Combine(packageB, file)), "Missing calibration file " + file);
            object geoA = ReadGeometry(packageA), geoB = ReadGeometry(packageB);
            Check((int)Get(geoB, "ImageWidth") == 220 && (int)Get(geoB, "ImageHeight") == 140, "B pixel dimensions");
            Check(MappedWidth(geoA) == 8 && MappedWidth(geoB) == 16 && MappedWidth(geoA) == 8, "Matrices leak between projects");
            Check(MappedWidth(ReadGeometry(matrixB)) == MappedWidth(geoB), "B complete/package calibration differs");
            Check(ApplyFullProjectDefaults(matrixB), "B full-project defaults not applied");
            Check((int)Get(sharedConfig, "ImageWidth") == 220 && (int)Get(sharedConfig, "ImageHeight") == 140,
                "Import did not refresh full-project image size");
            Check((double)Get(sharedConfig, "RealWidth") == 4.0 && (double)Get(sharedConfig, "DetectWidth") == 4.0,
                "Import did not refresh full-project calibrated and report widths");
            Check(!ApplyFullProjectDefaults(packageA) && (int)Get(sharedConfig, "ImageWidth") == 220,
                "Slim import changed full-project defaults");
            Check((double)Get(ReadGeometry(packageA), "DetectWidth") == 5.0,
                "Full-project import changed the width used by a slim package");
            Configure(777, 7, 6, 7);
            var defaultWidthPackage = Export(Project(matrixB), Dir(Path.Combine(root, "default-width")));
            var defaultGeometry = ReadGeometry(defaultWidthPackage);
            Check((double)Get(defaultGeometry, "DetectWidth") == (double)Get(defaultGeometry, "RealWidth"),
                "Package default detection width does not match calibrated capture width");
            Configure(777, 7, 6, 5);
            CheckDrawingSizeDisplay(source, completeA, "3.20 × 2.00 米", false);
            CheckDrawingSizeDisplay(packageB, geoB, "4.00 × 2.00 米", true);
            Type coordType = app.GetType("XRDataProcess.VillageHandleCoord");
            using (GeometryScope(geoA))
            {
                using (GeometryScope(geoB))
                    Check(ReferenceEquals(Get(geoB, "CoordinateTransform"), coordType.GetMethod("getInstance", Type.EmptyTypes).Invoke(null, null)), "Report does not use B matrix");
                Check(ReferenceEquals(Get(geoA, "CoordinateTransform"), coordType.GetMethod("getInstance", Type.EmptyTypes).Invoke(null, null)), "A scope was not restored");
            }
            Check((int)Get(sharedConfig, "ImageWidth") == 777, "Report mutated local RoadConfig");
            File.WriteAllBytes(Path.Combine(packageB, "u_d2.bin"), new byte[8]);
            Reject(() => ReadGeometry(packageB), "u_d2.bin");
            File.Delete(Path.Combine(packageA, GeometryFile));
            Reject(() => ReadGeometry(packageA), "无法确认");
            File.WriteAllText(Path.Combine(target, GeometryFile), "{broken");
            Reject(() => ReadGeometry(target), "尺寸配置损坏");
            Console.WriteLine("PASS: " + checks + " checks; actual 2D export, path aliases, batch preflight, copy failures and source protection");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
}
