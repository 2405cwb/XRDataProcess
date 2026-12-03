using System;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Collections.Generic;
using XRDataProcess;

class SlimExportTests
{
    static int checks;
    static Assembly app;
    static string root;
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
                string sampleCamera = Dir(Path.Combine(sampledSource, "RoadImg", "Camera0", "Image_0000"));
                for (int i = 0; i < imageCount; ++i)
                    File.WriteAllText(Path.Combine(sampleCamera, i.ToString("D3") + "_fixture" + (i % 2 == 0 ? ".jpg" : ".JPG")), "image-" + i);
                string sampledOutput = Dir(Path.Combine(root, "sample-output-" + imageCount));
                string sampledTarget = Export(Project(sampledSource), sampledOutput);
                string[] samples = Directory.GetFiles(sampledTarget, "*.jpg", SearchOption.AllDirectories);
                Check(samples.Length == 0, "2D simple export must not copy images");

            }
            Console.WriteLine("PASS: " + checks + " checks; actual 2D export, path aliases, batch preflight, copy failures and source protection");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
    }
}
