using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Security.Cryptography;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using Microsoft.Win32;

namespace OfficeRepairTool
{
    internal static class CommandPath
    {
        public static string Executable(string command)
        {
            command = Environment.ExpandEnvironmentVariables(command ?? "").Trim();
            Match m = Regex.Match(command, "^\"([^\"]+\\.exe)\"|^(.+?\\.exe)(?=\\s|$)", RegexOptions.IgnoreCase);
            return m.Success ? (m.Groups[1].Success ? m.Groups[1].Value : m.Groups[2].Value) : "";
        }
        public static bool Same(string a, string b)
        {
            if (string.IsNullOrWhiteSpace(a) || string.IsNullOrWhiteSpace(b)) return false;
            try { return string.Equals(Path.GetFullPath(a), Path.GetFullPath(b), StringComparison.OrdinalIgnoreCase); }
            catch { return false; }
        }
        public static bool IsWps(string command)
        {
            string path = Executable(command);
            // 不将任意含有“wps”字样的路径当成 WPS，必须是明确的表格可执行文件。
            return string.Equals(Path.GetFileName(path), "et.exe", StringComparison.OrdinalIgnoreCase)
                && path.IndexOf("WPS", StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }

    internal sealed class ProcessResult
    {
        public int ExitCode;
        public string Output = "";
        public bool TimedOut;
    }

    internal static class ChildProcess
    {
        public static string Quote(string arg) { return "\"" + arg.Replace("\"", "") + "\""; }
        public static ProcessResult Run(string file, string arguments, int timeout)
        {
            using (var p = new Process())
            {
                p.StartInfo = new ProcessStartInfo(file, arguments) {
                    UseShellExecute = false, CreateNoWindow = true, RedirectStandardOutput = true,
                    RedirectStandardError = true, WindowStyle = ProcessWindowStyle.Hidden
                };
                p.Start();
                Task<string> stdout = p.StandardOutput.ReadToEndAsync();
                Task<string> stderr = p.StandardError.ReadToEndAsync();
                if (!p.WaitForExit(timeout))
                {
                    // 只停止本工具启动的诊断子进程，绝不按进程名终止客户的 Office。
                    try { p.Kill(); p.WaitForExit(3000); } catch { }
                    return new ProcessResult { ExitCode = -1, TimedOut = true, Output = "检测超时" };
                }
                Task.WaitAll(new Task[] { stdout, stderr }, 5000);
                return new ProcessResult { ExitCode = p.ExitCode,
                    Output = (stdout.IsCompleted ? stdout.Result : "") + "\n" + (stderr.IsCompleted ? stderr.Result : "") };
            }
        }
    }

    internal sealed class RegistryValueCopy
    {
        public string Name;
        public RegistryValueKind Kind;
        public object Value;
    }
    internal sealed class RegistryTree
    {
        public List<RegistryValueCopy> Values = new List<RegistryValueCopy>();
        public SortedDictionary<string, RegistryTree> Children = new SortedDictionary<string, RegistryTree>(StringComparer.Ordinal);
        public static RegistryTree Read(RegistryKey key)
        {
            if (key == null) return null;
            var tree = new RegistryTree();
            foreach (string name in key.GetValueNames().OrderBy(x => x, StringComparer.Ordinal))
                tree.Values.Add(new RegistryValueCopy { Name = name, Kind = key.GetValueKind(name),
                    Value = key.GetValue(name, null, RegistryValueOptions.DoNotExpandEnvironmentNames) });
            foreach (string name in key.GetSubKeyNames().OrderBy(x => x, StringComparer.Ordinal))
                using (RegistryKey child = key.OpenSubKey(name)) tree.Children.Add(name, Read(child));
            return tree;
        }
        public void Write(RegistryKey key)
        {
            foreach (var v in Values) key.SetValue(v.Name, v.Value, v.Kind);
            foreach (var c in Children) using (var child = key.CreateSubKey(c.Key)) c.Value.Write(child);
        }
        private void Append(StringBuilder b)
        {
            foreach (var v in Values)
            {
                b.Append(Convert.ToBase64String(Encoding.UTF8.GetBytes(v.Name))).Append(':').Append((int)v.Kind).Append(':');
                var bytes = v.Value as byte[];
                var multi = v.Value as string[];
                b.Append(bytes != null ? Convert.ToBase64String(bytes) : multi != null
                    ? string.Join(",", multi.Select(x => Convert.ToBase64String(Encoding.UTF8.GetBytes(x))))
                    : Convert.ToBase64String(Encoding.UTF8.GetBytes(Convert.ToString(v.Value, System.Globalization.CultureInfo.InvariantCulture))));
                b.Append(';');
            }
            foreach (var c in Children) { b.Append('[').Append(c.Key).Append(']'); c.Value.Append(b); b.Append("[/]"); }
        }
        public static string Fingerprint(RegistryTree tree)
        {
            if (tree == null) return "missing";
            var b = new StringBuilder(); tree.Append(b);
            using (var hash = SHA256.Create()) return Convert.ToBase64String(hash.ComputeHash(Encoding.UTF8.GetBytes(b.ToString())));
        }
    }

    // 所有真实注册表操作集中在此处。规则和测试不需要访问客户机器。
    internal interface IRepairPlatform
    {
        EnvironmentInfo Inspect();
        RegistryTree ReadUser();
        void ExportUser(string file);
        void RemoveUser();
        void RestoreUser(RegistryTree tree);
        ProbeResult Probe(string expectedExcel);
    }

    internal sealed class WindowsPlatform : IRepairPlatform
    {
        internal readonly string TemplatePath;
        public WindowsPlatform(string templatePath = null) { TemplatePath = templatePath; }

        public const string ClassId = "{00024500-0000-0000-C000-000000000046}";
        public const string ClassPath = @"Software\Classes\CLSID\" + ClassId;
        public static RegistryView View { get { return Environment.Is64BitProcess ? RegistryView.Registry64 : RegistryView.Registry32; } }
        private static string ReadValue(RegistryHive hive, RegistryView view, string path, string name)
        {
            using (var root = RegistryKey.OpenBaseKey(hive, view))
            using (var key = root.OpenSubKey(path)) return key == null ? "" : Convert.ToString(key.GetValue(name, ""));
        }
        public RegistryTree ReadUser()
        {
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, View))
            using (var key = root.OpenSubKey(ClassPath)) return RegistryTree.Read(key);
        }
        private RegistryTree ReadMachine()
        {
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, View))
            using (var key = root.OpenSubKey(ClassPath)) return RegistryTree.Read(key);
        }
        public static bool IsMicrosoftExcel(string path)
        {
            try
            {
                if (!File.Exists(path) || !string.Equals(Path.GetFileName(path), "EXCEL.EXE", StringComparison.OrdinalIgnoreCase)) return false;
                string company = FileVersionInfo.GetVersionInfo(path).CompanyName ?? "";
                return company.IndexOf("Microsoft", StringComparison.OrdinalIgnoreCase) >= 0;
            }
            catch { return false; }
        }
        public EnvironmentInfo Inspect()
        {
            var e = new EnvironmentInfo();
            e.UserCommand = ReadValue(RegistryHive.CurrentUser, View, ClassPath + @"\LocalServer32", "");
            e.MachineCommand = ReadValue(RegistryHive.LocalMachine, View, ClassPath + @"\LocalServer32", "");
            e.EffectiveCommand = ReadValue(RegistryHive.ClassesRoot, View, @"CLSID\" + ClassId + @"\LocalServer32", "");
            e.UserFingerprint = RegistryTree.Fingerprint(ReadUser());
            e.MachineFingerprint = RegistryTree.Fingerprint(ReadMachine());
            var paths = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            Action<string> add = p => { if (IsMicrosoftExcel(p)) paths.Add(Path.GetFullPath(p)); };
            add(CommandPath.Executable(e.MachineCommand));
            add(CommandPath.Executable(e.EffectiveCommand));
            foreach (var view in new[] { RegistryView.Registry64, RegistryView.Registry32 })
            {
                if (view == RegistryView.Registry64 && !Environment.Is64BitOperatingSystem) continue;
                add(ReadValue(RegistryHive.LocalMachine, view, @"Software\Microsoft\Windows\CurrentVersion\App Paths\excel.exe", ""));
                foreach (string version in new[] { "12.0", "14.0", "15.0", "16.0" })
                {
                    string dir = ReadValue(RegistryHive.LocalMachine, view, @"Software\Microsoft\Office\" + version + @"\Excel\InstallRoot", "Path");
                    if (!string.IsNullOrWhiteSpace(dir)) add(Path.Combine(dir, "EXCEL.EXE"));
                }
                string c2r = ReadValue(RegistryHive.LocalMachine, view, @"Software\Microsoft\Office\ClickToRun\Configuration", "InstallationPath");
                if (!string.IsNullOrWhiteSpace(c2r)) { add(Path.Combine(c2r, @"root\Office16\EXCEL.EXE")); add(Path.Combine(c2r, @"Office16\EXCEL.EXE")); }
                string products = ReadValue(RegistryHive.LocalMachine, view, @"Software\Microsoft\Office\ClickToRun\Configuration", "ProductReleaseIds");
                foreach (string product in products.Split(new[] { ',', ';' }, StringSplitOptions.RemoveEmptyEntries))
                {
                    string id = product.Trim();
                    if (!LicenseInspector.IncludesExcel(id)) continue;
                    if (!e.InstalledProductIds.Contains(id, StringComparer.OrdinalIgnoreCase)) e.InstalledProductIds.Add(id);
                    // 只检查当前安装的 Excel 套件。旧产品的 LicensingNext 项不能决定查询方式。
                    string mode = ReadValue(RegistryHive.CurrentUser, view, @"Software\Microsoft\Office\16.0\Common\Licensing\LicensingNext", id);
                    if (mode == "2" || mode == "3") e.UsesModernLicensing = true;
                }
            }
            foreach (string pf in new[] { Environment.GetEnvironmentVariable("ProgramW6432"), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86) })
            {
                if (string.IsNullOrWhiteSpace(pf)) continue;
                foreach (string sub in new[] { @"root\Office16", "Office16", "Office15", "Office14", "Office12" })
                    add(Path.Combine(pf, @"Microsoft Office", sub, "EXCEL.EXE"));
            }
            foreach (string path in paths.OrderBy(x => x)) e.Installs.Add(new OfficeInstall { Path = path, Version = FileVersionInfo.GetVersionInfo(path).FileVersion });
            e.OfficeProcesses = GetOfficeProcesses();
            e.OfficeRunning = e.OfficeProcesses.Count != 0;
            return e;
        }

        internal static List<OfficeProcessInfo> GetOfficeProcesses()
        {
            var running = new List<OfficeProcessInfo>();
            foreach (string name in new[] { "EXCEL", "et", "wps", "wpp" })
                foreach (var process in Process.GetProcessesByName(name))
                    using (process)
                    {
                        var info = new OfficeProcessInfo { Name = name + ".exe", Id = process.Id };
                        try { info.SessionId = process.SessionId; }
                        catch (InvalidOperationException) { }
                        catch (System.ComponentModel.Win32Exception) { }
                        running.Add(info);
                    }
            return running;
        }

        internal static string OfficeProcessNames(IEnumerable<OfficeProcessInfo> processes)
        {
            return string.Join("、", processes.Select(p => p.Name).Distinct(StringComparer.OrdinalIgnoreCase));
        }
        public void ExportUser(string file)
        {
            string reg = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "reg.exe");
            var result = ChildProcess.Run(reg, "export " + ChildProcess.Quote(@"HKCU\" + ClassPath) + " " + ChildProcess.Quote(file), 15000);
            if (result.ExitCode != 0 || !File.Exists(file) || new FileInfo(file).Length < 100)
                throw new IOException("备份失败，未执行修复。");
            string content = File.ReadAllText(file);
            if (!content.Contains("Windows Registry Editor Version 5.00") || !content.Contains(ClassId))
                throw new IOException("备份校验失败，未执行修复。");
        }
        public void RemoveUser()
        {
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, View)) root.DeleteSubKeyTree(ClassPath, true);
        }
        public void RestoreUser(RegistryTree tree)
        {
            if (ReadUser() != null) throw new IOException("注册信息已被其他程序改动，已保留备份，请交技术人员恢复。");
            using (var root = RegistryKey.OpenBaseKey(RegistryHive.CurrentUser, View))
            using (var key = root.CreateSubKey(ClassPath)) tree.Write(key);
            if (RegistryTree.Fingerprint(ReadUser()) != RegistryTree.Fingerprint(tree)) throw new IOException("恢复校验失败，请保留备份并联系技术人员。");
        }
        internal static string DescribeApplicationTypeLibrary()
        {
            return DescribeTypeLibrary(ExcelProbe.ApplicationInterfaceId);
        }

        internal static string DescribeTypeLibrary(Guid interfaceId)
        {
            string iid = interfaceId.ToString("B").ToUpperInvariant();
            string interfacePath = @"Interface\" + iid + @"\TypeLib";
            const string prefix = @"Software\Classes\";
            string[] labels = { "当前用户", "系统", "实际" };
            RegistryHive[] hives = { RegistryHive.CurrentUser, RegistryHive.LocalMachine, RegistryHive.ClassesRoot };
            var lines = new List<string>();


            Guid libraryId;

            for (int i = 0; i < hives.Length; i++)
            {
                string relative = i < 2 ? prefix : "";
                string id = ReadValue(hives[i], View, relative + interfacePath, "");
                string ver = ReadValue(hives[i], View, relative + interfacePath, "Version");
                lines.Add(labels[i] + "接口： " + (string.IsNullOrEmpty(id) ? "未注册" : id + " " + ver));
                if (Guid.TryParse(id, out libraryId) && Regex.IsMatch(ver, @"^\d+(?:\.\d+)+$"))
                {
                    string libraryPath = relative + @"TypeLib\" + libraryId.ToString("B") + @"\" + ver + @"\0\";
                    foreach (string architecture in new[] { "win64", "win32" })
                    {
                        string path = ReadValue(hives[i], View, libraryPath + architecture, "");
                        if (!string.IsNullOrEmpty(path)) lines.Add(labels[i] + " " + architecture + "：" + path);
                    }
                }
            }
            return string.Join(Environment.NewLine, lines);
        }

        public ProbeResult Probe(string expectedExcel) { return ExcelProbe.RunIsolated(expectedExcel, TemplatePath); }
    }
}
