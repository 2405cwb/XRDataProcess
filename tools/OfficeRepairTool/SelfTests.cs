using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using Microsoft.Win32;

namespace OfficeRepairTool
{
    // 可重复的分支与事务测试：使用内存平台，绝不修改本机 Office 注册。
    internal static class SelfTests
    {
        private static readonly List<string> results = new List<string>();
        private static void Assert(bool condition, string message) { if (!condition) throw new Exception(message); }
        private static EnvironmentInfo Normal()
        {
            return new EnvironmentInfo { Installs = new List<OfficeInstall> { new OfficeInstall { Path = @"C:\Office\EXCEL.EXE" } },
                MachineCommand = @"C:\Office\EXCEL.EXE /automation", EffectiveCommand = @"C:\Office\EXCEL.EXE /automation",
                UserFingerprint = "missing", MachineFingerprint = "machine", License = LicenseState.Licensed };
        }
        private static EnvironmentInfo Wps(RegistryTree tree)
        {
            var e = Normal(); e.UserCommand = @"D:\WPS Office\office6\et.exe /Automation";
            e.EffectiveCommand = e.UserCommand; e.UserFingerprint = RegistryTree.Fingerprint(tree); return e;
        }
        private static RegistryTree Tree()
        {
            var tree = new RegistryTree();
            tree.Values.Add(new RegistryValueCopy { Name = "", Kind = RegistryValueKind.String, Value = "WPS" });
            return tree;
        }
        private static void Test(string name, Action action)
        {
            try { action(); results.Add("PASS " + name); }
            catch (Exception e) { results.Add("FAIL " + name + " : " + e.Message); }
        }
        private sealed class FakePlatform : IRepairPlatform
        {
            public EnvironmentInfo State;
            public RegistryTree User;
            public int Removes, Restores, Probes, Reads;
            public bool BackupFails, ProbeFails, Race, ConcurrentUser;
            public FakePlatform() { User = Tree(); State = Wps(User); }
            public EnvironmentInfo Inspect()
            {
                Reads++;
                var e = Normal(); e.UserCommand = State.UserCommand; e.EffectiveCommand = State.EffectiveCommand;
                e.UserFingerprint = RegistryTree.Fingerprint(User); e.OfficeRunning = State.OfficeRunning;
                if (Race && Reads >= 2) e.MachineFingerprint = "changed";
                return e;
            }
            public RegistryTree ReadUser() { return User; }
            public void ExportUser(string file) { if (BackupFails) throw new IOException("备份失败"); File.WriteAllText(file, "test backup"); }
            public void RemoveUser() { Removes++; User = null; State.UserCommand = ""; State.EffectiveCommand = State.MachineCommand; }
            public void RestoreUser(RegistryTree tree) { Restores++; User = tree; State = Wps(tree); }
            public ProbeResult Probe(string path)
            {
                Probes++;
                if (ConcurrentUser) { User = Tree(); User.Values[0].Value = "new setting"; }
                return new ProbeResult { Success = !ProbeFails, Message = ProbeFails ? "模拟启动失败" : "正常" };
            }
        }
        public static int Run(string output)
        {
            results.Clear();
            string folder = Path.Combine(Path.GetDirectoryName(Path.GetFullPath(output)), "office-repair-test-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(folder);
            Action<string, string> report = (a, b) => { };
            Test("没有用户覆盖时正常且不需要修复", () => {
                var d = new RuleEngine().Evaluate(Normal()); Assert(d.CanProbe && d.Action == ActionKind.None, "正常分支错误");
            });
            Test("未安装Excel不进入修复", () => {
                var e = Normal(); e.Installs.Clear(); Assert(!new RuleEngine().Evaluate(e).CanProbe, "错误进入修复");
            });
            Test("多个Office不擅自切换版本", () => {
                var e = Wps(Tree()); e.Installs.Add(new OfficeInstall { Path = @"D:\Office\EXCEL.EXE" });
                var d = new RuleEngine().Evaluate(e); Assert(d.RuleId == "MULTIPLE_OFFICE" && d.Action == ActionKind.None, "多版本未隔离");
            });
            Test("系统路径也是WPS时禁止清理", () => {
                var e = Wps(Tree()); e.MachineCommand = e.UserCommand; Assert(!new RuleEngine().Evaluate(e).CanProbe, "系统异常误删");
            });
            Test("正确识别含空格和引号路径", () => {
                Assert(CommandPath.Executable("\"C:\\Program Files\\Office\\EXCEL.EXE\" /automation") == @"C:\Program Files\Office\EXCEL.EXE", "引号错误");
                Assert(CommandPath.IsWps(@"D:\WPS Office\office6\et.exe /Automation"), "WPS识别错误");
                Assert(!CommandPath.IsWps(@"D:\wps-data\EXCEL.EXE /automation"), "误认WPS");
            });
            Test("正常环境只验证不删除", () => {
                var f = new FakePlatform(); f.State = Normal(); f.User = null;
                var r = new RepairService(f).Run(Normal(), folder, report); Assert(r.Success && f.Removes == 0 && f.Probes == 1, "正常环境被修改");
            });
            Test("已确认WPS覆盖备份后修复并验证", () => {
                var f = new FakePlatform(); var r = new RepairService(f).Run(Wps(f.User), folder, report);
                Assert(r.Success && f.Removes == 1 && f.Probes == 1 && File.Exists(r.Backup), "修复事务错误");
            });
            Test("备份失败绝不删除", () => {
                var f = new FakePlatform { BackupFails = true }; var r = new RepairService(f).Run(Wps(f.User), folder, report);
                Assert(!r.Success && f.Removes == 0 && f.Probes == 0, "备份失败仍修改");
            });
            Test("备份期间注册变化不删除", () => {
                var f = new FakePlatform { Race = true }; var r = new RepairService(f).Run(Wps(f.User), folder, report);
                Assert(!r.Success && f.Removes == 0, "并发检查失败");
            });
            Test("Excel启动失败自动恢复原设置", () => {
                var f = new FakePlatform { ProbeFails = true }; string original = RegistryTree.Fingerprint(f.User);
                var r = new RepairService(f).Run(Wps(f.User), folder, report);
                Assert(!r.Success && f.Restores == 1 && RegistryTree.Fingerprint(f.User) == original, "回退失败");
            });
            Test("回退不覆盖其他程序新增注册", () => {
                var f = new FakePlatform { ProbeFails = true, ConcurrentUser = true };
                var r = new RepairService(f).Run(Wps(f.User), folder, report);
                Assert(!r.Success && f.Restores == 0 && Convert.ToString(f.User.Values[0].Value) == "new setting", "覆盖并发修改");
            });
            Test("Office运行中不修改不启动探测", () => {
                var f = new FakePlatform(); var e = Wps(f.User); e.OfficeRunning = true;
                var r = new RepairService(f).Run(e, folder, report); Assert(!r.Success && f.Removes == 0 && f.Probes == 0, "运行检查失败");
            });
            Test("授权异常仍验证Excel和处理已确认覆盖", () => {
                var f = new FakePlatform(); var e = Wps(f.User); e.License = LicenseState.Unlicensed;
                var r = new RepairService(f).Run(e, folder, report); Assert(r.Success && f.Removes == 1 && f.Probes == 1 && r.Message.Contains("核实"), "授权不应拦截读写验证");
            });
            Test("无法确认授权不谎称已激活", () => {
                var f = new FakePlatform(); var e = Wps(f.User); e.License = LicenseState.Unknown;
                var r = new RepairService(f).Run(e, folder, report); Assert(r.Success && r.Message.Contains("核实"), "未知授权误报");
            });
            Test("Visio激活不能代替Excel", () => {
                Assert(LicenseInspector.ParseVNext("{\"Product\":\"VisioProRetail\",\"LicenseState\":\"Licensed\"}") == LicenseState.Unknown, "误判Visio");
                Assert(LicenseInspector.ParseOspp("LICENSE NAME: Office21VisioPro2021VL\nLICENSE STATUS: ---LICENSED---") == LicenseState.Unknown, "误判Visio批量授权");
            });
            Test("区分LICENSED和UNLICENSED", () => {
                Assert(LicenseInspector.ParseOspp("LICENSE NAME: Office21ProPlus2021VL\nLICENSE STATUS: ---UNLICENSED---") == LicenseState.Unlicensed, "未激活误报");
                Assert(LicenseInspector.ParseOspp("LICENSE NAME: Office21ProPlus2021VL\nLICENSE STATUS: ---LICENSED---") == LicenseState.Licensed, "已激活解析失败");
            });
            Test("订阅授权与宽限期分别识别", () => {
                Assert(LicenseInspector.ParseVNext("{\"Product\":\"O365ProPlusRetail\",\"LicenseState\":\"Licensed\"}") == LicenseState.Licensed, "订阅解析失败");
                Assert(LicenseInspector.ParseVNext("{\"Product\":\"O365BusinessRetail\",\"LicenseState\":\"Grace\"}") == LicenseState.Grace, "宽限期误报");
            });
            Test("家庭学生版已激活不受旧O365授权干扰", () => {
                string text = "{\"Product\":\"O365HomePremRetail\",\"LicenseState\":\"RFM\"}\n{\"Product\":\"HomeStudent2021Retail\",\"LicenseState\":\"Licensed\"}";
                Assert(LicenseInspector.ParseVNext(text, new[] { "HomeStudent2021Retail" }) == LicenseState.Licensed, "未按当前安装产品过滤");
            });
            Test("新版授权读取失败不能回退旧记录", () => {
                var e = Normal(); e.UsesModernLicensing = true;
                Assert(!LicenseInspector.CanReadLegacy(e, LicenseState.Unknown), "新版查询失败误用旧授权");
                Assert(!LicenseInspector.CanReadLegacy(e, LicenseState.Licensed), "已激活仍回退");
                e.UsesModernLicensing = false;
                Assert(LicenseInspector.CanReadLegacy(e, LicenseState.Unknown), "传统Office查询被阻断");
            });
            Test("当前产品未返回时不拿其他套件代替", () => {
                string text = "{\"Product\":\"O365HomePremRetail\",\"LicenseState\":\"Licensed\"}";
                Assert(LicenseInspector.ParseVNext(text, new[] { "HomeStudent2021Retail" }) == LicenseState.Unknown, "其他套件被当作当前授权");
            });
            Test("永久授权最大日期不因东八区溢出而误报", () => {
                string text = "{\"Product\":\"HomeStudent2021Retail\",\"LicenseState\":null,\"EntitlementStatus\":\"Provisioned\",\"NotBefore\":\"2000-01-01T00:00:00Z\",\"NotAfter\":\"2099-01-01T00:00:00Z\",\"EntitlementExpiration\":\"9999-12-31T23:59:59Z\"}";
                Assert(LicenseInspector.ParseVNext(text, new[] { "HomeStudent2021Retail" }) == LicenseState.Licensed, "永久授权解析失败");
                Assert(LicenseInspector.ParseVNext(text.Replace("2099-01-01", "2001-01-01")) == LicenseState.Unlicensed, "过期元数据误报有效");
                Assert(LicenseInspector.ParseVNext(text.Replace("9999-12-31", "2001-01-01")) == LicenseState.Grace, "过期权益误报已激活");
                Assert(LicenseInspector.ParseVNext(text.Replace("Provisioned", "Unknown")) == LicenseState.Unknown, "无效权益误报已激活");
            });
            Test("正常注册授权异常不修改设置也不中断验证", () => {
                var f = new FakePlatform(); f.State = Normal(); f.User = null;
                var e = Normal(); e.License = LicenseState.Unlicensed;
                var r = new RepairService(f).Run(e, folder, report);
                Assert(r.Success && f.Probes == 1 && f.Removes == 0 && r.Message.Contains("核实"), "正常电脑被授权记录阻断");
            });
            Test("混合授权和缺失输出不误报", () => {
                Assert(LicenseInspector.ParseVNext("No licenses found") == LicenseState.Unknown, "缺失授权误报");
                Assert(LicenseInspector.ParseOspp("LICENSE NAME: Office21ProPlus\nLICENSE STATUS: ---LICENSED---\nLICENSE NAME: Office16Standard\nLICENSE STATUS: ---UNLICENSED---") == LicenseState.Unknown, "混合授权误报");
            });
            File.WriteAllLines(output, results, Encoding.UTF8);
            return results.Exists(x => x.StartsWith("FAIL")) ? 1 : 0;
        }
    }
}
