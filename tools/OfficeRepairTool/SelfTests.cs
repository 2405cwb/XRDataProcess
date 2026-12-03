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
            public int? InterfaceHResult = 0;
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
                return new ProbeResult { ReadWriteSucceeded = !ProbeFails, Message = ProbeFails ? "模拟启动失败" : "正常", ApplicationInterfaceHResult = InterfaceHResult };
            }
        }
        private static ExcelInterfaceOverride.RepairItem BatchItem(string folder, int index, Action<string> trace)
        {
            RegistryTree initial = Tree(), current = initial;
            return new ExcelInterfaceOverride.RepairItem {
                Name = index.ToString(), Original = initial, BackupFile = Path.Combine(folder, "batch-" + index + ".reg"),
                Backup = path => trace("B" + index), Inspect = () => { trace("I" + index); return current; },
                Remove = () => { trace("D" + index); current = null; }, ReadUser = () => current,
                Restore = tree => { trace("R" + index); current = tree; }
            };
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
            Test("工作簿修复预检仅接受64位、正常启动路径和已选择的现有模板", () => {
                var decision = new RuleEngine().Evaluate(Normal());
                string template = Path.Combine(folder, "preflight.xlsx");
                File.WriteAllText(template, "fixture");
                Assert(RepairService.CanPreflightWorkbookRepair(decision, template, true), "有效请求应先预检");
                Assert(!RepairService.CanPreflightWorkbookRepair(decision, template, false), "32位不能修复该覆盖");
                Assert(!RepairService.CanPreflightWorkbookRepair(decision, "", true) &&
                    !RepairService.CanPreflightWorkbookRepair(decision, template + ".missing.xlsx", true), "缺模板不能修改注册");
                var wps = new RuleEngine().Evaluate(Wps(Tree()));
                Assert(!RepairService.CanPreflightWorkbookRepair(wps, template, true), "启动路径修复不应并入工作簿事务");
                Assert(ExcelProbe.WorkbookInterfaceId == new Guid("000208DA-0000-0000-C000-000000000046") &&
                    ExcelProbe.WorkbooksInterfaceId == new Guid("000208DB-0000-0000-C000-000000000046"), "工作簿接口 IID 错误");
            });
            Test("PCI模板追加Sheet1验证使用Excel普通工作表IID", () => {
                Assert(ExcelProbe.IsCityPciTemplate(@"F:\报表模板\城镇道路\路面破损评价等级记录表.xlsx"), "未识别PCI模板");
                Assert(!ExcelProbe.IsCityPciTemplate(@"F:\路面平整度评价等级记录表.xlsx"), "平整度模板不应进入PCI验证");
                Assert(ExcelProbe.WorksheetInterfaceId == new Guid("000208D8-0000-0000-C000-000000000046"), "工作表接口 IID 错误");
            });
            Test("批量修复两接口成功必须备份两项并实际打开模板", () => {
                var outcome = new RepairOutcome();
                string trace = "";
                var items = new[] { BatchItem(folder, 0, s => trace += s), BatchItem(folder, 1, s => trace += s) };
                bool ok = ExcelInterfaceOverride.TryRepairBatch(outcome, items, () =>
                {
                    trace += "V";
                    var p = ExcelProbe.CheckApplicationInterface(i => 0);
                    p.TemplateOpenHResult = p.ReturnedWorkbookHResult = 0;
                    p.TemplateOpenMessage = "模板打开成功";
                    return p;
                }, report, true);
                Assert(ok && trace == "B0B1I0I1D0I1D1V" && outcome.AdditionalBackups.Count == 1
                    && outcome.RuleId == "WPS_EXCEL_WORKBOOK_INTERFACES_REPAIRED", "双备份、删除或模板复验顺序错误：" + trace);
            });
            Test("批量修复写入前两个目标必须均可备份且保持不变", () => {
                foreach (bool backupFails in new[] { false, true })
                {
                    string trace = "";
                    var a = BatchItem(folder, 0, s => trace += s);
                    var b = BatchItem(folder, 1, s => trace += s);
                    if (backupFails) b.Backup = path => { throw new IOException("模拟备份失败"); };
                    else b.Inspect = () => null;
                    bool ok = ExcelInterfaceOverride.TryRepairBatch(new RepairOutcome(), new[] { a, b },
                        () => { throw new Exception("不应复验"); }, report, true);
                    Assert(!ok && !trace.Contains("D"), "预检未通过仍写入注册");
                }
            });
            Test("双接口复验失败或部分写入失败按项恢复", () => {
                foreach (int scenario in new[] { 0, 1, 2 })
                {
                    var outcome = new RepairOutcome();
                    string trace = "";
                    var a = BatchItem(folder, 0, s => trace += s);
                    var b = BatchItem(folder, 1, s => trace += s);
                    if (scenario == 1) b.Remove = () => { throw new IOException("模拟第二项删除失败"); };
                    if (scenario == 2) b.ReadUser = () => { var changed = Tree(); changed.Values[0].Value = "其他软件的新值"; return changed; };
                    bool ok = ExcelInterfaceOverride.TryRepairBatch(outcome, new[] { a, b },
                        () => ExcelProbe.CheckApplicationInterface(i => 0), report, true);
                    Assert(!ok && trace.Contains("R0") && (trace.Contains("R1") == (scenario == 0)),
                        "复验或部分写入失败未正确恢复：" + trace);
                    if (scenario == 2) Assert(outcome.Message.Contains("未覆盖新设置"), "未报告并发修改");
                }
            });

            Test("验证本次客户的WPS覆盖特征", () => {
                var tree = new RegistryTree();
                tree.Values.Add(new RegistryValueCopy { Name = "", Kind = RegistryValueKind.String, Value = ExcelInterfaceOverride.WpsLibrary.ToString("B") });
                tree.Values.Add(new RegistryValueCopy { Name = "Version", Kind = RegistryValueKind.String, Value = "3.0" });
                string path = @"C:\Users\admin\AppData\Local\Kingsoft\WPS Office\12.1\office6\etapi.dll";
                Assert(ExcelInterfaceOverride.IsKnownOverride(tree, ExcelInterfaceOverride.WpsLibrary, "3.0", path), "没有识别客户模式");
                Assert(!ExcelInterfaceOverride.IsKnownOverride(tree, ExcelInterfaceOverride.ExcelLibrary, "1.9", path), "实际接口正常仍尝试修复");
                Assert(!ExcelInterfaceOverride.IsKnownOverride(tree, ExcelInterfaceOverride.WpsLibrary, "3.0", @"C:\Other\etapi.dll"), "其他库误识别");
                tree.Values.Add(new RegistryValueCopy { Name = "Extra", Kind = RegistryValueKind.String, Value = "保留" });
                Assert(!ExcelInterfaceOverride.IsKnownOverride(tree, ExcelInterfaceOverride.WpsLibrary, "3.0", path), "未知设置不应删除");
            });
            Test("WPS接口修复先备份成功后才删除并复验", () => {
                var outcome = new RepairOutcome();
                var saved = Tree();
                string trace = "";
                bool ok = ExcelInterfaceOverride.TryRepair(outcome, saved, Path.Combine(folder, "interface-ok.reg"),
                    () => { trace += "I"; return saved; }, f => trace += "B", () => trace += "D",
                    () => { trace += "V"; return ExcelProbe.CheckApplicationInterface(i => 0); },
                    () => null, t => trace += "R", report);
                Assert(ok && trace == "BIDV" && outcome.RuleId == "WPS_EXCEL_INTERFACE_REPAIRED", "接口修复顺序或判定错误");
            });
            Test("WPS接口修复复验失败需恢复且不能覆盖并发修改", () => {
                foreach (bool concurrent in new[] { false, true })
                {
                    var outcome = new RepairOutcome();
                    var saved = Tree();
                    var changed = Tree(); changed.Values[0].Value = "new";
                    bool restored = false;
                    bool ok = ExcelInterfaceOverride.TryRepair(outcome, saved, Path.Combine(folder, "interface-fail.reg"),
                        () => saved, f => { }, () => { }, () => ExcelProbe.CheckApplicationInterface(i => ExcelProbe.CantLoadTypeLibrary),
                        () => concurrent ? changed : null, t => { restored = true; Assert(t == saved, "备份错误"); }, report);
                    Assert(!ok && restored == !concurrent && outcome.Message.Contains("0x80029C4A"), "复验或回退结果错误");
                }
            });
            Test("WPS接口备份失败或备份后状态变化不写入", () => {
                foreach (bool backupFails in new[] { false, true })
                {
                    bool removed = false;
                    bool ok = ExcelInterfaceOverride.TryRepair(new RepairOutcome(), Tree(), Path.Combine(folder, "interface-no-write.reg"),
                        () => null, f => { if (backupFails) throw new IOException("backup"); }, () => removed = true,
                        () => { throw new Exception("不应复验"); }, () => null, t => { }, report);
                    Assert(!ok && !removed, "写入前保护失效");
                }
            });

            Test("区分接口正常与实际模板打开失败", () => {
                string template = Path.Combine(folder, "template.xlsx");
                File.WriteAllText(template, "fixture");
                var probe = ExcelProbe.CheckApplicationInterface(iid => 0);
                ExcelProbe.CheckTemplate(probe, template, p =>
                {
                    throw new System.Runtime.InteropServices.COMException("模拟类型库错误", ExcelProbe.CantLoadTypeLibrary);
                });
                Assert(probe.ApplicationInterfaceHResult == 0 && probe.TemplateOpenHResult == ExcelProbe.CantLoadTypeLibrary
                    && !probe.Success && probe.TemplateOpenMessage.Contains("0x80029C4A"), "实际模板失败误报通过");
                ExcelProbe.CheckTemplate(probe, template, p => Assert(p == template, "未探测所选模板"));
                Assert(probe.Success, "模板打开成功未报告通过");
            });
            Test("普通读写通过但二维接口类型库失败", () => {
                var probe = ExcelProbe.CheckApplicationInterface(iid => {
                    Assert(iid == new Guid("000208D5-0000-0000-C000-000000000046"), "二维接口 IID 不一致");
                    return ExcelProbe.CantLoadTypeLibrary;
                });
                var f = new FakePlatform { InterfaceHResult = probe.ApplicationInterfaceHResult };
                Assert(probe.ReadWriteSucceeded && !probe.Success, "普通读写与二维接口结果必须分别判断");
                var r = new RepairService(f).Run(Normal(), folder, report);
                Assert(!r.Success && r.RuleId == "EXCEL_TYPELIB_FAILED" && r.Message.Contains("0x80029C4A") && f.Removes == 0,
                    "类型库故障误报正常或修改了注册");
            });
            Test("缺少二维接口结果不判定通过", () => {
                var f = new FakePlatform { InterfaceHResult = null };
                var r = new RepairService(f).Run(Normal(), folder, report);
                Assert(!r.Success && r.RuleId == "EXCEL_APPLICATION_INTERFACE_FAILED" && f.Removes == 0, "未验证接口误报正常");
            });
            Test("WPS修复后接口仍失败则回退", () => {
                var f = new FakePlatform { InterfaceHResult = ExcelProbe.TypeLibraryNotRegistered };
                var r = new RepairService(f).Run(f.State, folder, report);
                Assert(!r.Success && r.RuleId == "EXCEL_TYPELIB_FAILED" && f.Removes == 1 && f.Restores == 1, "接口失败后未恢复");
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
            Test("进程拦截显示程序名并记录PID和会话", () => {
                var f = new FakePlatform();
                var e = Normal();
                e.OfficeRunning = true;
                e.OfficeProcesses.Add(new OfficeProcessInfo { Name = "wps.exe", Id = 731, SessionId = 2 });
                e.OfficeProcesses.Add(new OfficeProcessInfo { Name = "wps.exe", Id = 732 });
                string log = "";
                var r = new RepairService(f).Run(e, folder, report, (a, b) => log += b + "\n");
                Assert(r.RuleId == "OFFICE_RUNNING" && !r.Success && r.Message.Contains("wps.exe")
                    && !r.Message.Contains("731") && log.Contains("PID=731 会话=2") && log.Contains("PID=732 会话=未知")
                    && f.Probes == 0 && f.Removes == 0, "进程提示、日志或拦截行为不正确");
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
