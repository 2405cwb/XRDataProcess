using System;
using System.IO;
using System.Text;
using System.Web.Script.Serialization;
using System.Windows.Forms;

namespace OfficeRepairTool
{
    internal static class Program
    {
        [STAThread]
        private static int Main(string[] args)
        {
            if ((args.Length == 3 || args.Length == 4) && args[0] == "--probe")
            {
                ProbeResult result = ExcelProbe.Execute(args[1], args.Length == 4 ? args[3] : null);
                File.WriteAllText(args[2], new JavaScriptSerializer().Serialize(result), Encoding.UTF8);
                return result.Success ? 0 : 1;
            }
            if (args.Length == 2 && args[0] == "--self-test") return SelfTests.Run(args[1]);
            if (args.Length == 2 && args[0] == "--diagnose")
            {
                // 开发验收用：只读取安装和注册状态，不启动 Excel、不修复、不检查授权账户信息。
                EnvironmentInfo info = new WindowsPlatform().Inspect();
                File.WriteAllText(args[1], new JavaScriptSerializer().Serialize(new {
                    Bits = Environment.Is64BitProcess ? 64 : 32, Installs = info.Installs,
                    info.UserCommand, info.MachineCommand, info.EffectiveCommand,
                    Decision = new RuleEngine().Evaluate(info)
                }), Encoding.UTF8);
                return 0;
            }
            if (args.Length == 2 && args[0] == "--license-diagnose")
            {
                // 开发验收用，仅输出授权汇总，不输出账号、租户、产品密钥等原始内容。
                EnvironmentInfo info = new WindowsPlatform().Inspect();
                try { LicenseInspector.Check(info); }
                catch { info.License = LicenseState.Unknown; info.LicenseNote = "授权读取未完成"; }
                File.WriteAllText(args[1], new JavaScriptSerializer().Serialize(new {
                    State = info.License.ToString(), Message = info.LicenseNote
                }), Encoding.UTF8);
                return 0;
            }
            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new MainForm());
            return 0;
        }
    }
}
