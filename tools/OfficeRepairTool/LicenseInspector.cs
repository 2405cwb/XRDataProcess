using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace OfficeRepairTool
{
    internal static class LicenseInspector
    {
        // 只认可包含 Excel 的套件或 Excel 单独授权，不能拿 Visio/Project 的激活状态代替。
        internal static bool IncludesExcel(string product)
        {
            if (Regex.IsMatch(product ?? "", "Visio|Project", RegexOptions.IgnoreCase)) return false;
            return Regex.IsMatch(product ?? "", "Excel|O365ProPlus|O365Business|O365HomePrem|O365EduCloud|ProPlus|Professional|HomeBusiness|HomeStudent|Standard|Mondo", RegexOptions.IgnoreCase);
        }
        internal static LicenseState ParseVNext(string text, IEnumerable<string> installedProducts = null)
        {
            var states = new List<LicenseState>();
            var products = installedProducts == null ? new List<string>() : installedProducts.ToList();
            foreach (Match m in Regex.Matches(text ?? "", "\\{[^{}]*\"Product\"[^{}]*\\}", RegexOptions.Singleline))
            {
                try
                {
                    var row = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(m.Value);
                    if (!row.ContainsKey("Product") || !IncludesExcel(Convert.ToString(row["Product"])) || !row.ContainsKey("LicenseState")) continue;
                    if (products.Count > 0 && !products.Contains(Convert.ToString(row["Product"]), StringComparer.OrdinalIgnoreCase)) continue;
                    states.Add(ReadModernState(row, DateTimeOffset.UtcNow));
                }
                catch (ArgumentException) { }
            }
            return Combine(states);
        }
        private static bool TryDate(Dictionary<string, object> row, string name, out DateTimeOffset value)
        {
            object raw;
            value = default(DateTimeOffset);
            return row.TryGetValue(name, out raw) && raw != null && DateTimeOffset.TryParse(Convert.ToString(raw),
                CultureInfo.InvariantCulture, DateTimeStyles.AssumeUniversal | DateTimeStyles.AdjustToUniversal, out value);
        }
        private static LicenseState ReadModernState(Dictionary<string, object> row, DateTimeOffset now)
        {
            string state = Convert.ToString(row["LicenseState"]);
            DateTimeOffset notBefore, notAfter, expiration;
            if (TryDate(row, "NotBefore", out notBefore) && now < notBefore) return LicenseState.Unknown;
            if (state == "Licensed") return LicenseState.Licensed;
            if (state == "RFM") return LicenseState.Unlicensed;
            if (state == "Grace") return LicenseState.Grace;
            if (!string.IsNullOrEmpty(state)) return LicenseState.Unknown;

            // Office 自带脚本在 Windows PowerShell 5.1 中用 Get-Date 解析永久授权的
            // 9999-12-31T23:59:59Z 时，转换为东八区会超出 DateTime 最大值，状态变成 null。
            // 仅在产品已匹配、状态为 Provisioned 且有效期字段齐全时，用 UTC 日期重算。
            // 只读取官方脚本返回的记录，不改动脚本、系统时区、许可证或激活配置。
            object status, rawExpiration;
            if (!row.TryGetValue("EntitlementStatus", out status) || !string.Equals(Convert.ToString(status), "Provisioned", StringComparison.OrdinalIgnoreCase)
                || !TryDate(row, "NotBefore", out notBefore) || !TryDate(row, "NotAfter", out notAfter)
                || !row.TryGetValue("EntitlementExpiration", out rawExpiration)) return LicenseState.Unknown;
            if (now < notBefore) return LicenseState.Unknown;
            if (now > notAfter) return LicenseState.Unlicensed;
            if (rawExpiration == null) return LicenseState.Licensed;
            if (!TryDate(row, "EntitlementExpiration", out expiration)) return LicenseState.Unknown;
            return now < expiration ? LicenseState.Licensed : LicenseState.Grace;
        }
        internal static LicenseState ParseOspp(string text)
        {
            var states = new List<LicenseState>();
            foreach (Match m in Regex.Matches(text ?? "", @"LICENSE NAME:\s*(.*?)(?=LICENSE NAME:|\z)", RegexOptions.Singleline | RegexOptions.IgnoreCase))
            {
                string block = m.Groups[1].Value;
                string name = block.Split(new[] { '\r', '\n' }, StringSplitOptions.RemoveEmptyEntries).FirstOrDefault() ?? "";
                if (!IncludesExcel(name)) continue;
                Match status = Regex.Match(block, @"LICENSE STATUS:\s*---([A-Z_]+)---", RegexOptions.IgnoreCase);
                if (!status.Success) { states.Add(LicenseState.Unknown); continue; }
                string value = status.Groups[1].Value.ToUpperInvariant();
                states.Add(value == "LICENSED" ? LicenseState.Licensed :
                    new[] { "UNLICENSED", "NOTIFICATIONS" }.Contains(value) ? LicenseState.Unlicensed :
                    new[] { "OOB_GRACE", "OOT_GRACE", "NON_GENUINE_GRACE", "EXTENDED_GRACE" }.Contains(value)
                    ? LicenseState.Grace : LicenseState.Unknown);
            }
            return Combine(states);
        }
        private static LicenseState Combine(List<LicenseState> states)
        {
            // 遇到混合、未知或多个互相矛盾的授权记录，保守返回无法确认，不误报已激活。
            return states.Count > 0 && states.All(x => x == LicenseState.Licensed) ? LicenseState.Licensed
                : states.Count > 0 && states.All(x => x == LicenseState.Unlicensed) ? LicenseState.Unlicensed
                : states.Count > 0 && states.All(x => x == LicenseState.Grace) ? LicenseState.Grace : LicenseState.Unknown;
        }
        internal static bool CanReadLegacy(EnvironmentInfo info, LicenseState modernState)
        {
            // 新版查询被策略阻止、超时、或没有当前产品记录时，也不能用旧 O365 记录替代。
            return !info.UsesModernLicensing && modernState == LicenseState.Unknown;
        }
        internal static string Describe(LicenseState state)
        {
            return state == LicenseState.Licensed ? "当前 Office 授权记录显示已激活"
                : state == LicenseState.Unlicensed ? "当前授权记录提示异常，请在 Excel“文件 → 账户”核实；继续检查出表能力"
                : state == LicenseState.Grace ? "授权处于宽限期，请在 Excel“文件 → 账户”核实；继续检查出表能力"
                : "无法自动确认当前授权，请在 Excel“文件 → 账户”核实；继续检查出表能力";
        }
        public static void Check(EnvironmentInfo info)
        {
            if (info.Installs.Count != 1) { info.LicenseNote = "安装状态未确定，暂不判断授权"; return; }
            string dir = Path.GetDirectoryName(info.Installs[0].Path);
            var dirs = new List<string> { dir };
            string parent = Path.GetDirectoryName(dir);
            if (parent != null)
            {
                dirs.Add(Path.Combine(parent, "Office16"));
                string grand = Path.GetDirectoryName(parent);
                if (grand != null) dirs.Add(Path.Combine(grand, "Office16"));
            }
            string next = dirs.Select(x => Path.Combine(x, "vNextDiag.ps1")).FirstOrDefault(File.Exists);
            string ospp = dirs.Select(x => Path.Combine(x, "OSPP.VBS")).FirstOrDefault(File.Exists);
            // 只运行 Office 自带脚本的查询命令，不重置授权、不修改密钥、不触发联网激活。
            if (next != null)
            {
                string powershell = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), @"WindowsPowerShell\v1.0\powershell.exe");
                // 仅为此只读查询进程允许本地脚本，避免 Windows 默认 Restricted 阻止 Office 自带脚本。
                // 不修改任何用户/系统执行策略；组织组策略仍然优先，受阻时报告无法确认。
                var result = ChildProcess.Run(powershell, "-NoLogo -NoProfile -NonInteractive -ExecutionPolicy RemoteSigned -File " + ChildProcess.Quote(next) + " -action list", 20000);
                if (result.ExitCode == 0) info.License = ParseVNext(result.Output, info.InstalledProductIds);
                if (!CanReadLegacy(info, info.License))
                {
                    info.LicenseNote = Describe(info.License);
                    return;
                }
            }
            if (ospp != null && CanReadLegacy(info, info.License))
            {
                string cscript = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.System), "cscript.exe");
                var result = ChildProcess.Run(cscript, "//Nologo " + ChildProcess.Quote(ospp) + " /dstatus", 20000);
                if (result.ExitCode == 0) info.License = ParseOspp(result.Output);
            }
            info.LicenseNote = Describe(info.License);
        }
    }
}
