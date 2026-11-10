using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;

namespace OfficeRepairTool
{
    internal sealed class ProbeResult
    {
        public bool Success;
        public string Message;
    }
    internal static class ExcelProbe
    {
        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        // Excel 对象模型使用 LCID 1033；InvariantCulture 的 LCID 127 会导致部分 Office 报 80028018。
        private static readonly CultureInfo ExcelCulture = CultureInfo.GetCultureInfo("en-US");
        private static object Get(object o, string name) { return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null, ExcelCulture); }
        private static void Set(object o, string name, object value) { o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new[] { value }, ExcelCulture); }
        private static object Call(object o, string name, params object[] args) { return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args, ExcelCulture); }
        private static void Release(object o) { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); }

        // 子进程必须为 STA，且位数与调用程序一致。隔离 COM 启动挂起，避免主界面无响应。
        public static ProbeResult Execute(string expectedExcel)
        {
            object app = null, books = null, book = null, sheets = null, sheet = null, cell = null;
            bool ownsApplication = false;
            try
            {
                // 再做一次进程检查，防止主进程检查后客户恰好打开了 Excel。
                // 不接管已打开的 Office，不对客户原有实例执行 Quit。
                foreach (string name in new[] { "EXCEL", "et" })
                {
                    var existing = Process.GetProcessesByName(name);
                    bool running = existing.Length > 0;
                    foreach (var process in existing) process.Dispose();
                    if (running) return new ProbeResult { Message = "请保存文件并关闭 Excel 和 WPS 后重新检测。" };
                }
                var beforeStart = DateTime.Now;
                app = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid(WindowsPlatform.ClassId), true));
                uint pid;
                GetWindowThreadProcessId(new IntPtr(Convert.ToInt64(Get(app, "Hwnd"))), out pid);
                using (var process = Process.GetProcessById((int)pid))
                {
                    ownsApplication = process.StartTime >= beforeStart.AddSeconds(-1);
                    if (!ownsApplication) throw new InvalidOperationException("检测到已有 Excel 实例，请关闭后重试。");
                    string actual = process.MainModule.FileName;
                    if (!CommandPath.Same(actual, expectedExcel) || !WindowsPlatform.IsMicrosoftExcel(actual))
                        throw new InvalidOperationException("实际启动的不是预期的 Microsoft Excel。");
                }
                Set(app, "Visible", false); Set(app, "DisplayAlerts", false);
                books = Get(app, "Workbooks"); book = Call(books, "Add");
                sheets = Get(book, "Worksheets");
                sheet = sheets.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, sheets, new object[] { 1 }, ExcelCulture);
                cell = sheet.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, sheet, new object[] { "A1", Type.Missing }, ExcelCulture);
                Set(cell, "Value2", "Excel check");
                if (Convert.ToString(Get(cell, "Value2")) != "Excel check") throw new InvalidOperationException("Excel 单元格读写失败。");
                return new ProbeResult { Success = true, Message = "Excel 启动及表格读写正常" };
            }
            catch (Exception ex)
            {
                while (ex.InnerException != null) ex = ex.InnerException;
                return new ProbeResult { Message = "Excel 检测失败：" + ex.Message + " (0x" + ex.HResult.ToString("X8") + ")" };
            }
            finally
            {
                try { if (book != null) Call(book, "Close", false, Type.Missing, Type.Missing); } catch { }
                try { if (app != null && ownsApplication) Call(app, "Quit"); } catch { }
                foreach (object o in new[] { cell, sheet, sheets, book, books, app }) try { Release(o); } catch { }
            }
        }
        public static ProbeResult RunIsolated(string excel)
        {
            string temp = Path.Combine(Path.GetTempPath(), "ExcelProbe-" + Guid.NewGuid().ToString("N") + ".json");
            try
            {
                var child = ChildProcess.Run(Assembly.GetExecutingAssembly().Location,
                    "--probe " + ChildProcess.Quote(excel) + " " + ChildProcess.Quote(temp), 45000);
                if (child.TimedOut) return new ProbeResult { Message = "Excel 启动超时，请关闭 Excel 弹窗后重试；工具未强制结束 Office。" };
                if (!File.Exists(temp)) return new ProbeResult { Message = "Excel 检测进程未返回结果，请导出结果交技术人员。" };
                return new JavaScriptSerializer().Deserialize<ProbeResult>(File.ReadAllText(temp, Encoding.UTF8));
            }
            finally { try { if (File.Exists(temp)) File.Delete(temp); } catch { } }
        }
    }
}
