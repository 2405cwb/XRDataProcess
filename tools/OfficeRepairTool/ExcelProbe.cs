using System;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Text;
using System.Web.Script.Serialization;
using Excel = Microsoft.Office.Interop.Excel;

namespace OfficeRepairTool
{
    internal sealed class ProbeResult
    {
        public bool Success { get { return ReadWriteSucceeded && ApplicationInterfaceHResult == 0 && (!TemplateOpenHResult.HasValue || TemplateOpenHResult == 0); } }
        public bool ReadWriteSucceeded;
        public string Message;
        public int? ApplicationInterfaceHResult;
        public int? TemplateOpenHResult;
        public string TemplateOpenMessage;
        public string WorkbookDiagnostics;
        public int? ReturnedWorkbookHResult;
    }
    internal static class ExcelProbe
    {
        // Microsoft.Office.Interop.Excel._Application：与二维出表转换使用同一个 IID。
        internal static readonly Guid ApplicationInterfaceId = new Guid("000208D5-0000-0000-C000-000000000046");
        internal static readonly Guid WorkbooksInterfaceId = typeof(Excel.Workbooks).GUID;
        internal static readonly Guid WorkbookInterfaceId = typeof(Excel._Workbook).GUID;
        internal static readonly Guid WorksheetInterfaceId = typeof(Excel._Worksheet).GUID;
        internal const int CantLoadTypeLibrary = unchecked((int)0x80029C4A);
        internal const int TypeLibraryNotRegistered = unchecked((int)0x8002801D);

        [DllImport("user32.dll")]
        private static extern uint GetWindowThreadProcessId(IntPtr window, out uint processId);

        // Excel 对象模型使用 LCID 1033；InvariantCulture 的 LCID 127 会导致部分 Office 报 80028018。
        private static readonly CultureInfo ExcelCulture = CultureInfo.GetCultureInfo("en-US");
        private static object Get(object o, string name) { return o.GetType().InvokeMember(name, BindingFlags.GetProperty, null, o, null, ExcelCulture); }
        private static void Set(object o, string name, object value) { o.GetType().InvokeMember(name, BindingFlags.SetProperty, null, o, new[] { value }, ExcelCulture); }
        private static object Call(object o, string name, params object[] args) { return o.GetType().InvokeMember(name, BindingFlags.InvokeMethod, null, o, args, ExcelCulture); }
        private static void Release(object o) { if (o != null && Marshal.IsComObject(o)) Marshal.FinalReleaseComObject(o); }

        // 子进程必须为 STA，且位数与调用程序一致。隔离 COM 启动挂起，避免主界面无响应。
        public static ProbeResult Execute(string expectedExcel, string templatePath = null)
        {
            object app = null, books = null, book = null, sheets = null, sheet = null, cell = null;
            bool ownsApplication = false;
            Process ownedExcel = null;
            try
            {
                // 再做一次进程检查，防止主进程检查后客户恰好打开了 Excel。
                // 不接管已打开的 Office，不对客户原有实例执行 Quit。
                var running = WindowsPlatform.GetOfficeProcesses();
                if (running.Count != 0)
                    return new ProbeResult { Message = "仍在运行：" + WindowsPlatform.OfficeProcessNames(running) + "。请保存文件并退出相关程序后重新检测。" };
                var beforeStart = DateTime.Now;
                app = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid(WindowsPlatform.ClassId), true));
                uint pid;
                GetWindowThreadProcessId(new IntPtr(Convert.ToInt64(Get(app, "Hwnd"))), out pid);
                ownedExcel = Process.GetProcessById((int)pid);
                ownsApplication = ownedExcel.StartTime >= beforeStart.AddSeconds(-1);
                if (!ownsApplication) throw new InvalidOperationException("检测到已有 Excel 实例，请关闭后重试。");
                string actual = ownedExcel.MainModule.FileName;
                if (!CommandPath.Same(actual, expectedExcel) || !WindowsPlatform.IsMicrosoftExcel(actual))
                    throw new InvalidOperationException("实际启动的不是预期的 Microsoft Excel。");
                Set(app, "Visible", false); Set(app, "DisplayAlerts", false);
                books = Get(app, "Workbooks"); book = Call(books, "Add");
                sheets = Get(book, "Worksheets");
                sheet = sheets.GetType().InvokeMember("Item", BindingFlags.GetProperty, null, sheets, new object[] { 1 }, ExcelCulture);
                cell = sheet.GetType().InvokeMember("Range", BindingFlags.GetProperty, null, sheet, new object[] { "A1", Type.Missing }, ExcelCulture);
                Set(cell, "Value2", "Excel check");
                if (Convert.ToString(Get(cell, "Value2")) != "Excel check") throw new InvalidOperationException("Excel 单元格读写失败。");
                ProbeResult answer = CheckApplicationInterface(iid => QueryInterface(app, iid));
                if (answer.Success && !string.IsNullOrWhiteSpace(templatePath))
                    CheckTemplate(answer, templatePath, p =>
                    {
                        Set(app, "AutomationSecurity", 3); // msoAutomationSecurityForceDisable
                        Set(app, "EnableEvents", false);
                        OpenTemplate(books, p, answer);
                    });
                return answer;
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
                if (ownedExcel != null)
                {
                    // Quit 可以先返回；短等本工具创建的实例退出，避免紧接着的修复预检被自身拦住。
                    // 只等待，不终止进程；后续仍会检查所有 Office 进程。
                    try { if (ownsApplication) ownedExcel.WaitForExit(3000); }
                    catch (InvalidOperationException) { }
                    catch (System.ComponentModel.Win32Exception) { }
                    finally { ownedExcel.Dispose(); }
                }
            }
        }
        private static int QueryInterface(object app, Guid iid)
        {
            IntPtr unknown = IntPtr.Zero, result = IntPtr.Zero;
            try
            {
                unknown = Marshal.GetIUnknownForObject(app);
                return Marshal.QueryInterface(unknown, ref iid, out result);
            }
            finally
            {
                if (result != IntPtr.Zero) Marshal.Release(result);
                if (unknown != IntPtr.Zero) Marshal.Release(unknown);
            }
        }

        internal static ProbeResult CheckApplicationInterface(Func<Guid, int> query)
        {
            const string readWriteOk = "Excel 启动及表格读写正常";
            return new ProbeResult { ReadWriteSucceeded = true, Message = readWriteOk, ApplicationInterfaceHResult = query(ApplicationInterfaceId) };
        }

        internal static void CheckTemplate(ProbeResult result, string path, Action<string> open)
        {
            try
            {
                if (!string.Equals(Path.GetExtension(path), ".xlsx", StringComparison.OrdinalIgnoreCase) || !File.Exists(path))
                    throw new FileNotFoundException("找不到所选的 Excel 报表模板。", path);
                open(path);
                result.TemplateOpenHResult = 0;
                result.TemplateOpenMessage = "报表模板可只读打开。";
            }
            catch (Exception ex)
            {
                while (ex.InnerException != null) ex = ex.InnerException;
                result.TemplateOpenHResult = ex.HResult;
                result.TemplateOpenMessage = "打开报表模板失败：" + ex.Message + "（0x" + ex.HResult.ToString("X8") + "）";
            }
        }

        private static void OpenTemplate(object books, string path, ProbeResult answer)
        {
            object opened = null;
            try
            {
                int hr = QueryInterface(books, WorkbooksInterfaceId);
                answer.WorkbookDiagnostics = "Workbooks " + WorkbooksInterfaceId.ToString("B") + "：0x" + hr.ToString("X8");
                Marshal.ThrowExceptionForHR(hr);
                // 使用与二维一致的强类型 Workbooks.Open，禁用链接更新、只读且不加入最近使用。
                opened = ((Excel.Workbooks)books).Open(path, 0, true, Type.Missing, Type.Missing,
                    Type.Missing, true, Type.Missing, Type.Missing, Type.Missing, false, Type.Missing, false, Type.Missing, Type.Missing);
                if (opened == null) throw new InvalidOperationException("Excel 未返回已打开的工作簿。");
                hr = QueryInterface(opened, WorkbookInterfaceId);
                answer.ReturnedWorkbookHResult = hr;
                answer.WorkbookDiagnostics += Environment.NewLine + "_Workbook " + WorkbookInterfaceId.ToString("B") + "：0x" + hr.ToString("X8");
                Marshal.ThrowExceptionForHR(hr);
                if (IsCityPciTemplate(path)) ValidatePciSheet(opened, answer);
            }
            catch (COMException ex)
            {
                if (opened == null && (ex.ErrorCode == CantLoadTypeLibrary || ex.ErrorCode == TypeLibraryNotRegistered))
                    answer.WorkbookDiagnostics += Environment.NewLine + ProbeLateTemplateOpen(books, path, answer);
                throw;
            }
            finally
            {
                if (opened != null)
                {
                    try { Call(opened, "Close", false, Type.Missing, Type.Missing); }
                    finally { Release(opened); }
                }
            }
        }

        internal static bool IsCityPciTemplate(string path)
        {
            return !string.IsNullOrWhiteSpace(path) && string.Equals(Path.GetFileName(path),
                "路面破损评价等级记录表.xlsx", StringComparison.OrdinalIgnoreCase);
        }

        private static void ValidatePciSheet(object opened, ProbeResult answer)
        {
            object sheets = null, sheet = null;
            try
            {
                // 与 PCI 主程序相同：取 Sheets["Sheet1"]，再验证普通工作表接口。
                var workbook = (Excel.Workbook)opened;
                var collection = workbook.Sheets;
                sheets = collection;
                sheet = collection["Sheet1"];
                if (sheet == null) throw new InvalidDataException("PCI 模板未返回 Sheet1。");
                int hr = QueryInterface(sheet, WorksheetInterfaceId);
                answer.WorkbookDiagnostics += Environment.NewLine + "Sheet1 / _Worksheet " +
                    WorksheetInterfaceId.ToString("B") + "：0x" + hr.ToString("X8");
                Marshal.ThrowExceptionForHR(hr);
                if (!(sheet is Excel.Worksheet)) throw new InvalidDataException("无法取得 PCI 模板的 Sheet1 工作表接口。");
            }
            finally
            {
                try { Release(sheet); } catch { }
                try { Release(sheets); } catch { }
            }
        }


        private static string ProbeLateTemplateOpen(object books, string path, ProbeResult answer)
        {
            object opened = null;
            try
            {
                opened = Call(books, "Open", path, 0, true, Type.Missing, Type.Missing, Type.Missing, true,
                    Type.Missing, Type.Missing, Type.Missing, false, Type.Missing, false, Type.Missing, Type.Missing);
                if (opened == null) return "通用方式未返回工作簿。";
                int hr = QueryInterface(opened, WorkbookInterfaceId);
                answer.ReturnedWorkbookHResult = hr;
                return "通用方式打开成功；_Workbook " + WorkbookInterfaceId.ToString("B") + "：0x" + hr.ToString("X8");
            }
            catch (Exception ex)
            {
                while (ex.InnerException != null) ex = ex.InnerException;
                return "通用方式验证失败：0x" + ex.HResult.ToString("X8") + " " + ex.Message;
            }
            finally
            {
                if (opened != null)
                {
                    try { Call(opened, "Close", false, Type.Missing, Type.Missing); } catch { }
                    try { Release(opened); } catch { }
                }
            }
        }

        public static ProbeResult RunIsolated(string excel, string templatePath = null)
        {
            string temp = Path.Combine(Path.GetTempPath(), "ExcelProbe-" + Guid.NewGuid().ToString("N") + ".json");
            try
            {
                var child = ChildProcess.Run(Assembly.GetExecutingAssembly().Location,
                    "--probe " + ChildProcess.Quote(excel) + " " + ChildProcess.Quote(temp) + (string.IsNullOrWhiteSpace(templatePath) ? "" : " " + ChildProcess.Quote(templatePath)), 45000);
                if (child.TimedOut) return new ProbeResult { Message = "Excel 启动超时，请关闭 Excel 弹窗后重试；工具未强制结束 Office。" };
                if (!File.Exists(temp)) return new ProbeResult { Message = "Excel 检测进程未返回结果，请导出结果交技术人员。" };
                return new JavaScriptSerializer().Deserialize<ProbeResult>(File.ReadAllText(temp, Encoding.UTF8));
            }
            finally { try { if (File.Exists(temp)) File.Delete(temp); } catch { } }
        }
    }
}
