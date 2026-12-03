using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Reflection;
using System.Runtime.Serialization;
using System.Windows.Forms;
using DevExpress.XtraBars;
using DevExpress.XtraBars.Ribbon;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

internal static class A8TotalTests
{
    private const BindingFlags InstancePrivate = BindingFlags.Instance | BindingFlags.NonPublic;

    [STAThread]
    private static int Main(string[] args)
    {
        try
        {
            var app = Assembly.LoadFrom(args[0]);
            var save = app.GetType("XRDataProcess.A8TotalProcessor", true)
                .GetMethod("SaveCopy", BindingFlags.Static | BindingFlags.NonPublic);
            string source = args[1];
            string output = args[2];
            Directory.CreateDirectory(output);
            byte[] before = File.ReadAllBytes(source);
            string result = (string)save.Invoke(null, new object[] { source, output });
            string second = (string)save.Invoke(null, new object[] { source, output });
            Check(result != second && File.Exists(second), "Output name collision");
            Check(before.SequenceEqual(File.ReadAllBytes(source)), "Source was modified");
            using (var oldBook = new XSSFWorkbook(new MemoryStream(before)))
            using (var newBook = new XSSFWorkbook(File.OpenRead(result)))
            {
                var oldSheet = oldBook.GetSheetAt(0);
                var newSheet = newBook.GetSheetAt(0);
                var row = newSheet.GetRow(5);
                var format = new DataFormatter(CultureInfo.InvariantCulture);
                string[] expected = { "C078422823", "422823", "庙麸线", "K0+000", "K0+242", "上行", "三级", "水泥/沥青" };
                for (int col = 0; col < expected.Length; col++)
                {
                    string actual = format.FormatCellValue(row.GetCell(col));
                    Check(actual == expected[col], string.Format("Column {0}: expected {1}, got {2}", col, expected[col], actual));
                }
                Check(row.GetCell(20).StringCellValue == "合计", "Total label");
                Check(row.GetCell(9).NumericCellValue == 3.2, "Road width");
                Check(format.FormatCellValue(row.GetCell(9)) == format.FormatCellValue(newSheet.GetRow(3).GetCell(9)), "Road width format");
                Check(row.GetCell(18).StringCellValue == "自动", "Inspection method");
                Check(row.GetCell(19).NumericCellValue == 2023, "Inspection year");
                foreach (int col in Enumerable.Range(8, 10).Where(col => col != 9))
                {
                    var oldCell = oldSheet.GetRow(5).GetCell(col);
                    var newCell = row.GetCell(col);
                    Check(format.FormatCellValue(oldCell) == format.FormatCellValue(newCell), "Existing total changed");
                    if (oldCell != null && oldCell.CellType == CellType.Numeric)
                        Check(oldCell.NumericCellValue == newCell.NumericCellValue, "Existing numeric value changed");
                }
                Check(oldSheet.GetMergedRegion(0).FormatAsString() == newSheet.GetMergedRegion(0).FormatAsString(), "Merged title changed");
            }

            foreach (var conflict in new[] { new { Column = 9, Label = "路面宽度" }, new { Column = 18, Label = "检测方式" }, new { Column = 19, Label = "检测年度" } })
            {
                string invalidField = Path.Combine(output, Guid.NewGuid().ToString("N") + ".xlsx");
                using (var book = new XSSFWorkbook(new MemoryStream(before)))
                {
                    var cell = book.GetSheetAt(0).GetRow(4).GetCell(conflict.Column);
                    if (cell.CellType == CellType.Numeric) cell.SetCellValue(cell.NumericCellValue + 1);
                    else
                    {
                        cell.SetCellType(CellType.Blank);
                        cell.SetCellValue("人工");
                    }
                    using (var stream = File.Create(invalidField)) book.Write(stream);
                }
                try
                {
                    save.Invoke(null, new object[] { invalidField, output });
                    throw new Exception("Conflicting field accepted: " + conflict.Label);
                }
                catch (TargetInvocationException ex)
                {
                    Check(ex.InnerException is InvalidDataException && ex.InnerException.Message.Contains(conflict.Label), "Missing conflict detail");
                }
                Check(!File.Exists(Path.Combine(output, Path.GetFileNameWithoutExtension(invalidField) + "_合计处理.xlsx")), "Invalid report exported");
            }

            string invalid = Path.Combine(output, Guid.NewGuid().ToString("N") + ".xlsx");
            using (var invalidBook = new XSSFWorkbook())
            {
                invalidBook.CreateSheet().CreateRow(0).CreateCell(0).SetCellValue("其他报表");
                using (var stream = File.Create(invalid)) invalidBook.Write(stream);
            }
            try
            {
                save.Invoke(null, new object[] { invalid, output });
                throw new Exception("Unrelated workbook was accepted");
            }
            catch (TargetInvocationException ex)
            {
                Check(ex.InnerException is InvalidDataException, "Unexpected validation error");
            }

            Application.EnableVisualStyles();
            var mainType = app.GetType("XRDataProcess.MainForm", true);
            using (var main = (RibbonForm)FormatterServices.GetUninitializedObject(mainType))
            {
                // 加载设计器布局，跳过实际启动时的设置、授权和更新逻辑。
                typeof(RibbonForm).GetConstructor(InstancePrivate | BindingFlags.Public, null, Type.EmptyTypes, null)
                    .Invoke(main, BindingFlags.Default, null, new object[0], null);
                mainType.GetMethod("InitializeComponent", InstancePrivate).Invoke(main, null);
                var ribbon = (RibbonControl)mainType.GetField("ribbonControl1", InstancePrivate).GetValue(main);
                var custom = ribbon.Pages.Cast<RibbonPage>().Single(page => page.Text == "定制需求");
                var group = custom.Groups.Cast<RibbonPageGroup>().Single(g => g.Text == "报表工具");
                var entry = group.ItemLinks.Cast<BarItemLink>().Single();
                Check(entry.Item.Name == "barButtonA8Total" && entry.Item.Caption == "A8表合计处理", "Custom report tools entry");
                var publicPage = ribbon.Pages.Cast<RibbonPage>().Single(page => page.Text == "公共功能菜单");
                var publicTools = publicPage.Groups.Cast<RibbonPageGroup>().Single(g => g.Text == "工具").ItemLinks.Cast<BarItemLink>().ToArray();
                Check(!publicTools.Any(link => link.Item.Name == "barButtonA8Total"), "Duplicate A8 entry");
                foreach (string name in new[] { "barButtonOfficeRepair", "barButtonProjectSplit", "barButtonLbiTrack" })
                    Check(publicTools.Count(link => link.Item.Name == name) == 1, name);

                using (var preview = new Form { StartPosition = FormStartPosition.Manual, Location = new Point(-3000, -3000), Width = 1100 })
                {
                    preview.Controls.Add(ribbon);
                    Application.DoEvents();
                    preview.Show();
                    foreach (var page in new[] { custom, publicPage })
                    {
                        ribbon.SelectedPage = page;
                        Application.DoEvents();
                        using (var image = new Bitmap(ribbon.Width, ribbon.Height))
                        {
                            ribbon.DrawToBitmap(image, ribbon.ClientRectangle);
                            image.Save(Path.Combine(output, page == custom ? "ribbon-custom.png" : "ribbon-public.png"), ImageFormat.Png);
                        }
                    }
                    main.Controls.Add(ribbon);
                }
            }
            using (var dialog = (Form)Activator.CreateInstance(app.GetType("XRDataProcess.A8TotalDialog", true), true))
            {
                var type = dialog.GetType();
                var grid = (DataGridView)type.GetField("files", InstancePrivate).GetValue(dialog);
                var process = (Button)type.GetField("process", InstancePrivate).GetValue(dialog);
                var remove = (Button)type.GetField("remove", InstancePrivate).GetValue(dialog);
                dialog.StartPosition = FormStartPosition.Manual;
                dialog.Location = new Point(-2000, -2000);
                dialog.Show();
                Application.DoEvents();
                Check(dialog.Text == "A8表合计处理" && !process.Enabled, "Initial dialog state");
                grid.Rows.Add(Path.GetFileName(source), "待处理", "");
                grid.Rows[0].Tag = source;
                grid.Rows[0].Selected = true;
                type.GetMethod("UpdateActions", InstancePrivate).Invoke(dialog, null);
                Check(process.Enabled && remove.Enabled, "Selected file controls");
                using (var image = new Bitmap(dialog.Width, dialog.Height))
                {
                    dialog.DrawToBitmap(image, new Rectangle(Point.Empty, dialog.Size));
                    image.Save(Path.Combine(output, "a8-dialog.png"), ImageFormat.Png);
                }
                remove.PerformClick();
                Check(grid.Rows.Count == 0 && !process.Enabled, "Remove selection");
            }
            Console.WriteLine("PASS: source workbook, summary values, retained totals, separate output, invalid file, dialog.");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex);
            return 1;
        }
    }

    private static void Check(bool condition, string reason)
    {
        if (!condition) throw new Exception(reason);
    }
}
