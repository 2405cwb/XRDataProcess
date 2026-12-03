using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace XRDataProcess
{
    internal static class A8TotalProcessor
    {
        private static readonly string[] Headings =
        {
            "路线编号", "行政区划代码", "路线名称", "起点桩号", "止点桩号", "检测方向", "技术等级", "路面类型"
        };
        private static readonly int[] CommonColumns = { 0, 1, 2, 5, 6 };
        private static readonly KeyValuePair<int, string>[] AdditionalColumns =
        {
            new KeyValuePair<int, string>(9, "路面宽度"),
            new KeyValuePair<int, string>(18, "检测方式"),
            new KeyValuePair<int, string>(19, "检测年度")
        };

        internal static string SaveCopy(string source, string folder)
        {
            using (var input = File.OpenRead(source))
            using (var workbook = new XSSFWorkbook(input))
            {
                Process(workbook);
                string temporary = Path.Combine(folder, Guid.NewGuid().ToString("N") + ".tmp");
                try
                {
                    using (var output = new FileStream(temporary, FileMode.CreateNew))
                        workbook.Write(output);
                    string stem = Path.GetFileNameWithoutExtension(source) + "_合计处理";
                    for (int n = 1; ; n++)
                    {
                        string path = Path.Combine(folder, stem + (n == 1 ? "" : "_" + n) + ".xlsx");
                        if (File.Exists(path)) continue;
                        File.Move(temporary, path);
                        return path;
                    }
                }
                finally
                {
                    if (File.Exists(temporary)) File.Delete(temporary);
                }
            }
        }

        internal static void Process(IWorkbook workbook)
        {
            var format = new DataFormatter(CultureInfo.InvariantCulture) { UseCachedValuesForFormulaCells = true };
            bool found = false;
            for (int s = 0; s < workbook.NumberOfSheets; s++)
            {
                var sheet = workbook.GetSheetAt(s);
                if (!string.Concat(Read(format, sheet.GetRow(0), 0).Where(c => !char.IsWhiteSpace(c)))
                    .Replace('－', '-').Contains("表A-8农村公路技术状况评定明细表")) continue;

                int header = Enumerable.Range(1, Math.Min(sheet.LastRowNum, 12))
                    .FirstOrDefault(index => Enumerable.Range(0, Headings.Length)
                        .All(col => MatchesHeading(col, Read(format, sheet.GetRow(index), col))));
                if (header == 0) throw new InvalidDataException(sheet.SheetName + "：未识别列标题。");
                foreach (var field in AdditionalColumns)
                {
                    string title = string.Concat(Read(format, sheet.GetRow(header), field.Key).Where(c => !char.IsWhiteSpace(c)))
                        .Replace('（', '(').Replace('）', ')');
                    if (title != field.Value && !(field.Key == 9 && title == "路面宽度(m)"))
                        throw RowError(sheet, header, "未识别" + field.Value + "列");
                }

                var rows = new List<IRow>();
                bool sheetHasTotal = false;
                for (int r = header + 1; r <= sheet.LastRowNum; r++)
                {
                    var row = sheet.GetRow(r);
                    string first = Read(format, row, 0);
                    string last = Read(format, row, 20);
                    if (first == "合计" || last == "合计")
                    {
                        if (last.Length != 0 && last != "合计")
                            throw RowError(sheet, r, "U 列已有内容");
                        WriteTotal(workbook, format, sheet, row, rows);
                        rows.Clear();
                        sheetHasTotal = true;
                    }
                    else if (first.Length > 0 && Enumerable.Range(1, 7).Any(col => Read(format, row, col).Length > 0))
                        rows.Add(row);
                }
                if (!sheetHasTotal || rows.Count != 0)
                    throw new InvalidDataException(sheet.SheetName + "：有明细未匹配到合计行。");
                found = true;
            }
            if (!found) throw new InvalidDataException("未找到表A-8农村公路技术状况评定明细表。");
        }

        private static void WriteTotal(IWorkbook workbook, DataFormatter format, ISheet sheet, IRow total, List<IRow> rows)
        {
            if (rows.Count == 0) throw RowError(sheet, total.RowNum, "合计上方没有明细");
            for (int i = 0; i < rows.Count; i++)
                for (int col = 0; col < Headings.Length; col++)
                    if (Read(format, rows[i], col).Length == 0)
                        throw RowError(sheet, rows[i].RowNum, Headings[col] + "为空");

            foreach (int col in CommonColumns)
            {
                string value = Read(format, rows[0], col);
                if (rows.Any(row => Read(format, row, col) != value))
                    throw RowError(sheet, total.RowNum, Headings[col] + "不一致");
            }

            foreach (var field in AdditionalColumns)
            {
                int col = field.Key;
                string expected = Read(format, rows[0], col);
                var first = rows[0].GetCell(col);
                foreach (var row in rows)
                {
                    string value = Read(format, row, col);
                    if (value.Length == 0)
                        throw RowError(sheet, row.RowNum, field.Value + "为空");

                    var current = row.GetCell(col);
                    bool equal = first != null && first.CellType == CellType.Numeric && current.CellType == CellType.Numeric
                        ? first.NumericCellValue == current.NumericCellValue
                        : expected == value;
                    if (!equal)
                        throw RowError(sheet, total.RowNum, field.Value + "不一致");
                }
            }

            foreach (int col in CommonColumns)
                CopyValue(workbook, format, rows[0], total, col);
            foreach (var field in AdditionalColumns)
                CopyValue(workbook, format, rows[0], total, field.Key);
            CopyValue(workbook, format, rows[0], total, 3);
            CopyValue(workbook, format, rows[rows.Count - 1], total, 4);
            Cell(total, 7).SetCellValue(string.Join("/", rows.Select(row => Read(format, row, 7)).Distinct()));
            var marker = total.GetCell(20);
            if (marker == null)
            {
                marker = total.CreateCell(20);
                marker.CellStyle = (total.GetCell(19) ?? total.GetCell(0)).CellStyle;
            }
            marker.SetCellValue("合计");
        }

        private static void CopyValue(IWorkbook workbook, DataFormatter format, IRow source, IRow target, int col)
        {
            var from = source.GetCell(col);
            var to = Cell(target, col);
            if (from.CellType == CellType.Numeric)
            {
                if (to.CellStyle.DataFormat != from.CellStyle.DataFormat)
                {
                    var style = workbook.CreateCellStyle();
                    style.CloneStyleFrom(to.CellStyle);
                    style.DataFormat = from.CellStyle.DataFormat;
                    to.CellStyle = style;
                }
                to.SetCellValue(from.NumericCellValue);
            }
            else
                to.SetCellValue(Read(format, source, col));
        }

        private static bool MatchesHeading(int col, string value)
        {
            value = string.Concat(value.Where(c => !char.IsWhiteSpace(c)));
            return value == Headings[col] || (col == 0 && value == "路线编码")
                || (col == 1 && value == "行政区域代码");
        }

        private static string Read(DataFormatter format, IRow row, int col)
        {
            return row == null ? "" : format.FormatCellValue(row.GetCell(col)).Trim();
        }

        private static ICell Cell(IRow row, int col)
        {
            var cell = row.GetCell(col);
            if (cell == null)
                return row.CreateCell(col);

            // NPOI otherwise keeps the old inline string when replacing it.
            cell.SetCellType(CellType.Blank);
            return cell;
        }

        private static InvalidDataException RowError(ISheet sheet, int row, string message)
        {
            return new InvalidDataException(string.Format("{0} 第 {1} 行：{2}。", sheet.SheetName, row + 1, message));
        }
    }
}
