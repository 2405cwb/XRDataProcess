using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace XRDataProcess
{
    internal sealed class AssetSheet
    {
        internal string Name;
        internal List<string[]> Rows = new List<string[]>();
    }

    internal static class AssetLedgerExcel
    {
        internal static readonly string[] Fields = { "道路编号", "起点桩号", "终点桩号", "公路等级", "道路宽度", "路面材质", "管养单位", "所属县区", "方向", "是否共用" };
        private static readonly string[][] Aliases = {
            new[] { "道路编号", "路线编号", "路线编码", "道路编码", "RoadNum" },
            new[] { "起点桩号", "起始桩号", "起点里程", "StartMile" },
            new[] { "终点桩号", "结束桩号", "终点里程", "EndMile" },
            new[] { "公路等级", "技术等级", "道路等级", "Grad" },
            new[] { "道路宽度", "路面宽度", "路宽", "Width" },
            new[] { "路面材质", "路面类型", "路面结构", "RoadType" },
            new[] { "管养单位", "管理单位", "养护单位", "Unit" },
            new[] { "所属县区", "区县", "县区", "县", "District" },
            new[] { "方向", "行车方向", "Direction" },
            new[] { "是否共用", "是否共用路段", "是否共有", "IsPub" }
        };

        internal static List<AssetSheet> Read(string path)
        {
            var result = new List<AssetSheet>();
            using (var stream = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            using (var workbook = WorkbookFactory.Create(stream))
            {
                var formatter = new DataFormatter(CultureInfo.InvariantCulture) { UseCachedValuesForFormulaCells = true };
                for (int i = 0; i < workbook.NumberOfSheets; i++)
                {
                    var sheet = workbook.GetSheetAt(i);
                    var table = new AssetSheet { Name = sheet.SheetName };
                    for (int row = 0; row <= sheet.LastRowNum; row++)
                    {
                        var source = sheet.GetRow(row);
                        if (source == null) { table.Rows.Add(new string[0]); continue; }
                        var cells = new string[Math.Max(0, (int)source.LastCellNum)];
                        for (int col = 0; col < cells.Length; col++) cells[col] = formatter.FormatCellValue(source.GetCell(col)).Trim();
                        table.Rows.Add(cells);
                    }
                    result.Add(table);
                }
            }
            if (result.Count == 0) throw new AssetLedgerException("Excel 中没有工作表。");
            return result;
        }
        internal static int[] Match(string[] headers)
        {
            Func<string, string> normalize = s => (s ?? "").Replace(" ", "").Replace("（", "(").Replace("）", ")").Trim();
            return Aliases.Select(names => Array.FindIndex(headers, h => names.Any(n =>
            {
                string header = normalize(h), name = normalize(n);
                return header.Equals(name, StringComparison.OrdinalIgnoreCase) || header.StartsWith(name + "(", StringComparison.OrdinalIgnoreCase);
            }))).ToArray();
        }
        internal static int HeaderRow(AssetSheet sheet)
        {
            return Enumerable.Range(0, Math.Min(30, sheet.Rows.Count)).OrderByDescending(i => Match(sheet.Rows[i]).Take(6).Count(c => c >= 0)).FirstOrDefault();
        }
        internal static AssetLedger ConvertSheet(string path, AssetSheet sheet, int header, int[] map, bool kilometres)
        {
            if (map.Length != Fields.Length || map.Take(6).Any(c => c < 0)) throw new AssetLedgerException("请对应道路编号、起终点桩号、等级、宽度和材质六个必填字段。");
            if (map.Where(c => c >= 0).Distinct().Count() != map.Count(c => c >= 0)) throw new AssetLedgerException("同一源列不能对应多个资产字段。");
            var result = new AssetLedger { Source = Path.GetFullPath(path) };
            for (int index = header + 1; index < sheet.Rows.Count; index++)
            {
                string[] values = sheet.Rows[index];
                Func<int, string> cell = field => map[field] >= 0 && map[field] < values.Length ? values[map[field]] : "";
                if (Enumerable.Range(0, 6).All(c => string.IsNullOrWhiteSpace(cell(c)))) continue;
                if (new[] { "合计", "总计", "小计" }.Contains(cell(0))) continue;
                var row = new AssetRecord { RoadCode = AssetLedgerService.Code(cell(0)), Unit = cell(6), District = cell(7), Location = sheet.Name + " 第" + (index + 1) + "行" };
                var errors = new List<string>();
                try { row.Start = AssetLedgerService.Mileage(cell(1), kilometres); row.End = AssetLedgerService.Mileage(cell(2), kilometres); }
                catch (AssetLedgerException e) { errors.Add(e.Message); }
                if (row.Start >= row.End) errors.Add("起点必须小于终点；资产区间统一按升序填写");
                try { row.Grade = AssetLedgerService.Grade(cell(3)); } catch (AssetLedgerException e) { errors.Add(e.Message); }
                try { row.Material = AssetLedgerService.Material(cell(5)); } catch (AssetLedgerException e) { errors.Add(e.Message); }
                double width;
                if (!double.TryParse(cell(4), NumberStyles.Float, CultureInfo.InvariantCulture, out width) || width <= 0 || double.IsNaN(width) || double.IsInfinity(width)) errors.Add("宽度必须是大于0的米数");
                row.Width = width;
                if (row.RoadCode.Length == 0) errors.Add("道路编号为空");
                string direction = cell(8);
                if (direction == "上行" || direction == "1") row.Direction = 1;
                else if (direction == "下行" || direction == "-1" || direction == "2") row.Direction = -1;
                else if (direction != "" && direction != "双向" && direction != "0") errors.Add("方向应为上行、下行或双向");
                string shared = cell(9);
                row.Shared = shared == "是" || shared == "1" || shared.Equals("true", StringComparison.OrdinalIgnoreCase);
                if (shared != "" && !row.Shared && shared != "否" && shared != "0" && !shared.Equals("false", StringComparison.OrdinalIgnoreCase)) errors.Add("是否共用应为是或否");
                row.Error = string.Join("；", errors);
                result.Records.Add(row);
            }
            if (result.Records.Count == 0) throw new AssetLedgerException("没有可导入的资产记录，请检查工作表和表头行。");
            return result;
        }
        internal static void WriteTemplate(string path)
        {
            using (var book = new XSSFWorkbook())
            {
                var sheet = book.CreateSheet("资产表");
                var style = book.CreateCellStyle();
                style.FillForegroundColor = IndexedColors.Grey25Percent.Index;
                style.FillPattern = FillPattern.SolidForeground;
                var font = book.CreateFont(); font.IsBold = true; style.SetFont(font);
                var header = sheet.CreateRow(0);
                for (int i = 0; i < Fields.Length; i++)
                {
                    var cell = header.CreateCell(i); cell.SetCellValue(Fields[i] + (i == 1 || i == 2 ? "(km)" : i == 4 ? "(m)" : "")); cell.CellStyle = style;
                    sheet.SetColumnWidth(i, (i == 6 ? 32 : 18) * 256);
                }
                string[] sample = { "示例路线", "0", "1.5", "四级公路", "3.2", "水泥", "示例管养单位", "", "双向", "否" };
                var row = sheet.CreateRow(1);
                for (int i = 0; i < sample.Length; i++) row.CreateCell(i).SetCellValue(sample[i]);
                sheet.CreateFreezePane(0, 1);
                using (var file = new FileStream(path, FileMode.Create, FileAccess.Write)) book.Write(file);
            }
        }
    }
}
