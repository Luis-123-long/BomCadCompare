using System.Collections.Generic;
using System.IO;
using BomCadCompare.Models;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace BomCadCompare.Services
{
    public class ExportService
    {
        public void ExportToExcel(string filePath, List<CompareResult> results)
        {
            var wb = new XSSFWorkbook();
            var sheet = wb.CreateSheet("对比结果");

            // 样式
            var greenStyle = wb.CreateCellStyle();
            var greenFont = wb.CreateFont();
            greenFont.Color = IndexedColors.Green.Index;
            greenFont.IsBold = true;
            greenStyle.SetFont(greenFont);

            var redStyle = wb.CreateCellStyle();
            var redFont = wb.CreateFont();
            redFont.Color = IndexedColors.Red.Index;
            redFont.IsBold = true;
            redStyle.SetFont(redFont);

            var greenBg = wb.CreateCellStyle();
            greenBg.FillForegroundColor = IndexedColors.LightGreen.Index;
            greenBg.FillPattern = FillPattern.SolidForeground;
            greenBg.SetFont(greenFont);

            var redBg = wb.CreateCellStyle();
            redBg.FillForegroundColor = IndexedColors.Rose.Index;
            redBg.FillPattern = FillPattern.SolidForeground;
            redBg.SetFont(redFont);

            var headerStyle = wb.CreateCellStyle();
            headerStyle.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            headerStyle.FillPattern = FillPattern.SolidForeground;
            var headerFont = wb.CreateFont();
            headerFont.IsBold = true;
            headerStyle.SetFont(headerFont);

            // 表头
            var hdr = sheet.CreateRow(0);
            string[] cols = { "#", "Layer", "Designator(位号)", "Center-X", "Center-Y",
                              "BOM GTA(料号)", "料号对比", "坐标对比", "程序Component", "程序X", "程序Y" };
            for (int i = 0; i < cols.Length; i++)
            {
                var cell = hdr.CreateCell(i);
                cell.SetCellValue(cols[i]);
                cell.CellStyle = headerStyle;
            }

            // 数据
            for (int r = 0; r < results.Count; r++)
            {
                var data = results[r];
                var row = sheet.CreateRow(r + 1);
                row.CreateCell(0).SetCellValue(data.Index);
                row.CreateCell(1).SetCellValue(data.Layer);
                row.CreateCell(2).SetCellValue(data.Designator);
                row.CreateCell(3).SetCellValue(data.CadCenterX);
                row.CreateCell(4).SetCellValue(data.CadCenterY);
                row.CreateCell(5).SetCellValue(data.BomGta);

                // 料号对比 (第6列)
                var gtaCell = row.CreateCell(6);
                gtaCell.SetCellValue(data.GtaMatchText);
                if (data.GtaMatch == true)
                    gtaCell.CellStyle = greenBg;
                else if (data.GtaMatch == false)
                    gtaCell.CellStyle = redBg;

                // 坐标对比 (第7列)
                var coordCell = row.CreateCell(7);
                coordCell.SetCellValue(data.CoordMatchText);
                if (data.CoordMatch == true)
                    coordCell.CellStyle = greenBg;
                else if (data.CoordMatch == false)
                    coordCell.CellStyle = redBg;

                row.CreateCell(8).SetCellValue(data.ProgComponent);
                row.CreateCell(9).SetCellValue(data.ProgX);
                row.CreateCell(10).SetCellValue(data.ProgY);
            }

            // 自适应列宽
            for (int i = 0; i < cols.Length; i++)
                sheet.AutoSizeColumn(i);

            using var fs = new FileStream(filePath, FileMode.Create, FileAccess.Write);
            wb.Write(fs);
        }

        /// <summary>
        /// 将结果写入已有 Workbook 的指定 Sheet
        /// </summary>
        public void ExportToSheet(IWorkbook wb, string sheetName, List<CompareResult> results)
        {
            var sheet = wb.CreateSheet(sheetName);

            var greenBg = wb.CreateCellStyle();
            greenBg.FillForegroundColor = IndexedColors.LightGreen.Index;
            greenBg.FillPattern = FillPattern.SolidForeground;
            var gf = wb.CreateFont(); gf.Color = IndexedColors.Green.Index; gf.IsBold = true;
            greenBg.SetFont(gf);

            var redBg = wb.CreateCellStyle();
            redBg.FillForegroundColor = IndexedColors.Rose.Index;
            redBg.FillPattern = FillPattern.SolidForeground;
            var rf = wb.CreateFont(); rf.Color = IndexedColors.Red.Index; rf.IsBold = true;
            redBg.SetFont(rf);

            var hs = wb.CreateCellStyle();
            hs.FillForegroundColor = IndexedColors.Grey25Percent.Index;
            hs.FillPattern = FillPattern.SolidForeground;
            var hf = wb.CreateFont(); hf.IsBold = true; hs.SetFont(hf);

            var hdr = sheet.CreateRow(0);
            string[] cols = { "#", "Layer", "Designator(位号)", "Center-X", "Center-Y",
                              "BOM GTA(料号)", "料号对比", "坐标对比", "程序Component", "程序X", "程序Y" };
            for (int i = 0; i < cols.Length; i++)
            { var c = hdr.CreateCell(i); c.SetCellValue(cols[i]); c.CellStyle = hs; }

            for (int r = 0; r < results.Count; r++)
            {
                var d = results[r];
                var row = sheet.CreateRow(r + 1);
                row.CreateCell(0).SetCellValue(d.Index);
                row.CreateCell(1).SetCellValue(d.Layer);
                row.CreateCell(2).SetCellValue(d.Designator);
                row.CreateCell(3).SetCellValue(d.CadCenterX);
                row.CreateCell(4).SetCellValue(d.CadCenterY);
                row.CreateCell(5).SetCellValue(d.BomGta);

                var gc = row.CreateCell(6); gc.SetCellValue(d.GtaMatchText);
                if (d.GtaMatch == true) gc.CellStyle = greenBg;
                else if (d.GtaMatch == false) gc.CellStyle = redBg;

                var cc = row.CreateCell(7); cc.SetCellValue(d.CoordMatchText);
                if (d.CoordMatch == true) cc.CellStyle = greenBg;
                else if (d.CoordMatch == false) cc.CellStyle = redBg;

                row.CreateCell(8).SetCellValue(d.ProgComponent);
                row.CreateCell(9).SetCellValue(d.ProgX);
                row.CreateCell(10).SetCellValue(d.ProgY);
            }
            for (int i = 0; i < cols.Length; i++) sheet.AutoSizeColumn(i);
        }
    }
}
