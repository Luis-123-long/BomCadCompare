using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using BomCadCompare.Models;
using NPOI.HSSF.UserModel;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace BomCadCompare.Services
{
    public class FileParserService
    {
        #region CAD Parsing

        /// <summary>
        /// 解析 CAD 文件 (Altium Pick and Place 格式)
        /// 支持 .xlsx, .xls, .csv, .txt
        /// 在第一列中寻找 Designator 关键字行作为表头
        /// </summary>
        public List<CadRecord> ParseCadFile(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLower();
            if (ext == ".xlsx" || ext == ".xls")
                return ParseCadFromExcel(filePath);
            else
                return ParseCadFromText(filePath);
        }

        private List<CadRecord> ParseCadFromExcel(string filePath)
        {
            var records = new List<CadRecord>();
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            IWorkbook wb = Path.GetExtension(filePath).ToLower() == ".xlsx"
                ? new XSSFWorkbook(fs)
                : new HSSFWorkbook(fs);
            var sheet = wb.GetSheetAt(0);

            // 找到表头行 (含 Designator 的行)
            int headerRow = -1;
            int colDesignator = -1, colCenterX = -1, colCenterY = -1, colLayer = -1;

            for (int r = 0; r <= sheet.LastRowNum && r < 30; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                for (int c = 0; c < row.LastCellNum; c++)
                {
                    var cell = row.GetCell(c);
                    if (cell == null) continue;
                    string val = GetCellString(cell).Trim();
                    if (val.Equals("Designator", StringComparison.OrdinalIgnoreCase))
                    {
                        headerRow = r;
                        colDesignator = c;
                        // 搜索其他列
                        for (int cc = 0; cc < row.LastCellNum; cc++)
                        {
                            var h = GetCellString(row.GetCell(cc)).Trim();
                            if (h.Contains("Center-X", StringComparison.OrdinalIgnoreCase) || h.Contains("CenterX", StringComparison.OrdinalIgnoreCase))
                                colCenterX = cc;
                            else if (h.Contains("Center-Y", StringComparison.OrdinalIgnoreCase) || h.Contains("CenterY", StringComparison.OrdinalIgnoreCase))
                                colCenterY = cc;
                            else if (h.Equals("Layer", StringComparison.OrdinalIgnoreCase))
                                colLayer = cc;
                        }
                        break;
                    }
                }
                if (headerRow >= 0) break;
            }

            if (headerRow < 0) return records;

            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                string des = GetCellString(row.GetCell(colDesignator)).Trim();
                if (string.IsNullOrEmpty(des)) continue;

                var rec = new CadRecord { Designator = des };
                if (colCenterX >= 0) rec.CenterX = GetCellDouble(row.GetCell(colCenterX));
                if (colCenterY >= 0) rec.CenterY = GetCellDouble(row.GetCell(colCenterY));
                if (colLayer >= 0) rec.Layer = NormalizeLayer(GetCellString(row.GetCell(colLayer)).Trim());
                records.Add(rec);
            }
            return records;
        }

        private List<CadRecord> ParseCadFromText(string filePath)
        {
            var records = new List<CadRecord>();
            var lines = File.ReadAllLines(filePath);
            char delimiter = filePath.ToLower().EndsWith(".csv") ? ',' : '\0';

            // 找到表头行
            int headerLine = -1;
            int colDesignator = -1, colCenterX = -1, colCenterY = -1, colLayer = -1;

            for (int i = 0; i < lines.Length && i < 30; i++)
            {
                string line = lines[i];
                if (delimiter == '\0')
                    delimiter = line.Contains('\t') ? '\t' : line.Contains(',') ? ',' : ' ';

                var parts = SplitLine(line, delimiter);
                for (int c = 0; c < parts.Length; c++)
                {
                    if (parts[c].Trim().Equals("Designator", StringComparison.OrdinalIgnoreCase))
                    {
                        headerLine = i;
                        colDesignator = c;
                        for (int cc = 0; cc < parts.Length; cc++)
                        {
                            string h = parts[cc].Trim();
                            if (h.Contains("Center-X", StringComparison.OrdinalIgnoreCase) || h.Contains("CenterX", StringComparison.OrdinalIgnoreCase))
                                colCenterX = cc;
                            else if (h.Contains("Center-Y", StringComparison.OrdinalIgnoreCase) || h.Contains("CenterY", StringComparison.OrdinalIgnoreCase))
                                colCenterY = cc;
                            else if (h.Equals("Layer", StringComparison.OrdinalIgnoreCase))
                                colLayer = cc;
                        }
                        break;
                    }
                }
                if (headerLine >= 0) break;
            }

            if (headerLine < 0) return records;

            for (int i = headerLine + 1; i < lines.Length; i++)
            {
                if (string.IsNullOrWhiteSpace(lines[i])) continue;
                var parts = SplitLine(lines[i], delimiter);
                if (colDesignator >= parts.Length) continue;
                string des = parts[colDesignator].Trim().Trim('"');
                if (string.IsNullOrEmpty(des)) continue;

                var rec = new CadRecord { Designator = des };
                if (colCenterX >= 0 && colCenterX < parts.Length)
                    rec.CenterX = ParseDouble(parts[colCenterX]);
                if (colCenterY >= 0 && colCenterY < parts.Length)
                    rec.CenterY = ParseDouble(parts[colCenterY]);
                if (colLayer >= 0 && colLayer < parts.Length)
                    rec.Layer = NormalizeLayer(parts[colLayer].Trim().Trim('"'));
                records.Add(rec);
            }
            return records;
        }

        #endregion

        #region BOM Parsing

        /// <summary>
        /// 解析 BOM 文件, 将同一单元格中的多位号拆分成多行
        /// </summary>
        public List<BomRecord> ParseBomFile(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLower();
            if (ext == ".xlsx" || ext == ".xls")
                return ParseBomFromExcel(filePath);
            else
                return ParseBomFromText(filePath);
        }

        private List<BomRecord> ParseBomFromExcel(string filePath)
        {
            var records = new List<BomRecord>();
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            IWorkbook wb = Path.GetExtension(filePath).ToLower() == ".xlsx"
                ? new XSSFWorkbook(fs) : new HSSFWorkbook(fs);
            var sheet = wb.GetSheetAt(0);

            int headerRow = -1, colDes = -1, colGta = -1;

            for (int r = 0; r <= sheet.LastRowNum && r < 30; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                for (int c = 0; c < row.LastCellNum; c++)
                {
                    string val = GetCellString(row.GetCell(c)).Trim();
                    if (val.Equals("Designator", StringComparison.OrdinalIgnoreCase) ||
                        val.Contains("位号", StringComparison.OrdinalIgnoreCase))
                    {
                        headerRow = r;
                        colDes = c;
                        break;
                    }
                }
                if (headerRow >= 0)
                {
                    // 找 GTA 列 (优先精确匹配 GTA, 避免被 MPN 等覆盖)
                    var hdrRow = sheet.GetRow(headerRow);
                    for (int c = 0; c < hdrRow.LastCellNum; c++)
                    {
                        string val = GetCellString(hdrRow.GetCell(c)).Trim();
                        if (colGta < 0 &&
                            (val.Equals("GTA", StringComparison.OrdinalIgnoreCase) ||
                             val.Contains("料号", StringComparison.OrdinalIgnoreCase) ||
                             val.Contains("Part Number", StringComparison.OrdinalIgnoreCase) ||
                             val.Contains("P/N", StringComparison.OrdinalIgnoreCase) ||
                             val.Contains("MPN", StringComparison.OrdinalIgnoreCase) ||
                             val.Contains("Component", StringComparison.OrdinalIgnoreCase)))
                        {
                            colGta = c;
                        }
                    }
                    break;
                }
            }

            if (headerRow < 0) return records;

            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                string desCell = GetCellString(row.GetCell(colDes)).Trim();
                string gta = colGta >= 0 ? GetCellString(row.GetCell(colGta)).Trim() : "";
                if (string.IsNullOrEmpty(desCell)) continue;

                // BOM中多个位号在同一单元格，用逗号/空格/分号分隔
                var designators = SplitDesignators(desCell);
                foreach (var d in designators)
                {
                    if (!string.IsNullOrWhiteSpace(d))
                        records.Add(new BomRecord { Designator = d.Trim(), Gta = gta });
                }
            }
            return records;
        }

        private List<BomRecord> ParseBomFromText(string filePath)
        {
            var records = new List<BomRecord>();
            var lines = File.ReadAllLines(filePath);
            char delimiter = filePath.ToLower().EndsWith(".csv") ? ',' : '\t';

            int headerLine = -1, colDes = -1, colGta = -1;
            for (int i = 0; i < lines.Length && i < 30; i++)
            {
                var parts = SplitLine(lines[i], delimiter);
                for (int c = 0; c < parts.Length; c++)
                {
                    string val = parts[c].Trim().Trim('"');
                    if (val.Equals("Designator", StringComparison.OrdinalIgnoreCase) ||
                        val.Contains("位号"))
                    {
                        headerLine = i;
                        colDes = c;
                        for (int cc = 0; cc < parts.Length; cc++)
                        {
                            string h = parts[cc].Trim().Trim('"');
                            if (colGta < 0 &&
                                (h.Equals("GTA", StringComparison.OrdinalIgnoreCase) || h.Contains("料号") ||
                                 h.Contains("Part Number", StringComparison.OrdinalIgnoreCase)))
                                colGta = cc;
                        }
                        break;
                    }
                }
                if (headerLine >= 0) break;
            }
            if (headerLine < 0) return records;

            for (int i = headerLine + 1; i < lines.Length; i++)
            {
                if (string.IsNullOrWhiteSpace(lines[i])) continue;
                var parts = SplitLine(lines[i], delimiter);
                if (colDes >= parts.Length) continue;
                string desCell = parts[colDes].Trim().Trim('"');
                string gta = colGta >= 0 && colGta < parts.Length ? parts[colGta].Trim().Trim('"') : "";
                var designators = SplitDesignators(desCell);
                foreach (var d in designators)
                {
                    if (!string.IsNullOrWhiteSpace(d))
                        records.Add(new BomRecord { Designator = d.Trim(), Gta = gta });
                }
            }
            return records;
        }

        #endregion

        #region Program Parsing

        /// <summary>
        /// 解析贴片机程序文件 (psa.txt 格式或 Excel)
        /// </summary>
        public List<ProgRecord> ParseProgFile(string filePath)
        {
            string ext = Path.GetExtension(filePath).ToLower();
            if (ext == ".xlsx" || ext == ".xls")
                return ParseProgFromExcel(filePath);
            else
                return ParseProgFromText(filePath);
        }

        private List<ProgRecord> ParseProgFromExcel(string filePath)
        {
            var records = new List<ProgRecord>();
            using var fs = new FileStream(filePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite);
            IWorkbook wb = Path.GetExtension(filePath).ToLower() == ".xlsx"
                ? new XSSFWorkbook(fs) : new HSSFWorkbook(fs);
            var sheet = wb.GetSheetAt(0);

            int headerRow = -1, colRef = -1, colComp = -1, colX = -1, colY = -1;

            // 搜索前30行, 每行搜索所有列(最多80列), 寻找 Ref-Designator 表头
            for (int r = 0; r <= sheet.LastRowNum && r < 30; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                int maxCol = Math.Min((int)row.LastCellNum, 80);
                for (int c = 0; c < maxCol; c++)
                {
                    string val = GetCellString(row.GetCell(c)).Trim();
                    if (val.Equals("Ref-Designator", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("Ref Designator", StringComparison.OrdinalIgnoreCase) ||
                        val.Equals("RefDesignator", StringComparison.OrdinalIgnoreCase) ||
                        val.Contains("标识") ||
                        val.Equals("Designator", StringComparison.OrdinalIgnoreCase))
                    {
                        headerRow = r;
                        colRef = c;
                        break;
                    }
                }
                if (headerRow >= 0) break;
            }
            if (headerRow < 0) return records;

            // 在表头行搜索其他关键列
            var hdrRow = sheet.GetRow(headerRow);
            int hdrMaxCol = Math.Min((int)hdrRow.LastCellNum, 80);
            for (int c = 0; c < hdrMaxCol; c++)
            {
                string h = GetCellString(hdrRow.GetCell(c)).Trim();
                if (string.IsNullOrEmpty(h)) continue;

                // Component / 元件ID 列
                if (colComp < 0 &&
                    (h.Equals("Component", StringComparison.OrdinalIgnoreCase) ||
                     h.Contains("元件ID")))
                    colComp = c;

                // X 坐标列: "X Offset", "X[mm]", "X(mm)" 等
                if (colX < 0 &&
                    (h.Equals("X Offset", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("X[mm]", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("X(mm)", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("Center-X", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("CenterX", StringComparison.OrdinalIgnoreCase)))
                    colX = c;

                // Y 坐标列: "Y Offset", "Y[mm]", "Y(mm)" 等
                if (colY < 0 &&
                    (h.Equals("Y Offset", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("Y[mm]", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("Y(mm)", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("Center-Y", StringComparison.OrdinalIgnoreCase) ||
                     h.Equals("CenterY", StringComparison.OrdinalIgnoreCase)))
                    colY = c;
            }

            // 读取数据行 (跳过空行)
            for (int r = headerRow + 1; r <= sheet.LastRowNum; r++)
            {
                var row = sheet.GetRow(r);
                if (row == null) continue;
                string refDes = GetCellString(row.GetCell(colRef)).Trim();
                if (string.IsNullOrEmpty(refDes)) continue;

                var rec = new ProgRecord { RefDesignator = refDes };
                if (colComp >= 0) rec.Component = GetCellString(row.GetCell(colComp)).Trim();
                if (colX >= 0) rec.X = GetCellDouble(row.GetCell(colX));
                if (colY >= 0) rec.Y = GetCellDouble(row.GetCell(colY));
                records.Add(rec);
            }
            return records;
        }

        private List<ProgRecord> ParseProgFromText(string filePath)
        {
            var records = new List<ProgRecord>();
            var lines = File.ReadAllLines(filePath);
            if (lines.Length < 2) return records;

            // 判断是否PSA格式: 第2行含 P-No 或 X[mm] 或 标识 或 元件ID
            string line2 = lines.Length > 1 ? lines[1] : "";
            bool isPsa = line2.Contains("P-No") || (line2.Contains("X[mm]") && line2.Contains("标识"));

            if (isPsa)
            {
                // PSA格式特殊处理:
                // 表头(第2行): P-No,X[mm],Y[mm],Z[°],H[mm],No.,元件ID,装置送料器,标识,C,注释
                // 但数据行没有 P-No 列, 所以实际数据列索引是表头索引-1:
                // 数据列: col0=X, col1=Y, col2=Z, col3=H, col4=No., col5=元件ID, col6=装置送料器, col7=标识, col8=C
                //
                // 直接使用固定列索引, 不依赖表头解析 (因为表头和数据有偏移)
                const int colX = 0;      // X 坐标
                const int colY = 1;      // Y 坐标
                const int colComp = 5;   // 元件ID (料号)
                const int colRef = 7;    // 标识 (位号)
                const int colC = 8;      // C 标记 (S/-)

                for (int i = 2; i < lines.Length; i++)
                {
                    if (string.IsNullOrWhiteSpace(lines[i])) continue;
                    var parts = lines[i].Split(',');
                    if (parts.Length < 9) continue;

                    // 跳过结束行 (Q标记在 col8)
                    string cFlag = parts[colC].Trim();
                    if (cFlag == "Q") continue;

                    string refDes = parts[colRef].Trim();
                    if (string.IsNullOrEmpty(refDes)) continue;

                    var rec = new ProgRecord
                    {
                        RefDesignator = refDes,
                        Component = parts[colComp].Trim(),
                        X = ParseDouble(parts[colX]),
                        Y = ParseDouble(parts[colY])
                    };
                    records.Add(rec);
                }
            }
            else
            {
                // 通用 CSV/TSV 格式: 搜索前30行找表头
                char delim = '\0';
                int headerLine = -1;
                int colRef = -1, colComp = -1, colX = -1, colY = -1;

                for (int i = 0; i < lines.Length && i < 30; i++)
                {
                    string line = lines[i];
                    if (delim == '\0')
                        delim = line.Contains('\t') ? '\t' : ',';
                    var parts = SplitLine(line, delim);
                    for (int c = 0; c < parts.Length; c++)
                    {
                        string h = parts[c].Trim().Trim('"');
                        if (h.Contains("Ref", StringComparison.OrdinalIgnoreCase) ||
                            h.Contains("标识") ||
                            h.Equals("Designator", StringComparison.OrdinalIgnoreCase))
                        {
                            headerLine = i;
                            colRef = c;
                            // 搜索其他列
                            for (int cc = 0; cc < parts.Length; cc++)
                            {
                                string hh = parts[cc].Trim().Trim('"');
                                if (hh.Contains("Component", StringComparison.OrdinalIgnoreCase) || hh.Contains("元件ID"))
                                    colComp = cc;
                                else if (hh.Contains("X", StringComparison.OrdinalIgnoreCase) && !hh.Contains("Max", StringComparison.OrdinalIgnoreCase))
                                    colX = cc;
                                else if (hh.Contains("Y", StringComparison.OrdinalIgnoreCase) && !hh.Contains("Max", StringComparison.OrdinalIgnoreCase))
                                    colY = cc;
                            }
                            break;
                        }
                    }
                    if (headerLine >= 0) break;
                }
                if (colRef < 0) return records;

                for (int i = headerLine + 1; i < lines.Length; i++)
                {
                    if (string.IsNullOrWhiteSpace(lines[i])) continue;
                    var parts = SplitLine(lines[i], delim);
                    if (colRef >= parts.Length) continue;
                    string refDes = parts[colRef].Trim().Trim('"');
                    if (string.IsNullOrEmpty(refDes)) continue;
                    var rec = new ProgRecord { RefDesignator = refDes };
                    if (colComp >= 0 && colComp < parts.Length) rec.Component = parts[colComp].Trim().Trim('"');
                    if (colX >= 0 && colX < parts.Length) rec.X = ParseDouble(parts[colX]);
                    if (colY >= 0 && colY < parts.Length) rec.Y = ParseDouble(parts[colY]);
                    records.Add(rec);
                }
            }
            return records;
        }

        #endregion

        #region PSA File Processing

        /// <summary>
        /// 解析 PSA 程序 txt 文件
        /// 格式: P-No,X[mm],Y[mm],Z[°],H[mm],No.,元件ID,装置送料器,标识,C,注释
        /// 判断 C 列是否有 S (有S=正确/跳过, 无S=错误/标红)
        /// </summary>
        public List<PsaRecord> ParsePsaFile(string filePath)
        {
            var records = new List<PsaRecord>();
            var lines = File.ReadAllLines(filePath);
            if (lines.Length < 3) return records;

            // 第1行: 文件信息, 第2行: 表头, 第3行起: 数据
            // P-No,X[mm],Y[mm],Z[°],H[mm],No.,元件ID,装置送料器,标识,C,注释
            // 对应索引: 0, 1, 2, 3, 4, 5, 6, 7, 8, 9

            int idx = 0;
            for (int i = 2; i < lines.Length; i++)
            {
                string line = lines[i].Trim();
                if (string.IsNullOrEmpty(line)) continue;

                var parts = line.Split(',');
                if (parts.Length < 9) continue;

                // 跳过结束行 (Q标记)
                string cFlag = parts.Length > 8 ? parts[8].Trim() : "";
                if (cFlag == "Q") continue;

                idx++;
                var rec = new PsaRecord
                {
                    Index = idx,
                    X = ParseDouble(parts[0]),
                    Y = ParseDouble(parts[1]),
                    Z = ParseDouble(parts[2]),
                    No = parts.Length > 4 ? parts[4].Trim() : "",
                    ComponentId = parts.Length > 5 ? parts[5].Trim() : "",
                    Feeder = parts.Length > 6 ? parts[6].Trim() : "",
                    Designator = parts.Length > 7 ? parts[7].Trim() : "",
                    CFlag = cFlag,
                };

                // 判断 S 标记
                rec.HasS = cFlag.Equals("S", StringComparison.OrdinalIgnoreCase);
                rec.StatusText = rec.HasS ? "✓ Skip (正确)" : "✗ 需贴装";

                records.Add(rec);
            }
            return records;
        }

        #endregion

        #region Helpers

        /// <summary>
        /// 统一 Layer 名称: "Top" → "TopLayer", "Bottom" → "BottomLayer"
        /// 兼容不同 Altium Pick and Place 导出格式
        /// </summary>
        private string NormalizeLayer(string layer)
        {
            if (layer.Equals("Top", StringComparison.OrdinalIgnoreCase))
                return "TopLayer";
            if (layer.Equals("Bottom", StringComparison.OrdinalIgnoreCase))
                return "BottomLayer";
            return layer;
        }

        private string[] SplitDesignators(string cell)
        {
            // BOM位号分隔: 逗号, 空格, 分号, 换行
            return Regex.Split(cell, @"[,;\s\n\r]+");
        }

        private string[] SplitLine(string line, char delimiter)
        {
            if (delimiter == ',')
                return SplitCsv(line);
            if (delimiter == ' ')
            {
                // Space-delimited: merge consecutive spaces
                return Regex.Split(line.Trim(), @"\s+");
            }
            return line.Split(delimiter);
        }

        private string[] SplitCsv(string line)
        {
            var result = new List<string>();
            bool inQuotes = false;
            var current = new System.Text.StringBuilder();
            for (int i = 0; i < line.Length; i++)
            {
                char c = line[i];
                if (c == '"')
                {
                    inQuotes = !inQuotes;
                    current.Append(c);
                }
                else if (c == ',' && !inQuotes)
                {
                    result.Add(current.ToString());
                    current.Clear();
                }
                else
                {
                    current.Append(c);
                }
            }
            result.Add(current.ToString());
            return result.ToArray();
        }

        private string GetCellString(ICell? cell)
        {
            if (cell == null) return "";
            switch (cell.CellType)
            {
                case CellType.String: return cell.StringCellValue ?? "";
                case CellType.Numeric: return cell.NumericCellValue.ToString(CultureInfo.InvariantCulture);
                case CellType.Boolean: return cell.BooleanCellValue.ToString();
                case CellType.Formula:
                    try { return cell.StringCellValue ?? ""; }
                    catch { try { return cell.NumericCellValue.ToString(CultureInfo.InvariantCulture); } catch { return ""; } }
                default: return "";
            }
        }

        private double GetCellDouble(ICell? cell)
        {
            if (cell == null) return 0;
            if (cell.CellType == CellType.Numeric) return cell.NumericCellValue;
            return ParseDouble(GetCellString(cell));
        }

        private double ParseDouble(string s)
        {
            s = s.Trim().Trim('"').Replace("+", "");
            if (double.TryParse(s, NumberStyles.Any, CultureInfo.InvariantCulture, out double v))
                return v;
            return 0;
        }

        #endregion
    }
}
