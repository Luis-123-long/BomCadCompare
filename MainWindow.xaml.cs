using System;
using System.Reflection;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Windows;
using System.Windows.Controls;
using BomCadCompare.Models;
using BomCadCompare.Services;
using Microsoft.Win32;
using NPOI.SS.UserModel;
using NPOI.XSSF.UserModel;

namespace BomCadCompare
{
    public partial class MainWindow : Window
    {
        private readonly FileParserService _parser = new();
        private readonly CompareService _comparer = new();
        private readonly ExportService _exporter = new();

        private string? _cadFilePath, _bomFilePath;
        private string? _progR1Path, _progR2Path;
        private string? _psaFilePath;

        private List<CompareResult> _mergedResults = new();
        private List<CompareResult> _r1Results = new();
        private List<CompareResult> _r2Results = new();
        private List<PsaRecord> _allPsaRecords = new();

        private bool _step2Done = false;

        public MainWindow()
        {
            InitializeComponent();
            var ver = Assembly.GetExecutingAssembly().GetName().Version;
            string verStr = ver != null ? $"{ver.Major}.{ver.Minor}.{ver.Build}" : "1.0.0";
            Title = $"BOM / CAD / 程序 对比工具  v{verStr}";
        }

        #region File Selection
        private void BtnSelectCad_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Title = "选择 CAD 文件", Filter = "所有|*.xlsx;*.xls;*.csv;*.txt|Excel|*.xlsx;*.xls|CSV|*.csv|TXT|*.txt" };
            if (dlg.ShowDialog() == true) { _cadFilePath = dlg.FileName; TxtCadFile.Text = Path.GetFileName(dlg.FileName); }
        }
        private void BtnSelectBom_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Title = "选择 BOM 文件", Filter = "所有|*.xlsx;*.xls;*.csv|Excel|*.xlsx;*.xls|CSV|*.csv" };
            if (dlg.ShowDialog() == true) { _bomFilePath = dlg.FileName; TxtBomFile.Text = Path.GetFileName(dlg.FileName); }
        }
        private void BtnSelectProgR1_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Title = "选择程序文件 R1", Filter = "所有|*.xlsx;*.xls;*.csv;*.txt|Excel|*.xlsx;*.xls|CSV|*.csv|TXT|*.txt" };
            if (dlg.ShowDialog() == true) { _progR1Path = dlg.FileName; TxtProgR1.Text = Path.GetFileName(dlg.FileName); }
        }
        private void BtnSelectProgR2_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Title = "选择程序文件 R2", Filter = "所有|*.xlsx;*.xls;*.csv;*.txt|Excel|*.xlsx;*.xls|CSV|*.csv|TXT|*.txt" };
            if (dlg.ShowDialog() == true) { _progR2Path = dlg.FileName; TxtProgR2.Text = Path.GetFileName(dlg.FileName); }
        }
        #endregion

        #region Step 1: BOM + CAD 合并
        private void BtnMergeBomCad_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(_cadFilePath))
                { MessageBox.Show("请先选择 CAD 文件！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
                if (string.IsNullOrEmpty(_bomFilePath))
                { MessageBox.Show("请先选择 BOM 文件！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning); return; }

                var cadRecords = _parser.ParseCadFile(_cadFilePath);
                if (cadRecords.Count == 0)
                { MessageBox.Show("CAD 文件解析为空，请检查格式。", "解析失败", MessageBoxButton.OK, MessageBoxImage.Warning); return; }

                var bomRecords = _parser.ParseBomFile(_bomFilePath);
                if (bomRecords.Count == 0)
                { MessageBox.Show("BOM 文件解析为空，请检查格式。", "解析失败", MessageBoxButton.OK, MessageBoxImage.Warning); return; }

                var bomDict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                foreach (var b in bomRecords)
                    if (!string.IsNullOrEmpty(b.Designator)) bomDict[b.Designator] = b.Gta;

                _mergedResults = new List<CompareResult>();
                int idx = 0;
                foreach (var cad in cadRecords)
                {
                    idx++;
                    var r = new CompareResult
                    {
                        Index = idx, Layer = cad.Layer, Designator = cad.Designator,
                        CadCenterX = cad.CenterX, CadCenterY = cad.CenterY,
                    };
                    r.BomGta = bomDict.TryGetValue(cad.Designator, out var gta) ? gta : "[BOM缺失]";
                    r.GtaMatchText = "-"; r.CoordMatchText = "-";
                    _mergedResults.Add(r);
                }

                var cadDesSet = new HashSet<string>(cadRecords.Select(c => c.Designator), StringComparer.OrdinalIgnoreCase);
                foreach (var b in bomRecords)
                {
                    if (!cadDesSet.Contains(b.Designator))
                    {
                        idx++;
                        _mergedResults.Add(new CompareResult
                        {
                            Index = idx, Layer = "[CAD缺失]", Designator = b.Designator,
                            BomGta = b.Gta, GtaMatchText = "⚠ CAD缺失", CoordMatchText = "⚠ CAD缺失",
                        });
                    }
                }

                _step2Done = false;
                _r1Results.Clear(); _r2Results.Clear();
                StatsPanel.Visibility = Visibility.Collapsed;
                BtnExportMerge.IsEnabled = true;
                BtnStep2.IsEnabled = true;
                BtnExportFinal.IsEnabled = false;
                CmbView.SelectedIndex = 0;
                ApplyFilter();

                MessageBox.Show(
                    $"第一步完成！\n\nCAD: {cadRecords.Count}  BOM: {bomRecords.Count}\n合并结果: {_mergedResults.Count} 行\n\n✅ 可进行第二步: 选择 R1/R2 → 点击「对比程序」",
                    "第一步完成", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex) { MessageBox.Show($"合并出错:\n{ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error); }
        }
        #endregion

        #region Step 2: 对比 R1/R2 程序
        private void BtnCompareWithProg_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (_mergedResults.Count == 0)
                { MessageBox.Show("请先完成第一步！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning); return; }
                if (string.IsNullOrEmpty(_progR1Path) && string.IsNullOrEmpty(_progR2Path))
                { MessageBox.Show("请至少选择一个程序文件(R1或R2)！", "提示", MessageBoxButton.OK, MessageBoxImage.Warning); return; }

                double tolerance = 0.01;
                if (double.TryParse(TxtTolerance.Text, NumberStyles.Any, CultureInfo.InvariantCulture, out double t))
                    tolerance = t;

                // 获取用户选择的层对应关系
                string r1Layer = (CmbR1Layer.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "BottomLayer";
                string r2Layer = (CmbR2Layer.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "TopLayer";

                string msg = "第二步完成！\n";

                if (!string.IsNullOrEmpty(_progR1Path))
                {
                    var r1Prog = _parser.ParseProgFile(_progR1Path);
                    // 只取对应层的合并结果来对比
                    var r1Merged = _mergedResults.Where(m =>
                        m.Layer.Equals(r1Layer, StringComparison.OrdinalIgnoreCase) ||
                        m.Layer.StartsWith("[")).ToList(); // 也包含[CAD缺失]等特殊行
                    _r1Results = CompareWithProg(r1Merged, r1Prog, tolerance);
                    var s1 = _comparer.GetStats(_r1Results);
                    msg += $"\n📌 R1 → {r1Layer} ({Path.GetFileName(_progR1Path)}):\n  合并筛选: {r1Merged.Count}  程序: {r1Prog.Count}  总对比: {s1.total}\n  料号 ✓{s1.gtaMatch} ✗{s1.gtaMismatch}  坐标 ✓{s1.coordMatch} ✗{s1.coordMismatch}\n";
                }

                if (!string.IsNullOrEmpty(_progR2Path))
                {
                    var r2Prog = _parser.ParseProgFile(_progR2Path);
                    var r2Merged = _mergedResults.Where(m =>
                        m.Layer.Equals(r2Layer, StringComparison.OrdinalIgnoreCase) ||
                        m.Layer.StartsWith("[")).ToList();
                    _r2Results = CompareWithProg(r2Merged, r2Prog, tolerance);
                    var s2 = _comparer.GetStats(_r2Results);
                    msg += $"\n📌 R2 → {r2Layer} ({Path.GetFileName(_progR2Path)}):\n  合并筛选: {r2Merged.Count}  程序: {r2Prog.Count}  总对比: {s2.total}\n  料号 ✓{s2.gtaMatch} ✗{s2.gtaMismatch}  坐标 ✓{s2.coordMatch} ✗{s2.coordMismatch}\n";
                }

                _step2Done = true;
                BtnExportFinal.IsEnabled = true;

                if (_r1Results.Count > 0) CmbView.SelectedIndex = 1;
                else if (_r2Results.Count > 0) CmbView.SelectedIndex = 2;
                ApplyFilter();

                MessageBox.Show(msg, "第二步完成", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex) { MessageBox.Show($"对比出错:\n{ex.Message}", "错误", MessageBoxButton.OK, MessageBoxImage.Error); }
        }

        private List<CompareResult> CompareWithProg(List<CompareResult> merged, List<ProgRecord> progRecords, double tolerance)
        {
            var progDict = new Dictionary<string, ProgRecord>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in progRecords)
                if (!string.IsNullOrEmpty(p.RefDesignator))
                    progDict[p.RefDesignator] = p;

            var matchedKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            var results = new List<CompareResult>();
            int idx = 0;

            foreach (var mr in merged)
            {
                idx++;
                var r = new CompareResult
                {
                    Index = idx, Layer = mr.Layer, Designator = mr.Designator,
                    CadCenterX = mr.CadCenterX, CadCenterY = mr.CadCenterY, BomGta = mr.BomGta,
                };

                if (progDict.TryGetValue(mr.Designator, out var prog))
                {
                    matchedKeys.Add(mr.Designator);
                    r.ProgComponent = prog.Component;
                    r.ProgX = prog.X; r.ProgY = prog.Y;

                    // 料号对比
                    if (!string.IsNullOrEmpty(mr.BomGta) && mr.BomGta != "[BOM缺失]" && !string.IsNullOrEmpty(prog.Component))
                    {
                        bool match = mr.BomGta.Equals(prog.Component, StringComparison.OrdinalIgnoreCase);
                        r.GtaMatch = match;
                        r.GtaMatchText = match ? "✓ 一致" : "✗ 不一致";
                    }
                    else { r.GtaMatch = null; r.GtaMatchText = "⚠ 数据缺失"; }

                    // 坐标对比
                    bool xOk = Math.Abs(mr.CadCenterX - prog.X) <= tolerance;
                    bool yOk = Math.Abs(mr.CadCenterY - prog.Y) <= tolerance;
                    r.CoordMatch = xOk && yOk;
                    r.CoordMatchText = (xOk && yOk) ? "✓ 一致"
                        : $"✗ ΔX={Math.Round(mr.CadCenterX - prog.X, 4)} ΔY={Math.Round(mr.CadCenterY - prog.Y, 4)}";
                }
                else
                {
                    r.ProgComponent = "[程序缺失]";
                    r.GtaMatch = false; r.GtaMatchText = "✗ 程序缺失";
                    r.CoordMatch = false; r.CoordMatchText = "✗ 程序缺失";
                }
                results.Add(r);
            }

            // 程序中有但合并结果中没有的
            foreach (var p in progRecords)
            {
                if (!matchedKeys.Contains(p.RefDesignator))
                {
                    idx++;
                    results.Add(new CompareResult
                    {
                        Index = idx, Layer = "[合并结果缺失]", Designator = p.RefDesignator,
                        ProgComponent = p.Component, ProgX = p.X, ProgY = p.Y,
                        BomGta = "[合并结果缺失]",
                        GtaMatch = false, GtaMatchText = "✗ 合并结果缺失",
                        CoordMatch = false, CoordMatchText = "✗ 合并结果缺失",
                    });
                }
            }
            return results;
        }
        #endregion

        #region Filter
        private void Filter_Changed(object sender, RoutedEventArgs e) => ApplyFilter();
        private void Filter_Changed(object sender, TextChangedEventArgs e) => ApplyFilter();

        private void ApplyFilter()
        {
            // 根据查看下拉选择数据源
            string view = (CmbView?.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "合并结果";
            List<CompareResult> source;
            if (view == "R1 对比" && _r1Results.Count > 0) source = _r1Results;
            else if (view == "R2 对比" && _r2Results.Count > 0) source = _r2Results;
            else source = _mergedResults;

            if (source.Count == 0) return;

            // 更新统计面板
            if (_step2Done && (view == "R1 对比" || view == "R2 对比"))
            {
                var stats = _comparer.GetStats(source);
                StatTotal.Text = stats.total.ToString();
                StatGtaOk.Text = stats.gtaMatch.ToString();
                StatGtaFail.Text = stats.gtaMismatch.ToString();
                StatCoordOk.Text = stats.coordMatch.ToString();
                StatCoordFail.Text = stats.coordMismatch.ToString();
                StatsPanel.Visibility = Visibility.Visible;
            }
            else
            {
                StatsPanel.Visibility = Visibility.Collapsed;
            }

            string lf = (CmbLayer?.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "全部";
            string sf = (CmbStatus?.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "全部";
            string search = TxtSearch?.Text?.Trim() ?? "";

            var filtered = source.AsEnumerable();
            if (lf != "全部") filtered = filtered.Where(r => r.Layer.Equals(lf, StringComparison.OrdinalIgnoreCase));
            if (_step2Done && (view == "R1 对比" || view == "R2 对比"))
            {
                if (sf == "仅一致") filtered = filtered.Where(r => r.GtaMatch == true && r.CoordMatch == true);
                else if (sf == "仅不一致") filtered = filtered.Where(r => r.GtaMatch == false || r.CoordMatch == false);
            }
            if (!string.IsNullOrEmpty(search)) filtered = filtered.Where(r => r.Designator.Contains(search, StringComparison.OrdinalIgnoreCase));

            DgResults.ItemsSource = filtered.ToList();
        }
        #endregion

        #region Export
        private void BtnExportMerge_Click(object sender, RoutedEventArgs e)
        {
            if (_mergedResults.Count == 0) { MessageBox.Show("没有合并结果。"); return; }
            var dlg = new SaveFileDialog { Title = "导出合并结果", Filter = "Excel|*.xlsx", FileName = $"BOM_CAD合并_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx" };
            if (dlg.ShowDialog() == true)
            {
                try { _exporter.ExportToExcel(dlg.FileName, _mergedResults); MessageBox.Show($"导出成功！\n{dlg.FileName}"); }
                catch (Exception ex) { MessageBox.Show($"导出失败:\n{ex.Message}"); }
            }
        }
        private void BtnExportFinal_Click(object sender, RoutedEventArgs e)
        {
            if (_r1Results.Count == 0 && _r2Results.Count == 0) { MessageBox.Show("没有对比结果。"); return; }
            var dlg = new SaveFileDialog { Title = "导出对比结果", Filter = "Excel|*.xlsx", FileName = $"程序对比结果_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx" };
            if (dlg.ShowDialog() == true)
            {
                try
                {
                    // 两个结果分别放在不同 Sheet
                    var wb = new XSSFWorkbook();
                    if (_r1Results.Count > 0) _exporter.ExportToSheet(wb, "R1对比结果", _r1Results);
                    if (_r2Results.Count > 0) _exporter.ExportToSheet(wb, "R2对比结果", _r2Results);
                    using var fs = new FileStream(dlg.FileName, FileMode.Create);
                    wb.Write(fs);
                    MessageBox.Show($"导出成功！R1/R2 在不同Sheet\n{dlg.FileName}");
                }
                catch (Exception ex) { MessageBox.Show($"导出失败:\n{ex.Message}"); }
            }
        }
        #endregion

        #region Tab2: PSA
        private void BtnSelectPsa_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new OpenFileDialog { Title = "选择 PSA 文件", Filter = "PSA|*.txt|所有|*.*" };
            if (dlg.ShowDialog() == true) { _psaFilePath = dlg.FileName; TxtPsaFile.Text = Path.GetFileName(dlg.FileName); }
        }
        private void BtnParsePsa_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(_psaFilePath)) { MessageBox.Show("请先选择 PSA 文件！"); return; }
                _allPsaRecords = _parser.ParsePsaFile(_psaFilePath);
                if (_allPsaRecords.Count == 0) { MessageBox.Show("PSA 解析为空。"); return; }
                int hasS = _allPsaRecords.Count(r => r.HasS), noS = _allPsaRecords.Count(r => !r.HasS);
                PsaStatTotal.Text = _allPsaRecords.Count.ToString();
                PsaStatS.Text = hasS.ToString(); PsaStatNoS.Text = noS.ToString();
                PsaStatsPanel.Visibility = Visibility.Visible; BtnExportPsa.IsEnabled = true;
                ApplyPsaFilter();
                MessageBox.Show($"PSA 解析完成！\n总: {_allPsaRecords.Count}  有S: {hasS}  无S: {noS}");
            }
            catch (Exception ex) { MessageBox.Show($"解析出错:\n{ex.Message}"); }
        }
        private void PsaFilter_Changed(object sender, RoutedEventArgs e) => ApplyPsaFilter();
        private void ApplyPsaFilter()
        {
            if (_allPsaRecords == null || _allPsaRecords.Count == 0) return;
            string f = (CmbPsaFilter.SelectedItem as ComboBoxItem)?.Content?.ToString() ?? "全部";
            var filtered = _allPsaRecords.AsEnumerable();
            if (f == "仅有S(正确)") filtered = filtered.Where(r => r.HasS);
            else if (f == "仅无S(标红)") filtered = filtered.Where(r => !r.HasS);
            DgPsa.ItemsSource = filtered.ToList();
        }
        private void BtnExportPsa_Click(object sender, RoutedEventArgs e)
        {
            if (_allPsaRecords.Count == 0) { MessageBox.Show("没有结果。"); return; }
            var dlg = new SaveFileDialog { Title = "导出 PSA 结果", Filter = "Excel|*.xlsx", FileName = $"PSA检查_{DateTime.Now:yyyyMMdd_HHmmss}.xlsx" };
            if (dlg.ShowDialog() == true)
            {
                try { ExportPsaToExcel(dlg.FileName, _allPsaRecords); MessageBox.Show($"导出成功！\n{dlg.FileName}"); }
                catch (Exception ex) { MessageBox.Show($"导出失败:\n{ex.Message}"); }
            }
        }
        private void ExportPsaToExcel(string filePath, List<PsaRecord> records)
        {
            var wb = new XSSFWorkbook(); var sheet = wb.CreateSheet("PSA检查");
            var greenBg = wb.CreateCellStyle(); greenBg.FillForegroundColor = IndexedColors.LightGreen.Index; greenBg.FillPattern = FillPattern.SolidForeground;
            var gf = wb.CreateFont(); gf.Color = IndexedColors.Green.Index; gf.IsBold = true; greenBg.SetFont(gf);
            var redBg = wb.CreateCellStyle(); redBg.FillForegroundColor = IndexedColors.Rose.Index; redBg.FillPattern = FillPattern.SolidForeground;
            var rf = wb.CreateFont(); rf.Color = IndexedColors.Red.Index; rf.IsBold = true; redBg.SetFont(rf);
            var hs = wb.CreateCellStyle(); hs.FillForegroundColor = IndexedColors.Grey25Percent.Index; hs.FillPattern = FillPattern.SolidForeground;
            var hf = wb.CreateFont(); hf.IsBold = true; hs.SetFont(hf);
            var hdr = sheet.CreateRow(0);
            string[] cols = { "#", "标识", "元件ID", "送料器", "X", "Y", "Z", "C", "状态" };
            for (int i = 0; i < cols.Length; i++) { var c = hdr.CreateCell(i); c.SetCellValue(cols[i]); c.CellStyle = hs; }
            for (int r = 0; r < records.Count; r++)
            {
                var d = records[r]; var row = sheet.CreateRow(r + 1);
                row.CreateCell(0).SetCellValue(d.Index); row.CreateCell(1).SetCellValue(d.Designator);
                row.CreateCell(2).SetCellValue(d.ComponentId); row.CreateCell(3).SetCellValue(d.Feeder);
                row.CreateCell(4).SetCellValue(d.X); row.CreateCell(5).SetCellValue(d.Y);
                row.CreateCell(6).SetCellValue(d.Z); row.CreateCell(7).SetCellValue(d.CFlag);
                var sc = row.CreateCell(8); sc.SetCellValue(d.StatusText); sc.CellStyle = d.HasS ? greenBg : redBg;
            }
            for (int i = 0; i < cols.Length; i++) sheet.AutoSizeColumn(i);
            using var fs = new FileStream(filePath, FileMode.Create); wb.Write(fs);
        }
        #endregion
    }
}