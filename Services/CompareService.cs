using System;
using System.Collections.Generic;
using System.Linq;
using BomCadCompare.Models;

namespace BomCadCompare.Services
{
    public class CompareService
    {
        /// <summary>
        /// 执行三方对比
        /// coordTolerance: 坐标容差 (mm)
        /// </summary>
        public List<CompareResult> Compare(
            List<CadRecord> cadRecords,
            List<BomRecord> bomRecords,
            List<ProgRecord> progRecords,
            double coordTolerance = 0.01)
        {
            var results = new List<CompareResult>();

            // 构建 BOM 字典: designator -> gta
            var bomDict = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            foreach (var b in bomRecords)
            {
                if (!string.IsNullOrEmpty(b.Designator))
                    bomDict[b.Designator] = b.Gta;
            }

            // 构建 程序字典: refDesignator -> ProgRecord
            var progDict = new Dictionary<string, ProgRecord>(StringComparer.OrdinalIgnoreCase);
            foreach (var p in progRecords)
            {
                if (!string.IsNullOrEmpty(p.RefDesignator))
                    progDict[p.RefDesignator] = p;
            }

            // 标记已匹配的程序位号
            var matchedProgKeys = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

            int idx = 0;
            foreach (var cad in cadRecords)
            {
                idx++;
                var r = new CompareResult
                {
                    Index = idx,
                    Layer = cad.Layer,
                    Designator = cad.Designator,
                    CadCenterX = cad.CenterX,
                    CadCenterY = cad.CenterY
                };

                // 匹配 BOM
                if (bomDict.TryGetValue(cad.Designator, out string? gta))
                {
                    r.BomGta = gta ?? "";
                }
                else
                {
                    r.BomGta = "[BOM缺失]";
                }

                // 匹配 程序
                if (progDict.TryGetValue(cad.Designator, out var prog))
                {
                    matchedProgKeys.Add(cad.Designator);
                    r.ProgComponent = prog.Component;
                    r.ProgX = prog.X;
                    r.ProgY = prog.Y;

                    // 料号对比: BOM.GTA vs 程序.Component
                    if (!string.IsNullOrEmpty(r.BomGta) && r.BomGta != "[BOM缺失]" && !string.IsNullOrEmpty(prog.Component))
                    {
                        bool match = r.BomGta.Equals(prog.Component, StringComparison.OrdinalIgnoreCase);
                        r.GtaMatch = match;
                        r.GtaMatchText = match ? "✓ 一致" : $"✗ 不一致 (程序:{prog.Component})";
                    }
                    else
                    {
                        r.GtaMatch = null;
                        r.GtaMatchText = "⚠ 数据缺失";
                    }

                    // 坐标对比
                    bool xMatch = Math.Abs(cad.CenterX - prog.X) <= coordTolerance;
                    bool yMatch = Math.Abs(cad.CenterY - prog.Y) <= coordTolerance;
                    r.CoordMatch = xMatch && yMatch;
                    if (xMatch && yMatch)
                    {
                        r.CoordMatchText = "✓ 一致";
                    }
                    else
                    {
                        double dx = Math.Round(cad.CenterX - prog.X, 4);
                        double dy = Math.Round(cad.CenterY - prog.Y, 4);
                        r.CoordMatchText = $"✗ ΔX={dx} ΔY={dy}";
                    }
                }
                else
                {
                    r.ProgComponent = "[程序缺失]";
                    r.GtaMatch = false;
                    r.GtaMatchText = "✗ 程序缺失";
                    r.CoordMatch = false;
                    r.CoordMatchText = "✗ 程序缺失";
                }

                results.Add(r);
            }

            // 检查程序中有但CAD中没有的位号
            foreach (var p in progRecords)
            {
                if (!matchedProgKeys.Contains(p.RefDesignator))
                {
                    idx++;
                    var r = new CompareResult
                    {
                        Index = idx,
                        Layer = "[CAD缺失]",
                        Designator = p.RefDesignator,
                        ProgComponent = p.Component,
                        ProgX = p.X,
                        ProgY = p.Y,
                        GtaMatch = false,
                        GtaMatchText = "✗ CAD缺失",
                        CoordMatch = false,
                        CoordMatchText = "✗ CAD缺失"
                    };
                    if (bomDict.TryGetValue(p.RefDesignator, out string? bomGta2))
                        r.BomGta = bomGta2 ?? "";
                    else
                        r.BomGta = "[BOM缺失]";
                    results.Add(r);
                }
            }

            return results;
        }

        /// <summary>生成汇总统计</summary>
        public (int total, int gtaMatch, int gtaMismatch, int coordMatch, int coordMismatch) GetStats(List<CompareResult> results)
        {
            int total = results.Count;
            int gtaMatch = results.Count(r => r.GtaMatch == true);
            int gtaMismatch = results.Count(r => r.GtaMatch == false);
            int coordMatch = results.Count(r => r.CoordMatch == true);
            int coordMismatch = results.Count(r => r.CoordMatch == false);
            return (total, gtaMatch, gtaMismatch, coordMatch, coordMismatch);
        }
    }
}
