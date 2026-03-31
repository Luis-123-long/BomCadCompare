namespace BomCadCompare.Models
{
    /// <summary>CAD 文件中解析出的一条记录</summary>
    public class CadRecord
    {
        public string Designator { get; set; } = "";
        public double CenterX { get; set; }
        public double CenterY { get; set; }
        public string Layer { get; set; } = "";
    }

    /// <summary>BOM 文件中解析出的一条记录（拆分后）</summary>
    public class BomRecord
    {
        public string Designator { get; set; } = "";
        public string Gta { get; set; } = "";
    }

    /// <summary>程序文件中解析出的一条记录</summary>
    public class ProgRecord
    {
        public string RefDesignator { get; set; } = "";
        public string Component { get; set; } = "";
        public double X { get; set; }
        public double Y { get; set; }
    }

    /// <summary>最终对比结果行</summary>
    public class CompareResult
    {
        public int Index { get; set; }
        public string Layer { get; set; } = "";
        public string Designator { get; set; } = "";
        public double CadCenterX { get; set; }
        public double CadCenterY { get; set; }
        public string BomGta { get; set; } = "";
        public string ProgComponent { get; set; } = "";
        public double ProgX { get; set; }
        public double ProgY { get; set; }

        // 料号对比: true=一致, false=不一致, null=缺少数据
        public bool? GtaMatch { get; set; }
        public string GtaMatchText { get; set; } = "";

        // 坐标对比
        public bool? CoordMatch { get; set; }
        public string CoordMatchText { get; set; } = "";

        // 供筛选使用
        public bool IsVisible { get; set; } = true;
    }

    /// <summary>PSA 程序文件中一行记录</summary>
    public class PsaRecord
    {
        public int Index { get; set; }
        public double X { get; set; }
        public double Y { get; set; }
        public double Z { get; set; }
        public string No { get; set; } = "";
        /// <summary>元件ID (料号)</summary>
        public string ComponentId { get; set; } = "";
        /// <summary>装置送料器</summary>
        public string Feeder { get; set; } = "";
        /// <summary>标识 (位号)</summary>
        public string Designator { get; set; } = "";
        /// <summary>C列原始值 (S / - / Q 等)</summary>
        public string CFlag { get; set; } = "";
        /// <summary>是否有S标记: true=有S(正确/跳过), false=无S(需关注)</summary>
        public bool HasS { get; set; }
        /// <summary>状态文字</summary>
        public string StatusText { get; set; } = "";
    }
}
