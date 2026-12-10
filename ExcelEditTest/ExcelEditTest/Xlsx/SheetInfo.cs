using System.Collections.Generic;

namespace ExcelEditTest.Xlsx
{
    /// <summary>ブック内のシート情報。</summary>
    public sealed class SheetInfo
    {
        /// <summary>シート名。</summary>
        public string Name { get; internal set; }

        /// <summary>パッケージ内のパス (例: xl/worksheets/sheet1.xml)。</summary>
        public string PartPath { get; internal set; }

        /// <summary>ワークシートなら true (グラフシート等は false で編集不可)。</summary>
        public bool IsWorksheet { get; internal set; }

        /// <summary>非表示シートなら true。</summary>
        public bool IsHidden { get; internal set; }

        public override string ToString()
        {
            string s = Name;
            if (IsHidden)
            {
                s += " (非表示)";
            }

            if (!IsWorksheet)
            {
                s += " (編集不可)";
            }

            return s;
        }
    }

    /// <summary>シートの読み取り結果。</summary>
    public sealed class SheetContent
    {
        public SheetContent()
        {
            Cells = new List<CellData>();
        }

        /// <summary>値または数式を持つセルの一覧。</summary>
        public List<CellData> Cells { get; private set; }

        /// <summary>使用されている最大行。</summary>
        public int MaxRow { get; set; }

        /// <summary>使用されている最大列。</summary>
        public int MaxColumn { get; set; }
    }
}
