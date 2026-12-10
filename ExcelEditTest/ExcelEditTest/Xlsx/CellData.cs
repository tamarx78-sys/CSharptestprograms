namespace ExcelEditTest.Xlsx
{
    /// <summary>
    /// シート上の 1 セルの読み取り結果。
    /// </summary>
    public sealed class CellData
    {
        /// <summary>行番号 (1 始まり)。</summary>
        public int Row { get; set; }

        /// <summary>列番号 (1 始まり)。</summary>
        public int Column { get; set; }

        /// <summary>"B3" 形式の番地。</summary>
        public string Reference
        {
            get { return CellRef.ToRef(Row, Column); }
        }

        /// <summary>画面表示用の文字列 (数式セルは計算済みのキャッシュ値)。</summary>
        public string DisplayText { get; set; }

        /// <summary>編集時に入力欄へ出す文字列 (数式なら "=..." )。</summary>
        public string EditText { get; set; }

        /// <summary>数式 (先頭の "=" なし)。数式でなければ null。</summary>
        public string Formula { get; set; }

        /// <summary>セルの型 (n, s, str, inlineStr, b, e, d)。</summary>
        public string CellType { get; set; }
    }
}
