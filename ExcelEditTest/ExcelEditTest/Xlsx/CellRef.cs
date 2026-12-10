using System;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelEditTest.Xlsx
{
    /// <summary>
    /// A1 形式のセル番地を扱うユーティリティ。行・列はいずれも 1 始まり。
    /// </summary>
    public static class CellRef
    {
        /// <summary>Excel の最大列 (XFD)。</summary>
        public const int MaxColumn = 16384;

        /// <summary>Excel の最大行。</summary>
        public const int MaxRow = 1048576;

        private static readonly Regex RefPattern =
            new Regex(@"^\$?([A-Za-z]{1,3})\$?([0-9]{1,7})$", RegexOptions.CultureInvariant);

        /// <summary>"B3" や "$B$3" を行・列番号に変換する。</summary>
        public static bool TryParse(string text, out int row, out int column)
        {
            row = 0;
            column = 0;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            Match m = RefPattern.Match(text.Trim());
            if (!m.Success)
            {
                return false;
            }

            column = ColumnNumber(m.Groups[1].Value);
            if (!int.TryParse(m.Groups[2].Value, out row))
            {
                return false;
            }

            return row >= 1 && row <= MaxRow && column >= 1 && column <= MaxColumn;
        }

        /// <summary>列文字 (A, Z, AA ...) を列番号に変換する。不正な場合は 0。</summary>
        public static int ColumnNumber(string letters)
        {
            int result = 0;
            foreach (char ch in letters)
            {
                char c = char.ToUpperInvariant(ch);
                if (c < 'A' || c > 'Z')
                {
                    return 0;
                }

                result = (result * 26) + (c - 'A' + 1);
                if (result > MaxColumn)
                {
                    return 0;
                }
            }

            return result;
        }

        /// <summary>列番号を列文字 (A, Z, AA ...) に変換する。</summary>
        public static string ColumnName(int column)
        {
            if (column < 1)
            {
                throw new ArgumentOutOfRangeException("column");
            }

            var sb = new StringBuilder();
            int n = column;
            while (n > 0)
            {
                int rem = (n - 1) % 26;
                sb.Insert(0, (char)('A' + rem));
                n = (n - 1) / 26;
            }

            return sb.ToString();
        }

        /// <summary>行・列番号から "B3" 形式の番地を作る。</summary>
        public static string ToRef(int row, int column)
        {
            return ColumnName(column) + row.ToString(System.Globalization.CultureInfo.InvariantCulture);
        }

        /// <summary>"A1:C10" 形式の範囲を解析する。単一セルも可。</summary>
        public static bool TryParseRange(string text, out int row1, out int col1, out int row2, out int col2)
        {
            row1 = col1 = row2 = col2 = 0;
            if (string.IsNullOrWhiteSpace(text))
            {
                return false;
            }

            string[] parts = text.Split(':');
            if (parts.Length == 1)
            {
                if (!TryParse(parts[0], out row1, out col1))
                {
                    return false;
                }

                row2 = row1;
                col2 = col1;
                return true;
            }

            if (parts.Length != 2)
            {
                return false;
            }

            if (!TryParse(parts[0], out row1, out col1) || !TryParse(parts[1], out row2, out col2))
            {
                return false;
            }

            if (row1 > row2)
            {
                int t = row1;
                row1 = row2;
                row2 = t;
            }

            if (col1 > col2)
            {
                int t = col1;
                col1 = col2;
                col2 = t;
            }

            return true;
        }
    }
}
