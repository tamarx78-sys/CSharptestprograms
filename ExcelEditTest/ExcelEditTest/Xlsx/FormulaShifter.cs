using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;

namespace ExcelEditTest.Xlsx
{
    /// <summary>
    /// 共有数式 (shared formula) の相対参照を行・列方向にずらす簡易実装。
    /// 文字列リテラルと 'シート名' の内部は変換しない。
    /// </summary>
    internal static class FormulaShifter
    {
        private static readonly Regex RefRegex = new Regex(
            @"(?<![A-Za-z0-9_.])(\$?)([A-Za-z]{1,3})(\$?)([0-9]{1,7})(?![A-Za-z0-9_(])",
            RegexOptions.CultureInvariant);

        public static string Shift(string formula, int rowOffset, int columnOffset)
        {
            if (string.IsNullOrEmpty(formula) || (rowOffset == 0 && columnOffset == 0))
            {
                return formula;
            }

            var result = new StringBuilder(formula.Length + 8);
            var plain = new StringBuilder();
            int i = 0;
            while (i < formula.Length)
            {
                char ch = formula[i];
                if (ch == '"' || ch == '\'')
                {
                    result.Append(ShiftPlain(plain.ToString(), rowOffset, columnOffset));
                    plain.Clear();

                    // 対応する閉じ引用符まで (二重引用符はエスケープ) をそのままコピー
                    int start = i;
                    i++;
                    while (i < formula.Length)
                    {
                        if (formula[i] == ch)
                        {
                            if (i + 1 < formula.Length && formula[i + 1] == ch)
                            {
                                i += 2;
                                continue;
                            }

                            break;
                        }

                        i++;
                    }

                    int end = i < formula.Length ? i + 1 : formula.Length;
                    result.Append(formula, start, end - start);
                    i = end;
                    continue;
                }

                plain.Append(ch);
                i++;
            }

            result.Append(ShiftPlain(plain.ToString(), rowOffset, columnOffset));
            return result.ToString();
        }

        private static string ShiftPlain(string text, int rowOffset, int columnOffset)
        {
            if (text.Length == 0)
            {
                return text;
            }

            return RefRegex.Replace(text, m =>
            {
                int col = CellRef.ColumnNumber(m.Groups[2].Value);
                int row;
                if (col == 0 || !int.TryParse(m.Groups[4].Value, out row) || row < 1 || row > CellRef.MaxRow)
                {
                    return m.Value;
                }

                bool absCol = m.Groups[1].Value.Length > 0;
                bool absRow = m.Groups[3].Value.Length > 0;
                int newCol = absCol ? col : col + columnOffset;
                int newRow = absRow ? row : row + rowOffset;
                if (newCol < 1 || newCol > CellRef.MaxColumn || newRow < 1 || newRow > CellRef.MaxRow)
                {
                    return "#REF!";
                }

                return m.Groups[1].Value + CellRef.ColumnName(newCol) + m.Groups[3].Value
                       + newRow.ToString(CultureInfo.InvariantCulture);
            });
        }
    }
}
