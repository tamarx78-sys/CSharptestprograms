using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using System.Xml;
using System.Xml.Linq;

namespace ExcelEditTest.Xlsx
{
    /// <summary>
    /// Excel (Office Open XML / .xlsx) ファイルを、Excel 本体や外部ライブラリを使わずに
    /// .NET Framework 標準の ZIP / XML 機能だけで読み書きするクラス。
    ///
    /// 方針:
    ///  - パッケージ内の全パートをメモリに保持し、変更したパートだけを書き換えて保存する。
    ///    (書式・グラフ・マクロ等、このクラスが理解しない部分はそのまま残る)
    ///  - セルの書き換えは既存のシート XML を直接編集する。
    /// </summary>
    public sealed class XlsxDocument
    {
        private const string RelTypeSuffixOfficeDocument = "/officeDocument";
        private const string RelTypeSuffixWorksheet = "/worksheet";
        private const string RelTypeSuffixSharedStrings = "/sharedStrings";
        private const string RelTypeSuffixStyles = "/styles";
        private const string RelTypeSuffixCalcChain = "/calcChain";

        private static readonly XNamespace PkgRelNs = "http://schemas.openxmlformats.org/package/2006/relationships";
        private static readonly XNamespace ContentTypesNs = "http://schemas.openxmlformats.org/package/2006/content-types";
        private static readonly XNamespace XmlNs = XNamespace.Xml;

        /// <summary>Excel 組み込みの日付・時刻書式 ID (日本語ロケール分を含む)。</summary>
        private static readonly HashSet<int> BuiltInDateFormats = new HashSet<int>
        {
            14, 15, 16, 17, 18, 19, 20, 21, 22,
            27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
            45, 46, 47,
            50, 51, 52, 53, 54, 55, 56, 57, 58,
        };

        private readonly List<PartEntry> _parts = new List<PartEntry>();
        private readonly Dictionary<string, XDocument> _xmlCache =
            new Dictionary<string, XDocument>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _dirtyParts = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        private readonly List<SheetInfo> _sheets = new List<SheetInfo>();
        private readonly List<string> _sharedStrings = new List<string>();
        private readonly Dictionary<string, int> _sharedStringIndex = new Dictionary<string, int>(StringComparer.Ordinal);
        private readonly List<int> _cellXfNumFmtIds = new List<int>();
        private readonly Dictionary<int, string> _customNumFmts = new Dictionary<int, string>();

        private string _workbookPath;
        private string _sharedStringsPath;
        private bool _date1904;
        private bool _formulaRemoved;

        private XlsxDocument()
        {
        }

        /// <summary>開いている (または最後に保存した) ファイルのパス。</summary>
        public string FilePath { get; private set; }

        /// <summary>未保存の変更があれば true。</summary>
        public bool IsModified { get; private set; }

        /// <summary>ブック内のシート一覧 (ブックでの並び順)。</summary>
        public IList<SheetInfo> Sheets
        {
            get { return _sheets.AsReadOnly(); }
        }

        // ------------------------------------------------------------------
        // 読み込み
        // ------------------------------------------------------------------

        /// <summary>既存の .xlsx / .xlsm ファイルを開く。</summary>
        public static XlsxDocument Open(string path)
        {
            if (path == null)
            {
                throw new ArgumentNullException("path");
            }

            byte[] bytes;

            // Excel で開いていても読めるように共有モードを緩める
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete))
            using (var ms = new MemoryStream())
            {
                fs.CopyTo(ms);
                bytes = ms.ToArray();
            }

            if (bytes.Length >= 4 && bytes[0] == 0xD0 && bytes[1] == 0xCF && bytes[2] == 0x11 && bytes[3] == 0xE0)
            {
                throw new InvalidDataException(
                    "このファイルは OLE 複合ドキュメント形式です。\n" +
                    "旧形式 (.xls) またはパスワード保護された .xlsx は対応していません。");
            }

            if (bytes.Length < 4 || bytes[0] != (byte)'P' || bytes[1] != (byte)'K')
            {
                throw new InvalidDataException("ZIP 形式ではないため、Excel ブック (.xlsx) として開けません。");
            }

            var doc = new XlsxDocument();
            doc.LoadPackage(bytes);
            doc.LoadWorkbook();
            doc.FilePath = Path.GetFullPath(path);
            return doc;
        }

        private void LoadPackage(byte[] bytes)
        {
            using (var ms = new MemoryStream(bytes, false))
            using (var zip = new ZipArchive(ms, ZipArchiveMode.Read))
            {
                foreach (ZipArchiveEntry entry in zip.Entries)
                {
                    // ディレクトリエントリは除外
                    if (entry.FullName.EndsWith("/", StringComparison.Ordinal))
                    {
                        continue;
                    }

                    using (Stream s = entry.Open())
                    using (var buf = new MemoryStream())
                    {
                        s.CopyTo(buf);
                        _parts.Add(new PartEntry
                        {
                            EntryName = entry.FullName,
                            PartPath = NormalizePartPath(entry.FullName),
                            Data = buf.ToArray(),
                            LastWriteTime = entry.LastWriteTime,
                        });
                    }
                }
            }
        }

        private void LoadWorkbook()
        {
            // _rels/.rels から workbook.xml を探す
            Relationship wbRel = GetRelationships(string.Empty)
                .FirstOrDefault(r => r.Type.EndsWith(RelTypeSuffixOfficeDocument, StringComparison.Ordinal) && !r.External);
            if (wbRel == null)
            {
                throw new InvalidDataException("ブック本体 (workbook.xml) が見つかりません。");
            }

            _workbookPath = wbRel.TargetPath;
            XDocument wb = GetXml(_workbookPath);
            XNamespace ns = wb.Root.Name.Namespace;

            XElement wbPr = wb.Root.Element(ns + "workbookPr");
            if (wbPr != null)
            {
                string d1904 = (string)wbPr.Attribute("date1904");
                _date1904 = d1904 == "1" || string.Equals(d1904, "true", StringComparison.OrdinalIgnoreCase);
            }

            List<Relationship> wbRels = GetRelationships(_workbookPath);

            XElement sheetsEl = wb.Root.Element(ns + "sheets");
            if (sheetsEl != null)
            {
                foreach (XElement sheetEl in sheetsEl.Elements(ns + "sheet"))
                {
                    XAttribute idAttr = sheetEl.Attributes()
                        .FirstOrDefault(a => a.Name.LocalName == "id" && a.Name.Namespace != XNamespace.None);
                    string relId = idAttr != null ? idAttr.Value : null;
                    Relationship rel = wbRels.FirstOrDefault(r => r.Id == relId);
                    string state = (string)sheetEl.Attribute("state");

                    _sheets.Add(new SheetInfo
                    {
                        Name = (string)sheetEl.Attribute("name") ?? "(無名)",
                        PartPath = rel != null && !rel.External ? rel.TargetPath : null,
                        IsWorksheet = rel != null && !rel.External
                                      && rel.Type.EndsWith(RelTypeSuffixWorksheet, StringComparison.Ordinal)
                                      && FindPart(rel.TargetPath) != null,
                        IsHidden = state == "hidden" || state == "veryHidden",
                    });
                }
            }

            Relationship ssRel = wbRels.FirstOrDefault(
                r => r.Type.EndsWith(RelTypeSuffixSharedStrings, StringComparison.Ordinal) && !r.External);
            if (ssRel != null && FindPart(ssRel.TargetPath) != null)
            {
                _sharedStringsPath = ssRel.TargetPath;
                LoadSharedStrings();
            }

            Relationship stRel = wbRels.FirstOrDefault(
                r => r.Type.EndsWith(RelTypeSuffixStyles, StringComparison.Ordinal) && !r.External);
            if (stRel != null && FindPart(stRel.TargetPath) != null)
            {
                LoadStyles(stRel.TargetPath);
            }
        }

        private void LoadSharedStrings()
        {
            XDocument sst = GetXml(_sharedStringsPath);
            XNamespace ns = sst.Root.Name.Namespace;
            foreach (XElement si in sst.Root.Elements(ns + "si"))
            {
                string text = ReadRichText(si, ns);
                if (!_sharedStringIndex.ContainsKey(text))
                {
                    _sharedStringIndex[text] = _sharedStrings.Count;
                }

                _sharedStrings.Add(text);
            }
        }

        private void LoadStyles(string stylesPath)
        {
            XDocument st = GetXml(stylesPath);
            XNamespace ns = st.Root.Name.Namespace;

            XElement numFmts = st.Root.Element(ns + "numFmts");
            if (numFmts != null)
            {
                foreach (XElement nf in numFmts.Elements(ns + "numFmt"))
                {
                    int id;
                    if (int.TryParse((string)nf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out id))
                    {
                        _customNumFmts[id] = (string)nf.Attribute("formatCode") ?? string.Empty;
                    }
                }
            }

            XElement cellXfs = st.Root.Element(ns + "cellXfs");
            if (cellXfs != null)
            {
                foreach (XElement xf in cellXfs.Elements(ns + "xf"))
                {
                    int id;
                    if (!int.TryParse((string)xf.Attribute("numFmtId"), NumberStyles.Integer, CultureInfo.InvariantCulture, out id))
                    {
                        id = 0;
                    }

                    _cellXfNumFmtIds.Add(id);
                }
            }
        }

        /// <summary>
        /// 共有文字列・インライン文字列の要素からテキストを取り出す。
        /// ふりがな (rPh) は含めない。
        /// </summary>
        private static string ReadRichText(XElement container, XNamespace ns)
        {
            var sb = new StringBuilder();
            foreach (XElement child in container.Elements())
            {
                if (child.Name == ns + "t")
                {
                    sb.Append(child.Value);
                }
                else if (child.Name == ns + "r")
                {
                    foreach (XElement t in child.Elements(ns + "t"))
                    {
                        sb.Append(t.Value);
                    }
                }
            }

            return DecodeEscapedChars(sb.ToString());
        }

        /// <summary>Excel 独自のエスケープ "_x000D_" 等を元の文字に戻す。</summary>
        private static string DecodeEscapedChars(string s)
        {
            if (s.IndexOf("_x", StringComparison.Ordinal) < 0)
            {
                return s;
            }

            var sb = new StringBuilder(s.Length);
            int i = 0;
            while (i < s.Length)
            {
                if (i + 6 < s.Length && s[i] == '_' && s[i + 1] == 'x' && s[i + 6] == '_')
                {
                    int code;
                    if (int.TryParse(s.Substring(i + 2, 4), NumberStyles.HexNumber, CultureInfo.InvariantCulture, out code))
                    {
                        sb.Append((char)code);
                        i += 7;
                        continue;
                    }
                }

                sb.Append(s[i]);
                i++;
            }

            return sb.ToString();
        }

        /// <summary>指定シートのセルを全て読み取る。</summary>
        public SheetContent ReadSheet(int sheetIndex)
        {
            SheetInfo info = GetSheet(sheetIndex);
            var content = new SheetContent();
            if (!info.IsWorksheet)
            {
                return content;
            }

            XDocument xml = GetXml(info.PartPath);
            XNamespace ns = xml.Root.Name.Namespace;
            XElement sheetData = xml.Root.Element(ns + "sheetData");
            if (sheetData == null)
            {
                return content;
            }

            // 共有数式の親 (si -> 親セル) を先に集める
            var sharedMasters = new Dictionary<string, Tuple<int, int, string>>();

            int lastRow = 0;
            var pending = new List<Tuple<CellData, XElement>>();
            foreach (XElement rowEl in sheetData.Elements(ns + "row"))
            {
                int rowNum;
                if (!TryGetIntAttr(rowEl, "r", out rowNum))
                {
                    rowNum = lastRow + 1;
                }

                lastRow = rowNum;
                int lastCol = 0;
                foreach (XElement c in rowEl.Elements(ns + "c"))
                {
                    int row = rowNum;
                    int col;
                    string r = (string)c.Attribute("r");
                    int parsedRow;
                    if (r == null || !CellRef.TryParse(r, out parsedRow, out col))
                    {
                        col = lastCol + 1;
                    }
                    else
                    {
                        row = parsedRow;
                    }

                    lastCol = col;

                    CellData cell = ReadCell(c, ns, row, col);
                    XElement f = c.Element(ns + "f");
                    if (f != null && (string)f.Attribute("t") == "shared" && f.Attribute("si") != null
                        && !string.IsNullOrEmpty(f.Value))
                    {
                        sharedMasters[(string)f.Attribute("si")] = Tuple.Create(row, col, f.Value);
                    }

                    if (cell.DisplayText.Length == 0 && cell.Formula == null && f == null)
                    {
                        // 書式だけのセルは表示対象外
                        continue;
                    }

                    pending.Add(Tuple.Create(cell, f));
                }
            }

            foreach (Tuple<CellData, XElement> p in pending)
            {
                CellData cell = p.Item1;
                XElement f = p.Item2;

                // 共有数式の子セルは親の数式をずらして復元する
                if (f != null && cell.Formula == null && (string)f.Attribute("t") == "shared")
                {
                    Tuple<int, int, string> master;
                    if (sharedMasters.TryGetValue((string)f.Attribute("si") ?? string.Empty, out master))
                    {
                        cell.Formula = FormulaShifter.Shift(master.Item3, cell.Row - master.Item1, cell.Column - master.Item2);
                        cell.EditText = "=" + cell.Formula;
                    }
                }

                content.Cells.Add(cell);
                content.MaxRow = Math.Max(content.MaxRow, cell.Row);
                content.MaxColumn = Math.Max(content.MaxColumn, cell.Column);
            }

            return content;
        }

        /// <summary>指定セル 1 つを読み取る。値が無ければ null。</summary>
        public CellData ReadCell(int sheetIndex, string reference)
        {
            int row, col;
            if (!CellRef.TryParse(reference, out row, out col))
            {
                throw new ArgumentException("セル番地が不正です: " + reference);
            }

            return ReadCell(sheetIndex, row, col);
        }

        /// <summary>行・列番号 (1 始まり) で指定セル 1 つを読み取る。値が無ければ null。</summary>
        public CellData ReadCell(int sheetIndex, int row, int col)
        {
            SheetInfo info = GetSheet(sheetIndex);
            if (!info.IsWorksheet)
            {
                return null;
            }

            XDocument xml = GetXml(info.PartPath);
            XNamespace ns = xml.Root.Name.Namespace;
            XElement sheetData = xml.Root.Element(ns + "sheetData");
            if (sheetData == null)
            {
                return null;
            }

            string reference = CellRef.ToRef(row, col);
            XElement c = sheetData.Elements(ns + "row").Elements(ns + "c")
                .FirstOrDefault(x => string.Equals((string)x.Attribute("r"), reference, StringComparison.OrdinalIgnoreCase));
            XElement f = c != null ? c.Element(ns + "f") : null;
            if (c == null || (f != null && string.IsNullOrEmpty(f.Value)))
            {
                // r 属性の無いセルや共有数式の子セルはシート全体の解析で求める
                return ReadSheet(sheetIndex).Cells.FirstOrDefault(x => x.Row == row && x.Column == col);
            }

            CellData cell = ReadCell(c, ns, row, col);
            return cell.DisplayText.Length == 0 && cell.Formula == null ? null : cell;
        }

        private CellData ReadCell(XElement c, XNamespace ns, int row, int col)
        {
            string type = (string)c.Attribute("t") ?? "n";
            XElement vEl = c.Element(ns + "v");
            string v = vEl != null ? vEl.Value : null;
            XElement fEl = c.Element(ns + "f");
            string formula = fEl != null && !string.IsNullOrEmpty(fEl.Value) ? fEl.Value : null;

            string display;
            string edit;
            switch (type)
            {
                case "s":
                    {
                        int idx;
                        display = v != null && int.TryParse(v, NumberStyles.Integer, CultureInfo.InvariantCulture, out idx)
                                  && idx >= 0 && idx < _sharedStrings.Count
                            ? _sharedStrings[idx]
                            : string.Empty;
                        edit = EscapeTextForEdit(display);
                        break;
                    }

                case "inlineStr":
                    {
                        XElement isEl = c.Element(ns + "is");
                        display = isEl != null ? ReadRichText(isEl, ns) : (v ?? string.Empty);
                        edit = EscapeTextForEdit(display);
                        break;
                    }

                case "str":
                    display = DecodeEscapedChars(v ?? string.Empty);
                    edit = EscapeTextForEdit(display);
                    break;

                case "b":
                    display = v == "1" ? "TRUE" : (v == null ? string.Empty : "FALSE");
                    edit = display;
                    break;

                case "e":
                case "d":
                    display = v ?? string.Empty;
                    edit = display;
                    break;

                default:
                    display = FormatNumber(v, GetStyleIndex(c));
                    edit = v ?? string.Empty;
                    double num;
                    if (v != null && double.TryParse(v, NumberStyles.Float, CultureInfo.InvariantCulture, out num))
                    {
                        edit = IsDateStyle(GetStyleIndex(c)) ? display : num.ToString("R", CultureInfo.CurrentCulture);
                    }

                    break;
            }

            if (formula != null)
            {
                edit = "=" + formula;
                if (string.IsNullOrEmpty(v) && c.Element(ns + "is") == null)
                {
                    // 未計算 (このプログラムで書き込んだ数式など) は数式をそのまま表示
                    display = edit;
                }
            }

            return new CellData
            {
                Row = row,
                Column = col,
                CellType = type,
                DisplayText = display,
                EditText = edit,
                Formula = formula,
            };
        }

        /// <summary>数値や "=" で始まる文字列は先頭に ' を付けて文字列として編集させる。</summary>
        private static string EscapeTextForEdit(string text)
        {
            double dummy;
            if (text.StartsWith("=", StringComparison.Ordinal) || text.StartsWith("'", StringComparison.Ordinal)
                || double.TryParse(text, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out dummy)
                || string.Equals(text, "TRUE", StringComparison.OrdinalIgnoreCase)
                || string.Equals(text, "FALSE", StringComparison.OrdinalIgnoreCase))
            {
                return "'" + text;
            }

            return text;
        }

        private static int GetStyleIndex(XElement c)
        {
            int s;
            return TryGetIntAttr(c, "s", out s) ? s : 0;
        }

        private int GetNumFmtId(int styleIndex)
        {
            return styleIndex >= 0 && styleIndex < _cellXfNumFmtIds.Count ? _cellXfNumFmtIds[styleIndex] : 0;
        }

        private bool IsDateStyle(int styleIndex)
        {
            int id = GetNumFmtId(styleIndex);
            if (BuiltInDateFormats.Contains(id))
            {
                return true;
            }

            string code;
            if (!_customNumFmts.TryGetValue(id, out code))
            {
                return false;
            }

            return IsDateFormatCode(code);
        }

        private static bool IsDateFormatCode(string code)
        {
            // "..." と [..] (色・条件・ロケール指定) と \x を除いてから日付記号を探す
            var sb = new StringBuilder();
            bool inQuote = false;
            bool inBracket = false;
            for (int i = 0; i < code.Length; i++)
            {
                char ch = code[i];
                if (inQuote)
                {
                    if (ch == '"')
                    {
                        inQuote = false;
                    }

                    continue;
                }

                if (inBracket)
                {
                    if (ch == ']')
                    {
                        inBracket = false;
                    }

                    continue;
                }

                if (ch == '"')
                {
                    inQuote = true;
                }
                else if (ch == '[')
                {
                    // [h] [mm] [ss] の経過時間書式は日付扱い
                    int close = code.IndexOf(']', i);
                    if (close > i)
                    {
                        string inner = code.Substring(i + 1, close - i - 1).ToLowerInvariant();
                        if (inner.Length > 0 && inner.All(x => x == 'h' || x == 'm' || x == 's'))
                        {
                            return true;
                        }
                    }

                    inBracket = true;
                }
                else if (ch == '\\' || ch == '_' || ch == '*')
                {
                    i++;
                }
                else
                {
                    sb.Append(char.ToLowerInvariant(ch));
                }
            }

            string s = sb.ToString();
            if (s.Contains("general") || s.Contains("e+") || s.Contains("e-"))
            {
                return false;
            }

            return s.IndexOfAny(new[] { 'y', 'd', 'h', 's', 'e', 'g' }) >= 0
                   || (s.Contains("m") && !s.Contains("0") && !s.Contains("#"));
        }

        private string FormatNumber(string raw, int styleIndex)
        {
            if (string.IsNullOrEmpty(raw))
            {
                return string.Empty;
            }

            double value;
            if (!double.TryParse(raw, NumberStyles.Float, CultureInfo.InvariantCulture, out value))
            {
                return raw;
            }

            if (IsDateStyle(styleIndex))
            {
                try
                {
                    DateTime dt = SerialToDateTime(value);
                    if (value < 1 && value >= 0)
                    {
                        return dt.ToString("HH:mm:ss", CultureInfo.InvariantCulture);
                    }

                    if (Math.Abs(value - Math.Floor(value)) < 1e-9)
                    {
                        return dt.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
                    }

                    return dt.ToString("yyyy/MM/dd HH:mm:ss", CultureInfo.InvariantCulture);
                }
                catch (ArgumentException)
                {
                    // 日付として範囲外ならそのまま数値表示
                }
            }

            int fmtId = GetNumFmtId(styleIndex);
            string code;
            _customNumFmts.TryGetValue(fmtId, out code);
            if (fmtId == 9 || fmtId == 10 || (code != null && code.TrimEnd().EndsWith("%", StringComparison.Ordinal)))
            {
                int decimals = fmtId == 10 ? 2 : 0;
                if (code != null)
                {
                    int dot = code.IndexOf('.');
                    int pct = code.IndexOf('%');
                    if (dot >= 0 && pct > dot)
                    {
                        decimals = code.Substring(dot + 1, pct - dot - 1).Count(ch => ch == '0');
                    }
                }

                return (value * 100).ToString("F" + decimals, CultureInfo.CurrentCulture) + "%";
            }

            return value.ToString("G15", CultureInfo.CurrentCulture);
        }

        private DateTime SerialToDateTime(double serial)
        {
            if (_date1904)
            {
                serial += 1462;
            }
            else if (serial < 60)
            {
                // 1900 年をうるう年と扱う Excel の仕様に合わせる
                serial += 1;
            }

            return DateTime.FromOADate(serial);
        }

        // ------------------------------------------------------------------
        // 書き換え
        // ------------------------------------------------------------------

        /// <summary>
        /// セルの値を書き換える。入力の解釈:
        ///  - 空文字      : 値と数式を消去 (書式は残す)
        ///  - "=..."      : 数式 (保存後 Excel で開いたときに再計算される)
        ///  - "'..."      : ' 以降を文字列として格納
        ///  - 数値        : 数値
        ///  - TRUE/FALSE  : 論理値
        ///  - それ以外    : 文字列
        /// </summary>
        public void SetCellValue(int sheetIndex, string reference, string input)
        {
            int row, col;
            if (!CellRef.TryParse(reference, out row, out col))
            {
                throw new ArgumentException("セル番地が不正です: " + reference);
            }

            SetCellValue(sheetIndex, row, col, input);
        }

        /// <summary>行・列番号 (1 始まり) でセルの値を書き換える。</summary>
        public void SetCellValue(int sheetIndex, int row, int col, string input)
        {
            if (row < 1 || row > CellRef.MaxRow || col < 1 || col > CellRef.MaxColumn)
            {
                throw new ArgumentOutOfRangeException("row", "セル位置が範囲外です。");
            }

            SheetInfo info = GetSheet(sheetIndex);
            if (!info.IsWorksheet)
            {
                throw new InvalidOperationException("シート「" + info.Name + "」はワークシートではないため編集できません。");
            }

            input = input ?? string.Empty;
            string reference = CellRef.ToRef(row, col);

            XDocument xml = GetXml(info.PartPath);
            XNamespace ns = xml.Root.Name.Namespace;
            XElement sheetData = xml.Root.Element(ns + "sheetData");
            if (sheetData == null)
            {
                throw new InvalidDataException("シート XML に sheetData がありません。");
            }

            EnsureReferences(sheetData, ns);
            CheckArrayFormula(sheetData, ns, row, col);

            XElement rowEl = GetOrCreateRow(sheetData, ns, row);
            XElement cell = GetOrCreateCell(rowEl, ns, row, col, reference);

            RemoveCellContent(sheetData, ns, cell, row, col);

            if (input.Length == 0)
            {
                // 書式も無いならセル要素自体を削除
                if (cell.Attribute("s") == null)
                {
                    cell.Remove();
                }
            }
            else if (input.Length > 1 && input[0] == '=')
            {
                // 数式。キャッシュ値は持たせず、開いたときに再計算させる
                InsertCellChild(cell, ns, new XElement(ns + "f", input.Substring(1)));
            }
            else if (input[0] == '\'')
            {
                SetStringValue(cell, ns, input.Substring(1));
            }
            else
            {
                double number;
                if (double.TryParse(input, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out number)
                    && !double.IsNaN(number) && !double.IsInfinity(number))
                {
                    InsertCellChild(cell, ns, new XElement(ns + "v", number.ToString("R", CultureInfo.InvariantCulture)));
                }
                else if (string.Equals(input, "TRUE", StringComparison.OrdinalIgnoreCase)
                         || string.Equals(input, "FALSE", StringComparison.OrdinalIgnoreCase))
                {
                    cell.SetAttributeValue("t", "b");
                    InsertCellChild(cell, ns,
                        new XElement(ns + "v", string.Equals(input, "TRUE", StringComparison.OrdinalIgnoreCase) ? "1" : "0"));
                }
                else
                {
                    SetStringValue(cell, ns, input);
                }
            }

            // 行のスパン情報は最適化用の任意属性なので、ずれないよう削除する
            rowEl.SetAttributeValue("spans", null);
            if (!rowEl.HasElements && !rowEl.HasAttributesOtherThan("r"))
            {
                rowEl.Remove();
            }

            UpdateDimension(xml.Root, ns, row, col);
            MarkDirty(info.PartPath);
            RequestFullCalcOnLoad();
            IsModified = true;
        }

        /// <summary>r 属性が省略された行・セルに番地を付与する (挿入位置の判定に必要)。</summary>
        private static void EnsureReferences(XElement sheetData, XNamespace ns)
        {
            int lastRow = 0;
            foreach (XElement rowEl in sheetData.Elements(ns + "row"))
            {
                int r;
                if (!TryGetIntAttr(rowEl, "r", out r))
                {
                    r = lastRow + 1;
                    rowEl.SetAttributeValue("r", r.ToString(CultureInfo.InvariantCulture));
                }

                lastRow = r;
                int lastCol = 0;
                foreach (XElement c in rowEl.Elements(ns + "c"))
                {
                    int cr, cc;
                    string refText = (string)c.Attribute("r");
                    if (refText == null || !CellRef.TryParse(refText, out cr, out cc))
                    {
                        cc = lastCol + 1;
                        c.SetAttributeValue("r", CellRef.ToRef(r, cc));
                    }

                    lastCol = cc;
                }
            }
        }

        /// <summary>配列数式の範囲内 (先頭以外) のセルは Excel 同様に変更不可とする。</summary>
        private static void CheckArrayFormula(XElement sheetData, XNamespace ns, int row, int col)
        {
            foreach (XElement f in sheetData.Descendants(ns + "f"))
            {
                string t = (string)f.Attribute("t");
                if (t != "array" && t != "dataTable")
                {
                    continue;
                }

                int r1, c1, r2, c2;
                if (!CellRef.TryParseRange((string)f.Attribute("ref"), out r1, out c1, out r2, out c2))
                {
                    continue;
                }

                if (row < r1 || row > r2 || col < c1 || col > c2)
                {
                    continue;
                }

                int mr, mc;
                XElement owner = f.Parent;
                if (owner != null && CellRef.TryParse((string)owner.Attribute("r"), out mr, out mc) && mr == row && mc == col)
                {
                    continue; // 配列数式の先頭セル自体は書き換え可
                }

                throw new InvalidOperationException(
                    "セル " + CellRef.ToRef(row, col) + " は配列数式 (" + (string)f.Attribute("ref") + ") の一部のため変更できません。");
            }
        }

        private static XElement GetOrCreateRow(XElement sheetData, XNamespace ns, int row)
        {
            XElement before = null;
            foreach (XElement rowEl in sheetData.Elements(ns + "row"))
            {
                int r;
                TryGetIntAttr(rowEl, "r", out r);
                if (r == row)
                {
                    return rowEl;
                }

                if (r > row)
                {
                    before = rowEl;
                    break;
                }
            }

            var newRow = new XElement(ns + "row", new XAttribute("r", row.ToString(CultureInfo.InvariantCulture)));
            if (before != null)
            {
                before.AddBeforeSelf(newRow);
            }
            else
            {
                sheetData.Add(newRow);
            }

            return newRow;
        }

        private static XElement GetOrCreateCell(XElement rowEl, XNamespace ns, int row, int col, string reference)
        {
            XElement before = null;
            foreach (XElement c in rowEl.Elements(ns + "c"))
            {
                int cr, cc;
                CellRef.TryParse((string)c.Attribute("r"), out cr, out cc);
                if (cc == col)
                {
                    return c;
                }

                if (cc > col)
                {
                    before = c;
                    break;
                }
            }

            var cell = new XElement(ns + "c", new XAttribute("r", reference));

            // 行に既定の書式があれば引き継ぐ
            if ((string)rowEl.Attribute("customFormat") == "1" && rowEl.Attribute("s") != null)
            {
                cell.SetAttributeValue("s", (string)rowEl.Attribute("s"));
            }

            if (before != null)
            {
                before.AddBeforeSelf(cell);
            }
            else
            {
                XElement ext = rowEl.Element(ns + "extLst");
                if (ext != null)
                {
                    ext.AddBeforeSelf(cell);
                }
                else
                {
                    rowEl.Add(cell);
                }
            }

            return cell;
        }

        /// <summary>セルの値・数式を取り除く。共有数式の親だった場合は子セルに数式を引き継ぐ。</summary>
        private void RemoveCellContent(XElement sheetData, XNamespace ns, XElement cell, int row, int col)
        {
            XElement f = cell.Element(ns + "f");
            if (f != null)
            {
                _formulaRemoved = true;
                if ((string)f.Attribute("t") == "shared" && f.Attribute("ref") != null && !string.IsNullOrEmpty(f.Value))
                {
                    PromoteSharedFormula(sheetData, ns, cell, f, row, col);
                }

                f.Remove();
            }

            XElement v = cell.Element(ns + "v");
            if (v != null)
            {
                v.Remove();
            }

            XElement isEl = cell.Element(ns + "is");
            if (isEl != null)
            {
                isEl.Remove();
            }

            cell.SetAttributeValue("t", null);
            cell.SetAttributeValue("vm", null);
            cell.SetAttributeValue("cm", null);
        }

        /// <summary>
        /// 共有数式の親セルを書き換える前に、同じ共有数式を参照している子セルを
        /// それぞれ独立した通常の数式に展開する。
        /// </summary>
        private static void PromoteSharedFormula(XElement sheetData, XNamespace ns, XElement masterCell, XElement masterF, int row, int col)
        {
            string si = (string)masterF.Attribute("si");
            List<XElement> children = sheetData.Descendants(ns + "f")
                .Where(x => x != masterF && (string)x.Attribute("t") == "shared" && (string)x.Attribute("si") == si)
                .ToList();
            foreach (XElement child in children)
            {
                int nr, nc;
                if (child.Parent == null || !CellRef.TryParse((string)child.Parent.Attribute("r"), out nr, out nc))
                {
                    continue;
                }

                child.ReplaceWith(new XElement(ns + "f", FormulaShifter.Shift(masterF.Value, nr - row, nc - col)));
            }
        }

        private static void InsertCellChild(XElement cell, XNamespace ns, XElement child)
        {
            // スキーマ上の順序: f, v, is, extLst
            XElement ext = cell.Element(ns + "extLst");
            if (ext != null)
            {
                ext.AddBeforeSelf(child);
            }
            else
            {
                cell.Add(child);
            }
        }

        private void SetStringValue(XElement cell, XNamespace ns, string text)
        {
            if (_sharedStringsPath != null)
            {
                int idx = AddSharedString(text);
                cell.SetAttributeValue("t", "s");
                InsertCellChild(cell, ns, new XElement(ns + "v", idx.ToString(CultureInfo.InvariantCulture)));
            }
            else
            {
                // 共有文字列テーブルが無いブックはインライン文字列で格納
                cell.SetAttributeValue("t", "inlineStr");
                InsertCellChild(cell, ns, new XElement(ns + "is", CreateTextElement(ns, text)));
            }
        }

        private static XElement CreateTextElement(XNamespace ns, string text)
        {
            var t = new XElement(ns + "t", EncodeXmlUnsafeChars(text));
            if (text.Length > 0 && (char.IsWhiteSpace(text[0]) || char.IsWhiteSpace(text[text.Length - 1]) || text.Contains("\n")))
            {
                t.SetAttributeValue(XmlNs + "space", "preserve");
            }

            return t;
        }

        /// <summary>XML に書けない制御文字を Excel 方式 (_xHHHH_) でエスケープする。</summary>
        private static string EncodeXmlUnsafeChars(string s)
        {
            var sb = new StringBuilder(s.Length);
            foreach (char ch in s)
            {
                if ((ch < 0x20 && ch != '\t' && ch != '\n' && ch != '\r') || ch == 0xFFFE || ch == 0xFFFF)
                {
                    sb.Append("_x").Append(((int)ch).ToString("X4", CultureInfo.InvariantCulture)).Append('_');
                }
                else
                {
                    sb.Append(ch);
                }
            }

            return sb.ToString();
        }

        private int AddSharedString(string text)
        {
            int idx;
            if (_sharedStringIndex.TryGetValue(text, out idx))
            {
                IncrementSharedStringCount(false);
                return idx;
            }

            XDocument sst = GetXml(_sharedStringsPath);
            XNamespace ns = sst.Root.Name.Namespace;
            sst.Root.Add(new XElement(ns + "si", CreateTextElement(ns, text)));

            idx = _sharedStrings.Count;
            _sharedStrings.Add(text);
            _sharedStringIndex[text] = idx;
            IncrementSharedStringCount(true);
            return idx;
        }

        private void IncrementSharedStringCount(bool unique)
        {
            XDocument sst = GetXml(_sharedStringsPath);
            XElement root = sst.Root;
            int count;
            if (TryGetIntAttr(root, "count", out count))
            {
                root.SetAttributeValue("count", (count + 1).ToString(CultureInfo.InvariantCulture));
            }

            if (unique && root.Attribute("uniqueCount") != null)
            {
                root.SetAttributeValue("uniqueCount", _sharedStrings.Count.ToString(CultureInfo.InvariantCulture));
            }

            MarkDirty(_sharedStringsPath);
        }

        private static void UpdateDimension(XElement root, XNamespace ns, int row, int col)
        {
            XElement dim = root.Element(ns + "dimension");
            if (dim == null)
            {
                return;
            }

            int r1, c1, r2, c2;
            if (!CellRef.TryParseRange((string)dim.Attribute("ref"), out r1, out c1, out r2, out c2))
            {
                return;
            }

            int nr1 = Math.Min(r1, row), nc1 = Math.Min(c1, col), nr2 = Math.Max(r2, row), nc2 = Math.Max(c2, col);
            if (nr1 == r1 && nc1 == c1 && nr2 == r2 && nc2 == c2)
            {
                return;
            }

            string newRef = nr1 == nr2 && nc1 == nc2
                ? CellRef.ToRef(nr1, nc1)
                : CellRef.ToRef(nr1, nc1) + ":" + CellRef.ToRef(nr2, nc2);
            dim.SetAttributeValue("ref", newRef);
        }

        /// <summary>Excel で開いたときに全数式を再計算させる (calcPr fullCalcOnLoad="1")。</summary>
        private void RequestFullCalcOnLoad()
        {
            XDocument wb = GetXml(_workbookPath);
            XNamespace ns = wb.Root.Name.Namespace;
            XElement calcPr = wb.Root.Element(ns + "calcPr");
            if (calcPr == null)
            {
                calcPr = new XElement(ns + "calcPr");

                // スキーマ順: ... sheets, functionGroups, externalReferences, definedNames, calcPr ...
                string[] predecessors = { "definedNames", "externalReferences", "functionGroups", "sheets" };
                XElement anchor = null;
                foreach (string name in predecessors)
                {
                    anchor = wb.Root.Element(ns + name);
                    if (anchor != null)
                    {
                        break;
                    }
                }

                if (anchor != null)
                {
                    anchor.AddAfterSelf(calcPr);
                }
                else
                {
                    wb.Root.Add(calcPr);
                }
            }

            if ((string)calcPr.Attribute("fullCalcOnLoad") != "1")
            {
                calcPr.SetAttributeValue("fullCalcOnLoad", "1");
                MarkDirty(_workbookPath);
            }
        }

        /// <summary>数式を消した場合、calcChain.xml の不整合で Excel が修復を求めないよう削除する。</summary>
        private void RemoveCalcChain()
        {
            string wbRelsPath = GetRelsPath(_workbookPath);
            XDocument rels = FindPart(wbRelsPath) != null ? GetXml(wbRelsPath) : null;
            if (rels == null)
            {
                return;
            }

            List<XElement> calcRels = rels.Root.Elements(PkgRelNs + "Relationship")
                .Where(r => ((string)r.Attribute("Type") ?? string.Empty).EndsWith(RelTypeSuffixCalcChain, StringComparison.Ordinal))
                .ToList();
            foreach (XElement rel in calcRels)
            {
                string target = ResolveTarget(_workbookPath, (string)rel.Attribute("Target"));
                rel.Remove();
                MarkDirty(wbRelsPath);

                PartEntry part = FindPart(target);
                if (part != null)
                {
                    _parts.Remove(part);
                    _xmlCache.Remove(target);
                    _dirtyParts.Remove(target);
                }

                PartEntry ctPart = FindPart("[Content_Types].xml");
                if (ctPart != null)
                {
                    XDocument ct = GetXml(ctPart.PartPath);
                    List<XElement> overrides = ct.Root.Elements(ContentTypesNs + "Override")
                        .Where(o => string.Equals(NormalizePartPath((string)o.Attribute("PartName") ?? string.Empty), target,
                            StringComparison.OrdinalIgnoreCase))
                        .ToList();
                    foreach (XElement o in overrides)
                    {
                        o.Remove();
                        MarkDirty(ctPart.PartPath);
                    }
                }
            }
        }

        // ------------------------------------------------------------------
        // 保存
        // ------------------------------------------------------------------

        /// <summary>開いたファイルに上書き保存する。</summary>
        public void Save()
        {
            SaveAs(FilePath);
        }

        /// <summary>
        /// 指定パスに保存する。一時ファイルに書き出してから置き換えるので、
        /// 書き込み途中で失敗しても元ファイルは壊れない。
        /// </summary>
        public void SaveAs(string path)
        {
            if (path == null)
            {
                throw new ArgumentNullException("path");
            }

            string fullPath = Path.GetFullPath(path);
            string dir = Path.GetDirectoryName(fullPath);
            string tempPath = Path.Combine(dir ?? ".", "~$" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp");
            try
            {
                using (var fs = new FileStream(tempPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    WritePackage(fs);
                }

                File.Copy(tempPath, fullPath, true);
            }
            finally
            {
                try
                {
                    if (File.Exists(tempPath))
                    {
                        File.Delete(tempPath);
                    }
                }
                catch (IOException)
                {
                    // 一時ファイルの削除失敗は無視
                }
                catch (UnauthorizedAccessException)
                {
                    // 同上
                }
            }

            FilePath = fullPath;
            IsModified = false;
        }

        /// <summary>
        /// 現在の内容を xlsx (ZIP) としてストリームに書き出す。ストリームは閉じない。
        /// ファイルパスや未保存フラグは変更しない (保存先の検証用にも使う)。
        /// </summary>
        public void WritePackage(Stream output)
        {
            if (output == null)
            {
                throw new ArgumentNullException("output");
            }

            FlushChanges();
            using (var zip = new ZipArchive(output, ZipArchiveMode.Create, true))
            {
                foreach (PartEntry part in _parts)
                {
                    ZipArchiveEntry entry = zip.CreateEntry(part.EntryName, CompressionLevel.Optimal);
                    if (part.LastWriteTime.Year >= 1980 && part.LastWriteTime.Year <= 2107)
                    {
                        entry.LastWriteTime = part.LastWriteTime;
                    }

                    using (Stream s = entry.Open())
                    {
                        s.Write(part.Data, 0, part.Data.Length);
                    }
                }
            }
        }

        /// <summary>現在の内容を xlsx (ZIP) のバイト列として作る。</summary>
        public byte[] BuildPackage()
        {
            using (var ms = new MemoryStream())
            {
                WritePackage(ms);
                return ms.ToArray();
            }
        }

        /// <summary>編集中の XML をパートのバイト列に反映する。</summary>
        private void FlushChanges()
        {
            if (_formulaRemoved)
            {
                RemoveCalcChain();
                _formulaRemoved = false;
            }

            foreach (string dirty in _dirtyParts.ToList())
            {
                PartEntry part = FindPart(dirty);
                XDocument xml;
                if (part != null && _xmlCache.TryGetValue(dirty, out xml))
                {
                    part.Data = SerializeXml(xml);
                }
            }

            _dirtyParts.Clear();
        }

        private static byte[] SerializeXml(XDocument xml)
        {
            var settings = new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                Indent = false,
                NewLineHandling = NewLineHandling.Entitize,
                OmitXmlDeclaration = false,
            };

            using (var ms = new MemoryStream())
            {
                using (XmlWriter w = XmlWriter.Create(ms, settings))
                {
                    xml.Save(w);
                }

                return ms.ToArray();
            }
        }

        // ------------------------------------------------------------------
        // パッケージ (OPC) ヘルパー
        // ------------------------------------------------------------------

        private SheetInfo GetSheet(int sheetIndex)
        {
            if (sheetIndex < 0 || sheetIndex >= _sheets.Count)
            {
                throw new ArgumentOutOfRangeException("sheetIndex");
            }

            return _sheets[sheetIndex];
        }

        private void MarkDirty(string partPath)
        {
            _dirtyParts.Add(partPath);
        }

        private PartEntry FindPart(string partPath)
        {
            if (partPath == null)
            {
                return null;
            }

            string norm = NormalizePartPath(partPath);
            return _parts.FirstOrDefault(p => string.Equals(p.PartPath, norm, StringComparison.OrdinalIgnoreCase));
        }

        private XDocument GetXml(string partPath)
        {
            string norm = NormalizePartPath(partPath);
            XDocument xml;
            if (_xmlCache.TryGetValue(norm, out xml))
            {
                return xml;
            }

            PartEntry part = FindPart(norm);
            if (part == null)
            {
                throw new InvalidDataException("パッケージ内にパートがありません: " + norm);
            }

            using (var ms = new MemoryStream(part.Data, false))
            {
                var readerSettings = new XmlReaderSettings { DtdProcessing = DtdProcessing.Prohibit, XmlResolver = null };
                using (XmlReader reader = XmlReader.Create(ms, readerSettings))
                {
                    xml = XDocument.Load(reader, LoadOptions.PreserveWhitespace);
                }
            }

            _xmlCache[norm] = xml;
            return xml;
        }

        private List<Relationship> GetRelationships(string sourcePartPath)
        {
            var list = new List<Relationship>();
            string relsPath = GetRelsPath(sourcePartPath);
            if (FindPart(relsPath) == null)
            {
                return list;
            }

            XDocument rels = GetXml(relsPath);
            foreach (XElement r in rels.Root.Elements(PkgRelNs + "Relationship"))
            {
                bool external = string.Equals((string)r.Attribute("TargetMode"), "External", StringComparison.OrdinalIgnoreCase);
                string target = (string)r.Attribute("Target") ?? string.Empty;
                list.Add(new Relationship
                {
                    Id = (string)r.Attribute("Id"),
                    Type = (string)r.Attribute("Type") ?? string.Empty,
                    External = external,
                    TargetPath = external ? target : ResolveTarget(sourcePartPath, target),
                });
            }

            return list;
        }

        private static string GetRelsPath(string partPath)
        {
            if (string.IsNullOrEmpty(partPath))
            {
                return "_rels/.rels";
            }

            int slash = partPath.LastIndexOf('/');
            string dir = slash >= 0 ? partPath.Substring(0, slash + 1) : string.Empty;
            string name = slash >= 0 ? partPath.Substring(slash + 1) : partPath;
            return dir + "_rels/" + name + ".rels";
        }

        private static string ResolveTarget(string sourcePartPath, string target)
        {
            target = Uri.UnescapeDataString(target ?? string.Empty).Replace('\\', '/');
            if (target.StartsWith("/", StringComparison.Ordinal))
            {
                return NormalizePartPath(target);
            }

            int slash = string.IsNullOrEmpty(sourcePartPath) ? -1 : sourcePartPath.LastIndexOf('/');
            string baseDir = slash >= 0 ? sourcePartPath.Substring(0, slash + 1) : string.Empty;
            return NormalizePartPath(baseDir + target);
        }

        private static string NormalizePartPath(string path)
        {
            string[] segments = path.Replace('\\', '/').Split(new[] { '/' }, StringSplitOptions.RemoveEmptyEntries);
            var stack = new List<string>();
            foreach (string seg in segments)
            {
                if (seg == ".")
                {
                    continue;
                }

                if (seg == "..")
                {
                    if (stack.Count > 0)
                    {
                        stack.RemoveAt(stack.Count - 1);
                    }

                    continue;
                }

                stack.Add(seg);
            }

            return string.Join("/", stack);
        }

        private static bool TryGetIntAttr(XElement el, string name, out int value)
        {
            return int.TryParse((string)el.Attribute(name), NumberStyles.Integer, CultureInfo.InvariantCulture, out value);
        }

        private sealed class PartEntry
        {
            public string EntryName { get; set; }

            public string PartPath { get; set; }

            public byte[] Data { get; set; }

            public DateTimeOffset LastWriteTime { get; set; }
        }

        private sealed class Relationship
        {
            public string Id { get; set; }

            public string Type { get; set; }

            public string TargetPath { get; set; }

            public bool External { get; set; }
        }
    }

    internal static class XElementExtensions
    {
        public static bool HasAttributesOtherThan(this XElement el, string name)
        {
            return el.Attributes().Any(a => a.Name.LocalName != name || a.Name.Namespace != XNamespace.None);
        }
    }
}
