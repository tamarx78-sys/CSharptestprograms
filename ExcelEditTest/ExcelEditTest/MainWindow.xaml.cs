using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.IO;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Threading;
using ExcelEditTest.Xlsx;
using Microsoft.Win32;

namespace ExcelEditTest
{
    /// <summary>
    /// メイン画面。xlsx を開いてスプレッドシート表示し、セルを書き換えて保存する。
    /// </summary>
    public partial class MainWindow : Window
    {
        /// <summary>DataTable 内で行番号を保持する非表示列。</summary>
        private const string RowNumberColumn = "__row";

        private const int MinVisibleRows = 100;
        private const int MinVisibleColumns = 26;
        private const int ExtraRows = 20;
        private const int ExtraColumns = 5;

        private readonly Dictionary<long, CellData> _cells = new Dictionary<long, CellData>();

        private XlsxDocument _doc;
        private int _sheetIndex = -1;
        private DataTable _table;
        private string _editOriginalText;
        private bool _suppressSheetChange;

        public MainWindow()
        {
            InitializeComponent();
            UpdateTitle();

            // コマンドライン引数でファイルを渡された場合は開く
            string[] args = Environment.GetCommandLineArgs();
            if (args.Length > 1 && File.Exists(args[1]))
            {
                Loaded += (s, e) => OpenFile(args[1]);
            }
        }

        // ------------------------------------------------------------------
        // ファイル操作
        // ------------------------------------------------------------------

        private void Open_Executed(object sender, ExecutedRoutedEventArgs e)
        {
            if (!ConfirmDiscardChanges())
            {
                return;
            }

            var dlg = new OpenFileDialog
            {
                Title = "Excel ファイルを開く",
                Filter = "Excel ブック (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|すべてのファイル (*.*)|*.*",
            };
            if (dlg.ShowDialog(this) == true)
            {
                OpenFile(dlg.FileName);
            }
        }

        private void OpenFile(string path)
        {
            XlsxDocument doc;
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                doc = XlsxDocument.Open(path);
            }
            catch (Exception ex)
            {
                Mouse.OverrideCursor = null;
                ShowError("ファイルを開けませんでした。", ex);
                return;
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }

            _doc = doc;
            _suppressSheetChange = true;
            try
            {
                SheetCombo.ItemsSource = new List<SheetInfo>(_doc.Sheets);
                int first = 0;
                for (int i = 0; i < _doc.Sheets.Count; i++)
                {
                    if (_doc.Sheets[i].IsWorksheet && !_doc.Sheets[i].IsHidden)
                    {
                        first = i;
                        break;
                    }
                }

                SheetCombo.SelectedIndex = _doc.Sheets.Count > 0 ? first : -1;
            }
            finally
            {
                _suppressSheetChange = false;
            }

            if (_doc.Sheets.Count > 0)
            {
                LoadSheet(SheetCombo.SelectedIndex);
            }
            else
            {
                SheetGrid.ItemsSource = null;
            }

            StatusText.Text = "開きました: " + _doc.FilePath;
            UpdateTitle();
            CommandManager.InvalidateRequerySuggested();
        }

        private void Save_Executed(object sender, ExecutedRoutedEventArgs e)
        {
            SaveTo(null);
        }

        private void SaveAs_Executed(object sender, ExecutedRoutedEventArgs e)
        {
            if (_doc == null)
            {
                return;
            }

            // 拡張子を変えると Content-Type が合わなくなるため元と同じ形式に限定
            string ext = Path.GetExtension(_doc.FilePath).ToLowerInvariant();
            if (ext != ".xlsm")
            {
                ext = ".xlsx";
            }

            var dlg = new SaveFileDialog
            {
                Title = "名前を付けて保存",
                Filter = ext == ".xlsm" ? "Excel マクロ有効ブック (*.xlsm)|*.xlsm" : "Excel ブック (*.xlsx)|*.xlsx",
                DefaultExt = ext,
                AddExtension = true,
                InitialDirectory = Path.GetDirectoryName(_doc.FilePath),
                FileName = Path.GetFileNameWithoutExtension(_doc.FilePath) + "_edited" + ext,
                OverwritePrompt = true,
            };
            if (dlg.ShowDialog(this) == true)
            {
                SaveTo(dlg.FileName);
            }
        }

        private void PathTest_Click(object sender, RoutedEventArgs e)
        {
            if (_doc == null)
            {
                MessageBox.Show(this, "先にテストに使う Excel ファイルを開いてください。", "情報",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            SheetGrid.CommitEdit(DataGridEditingUnit.Row, true);
            var window = new PathTestWindow(_doc) { Owner = this };
            window.ShowDialog();
        }

        private bool SaveTo(string path)
        {
            if (_doc == null)
            {
                return false;
            }

            SheetGrid.CommitEdit(DataGridEditingUnit.Row, true);
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                if (path == null)
                {
                    _doc.Save();
                }
                else
                {
                    _doc.SaveAs(path);
                }
            }
            catch (IOException ex)
            {
                Mouse.OverrideCursor = null;
                ShowError("保存できませんでした。\nファイルが Excel など他のアプリで開かれていないか確認してください。", ex);
                return false;
            }
            catch (Exception ex)
            {
                Mouse.OverrideCursor = null;
                ShowError("保存できませんでした。", ex);
                return false;
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }

            StatusText.Text = "保存しました: " + _doc.FilePath + " (" + DateTime.Now.ToString("HH:mm:ss") + ")";
            UpdateTitle();
            return true;
        }

        private void DocumentLoaded_CanExecute(object sender, CanExecuteRoutedEventArgs e)
        {
            e.CanExecute = _doc != null;
        }

        private void Window_Closing(object sender, CancelEventArgs e)
        {
            if (!ConfirmDiscardChanges())
            {
                e.Cancel = true;
            }
        }

        /// <summary>未保存の変更があれば保存するか確認する。続行してよければ true。</summary>
        private bool ConfirmDiscardChanges()
        {
            SheetGrid.CommitEdit(DataGridEditingUnit.Row, true);
            if (_doc == null || !_doc.IsModified)
            {
                return true;
            }

            MessageBoxResult r = MessageBox.Show(
                this,
                "「" + Path.GetFileName(_doc.FilePath) + "」への変更を保存しますか?",
                "確認",
                MessageBoxButton.YesNoCancel,
                MessageBoxImage.Question);
            if (r == MessageBoxResult.Cancel)
            {
                return false;
            }

            return r == MessageBoxResult.No || SaveTo(null);
        }

        // ------------------------------------------------------------------
        // シート表示
        // ------------------------------------------------------------------

        private void SheetCombo_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressSheetChange || _doc == null || SheetCombo.SelectedIndex < 0)
            {
                return;
            }

            SheetGrid.CommitEdit(DataGridEditingUnit.Row, true);
            LoadSheet(SheetCombo.SelectedIndex);
        }

        private void LoadSheet(int sheetIndex)
        {
            SheetContent content;
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                content = _doc.ReadSheet(sheetIndex);
            }
            catch (Exception ex)
            {
                Mouse.OverrideCursor = null;
                ShowError("シートを読み込めませんでした。", ex);
                return;
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }

            _sheetIndex = sheetIndex;
            _cells.Clear();

            int rowCount = Math.Min(Math.Max(content.MaxRow + ExtraRows, MinVisibleRows), CellRef.MaxRow);
            int colCount = Math.Min(Math.Max(content.MaxColumn + ExtraColumns, MinVisibleColumns), CellRef.MaxColumn);

            var table = new DataTable();
            table.Columns.Add(RowNumberColumn, typeof(int));
            for (int c = 1; c <= colCount; c++)
            {
                table.Columns.Add(CellRef.ColumnName(c), typeof(string));
            }

            table.BeginLoadData();
            for (int r = 1; r <= rowCount; r++)
            {
                DataRow dr = table.NewRow();
                dr[0] = r;
                table.Rows.Add(dr);
            }

            foreach (CellData cell in content.Cells)
            {
                _cells[CellKey(cell.Row, cell.Column)] = cell;
                table.Rows[cell.Row - 1][cell.Column] = cell.DisplayText;
            }

            table.EndLoadData();
            table.AcceptChanges();

            _table = table;
            SheetGrid.ItemsSource = null;
            SheetGrid.ItemsSource = table.DefaultView;
            SheetGrid.IsReadOnly = !_doc.Sheets[sheetIndex].IsWorksheet;

            StatusText.Text = string.Format(
                "シート「{0}」: 値のあるセル {1} 個 / 使用範囲 {2}",
                _doc.Sheets[sheetIndex].Name,
                content.Cells.Count,
                content.MaxRow > 0 ? "A1:" + CellRef.ToRef(content.MaxRow, content.MaxColumn) : "なし");
            CellInfoText.Text = string.Empty;
        }

        private void SheetGrid_AutoGeneratingColumn(object sender, DataGridAutoGeneratingColumnEventArgs e)
        {
            if (e.PropertyName == RowNumberColumn)
            {
                e.Cancel = true;
                return;
            }

            e.Column.Width = new DataGridLength(90);
            e.Column.CanUserSort = false;
        }

        private void SheetGrid_LoadingRow(object sender, DataGridRowEventArgs e)
        {
            var view = e.Row.Item as DataRowView;
            e.Row.Header = view != null ? Convert.ToString(view[RowNumberColumn]) : string.Empty;
        }

        // ------------------------------------------------------------------
        // グリッド上での編集
        // ------------------------------------------------------------------

        private void SheetGrid_PreparingCellForEdit(object sender, DataGridPreparingCellForEditEventArgs e)
        {
            int row, col;
            if (!TryGetPosition(e.Column, e.Row.Item, out row, out col))
            {
                return;
            }

            CellData cell;
            _cells.TryGetValue(CellKey(row, col), out cell);
            _editOriginalText = cell != null ? cell.EditText : string.Empty;

            // F2 / ダブルクリック時は表示値ではなく数式・生の値を編集させる。
            // 文字入力で編集が始まった場合は、入力された文字をそのまま使う。
            var textBox = e.EditingElement as TextBox;
            if (textBox != null && !(e.EditingEventArgs is TextCompositionEventArgs))
            {
                textBox.Text = _editOriginalText;
                textBox.CaretIndex = textBox.Text.Length;
            }
        }

        private void SheetGrid_CellEditEnding(object sender, DataGridCellEditEndingEventArgs e)
        {
            if (e.EditAction != DataGridEditAction.Commit || _doc == null)
            {
                return;
            }

            int row, col;
            var textBox = e.EditingElement as TextBox;
            if (textBox == null || !TryGetPosition(e.Column, e.Row.Item, out row, out col))
            {
                return;
            }

            string newText = textBox.Text;
            if (newText == (_editOriginalText ?? string.Empty))
            {
                // 変更なし: 表示値に戻す
                Dispatcher.BeginInvoke(new Action(() => RefreshCell(row, col)), DispatcherPriority.Background);
                return;
            }

            try
            {
                _doc.SetCellValue(_sheetIndex, row, col, newText);
            }
            catch (Exception ex)
            {
                e.Cancel = true;
                ShowError("セルを書き換えられませんでした。", ex);
                return;
            }

            // バインディングの確定後に、解釈後の表示値で置き換える
            Dispatcher.BeginInvoke(new Action(() => RefreshCell(row, col)), DispatcherPriority.Background);
            StatusText.Text = CellRef.ToRef(row, col) + " を書き換えました (未保存)";
            UpdateTitle();
        }

        private void SheetGrid_CurrentCellChanged(object sender, EventArgs e)
        {
            DataGridCellInfo current = SheetGrid.CurrentCell;
            int row, col;
            if (current.Column == null || !TryGetPosition(current.Column, current.Item, out row, out col))
            {
                return;
            }

            CellData cell;
            _cells.TryGetValue(CellKey(row, col), out cell);
            AddressBox.Text = CellRef.ToRef(row, col);
            ValueBox.Text = cell != null ? cell.EditText : string.Empty;
            ShowCellInfo(row, col, cell);
        }

        // ------------------------------------------------------------------
        // 番地指定での読み書き
        // ------------------------------------------------------------------

        private void ReadCell_Click(object sender, RoutedEventArgs e)
        {
            ReadAddressedCell();
        }

        private void WriteCell_Click(object sender, RoutedEventArgs e)
        {
            WriteAddressedCell();
        }

        private void AddressBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                ReadAddressedCell();
                ValueBox.Focus();
                ValueBox.SelectAll();
                e.Handled = true;
            }
        }

        private void ValueBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                WriteAddressedCell();
                e.Handled = true;
            }
        }

        private void ReadAddressedCell()
        {
            int row, col;
            if (!ParseAddress(out row, out col))
            {
                return;
            }

            CellData cell;
            try
            {
                cell = _doc.ReadCell(_sheetIndex, row, col);
            }
            catch (Exception ex)
            {
                ShowError("セルを読み取れませんでした。", ex);
                return;
            }

            ValueBox.Text = cell != null ? cell.EditText : string.Empty;
            ShowCellInfo(row, col, cell);
            SelectCell(row, col);
        }

        private void WriteAddressedCell()
        {
            int row, col;
            if (!ParseAddress(out row, out col))
            {
                return;
            }

            SheetGrid.CancelEdit(DataGridEditingUnit.Row);
            try
            {
                _doc.SetCellValue(_sheetIndex, row, col, ValueBox.Text);
            }
            catch (Exception ex)
            {
                ShowError("セルを書き換えられませんでした。", ex);
                return;
            }

            RefreshCell(row, col);
            SelectCell(row, col);
            StatusText.Text = CellRef.ToRef(row, col) + " を書き換えました (未保存)";
            UpdateTitle();
        }

        private bool ParseAddress(out int row, out int col)
        {
            row = col = 0;
            if (_doc == null || _sheetIndex < 0)
            {
                MessageBox.Show(this, "先にファイルを開いてください。", "情報", MessageBoxButton.OK, MessageBoxImage.Information);
                return false;
            }

            if (!CellRef.TryParse(AddressBox.Text, out row, out col))
            {
                MessageBox.Show(this, "セル番地を A1 形式で入力してください (例: B3)。", "入力エラー",
                    MessageBoxButton.OK, MessageBoxImage.Warning);
                AddressBox.Focus();
                return false;
            }

            return true;
        }

        // ------------------------------------------------------------------
        // 補助
        // ------------------------------------------------------------------

        /// <summary>ドキュメントから 1 セルを読み直してグリッドに反映する。</summary>
        private void RefreshCell(int row, int col)
        {
            if (_doc == null || _table == null)
            {
                return;
            }

            CellData cell = _doc.ReadCell(_sheetIndex, row, col);
            long key = CellKey(row, col);
            if (cell != null)
            {
                _cells[key] = cell;
            }
            else
            {
                _cells.Remove(key);
            }

            if (row > _table.Rows.Count || col > _table.Columns.Count - 1)
            {
                // 表示範囲外に書き込んだ場合は表を作り直す
                LoadSheet(_sheetIndex);
                return;
            }

            DataRow dr = _table.Rows[row - 1];
            dr[col] = cell != null ? cell.DisplayText : string.Empty;
            dr.AcceptChanges();
            ShowCellInfo(row, col, cell);
        }

        private void SelectCell(int row, int col)
        {
            if (_table == null || row > _table.Rows.Count)
            {
                return;
            }

            string colName = CellRef.ColumnName(col);
            DataGridColumn column = null;
            foreach (DataGridColumn c in SheetGrid.Columns)
            {
                if ((c.Header as string) == colName)
                {
                    column = c;
                    break;
                }
            }

            if (column == null)
            {
                return;
            }

            object item = _table.DefaultView[row - 1];
            SheetGrid.ScrollIntoView(item, column);
            SheetGrid.SelectedCells.Clear();
            var info = new DataGridCellInfo(item, column);
            SheetGrid.CurrentCell = info;
            SheetGrid.SelectedCells.Add(info);
        }

        private void ShowCellInfo(int row, int col, CellData cell)
        {
            string text = CellRef.ToRef(row, col);
            if (cell == null)
            {
                text += " : (空)";
            }
            else
            {
                text += " : 型=" + cell.CellType;
                if (cell.Formula != null)
                {
                    text += "  数式: =" + cell.Formula;
                }

                text += "  表示値=" + cell.DisplayText;
            }

            CellInfoText.Text = text;
        }

        private bool TryGetPosition(DataGridColumn column, object item, out int row, out int col)
        {
            row = col = 0;
            var view = item as DataRowView;
            string header = column != null ? column.Header as string : null;
            if (view == null || header == null)
            {
                return false;
            }

            row = Convert.ToInt32(view[RowNumberColumn]);
            col = CellRef.ColumnNumber(header);
            return row > 0 && col > 0;
        }

        private static long CellKey(int row, int col)
        {
            return ((long)row * (CellRef.MaxColumn + 1)) + col;
        }

        private void UpdateTitle()
        {
            string title = "Excel 編集テスト";
            if (_doc != null)
            {
                title += " - " + Path.GetFileName(_doc.FilePath) + (_doc.IsModified ? " *" : string.Empty);
            }

            Title = title;
        }

        private void ShowError(string message, Exception ex)
        {
            MessageBox.Show(this, message + "\n\n" + ex.Message, "エラー", MessageBoxButton.OK, MessageBoxImage.Error);
        }
    }
}
