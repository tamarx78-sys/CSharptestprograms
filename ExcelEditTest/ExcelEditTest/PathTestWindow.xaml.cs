using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Input;
using ExcelEditTest.Diagnostics;
using ExcelEditTest.Xlsx;
using Microsoft.Win32;

namespace ExcelEditTest
{
    /// <summary>
    /// 保存先をドライブレター形式で指定した場合と UNC 形式で指定した場合で、
    /// 保存の挙動が変わるかを確認する画面。
    /// </summary>
    public partial class PathTestWindow : Window
    {
        private readonly XlsxDocument _doc;
        private readonly ObservableCollection<SaveTestResult> _results = new ObservableCollection<SaveTestResult>();
        private CancellationTokenSource _cancel;

        public PathTestWindow(XlsxDocument doc)
        {
            InitializeComponent();
            _doc = doc;
            ResultGrid.ItemsSource = _results;

            AppendLog("■ 実行環境 (" + DateTime.Now.ToString("yyyy/MM/dd HH:mm:ss") + ")");
            AppendLog(EnvironmentInfo.Describe());
            AppendLog("■ 対象ブック: " + doc.FilePath);
            AppendLog(string.Empty);

            // 初期値は開いているファイルのフォルダ
            string dir = Path.GetDirectoryName(doc.FilePath);
            if (!string.IsNullOrEmpty(dir))
            {
                InputPathBox.Text = dir;
                Analyze();
            }
        }

        private bool IsRunning
        {
            get { return _cancel != null; }
        }

        // ------------------------------------------------------------------
        // パスの指定と解析
        // ------------------------------------------------------------------

        private void Browse_Click(object sender, RoutedEventArgs e)
        {
            using (var dlg = new System.Windows.Forms.FolderBrowserDialog())
            {
                dlg.Description = "保存テストを行うフォルダを選択してください。\n(ネットワークドライブから選ぶとドライブレター形式、「ネットワーク」から選ぶと UNC 形式になります)";
                dlg.ShowNewFolderButton = true;
                if (Directory.Exists(InputPathBox.Text))
                {
                    dlg.SelectedPath = InputPathBox.Text;
                }

                if (dlg.ShowDialog() == System.Windows.Forms.DialogResult.OK)
                {
                    InputPathBox.Text = dlg.SelectedPath;
                    Analyze();
                }
            }
        }

        private void Analyze_Click(object sender, RoutedEventArgs e)
        {
            Analyze();
        }

        private void InputPathBox_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.Key == Key.Enter)
            {
                Analyze();
                e.Handled = true;
            }
        }

        private void Analyze()
        {
            PathAnalysis a;
            try
            {
                Mouse.OverrideCursor = Cursors.Wait;
                a = PathAnalyzer.Analyze(InputPathBox.Text);
            }
            finally
            {
                Mouse.OverrideCursor = null;
            }

            DrivePathBox.Text = a.DriveLetterPath ?? string.Empty;
            UncPathBox.Text = a.UncPath ?? string.Empty;
            UseDriveCheck.IsChecked = a.DriveLetterPath != null;
            UseUncCheck.IsChecked = a.UncPath != null;

            AppendLog("■ パス解析");
            AppendLog(a.Describe());
        }

        // ------------------------------------------------------------------
        // テスト実行
        // ------------------------------------------------------------------

        private async void Run_Click(object sender, RoutedEventArgs e)
        {
            if (IsRunning)
            {
                return;
            }

            var targets = new List<SaveTestTarget>();
            if (UseDriveCheck.IsChecked == true && DrivePathBox.Text.Trim().Length > 0)
            {
                targets.Add(new SaveTestTarget("ドライブ", DrivePathBox.Text.Trim()));
            }

            if (UseUncCheck.IsChecked == true && UncPathBox.Text.Trim().Length > 0)
            {
                targets.Add(new SaveTestTarget("UNC", UncPathBox.Text.Trim()));
            }

            if (targets.Count == 0)
            {
                MessageBox.Show(this, "テストするフォルダ (ドライブ / UNC) を入力し、チェックを付けてください。", "情報",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }

            SaveTestRunner runner;
            try
            {
                runner = new SaveTestRunner(_doc) { DeleteAfterTest = DeleteAfterCheck.IsChecked == true };
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "保存内容を作成できませんでした。\n\n" + ex.Message, "エラー",
                    MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            _results.Clear();
            SummaryText.Text = "実行中...";
            SetRunning(true);
            AppendLog("■ 保存テスト開始 (" + DateTime.Now.ToString("HH:mm:ss") + ")");

            string baseName = Path.GetFileName(_doc.FilePath);
            CancellationToken token = _cancel.Token;
            try
            {
                await Task.Run(() => runner.Run(
                    targets,
                    baseName,
                    r => Dispatcher.Invoke(new Action(() => _results.Add(r))),
                    msg => Dispatcher.Invoke(new Action(() => AppendLog(msg))),
                    token));
                AppendLog("■ 保存テスト終了");
            }
            catch (OperationCanceledException)
            {
                AppendLog("■ 中止しました");
            }
            catch (Exception ex)
            {
                AppendLog("■ 予期しないエラー: " + ex);
            }
            finally
            {
                SetRunning(false);
            }

            AppendLog(BuildSummary());
            int ng = _results.Count(r => !r.Success);
            SummaryText.Text = string.Format("{0} 件中 OK {1} 件 / NG {2} 件", _results.Count, _results.Count - ng, ng);
            SummaryText.Foreground = ng == 0 ? System.Windows.Media.Brushes.DarkGreen : System.Windows.Media.Brushes.DarkRed;
        }

        private void Cancel_Click(object sender, RoutedEventArgs e)
        {
            if (_cancel != null)
            {
                _cancel.Cancel();
                CancelButton.IsEnabled = false;
            }
        }

        private void SetRunning(bool running)
        {
            if (running)
            {
                _cancel = new CancellationTokenSource();
            }
            else if (_cancel != null)
            {
                _cancel.Dispose();
                _cancel = null;
            }

            RunButton.IsEnabled = !running;
            CancelButton.IsEnabled = running;
            InputPathBox.IsEnabled = !running;
            DrivePathBox.IsEnabled = !running;
            UncPathBox.IsEnabled = !running;
        }

        /// <summary>ドライブ形式と UNC 形式の結果を方式ごとに並べた比較表を作る。</summary>
        private string BuildSummary()
        {
            var sb = new StringBuilder();
            sb.AppendLine("■ 比較 (方式 / 新規・上書き → パス形式ごとの結果)");
            List<string> forms = _results.Select(r => r.PathForm).Distinct().ToList();
            var keys = _results.Select(r => r.MethodName + " / " + r.ModeName).Distinct();
            foreach (string key in keys)
            {
                var parts = new List<string>();
                foreach (string form in forms)
                {
                    SaveTestResult r = _results.FirstOrDefault(x => x.PathForm == form && x.MethodName + " / " + x.ModeName == key);
                    parts.Add(form + "=" + (r == null ? "-" : r.ResultText + (r.Success ? string.Empty : "(" + r.Win32Text.Trim() + ")")));
                }

                bool differs = forms.Count > 1 && parts.Select(p => p.Contains("=OK")).Distinct().Count() > 1;
                sb.AppendLine((differs ? "★ " : "   ") + key + " : " + string.Join("  ", parts));
            }

            if (forms.Count > 1)
            {
                sb.AppendLine("(★ はドライブ形式と UNC 形式で結果が異なる組み合わせ)");
            }

            return sb.ToString();
        }

        // ------------------------------------------------------------------
        // ログ
        // ------------------------------------------------------------------

        private void AppendLog(string text)
        {
            LogBox.AppendText(text.TrimEnd('\r', '\n') + Environment.NewLine);
            LogBox.ScrollToEnd();
        }

        private void CopyLog_Click(object sender, RoutedEventArgs e)
        {
            try
            {
                Clipboard.SetText(LogBox.Text);
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "クリップボードにコピーできませんでした。\n\n" + ex.Message, "エラー",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void SaveLog_Click(object sender, RoutedEventArgs e)
        {
            var dlg = new SaveFileDialog
            {
                Title = "ログを保存",
                Filter = "テキストファイル (*.txt)|*.txt",
                FileName = "pathtest_" + DateTime.Now.ToString("yyyyMMdd_HHmmss") + ".txt",
            };
            if (dlg.ShowDialog(this) != true)
            {
                return;
            }

            try
            {
                File.WriteAllText(dlg.FileName, LogBox.Text, new UTF8Encoding(true));
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "ログを保存できませんでした。\n\n" + ex.Message, "エラー",
                    MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }

        private void Close_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }

        private void Window_Closing(object sender, CancelEventArgs e)
        {
            if (IsRunning)
            {
                MessageBox.Show(this, "テスト実行中です。「中止」してから閉じてください。", "情報",
                    MessageBoxButton.OK, MessageBoxImage.Information);
                e.Cancel = true;
            }
        }
    }
}
