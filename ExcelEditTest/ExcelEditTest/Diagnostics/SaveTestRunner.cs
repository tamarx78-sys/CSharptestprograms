using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Threading;
using ExcelEditTest.Xlsx;

namespace ExcelEditTest.Diagnostics
{
    /// <summary>保存方式。ライブラリやアプリによって保存の仕方が違うため、方式ごとに挙動を比べる。</summary>
    public enum SaveMethod
    {
        /// <summary>保存先フォルダに一時ファイルを作り File.Copy で上書き (このアプリの通常保存と同じ)。</summary>
        TempCopy,

        /// <summary>保存先に FileStream を開き、ZIP をそのまま書き込む (多くのライブラリの SaveAs と同じ)。</summary>
        DirectStream,

        /// <summary>メモリ上で作ったバイト列を File.WriteAllBytes で書き込む。</summary>
        WriteAllBytes,

        /// <summary>保存先フォルダに一時ファイルを作り File.Replace で置き換え (既存ファイルが無ければ File.Move)。</summary>
        TempReplace,

        /// <summary>保存先フォルダに一時ファイルを作り、既存ファイルを削除してから File.Move。</summary>
        TempDeleteMove,

        /// <summary>ローカルの %TEMP% に一時ファイルを作り File.Copy で保存先へコピー。</summary>
        LocalTempCopy,
    }

    /// <summary>新規作成か上書きか。</summary>
    public enum SaveMode
    {
        NewFile,
        Overwrite,
    }

    /// <summary>1 回分のテスト結果。</summary>
    public sealed class SaveTestResult
    {
        public string PathForm { get; set; }

        public string MethodName { get; set; }

        public string ModeName { get; set; }

        public string TargetPath { get; set; }

        public bool Success { get; set; }

        public string ResultText
        {
            get { return Success ? "OK" : "NG"; }
        }

        /// <summary>失敗した工程 (成功時は空)。</summary>
        public string FailedStep { get; set; }

        public long ElapsedMs { get; set; }

        public string ExceptionType { get; set; }

        public string HResultText { get; set; }

        public string Win32Text { get; set; }

        public string Message { get; set; }
    }

    /// <summary>テスト対象とするパス (形式名とフォルダ)。</summary>
    public sealed class SaveTestTarget
    {
        public SaveTestTarget(string formName, string folder)
        {
            FormName = formName;
            Folder = folder;
        }

        public string FormName { get; private set; }

        public string Folder { get; private set; }
    }

    /// <summary>
    /// 現在のブックを、指定フォルダに複数の方式で保存してみて結果を集める。
    /// 元のファイルは変更せず、専用のテスト用ファイル名で保存する。
    /// </summary>
    public sealed class SaveTestRunner
    {
        private readonly XlsxDocument _doc;
        private readonly byte[] _package;
        private readonly int _expectedSheetCount;

        public SaveTestRunner(XlsxDocument doc)
        {
            _doc = doc;

            // 書き込む内容はあらかじめメモリ上で作っておく (方式間で同じ内容にする)
            _package = doc.BuildPackage();
            _expectedSheetCount = doc.Sheets.Count;
        }

        /// <summary>テスト後にテスト用ファイルを削除するか。</summary>
        public bool DeleteAfterTest { get; set; }

        public static IEnumerable<SaveMethod> AllMethods
        {
            get { return (SaveMethod[])Enum.GetValues(typeof(SaveMethod)); }
        }

        public static string MethodName(SaveMethod method)
        {
            switch (method)
            {
                case SaveMethod.TempCopy: return "一時ファイル(同フォルダ)→File.Copy";
                case SaveMethod.DirectStream: return "FileStreamへ直接ZIP書込";
                case SaveMethod.WriteAllBytes: return "File.WriteAllBytes";
                case SaveMethod.TempReplace: return "一時ファイル(同フォルダ)→File.Replace";
                case SaveMethod.TempDeleteMove: return "一時ファイル(同フォルダ)→削除+File.Move";
                case SaveMethod.LocalTempCopy: return "一時ファイル(ローカル%TEMP%)→File.Copy";
                default: return method.ToString();
            }
        }

        /// <summary>全組み合わせを実行する。結果は 1 件ごとに onResult へ通知する。</summary>
        public void Run(
            IList<SaveTestTarget> targets,
            string baseFileName,
            Action<SaveTestResult> onResult,
            Action<string> log,
            CancellationToken cancel)
        {
            string ext = Path.GetExtension(baseFileName);
            if (string.IsNullOrEmpty(ext))
            {
                ext = ".xlsx";
            }

            string stem = Path.GetFileNameWithoutExtension(baseFileName);
            int targetNo = 0;
            foreach (SaveTestTarget target in targets)
            {
                targetNo++;
                log("=== " + target.FormName + ": " + target.Folder + " ===");
                int methodNo = 0;
                foreach (SaveMethod method in AllMethods)
                {
                    methodNo++;
                    foreach (SaveMode mode in new[] { SaveMode.NewFile, SaveMode.Overwrite })
                    {
                        cancel.ThrowIfCancellationRequested();
                        string fileName = string.Format(
                            CultureInfo.InvariantCulture,
                            "{0}__pathtest_{1}{2}_{3}{4}",
                            stem,
                            targetNo,
                            methodNo,
                            mode == SaveMode.NewFile ? "new" : "over",
                            ext);
                        string path = CombinePath(target.Folder, fileName);
                        SaveTestResult r = RunOne(target.FormName, path, method, mode, log);
                        onResult(r);
                    }
                }
            }
        }

        private SaveTestResult RunOne(string form, string path, SaveMethod method, SaveMode mode, Action<string> log)
        {
            var result = new SaveTestResult
            {
                PathForm = form,
                MethodName = MethodName(method),
                ModeName = mode == SaveMode.NewFile ? "新規" : "上書き",
                TargetPath = path,
            };

            string step = "準備";
            var sw = new Stopwatch();
            try
            {
                // 前回の残りを消して条件をそろえる
                step = "事前削除";
                if (File.Exists(path))
                {
                    File.Delete(path);
                }

                if (mode == SaveMode.Overwrite)
                {
                    step = "事前作成 (上書き対象の作成)";
                    File.WriteAllBytes(path, new byte[] { 0x50, 0x4B, 0x05, 0x06, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 });
                }

                sw.Start();
                Save(path, method, ref step);
                sw.Stop();

                step = "検証 (読み戻し)";
                Verify(path);

                result.Success = true;
                result.FailedStep = string.Empty;
                log("[OK] " + result.PathForm + " / " + result.MethodName + " / " + result.ModeName + " : " + path +
                    " (" + sw.ElapsedMilliseconds + " ms)");
            }
            catch (Exception ex)
            {
                sw.Stop();
                result.Success = false;
                result.FailedStep = step;
                FillException(result, ex);
                log("[NG] " + result.PathForm + " / " + result.MethodName + " / " + result.ModeName + " : " + path);
                log("     失敗工程: " + step);
                log("     例外    : " + ex.GetType().FullName + "  HResult=" + result.HResultText +
                    (string.IsNullOrEmpty(result.Win32Text) ? string.Empty : "  Win32=" + result.Win32Text));
                log("     内容    : " + ex.Message);
                if (ex.InnerException != null)
                {
                    log("     内部例外: " + ex.InnerException.GetType().FullName + ": " + ex.InnerException.Message);
                }
            }
            finally
            {
                result.ElapsedMs = sw.ElapsedMilliseconds;
                if (DeleteAfterTest)
                {
                    TryDelete(path, log);
                }
            }

            return result;
        }

        private void Save(string path, SaveMethod method, ref string step)
        {
            string dir = Path.GetDirectoryName(path) ?? ".";
            string temp = null;
            try
            {
                switch (method)
                {
                    case SaveMethod.TempCopy:
                        step = "一時ファイル作成 (保存先フォルダ)";
                        temp = NewTempPath(dir);
                        File.WriteAllBytes(temp, _package);
                        step = "File.Copy (一時ファイル→保存先)";
                        File.Copy(temp, path, true);
                        break;

                    case SaveMethod.DirectStream:
                        step = "FileStream オープン";
                        using (var fs = new FileStream(path, FileMode.Create, FileAccess.ReadWrite, FileShare.None))
                        {
                            step = "ZIP 書き込み";
                            _doc.WritePackage(fs);
                            step = "Flush / Close";
                            fs.Flush(true);
                        }

                        break;

                    case SaveMethod.WriteAllBytes:
                        step = "File.WriteAllBytes";
                        File.WriteAllBytes(path, _package);
                        break;

                    case SaveMethod.TempReplace:
                        step = "一時ファイル作成 (保存先フォルダ)";
                        temp = NewTempPath(dir);
                        File.WriteAllBytes(temp, _package);
                        if (File.Exists(path))
                        {
                            step = "File.Replace (一時ファイル→保存先)";
                            File.Replace(temp, path, null);
                        }
                        else
                        {
                            step = "File.Move (一時ファイル→保存先)";
                            File.Move(temp, path);
                        }

                        break;

                    case SaveMethod.TempDeleteMove:
                        step = "一時ファイル作成 (保存先フォルダ)";
                        temp = NewTempPath(dir);
                        File.WriteAllBytes(temp, _package);
                        if (File.Exists(path))
                        {
                            step = "File.Delete (既存ファイル)";
                            File.Delete(path);
                        }

                        step = "File.Move (一時ファイル→保存先)";
                        File.Move(temp, path);
                        break;

                    case SaveMethod.LocalTempCopy:
                        step = "一時ファイル作成 (ローカル %TEMP%)";
                        temp = NewTempPath(Path.GetTempPath());
                        File.WriteAllBytes(temp, _package);
                        step = "File.Copy (ローカル→保存先)";
                        File.Copy(temp, path, true);
                        break;
                }
            }
            finally
            {
                if (temp != null)
                {
                    try
                    {
                        if (File.Exists(temp))
                        {
                            File.Delete(temp);
                        }
                    }
                    catch (Exception)
                    {
                        // 一時ファイルの後始末失敗は結果に影響させない
                    }
                }
            }
        }

        private void Verify(string path)
        {
            XlsxDocument check = XlsxDocument.Open(path);
            if (check.Sheets.Count != _expectedSheetCount)
            {
                throw new InvalidDataException(
                    "読み戻したシート数が一致しません (期待 " + _expectedSheetCount + ", 実際 " + check.Sheets.Count + ")。");
            }
        }

        private static string NewTempPath(string dir)
        {
            return Path.Combine(dir, "~$pathtest_" + Guid.NewGuid().ToString("N").Substring(0, 8) + ".tmp");
        }

        private static string CombinePath(string folder, string fileName)
        {
            return Path.Combine(folder, fileName);
        }

        private static void TryDelete(string path, Action<string> log)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                }
            }
            catch (Exception ex)
            {
                log("     (テストファイルを削除できませんでした: " + ex.Message + ")");
            }
        }

        private static void FillException(SaveTestResult result, Exception ex)
        {
            result.ExceptionType = ex.GetType().Name;
            result.Message = ex.Message;
            int hr = ex.HResult;
            result.HResultText = "0x" + hr.ToString("X8", CultureInfo.InvariantCulture);

            // 0x8007xxxx は Win32 エラーコードを含む
            if (((uint)hr & 0xFFFF0000) == 0x80070000)
            {
                int code = hr & 0xFFFF;
                result.Win32Text = code.ToString(CultureInfo.InvariantCulture) + " " + Win32Hint(code);
            }
            else if (ex is UnauthorizedAccessException)
            {
                result.Win32Text = "5 " + Win32Hint(5);
            }
            else
            {
                result.Win32Text = string.Empty;
            }
        }

        /// <summary>ネットワーク保存でよく出る Win32 エラーの説明。</summary>
        public static string Win32Hint(int code)
        {
            switch (code)
            {
                case 2: return "(ファイルが見つからない)";
                case 3: return "(パスが見つからない)";
                case 5: return "(アクセス拒否: 権限不足、読み取り専用、または削除/名前変更の権限なし)";
                case 32: return "(共有違反: 他のプロセスが使用中)";
                case 33: return "(ロック違反)";
                case 53: return "(ネットワークパスが見つからない)";
                case 59: return "(予期しないネットワークエラー)";
                case 64: return "(ネットワーク名が利用できなくなった: 接続切断)";
                case 65: return "(ネットワークアクセスが拒否された)";
                case 67: return "(ネットワーク名が見つからない)";
                case 80: return "(ファイルが既に存在する)";
                case 87: return "(パラメーターが正しくない)";
                case 112: return "(ディスク容量不足)";
                case 183: return "(既に存在するため作成できない)";
                case 206: return "(ファイル名またはパスが長すぎる)";
                case 1176: return "(File.Replace: 置き換え先を移動できない)";
                case 1177: return "(File.Replace: 置き換え元を移動できない)";
                case 1219: return "(同じサーバーに別の資格情報で接続済み)";
                case 1326: return "(ログオン失敗: ユーザー名またはパスワードが違う)";
                case 1385: return "(ログオン権限なし)";
                default: return string.Empty;
            }
        }
    }
}
