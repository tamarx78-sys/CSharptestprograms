using System;
using System.IO;
using System.Security.AccessControl;
using System.Security.Principal;

namespace ExcelEditTest.Diagnostics
{
    /// <summary>
    /// 保存先フォルダに作ったテスト用ファイルに対して、アクセス権を 1 つずつ要求して開けるかを調べる。
    /// File.Replace (ReplaceFile) だけが失敗する原因 (WRITE_DAC / WRITE_OWNER / DELETE 等の不足) を切り分ける。
    /// 結果は保存テストと同じ形式 (保存方式欄に「権限: …」、新規/上書き欄に「プローブ」) で通知する。
    /// </summary>
    public sealed class PermissionProbe
    {
        private const string ModeName = "プローブ";

        private readonly string _form;
        private readonly string _folder;
        private readonly string _fileName;

        public PermissionProbe(string form, string folder, string fileName)
        {
            _form = form;
            _folder = folder;
            _fileName = fileName;
        }

        public void Run(Action<SaveTestResult> onResult, Action<string> log)
        {
            string path = Path.Combine(_folder, _fileName);
            string temp = SaveTestRunner.NewTempPath(_folder);

            log("--- 権限プローブ: " + path);
            log("     ファイルシステム: " + (NativeFileApi.GetFileSystemName(path) ?? "(不明)"));
            log("     実行ユーザー    : " + CurrentUserName());

            try
            {
                try
                {
                    if (File.Exists(path))
                    {
                        File.Delete(path);
                    }

                    File.WriteAllBytes(path, new byte[] { 0x50, 0x4B, 0x05, 0x06, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0, 0 });
                    File.WriteAllBytes(temp, new byte[] { 0 });
                }
                catch (Exception ex)
                {
                    Report(onResult, log, "権限: プローブ用ファイル作成", path, ex);
                    return;
                }

                log("     所有者 (作成直後): " + OwnerName(path));

                // 既存ファイル (上書きされる側) に必要になりうる権限を 1 つずつ
                Open(onResult, log, path, "既存", NativeFileApi.READ_CONTROL, "READ_CONTROL");
                Open(onResult, log, path, "既存", NativeFileApi.FILE_WRITE_ATTRIBUTES, "FILE_WRITE_ATTRIBUTES");
                Open(onResult, log, path, "既存", NativeFileApi.DELETE, "DELETE");
                Open(onResult, log, path, "既存", NativeFileApi.WRITE_DAC, "WRITE_DAC");
                Open(onResult, log, path, "既存", NativeFileApi.WRITE_OWNER, "WRITE_OWNER");
                Open(onResult, log, path, "既存", NativeFileApi.GENERIC_READ | NativeFileApi.GENERIC_WRITE, "GENERIC_READ|GENERIC_WRITE");

                // ReplaceFile のドキュメントにある要求権限の組み合わせ
                Open(
                    onResult,
                    log,
                    path,
                    "既存",
                    NativeFileApi.GENERIC_READ | NativeFileApi.DELETE | NativeFileApi.SYNCHRONIZE,
                    "ReplaceFile置換先用 (GENERIC_READ|DELETE|SYNCHRONIZE)");
                Open(onResult, log, temp, "一時", NativeFileApi.DELETE, "DELETE");
                Open(onResult, log, temp, "一時", NativeFileApi.WRITE_DAC, "WRITE_DAC");
                Open(
                    onResult,
                    log,
                    temp,
                    "一時",
                    NativeFileApi.GENERIC_READ | NativeFileApi.GENERIC_WRITE | NativeFileApi.DELETE | NativeFileApi.WRITE_DAC | NativeFileApi.SYNCHRONIZE,
                    "ReplaceFile置換元用 (GENERIC_READ|GENERIC_WRITE|DELETE|WRITE_DAC|SYNCHRONIZE)");

                // 実際に ACL / 所有者を書き込めるか (同じ内容を書き戻すだけ)
                WriteBackDacl(onResult, log, path);
                WriteBackOwner(onResult, log, path);
            }
            finally
            {
                TryDelete(path, log);
                TryDelete(temp, log);
            }
        }

        private void Open(Action<SaveTestResult> onResult, Action<string> log, string path, string which, uint access, string accessName)
        {
            string name = "権限: " + which + "ファイルを " + accessName + " で開く";
            try
            {
                NativeFileApi.ProbeOpen(path, access, accessName);
                Report(onResult, log, name, path, null);
            }
            catch (Exception ex)
            {
                Report(onResult, log, name, path, ex);
            }
        }

        private void WriteBackDacl(Action<SaveTestResult> onResult, Action<string> log, string path)
        {
            const string name = "権限: 既存ファイルの DACL を同じ内容で書き戻す";
            try
            {
                FileSecurity sec = File.GetAccessControl(path, AccessControlSections.Access);

                // 変更フラグを立てないと書き込みが行われないため、保護状態を同じ値で設定し直す
                sec.SetAccessRuleProtection(sec.AreAccessRulesProtected, true);
                File.SetAccessControl(path, sec);
                Report(onResult, log, name, path, null);
            }
            catch (Exception ex)
            {
                Report(onResult, log, name, path, ex);
            }
        }

        private void WriteBackOwner(Action<SaveTestResult> onResult, Action<string> log, string path)
        {
            const string name = "権限: 既存ファイルの所有者を同じ値で書き戻す";
            try
            {
                FileSecurity sec = File.GetAccessControl(path, AccessControlSections.Owner);
                IdentityReference owner = sec.GetOwner(typeof(SecurityIdentifier));
                if (owner == null)
                {
                    throw new InvalidOperationException("所有者を取得できませんでした。");
                }

                sec.SetOwner(owner);
                File.SetAccessControl(path, sec);
                Report(onResult, log, name, path, null);
            }
            catch (Exception ex)
            {
                Report(onResult, log, name, path, ex);
            }
        }

        private void Report(Action<SaveTestResult> onResult, Action<string> log, string name, string path, Exception ex)
        {
            var r = new SaveTestResult
            {
                PathForm = _form,
                MethodName = name,
                ModeName = ModeName,
                TargetPath = path,
                Success = ex == null,
                FailedStep = ex == null ? string.Empty : name,
            };

            if (ex == null)
            {
                log("     [OK] " + name);
            }
            else
            {
                SaveTestRunner.FillException(r, ex);
                log("     [NG] " + name + " : " + r.ExceptionType + " HResult=" + r.HResultText +
                    (string.IsNullOrEmpty(r.Win32Text) ? string.Empty : " Win32=" + r.Win32Text));
            }

            onResult(r);
        }

        private static string OwnerName(string path)
        {
            try
            {
                FileSecurity sec = File.GetAccessControl(path, AccessControlSections.Owner);
                IdentityReference sid = sec.GetOwner(typeof(SecurityIdentifier));
                if (sid == null)
                {
                    return "(なし)";
                }

                try
                {
                    return sid.Translate(typeof(NTAccount)).Value + " (" + sid.Value + ")";
                }
                catch (Exception)
                {
                    return sid.Value + " (名前に変換できない SID)";
                }
            }
            catch (Exception ex)
            {
                return "(取得失敗: " + ex.Message + ")";
            }
        }

        private static string CurrentUserName()
        {
            try
            {
                using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                {
                    return id.Name + " (" + (id.User == null ? "?" : id.User.Value) + ")";
                }
            }
            catch (Exception ex)
            {
                return "(取得失敗: " + ex.Message + ")";
            }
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
                log("     (プローブ用ファイルを削除できませんでした: " + path + " : " + ex.Message + ")");
            }
        }
    }
}
