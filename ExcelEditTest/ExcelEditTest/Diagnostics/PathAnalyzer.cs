using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Principal;
using System.Text;

namespace ExcelEditTest.Diagnostics
{
    /// <summary>パスの書式。</summary>
    public enum PathKind
    {
        /// <summary>空、または解釈できない。</summary>
        Unknown,

        /// <summary>ドライブレター付き (例: Z:\folder)。</summary>
        DriveLetter,

        /// <summary>UNC パス (例: \\server\share\folder)。</summary>
        Unc,

        /// <summary>相対パス。</summary>
        Relative,
    }

    /// <summary>保存先パスの解析結果。</summary>
    public sealed class PathAnalysis
    {
        public string InputPath { get; set; }

        public string FullPath { get; set; }

        public PathKind Kind { get; set; }

        /// <summary>ドライブレター形式の場合のドライブ (例: "Z:")。</summary>
        public string Drive { get; set; }

        /// <summary>ドライブの種類 (ネットワーク / 固定ディスク等)。取得できなければ null。</summary>
        public DriveType? DriveType { get; set; }

        /// <summary>同じ場所を指すドライブレター形式のパス。分からなければ null。</summary>
        public string DriveLetterPath { get; set; }

        /// <summary>同じ場所を指す UNC 形式のパス。分からなければ null。</summary>
        public string UncPath { get; set; }

        /// <summary>フォルダが存在するか (Directory.Exists の結果)。</summary>
        public bool DirectoryExists { get; set; }

        /// <summary>解析中の補足メッセージ。</summary>
        public List<string> Notes { get; } = new List<string>();

        public string Describe()
        {
            var sb = new StringBuilder();
            sb.AppendLine("入力パス        : " + InputPath);
            sb.AppendLine("絶対パス        : " + (FullPath ?? "(取得失敗)"));
            sb.AppendLine("形式            : " + KindText(Kind));
            if (Drive != null)
            {
                sb.AppendLine("ドライブ        : " + Drive + "  種類=" + (DriveType.HasValue ? DriveTypeText(DriveType.Value) : "(不明)"));
            }

            sb.AppendLine("ドライブレター形式: " + (DriveLetterPath ?? "(対応するドライブなし)"));
            sb.AppendLine("UNC 形式        : " + (UncPath ?? "(対応する UNC なし)"));
            sb.AppendLine("フォルダの存在  : " + (DirectoryExists ? "あり" : "なし / 参照不可"));
            if (FullPath != null)
            {
                sb.AppendLine("パス長          : " + FullPath.Length + " 文字" + (FullPath.Length >= 248 ? " (MAX_PATH 付近のため注意)" : string.Empty));
            }

            foreach (string note in Notes)
            {
                sb.AppendLine("※ " + note);
            }

            return sb.ToString();
        }

        public static string KindText(PathKind kind)
        {
            switch (kind)
            {
                case PathKind.DriveLetter: return "ドライブレター";
                case PathKind.Unc: return "UNC";
                case PathKind.Relative: return "相対パス";
                default: return "不明";
            }
        }

        public static string DriveTypeText(DriveType type)
        {
            switch (type)
            {
                case System.IO.DriveType.Network: return "ネットワーク";
                case System.IO.DriveType.Fixed: return "固定ディスク";
                case System.IO.DriveType.Removable: return "リムーバブル";
                case System.IO.DriveType.CDRom: return "CD/DVD";
                case System.IO.DriveType.Ram: return "RAM ディスク";
                case System.IO.DriveType.NoRootDirectory: return "存在しない";
                default: return "不明";
            }
        }
    }

    /// <summary>
    /// ドライブレター形式と UNC 形式の相互変換、および実行環境の情報取得。
    /// Windows API (mpr.dll の WNetGetConnection) を使う。
    /// </summary>
    public static class PathAnalyzer
    {
        private const int NoError = 0;
        private const int ErrorMoreData = 234;
        private const int ErrorNotConnected = 2250;
        private const int ErrorConnectionUnavail = 1201;

        public static PathAnalysis Analyze(string input)
        {
            var result = new PathAnalysis { InputPath = input ?? string.Empty };
            string path = (input ?? string.Empty).Trim().Trim('"');
            if (path.Length == 0)
            {
                result.Notes.Add("パスが空です。");
                return result;
            }

            result.Kind = GetKind(path);
            try
            {
                result.FullPath = Path.GetFullPath(path);
            }
            catch (Exception ex)
            {
                result.Notes.Add("Path.GetFullPath で例外: " + ex.GetType().Name + ": " + ex.Message);
                return result;
            }

            if (result.Kind == PathKind.Relative)
            {
                result.Notes.Add("相対パスはカレントフォルダ (" + Environment.CurrentDirectory + ") 基準で解決されます。");
                result.Kind = GetKind(result.FullPath);
            }

            try
            {
                result.DirectoryExists = Directory.Exists(result.FullPath);
            }
            catch (Exception ex)
            {
                result.Notes.Add("Directory.Exists で例外: " + ex.Message);
            }

            if (result.Kind == PathKind.DriveLetter)
            {
                result.Drive = result.FullPath.Substring(0, 2).ToUpperInvariant();
                result.DriveLetterPath = result.FullPath;
                result.DriveType = GetDriveType(result.Drive);

                int code;
                string unc = GetUncForDrive(result.Drive, out code);
                if (unc != null)
                {
                    result.UncPath = CombineRemainder(unc, result.FullPath.Substring(2));
                    if (code == ErrorConnectionUnavail)
                    {
                        result.Notes.Add("ドライブ " + result.Drive + " は割り当て登録されていますが、現在は接続されていません (再接続が必要)。");
                    }
                }
                else if (result.DriveType == System.IO.DriveType.Network)
                {
                    result.Notes.Add("ネットワークドライブですが UNC パスを取得できませんでした (WNetGetConnection エラー " + code + ")。");
                }
                else if (result.DriveType == System.IO.DriveType.NoRootDirectory || result.DriveType == null)
                {
                    result.Notes.Add("ドライブ " + result.Drive + " はこのプロセスから見えません。");
                    if (EnvironmentInfo.IsElevated)
                    {
                        result.Notes.Add("管理者として実行中です。通常の権限で割り当てたネットワークドライブは、" +
                                         "管理者権限のプロセスからは見えないことがあります (UAC のリンク接続)。");
                    }
                }
                else if (result.DriveType != System.IO.DriveType.Network)
                {
                    result.Notes.Add("ローカルドライブのため UNC 形式はありません (管理共有 \\\\" + Environment.MachineName +
                                     "\\" + result.Drive.Substring(0, 1) + "$ でのアクセスは別途権限が必要)。");
                }
            }
            else if (result.Kind == PathKind.Unc)
            {
                result.UncPath = result.FullPath;
                string drivePath = FindDrivePathForUnc(result.FullPath);
                if (drivePath != null)
                {
                    result.DriveLetterPath = drivePath;
                    result.Drive = drivePath.Substring(0, 2);
                    result.DriveType = GetDriveType(result.Drive);
                }
                else
                {
                    result.Notes.Add("この UNC パスに対応するネットワークドライブの割り当てが見つかりません。" +
                                     "ドライブレター形式でもテストする場合は、欄に直接入力してください。");
                }
            }

            return result;
        }

        public static PathKind GetKind(string path)
        {
            if (string.IsNullOrEmpty(path))
            {
                return PathKind.Unknown;
            }

            if (path.StartsWith(@"\\", StringComparison.Ordinal) || path.StartsWith("//", StringComparison.Ordinal))
            {
                return PathKind.Unc;
            }

            if (path.Length >= 2 && char.IsLetter(path[0]) && path[1] == ':')
            {
                return PathKind.DriveLetter;
            }

            return PathKind.Relative;
        }

        /// <summary>"Z:" に割り当てられた UNC (\\server\share) を返す。割り当てが無ければ null。</summary>
        public static string GetUncForDrive(string drive, out int errorCode)
        {
            errorCode = -1;
            try
            {
                int length = 260;
                var sb = new StringBuilder(length);
                errorCode = NativeMethods.WNetGetConnection(drive, sb, ref length);
                if (errorCode == ErrorMoreData)
                {
                    sb = new StringBuilder(length);
                    errorCode = NativeMethods.WNetGetConnection(drive, sb, ref length);
                }

                if ((errorCode == NoError || errorCode == ErrorConnectionUnavail) && sb.Length > 0)
                {
                    return sb.ToString();
                }
            }
            catch (DllNotFoundException)
            {
            }
            catch (EntryPointNotFoundException)
            {
            }

            return null;
        }

        /// <summary>割り当て済みネットワークドライブから、UNC パスに対応するドライブレター形式のパスを探す。</summary>
        public static string FindDrivePathForUnc(string uncPath)
        {
            string best = null;
            int bestLength = 0;
            for (char letter = 'A'; letter <= 'Z'; letter++)
            {
                string drive = letter + ":";
                int code;
                string unc = GetUncForDrive(drive, out code);
                if (unc == null)
                {
                    continue;
                }

                string prefix = unc.TrimEnd('\\');
                bool match = string.Equals(uncPath.TrimEnd('\\'), prefix, StringComparison.OrdinalIgnoreCase)
                             || uncPath.StartsWith(prefix + "\\", StringComparison.OrdinalIgnoreCase);
                if (match && prefix.Length > bestLength)
                {
                    best = CombineRemainder(drive + "\\", uncPath.Substring(prefix.Length));
                    bestLength = prefix.Length;
                }
            }

            return best;
        }

        /// <summary>割り当て済みのネットワークドライブ一覧 ("Z: = \\server\share")。</summary>
        public static List<string> ListNetworkDrives()
        {
            var list = new List<string>();
            for (char letter = 'A'; letter <= 'Z'; letter++)
            {
                string drive = letter + ":";
                int code;
                string unc = GetUncForDrive(drive, out code);
                if (unc != null)
                {
                    list.Add(drive + " = " + unc + (code == ErrorConnectionUnavail ? " (未接続)" : string.Empty));
                }
            }

            return list;
        }

        private static DriveType? GetDriveType(string drive)
        {
            try
            {
                return new DriveInfo(drive).DriveType;
            }
            catch (Exception)
            {
                return null;
            }
        }

        private static string CombineRemainder(string root, string remainder)
        {
            remainder = (remainder ?? string.Empty).TrimStart('\\', '/');
            if (remainder.Length == 0)
            {
                return root;
            }

            return root.TrimEnd('\\') + "\\" + remainder;
        }

        private static class NativeMethods
        {
            [DllImport("mpr.dll", CharSet = CharSet.Unicode, EntryPoint = "WNetGetConnectionW")]
            public static extern int WNetGetConnection(string localName, StringBuilder remoteName, ref int length);
        }
    }

    /// <summary>実行環境の情報。</summary>
    public static class EnvironmentInfo
    {
        /// <summary>管理者権限 (昇格済み) で実行しているか。</summary>
        public static bool IsElevated
        {
            get
            {
                try
                {
                    using (WindowsIdentity id = WindowsIdentity.GetCurrent())
                    {
                        return new WindowsPrincipal(id).IsInRole(WindowsBuiltInRole.Administrator);
                    }
                }
                catch (Exception)
                {
                    return false;
                }
            }
        }

        public static string Describe()
        {
            var sb = new StringBuilder();
            sb.AppendLine("ユーザー        : " + Environment.UserDomainName + "\\" + Environment.UserName);
            sb.AppendLine("コンピューター  : " + Environment.MachineName);
            sb.AppendLine("管理者として実行: " + (IsElevated ? "はい" : "いいえ"));
            sb.AppendLine("OS              : " + Environment.OSVersion + (Environment.Is64BitOperatingSystem ? " (64bit)" : " (32bit)"));
            sb.AppendLine("プロセス        : " + (Environment.Is64BitProcess ? "64bit" : "32bit") + "  CLR " + Environment.Version);
            sb.AppendLine("カレントフォルダ: " + Environment.CurrentDirectory);
            sb.AppendLine("一時フォルダ    : " + Path.GetTempPath());

            List<string> drives = PathAnalyzer.ListNetworkDrives();
            sb.AppendLine("ネットワークドライブ: " + (drives.Count == 0 ? "(このプロセスからは見えません)" : string.Empty));
            foreach (string d in drives)
            {
                sb.AppendLine("    " + d);
            }

            return sb.ToString();
        }
    }
}
