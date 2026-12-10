using System;
using System.ComponentModel;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Win32.SafeHandles;

namespace ExcelEditTest.Diagnostics
{
    /// <summary>
    /// 保存先テスト用の Win32 API 呼び出し。
    /// .NET Framework の File.Replace は REPLACEFILE_IGNORE_ACL_ERRORS を指定できないため、
    /// ReplaceFileW などを直接呼んでフラグごとの違いを確かめる。
    /// 失敗時は Win32 エラーコードを HResult (0x8007xxxx) に入れた IOException を投げる。
    /// </summary>
    internal static class NativeFileApi
    {
        public const uint REPLACEFILE_WRITE_THROUGH = 0x00000001;
        public const uint REPLACEFILE_IGNORE_MERGE_ERRORS = 0x00000002;
        public const uint REPLACEFILE_IGNORE_ACL_ERRORS = 0x00000004;

        public const uint MOVEFILE_REPLACE_EXISTING = 0x00000001;
        public const uint MOVEFILE_WRITE_THROUGH = 0x00000008;

        // アクセス権 (CreateFile の dwDesiredAccess)
        public const uint FILE_READ_DATA = 0x00000001;
        public const uint FILE_WRITE_DATA = 0x00000002;
        public const uint FILE_WRITE_ATTRIBUTES = 0x00000100;
        public const uint DELETE = 0x00010000;
        public const uint READ_CONTROL = 0x00020000;
        public const uint WRITE_DAC = 0x00040000;
        public const uint WRITE_OWNER = 0x00080000;
        public const uint SYNCHRONIZE = 0x00100000;
        public const uint GENERIC_WRITE = 0x40000000;
        public const uint GENERIC_READ = 0x80000000;

        private const uint FILE_SHARE_READ = 0x00000001;
        private const uint FILE_SHARE_WRITE = 0x00000002;
        private const uint FILE_SHARE_DELETE = 0x00000004;
        private const uint OPEN_EXISTING = 3;
        private const uint FILE_ATTRIBUTE_NORMAL = 0x00000080;

        /// <summary>ReplaceFileW を呼ぶ。backupPath は null 可。</summary>
        public static void ReplaceFile(string replacementPath, string replacedPath, string backupPath, uint flags)
        {
            if (!ReplaceFileW(replacedPath, replacementPath, backupPath, flags, IntPtr.Zero, IntPtr.Zero))
            {
                ThrowLastError("ReplaceFileW (flags=0x" + flags.ToString("X") + ")", Marshal.GetLastWin32Error());
            }
        }

        /// <summary>MoveFileExW を呼ぶ。</summary>
        public static void MoveFileEx(string source, string dest, uint flags)
        {
            if (!MoveFileExW(source, dest, flags))
            {
                ThrowLastError("MoveFileExW (flags=0x" + flags.ToString("X") + ")", Marshal.GetLastWin32Error());
            }
        }

        /// <summary>
        /// 指定したアクセス権だけを要求して既存ファイルを開き、すぐ閉じる。
        /// 開けなければ Win32 エラー付きの IOException を投げる。
        /// </summary>
        public static void ProbeOpen(string path, uint desiredAccess, string accessName)
        {
            using (SafeFileHandle h = CreateFileW(
                path,
                desiredAccess,
                FILE_SHARE_READ | FILE_SHARE_WRITE | FILE_SHARE_DELETE,
                IntPtr.Zero,
                OPEN_EXISTING,
                FILE_ATTRIBUTE_NORMAL,
                IntPtr.Zero))
            {
                if (h.IsInvalid)
                {
                    ThrowLastError("CreateFileW (" + accessName + ")", Marshal.GetLastWin32Error());
                }
            }
        }

        /// <summary>パスが属するボリュームのファイルシステム名 (NTFS 等) を返す。取れなければ null。</summary>
        public static string GetFileSystemName(string path)
        {
            try
            {
                string root = Path.GetPathRoot(Path.GetFullPath(path));
                if (string.IsNullOrEmpty(root))
                {
                    return null;
                }

                if (!root.EndsWith("\\", StringComparison.Ordinal))
                {
                    root += "\\";
                }

                var volName = new StringBuilder(261);
                var fsName = new StringBuilder(261);
                uint serial, maxLen, fsFlags;
                if (!GetVolumeInformationW(root, volName, volName.Capacity, out serial, out maxLen, out fsFlags, fsName, fsName.Capacity))
                {
                    return "(取得失敗 Win32=" + Marshal.GetLastWin32Error() + ")";
                }

                return fsName + " (flags=0x" + fsFlags.ToString("X8") + ", " +
                       ((fsFlags & 0x00000008) != 0 ? "ACL対応" : "ACL非対応") + ")";
            }
            catch (Exception ex)
            {
                return "(取得失敗: " + ex.Message + ")";
            }
        }

        private static void ThrowLastError(string api, int code)
        {
            string text = new Win32Exception(code).Message;
            throw new IOException(api + " が失敗: " + text + " (Win32=" + code + ")", unchecked((int)0x80070000) | (code & 0xFFFF));
        }

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool ReplaceFileW(
            string lpReplacedFileName,
            string lpReplacementFileName,
            string lpBackupFileName,
            uint dwReplaceFlags,
            IntPtr lpExclude,
            IntPtr lpReserved);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileExW(string lpExistingFileName, string lpNewFileName, uint dwFlags);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        private static extern SafeFileHandle CreateFileW(
            string lpFileName,
            uint dwDesiredAccess,
            uint dwShareMode,
            IntPtr lpSecurityAttributes,
            uint dwCreationDisposition,
            uint dwFlagsAndAttributes,
            IntPtr hTemplateFile);

        [DllImport("kernel32.dll", CharSet = CharSet.Unicode, SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool GetVolumeInformationW(
            string lpRootPathName,
            StringBuilder lpVolumeNameBuffer,
            int nVolumeNameSize,
            out uint lpVolumeSerialNumber,
            out uint lpMaximumComponentLength,
            out uint lpFileSystemFlags,
            StringBuilder lpFileSystemNameBuffer,
            int nFileSystemNameSize);
    }
}
