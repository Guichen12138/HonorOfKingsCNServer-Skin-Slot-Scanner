using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;

namespace System.Runtime.CompilerServices
{
    internal static class IsExternalInit { }
}

namespace SkinViewer
{
    internal static class Compat
    {
        private const uint MOVEFILE_REPLACE_EXISTING = 0x00000001;
        private const uint MOVEFILE_WRITE_THROUGH = 0x00000008;

        [DllImport("kernel32.dll", EntryPoint = "MoveFileExW", SetLastError = true, CharSet = CharSet.Unicode, ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool MoveFileExW(string lpExistingFileName, string lpNewFileName, uint dwFlags);

        [DllImport("user32.dll", EntryPoint = "GetDpiForWindow", ExactSpelling = true)]
        private static extern uint GetDpiForWindow(IntPtr hwnd);

        [DllImport("user32.dll", EntryPoint = "GetDpiForSystem", ExactSpelling = true)]
        private static extern uint GetDpiForSystem();

        [DllImport("user32.dll", EntryPoint = "SetProcessDpiAwarenessContext", ExactSpelling = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool SetProcessDpiAwarenessContext(IntPtr value);

        public static void EnsurePerMonitorDpi()
        {
            try { SetProcessDpiAwarenessContext(new IntPtr(-4)); } catch { }
        }

        public static int ScalePx(int logicalPx, IntPtr hwnd)
        {
            uint dpi = 96;
            try
            {
                if (hwnd != IntPtr.Zero)
                {
                    uint wDpi = GetDpiForWindow(hwnd);
                    if (wDpi >= 72 && wDpi <= 576) dpi = wDpi;
                }
                if (dpi == 96)
                {
                    uint sDpi = GetDpiForSystem();
                    if (sDpi >= 72 && sDpi <= 576) dpi = sDpi;
                }
            }
            catch { }

            return (int)Math.Round(logicalPx * (dpi / 96.0));
        }

        public static string ProcessPath
        {
            get
            {
                try
                {
                    string? p = Process.GetCurrentProcess().MainModule?.FileName;
                    if (!string.IsNullOrEmpty(p)) return p!;
                }
                catch { }
                return Assembly.GetExecutingAssembly().Location;
            }
        }

        public static int ProcessId => Process.GetCurrentProcess().Id;

        public static int Clamp(int value, int min, int max) =>
            value < min ? min : (value > max ? max : value);

        public static long Clamp(long value, long min, long max) =>
            value < min ? min : (value > max ? max : value);

        public static bool ContainsIgnoreCase(this string source, string value) =>
            source is not null && value is not null && source.IndexOf(value, StringComparison.OrdinalIgnoreCase) >= 0;

        public static void MoveOverwrite(string sourceFileName, string destFileName)
        {
            if (MoveFileExW(sourceFileName, destFileName, MOVEFILE_REPLACE_EXISTING | MOVEFILE_WRITE_THROUGH))
            {
                return;
            }

            // 重命名失败时绝不先删目标文件。保留原文件属性和内容，提示用户重试。
            int error = Marshal.GetLastWin32Error();
            throw new IOException("原子替换文件失败。", new System.ComponentModel.Win32Exception(error));
        }

        public static void WriteExcelIfUnchanged(string path, byte[] bytes, string? expectedHash)
        {
            string tmpPath = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            try
            {
                using (var fs = new FileStream(tmpPath, FileMode.CreateNew, FileAccess.Write, FileShare.None))
                {
                    fs.Write(bytes, 0, bytes.Length);
                    fs.Flush(true);
                }
                if (expectedHash is null)
                {
                    // 首次安装或下载期间若另一窗口已创建文件，禁止覆盖。
                    File.Move(tmpPath, path);
                    return;
                }

                // 检查与点击更新之间可能已有人编辑表格。在替换前核对当时读取的原始内容。
                // Windows 替换目标前必须关闭读取句柄，避免把自身误判为 Excel 占用。
                using (var current = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.Read))
                {
                    if (!string.Equals(Sha256Hex(current), expectedHash, StringComparison.Ordinal))
                        throw new IOException("检查更新后本地表格已变化，已保留最新文件，请重新检查更新。");
                }
                MoveOverwrite(tmpPath, path);
            }
            finally
            {
                try { File.Delete(tmpPath); } catch (IOException) { } catch (UnauthorizedAccessException) { }
            }
        }

        public static string Sha256Hex(byte[] data)
        {
            using var stream = new MemoryStream(data, writable: false);
            return Sha256Hex(stream);
        }

        private static string Sha256Hex(Stream data)
        {
            using var sha = SHA256.Create();
            byte[] hash = sha.ComputeHash(data);
            char[] chars = new char[hash.Length * 2];
            const string hex = "0123456789ABCDEF";
            for (int i = 0; i < hash.Length; i++)
            {
                byte b = hash[i];
                chars[i * 2] = hex[b >> 4];
                chars[i * 2 + 1] = hex[b & 0x0F];
            }
            return new string(chars);
        }

        public static void Deconstruct<TKey, TValue>(this KeyValuePair<TKey, TValue> kvp, out TKey key, out TValue value)
        {
            key = kvp.Key;
            value = kvp.Value;
        }
    }
}
