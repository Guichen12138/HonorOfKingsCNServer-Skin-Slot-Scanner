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

            if (File.Exists(destFileName))
            {
                File.SetAttributes(destFileName, FileAttributes.Normal);
                File.Delete(destFileName);
            }
            File.Move(sourceFileName, destFileName);
        }

        public static string Sha256Hex(byte[] data)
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
