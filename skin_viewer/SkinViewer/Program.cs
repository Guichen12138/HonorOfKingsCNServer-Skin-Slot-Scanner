using System;
using System.IO;
using System.Linq;
using System.Net;
using System.Windows.Forms;

namespace SkinViewer;

internal static class Program
{
    [STAThread]
    static int Main(string[] args)
    {
        Compat.EnsurePerMonitorDpi();

        // 启用 TLS 1.2 / TLS 1.3 并放宽单域名默认并发连接上限（.NET Framework 默认仅 2 条）
        try
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12 | (SecurityProtocolType)12288;
        }
        catch
        {
            ServicePointManager.SecurityProtocol |= SecurityProtocolType.Tls12;
        }
        ServicePointManager.DefaultConnectionLimit = 32;

        string baseDir = AppDomain.CurrentDomain.BaseDirectory.TrimEnd(Path.DirectorySeparatorChar, Path.AltDirectorySeparatorChar);
        AppConfig.CleanupOldUpgradeFiles(baseDir);

        // 支持命令行静默安装：Setup.exe --silent-install <dir> [--with-shortcuts]
        int silentIdx = Array.FindIndex(args, a => string.Equals(a, "--silent-install", StringComparison.OrdinalIgnoreCase));
        if (silentIdx >= 0 && silentIdx + 1 < args.Length)
        {
            bool withShortcuts = args.Any(a => string.Equals(a, "--with-shortcuts", StringComparison.OrdinalIgnoreCase));
            try
            {
                SetupForm.PerformInstall(
                    args[silentIdx + 1],
                    createDesktopShortcut: withShortcuts,
                    createStartMenuAndRegistry: withShortcuts);
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                return 1;
            }
        }

        Application.EnableVisualStyles();
        Application.SetCompatibleTextRenderingDefault(false);

        bool forceSetup = args.Any(a => string.Equals(a, "--setup", StringComparison.OrdinalIgnoreCase));
        bool forceViewer = args.Any(a => string.Equals(a, "--viewer", StringComparison.OrdinalIgnoreCase));
        bool justUpgraded = args.Any(a => string.Equals(a, "--upgraded", StringComparison.OrdinalIgnoreCase));

        string exeName = Path.GetFileName(Compat.ProcessPath);
        bool nameIsSetup = exeName.ContainsIgnoreCase("Setup")
                        || exeName.ContainsIgnoreCase("安装");

        bool hasInstalledFiles = File.Exists(Path.Combine(baseDir, AppConfig.ExcelFileName))
                              || File.Exists(Path.Combine(baseDir, AppConfig.UninstallFileName));

        bool runAsSetup = forceSetup || (!forceViewer && (nameIsSetup || !hasInstalledFiles));

        if (runAsSetup)
        {
            Application.Run(new SetupForm());
        }
        else
        {
            Application.Run(new ViewerForm(justUpgraded));
        }

        return 0;
    }
}
