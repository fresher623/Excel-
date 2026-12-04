using System;
using System.Diagnostics;
using System.IO;
using System.Windows.Forms;
using Microsoft.Win32;

namespace ExcelMergerSetup
{
    internal static class Uninstaller
    {
        private const string ProductName = "Excel 合并助手";
        private const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ExcelMerger";

        [STAThread]
        public static int Main(string[] args)
        {
            if (args.Length == 3 && args[0] == "/FINISH")
                return Finish(args[1], args[2]);

            bool silent = Array.Exists(args, arg => string.Equals(arg, "/S", StringComparison.OrdinalIgnoreCase));
            string dir = Path.GetDirectoryName(Application.ExecutablePath);
            if (!silent && MessageBox.Show(
                "卸载 Excel 合并助手？\n\n位置：" + dir + "\n\n会保留合并结果、自定义模板和其他资料。",
                ProductName, MessageBoxButtons.OKCancel, MessageBoxIcon.Question) != DialogResult.OK)
                return 0;

            try
            {
                string manifest = InstalledFiles.Resolve(dir, InstalledFiles.Manifest);
                if (!File.Exists(manifest))
                    throw new IOException("找不到安装文件清单。已保留目录中的文件。");
                CleanupFiles(dir);

                RemoveRegistration(dir);
                string helper = Path.Combine(Path.GetTempPath(), "ExcelMergerUninstall-" + Guid.NewGuid().ToString("N") + ".exe");
                File.Copy(Application.ExecutablePath, helper);
                Process.Start(helper, "/FINISH \"" + Application.ExecutablePath + "\"" + (silent ? " /S" : " /SHOW"));
                return 0;
            }
            catch (Exception ex)
            {
                Report("卸载未完成：" + ex.Message, silent, true);
                return 1;
            }
        }

        internal static void CleanupFiles(string dir)
        {
            foreach (var entry in InstalledFiles.Read(dir))
            {
                string path = InstalledFiles.Resolve(dir, entry.Key);
                if (File.Exists(path) && InstalledFiles.Hash(path) == entry.Value)
                    File.Delete(path);
            }
        }

        private static int Finish(string original, string displayMode)
        {
            bool silent = displayMode == "/S";
            try
            {
                if (!Path.IsPathRooted(original) || Path.GetFileName(original) != "uninstall.exe" ||
                    InstalledFiles.Hash(original) != InstalledFiles.Hash(Application.ExecutablePath))
                    throw new IOException("无法确认原卸载程序。");
                string manifest = InstalledFiles.Resolve(Path.GetDirectoryName(original), InstalledFiles.Manifest);
                if (!File.Exists(manifest)) throw new IOException("找不到安装文件清单。");
                for (int attempt = 0; ; attempt++)
                {
                    try { File.Delete(original); break; }
                    catch (IOException) { if (attempt >= 30) throw; }
                    catch (UnauthorizedAccessException) { if (attempt >= 30) throw; }
                    System.Threading.Thread.Sleep(300);
                }
                File.Delete(manifest);
                Report("卸载完成。合并结果、自定义模板和其他资料已保留。", silent, false);
                return 0;
            }
            catch (Exception ex)
            {
                Report("卸载清理未完成：" + ex.Message, silent, true);
                return 1;
            }
            finally
            {
                string command = "Start-Sleep -Seconds 2; Remove-Item -LiteralPath '" +
                    Application.ExecutablePath.Replace("'", "''") + "' -Force";
                string encoded = Convert.ToBase64String(System.Text.Encoding.Unicode.GetBytes(command));
                try
                {
                    Process.Start(new ProcessStartInfo("powershell.exe", "-NoProfile -NonInteractive -EncodedCommand " + encoded)
                    { CreateNoWindow = true, UseShellExecute = false });
                }
                catch { }
            }
        }

        private static void RemoveRegistration(string dir)
        {
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(UninstallKey))
            {
                string location = key == null ? null : key.GetValue("InstallLocation") as string;
                if (!string.Equals(location, dir, StringComparison.OrdinalIgnoreCase)) return;
            }
            string[] folders = {
                Environment.GetFolderPath(Environment.SpecialFolder.Programs),
                Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory)
            };
            foreach (string folder in folders)
                if (folder.Length > 0) File.Delete(Path.Combine(folder, ProductName + ".lnk"));
            Registry.CurrentUser.DeleteSubKeyTree(UninstallKey, false);
        }

        private static void Report(string message, bool silent, bool error)
        {
            if (error)
            {
                Console.Error.WriteLine(message);
                try { File.AppendAllText(Path.Combine(Path.GetTempPath(), "ExcelMergerUninstall.log"), message + Environment.NewLine); }
                catch { }
            }
            if (!silent)
                MessageBox.Show(message, ProductName, MessageBoxButtons.OK,
                    error ? MessageBoxIcon.Error : MessageBoxIcon.Information);
        }
    }
}
