using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Windows.Forms;
using Microsoft.Win32;

namespace ExcelMergerSetup
{
    internal static class Info
    {
        public const string ProductName = "Excel 合并助手";
        public const string Version = "1.10.0";
        public const string Publisher = "内部工具";
        public const string ExeName = "Excel合并助手.exe";
        public const string UninstallExeName = "uninstall.exe";
        public const string UninstallKey = @"Software\Microsoft\Windows\CurrentVersion\Uninstall\ExcelMerger";
        public const string PayloadResource = "payload.zip";
        public const string UninstallResource = "uninstall.exe";

        public static string DefaultDir()
        {
            string local = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
            return Path.Combine(local, "Excel合并助手");
        }
    }

    internal static class Installer
    {
        /// <summary>执行安装；返回无法完成但不影响使用的警告项（例如快捷方式被策略拦截）。</summary>
        public static List<string> Install(string dir, bool desktopShortcut, Action<string> status)
        {
            List<string> warnings = new List<string>();
            dir = dir.Trim();
            if (dir.Length == 0) throw new Exception("安装位置不能为空。");
            if (!Path.IsPathRooted(dir)) throw new Exception("请填写完整的安装路径，例如 D:\\Tools\\Excel合并助手。");
            dir = Path.GetFullPath(dir);
            if (dir.TrimEnd('\\', '/') == Path.GetPathRoot(dir).TrimEnd('\\', '/'))
                throw new IOException("请选择专用安装目录，不能直接安装到磁盘根目录。");

            if (status != null) status("正在创建目录…");
            Directory.CreateDirectory(dir);

            if (status != null) status("正在释放程序文件…");
            var ownedFiles = InstalledFiles.Read(dir);
            bool legacy = IsLegacyInstall(dir);
            try
            {
                ExtractPayload(dir, ownedFiles, legacy);
            }
            finally
            {
                if (ownedFiles.Count > 0) InstalledFiles.Save(dir, ownedFiles);
            }

            if (status != null) status("正在登记卸载信息…");
            ExtractUninstaller(dir);
            try
            {
                WriteRegistry(dir);
            }
            catch (Exception ex)
            {
                warnings.Add("写入卸载信息失败（控制面板里可能看不到本程序）：" + ex.Message);
            }

            if (status != null) status("正在创建快捷方式…");
            string exe = Path.Combine(dir, Info.ExeName);
            string startMenu = Path.Combine(
                Environment.GetFolderPath(Environment.SpecialFolder.Programs), Info.ProductName + ".lnk");
            try
            {
                CreateShortcut(startMenu, exe, dir);
            }
            catch (Exception ex)
            {
                warnings.Add("创建开始菜单快捷方式失败（可以直接从安装目录启动）：" + ex.Message);
            }
            if (desktopShortcut)
            {
                string desktop = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory), Info.ProductName + ".lnk");
                try
                {
                    CreateShortcut(desktop, exe, dir);
                }
                catch (Exception ex)
                {
                    warnings.Add("创建桌面快捷方式失败：" + ex.Message);
                }
            }

            return warnings;
        }

        private static bool IsLegacyInstall(string dir)
        {
            using (RegistryKey key = Registry.CurrentUser.OpenSubKey(Info.UninstallKey))
            {
                string location = key == null ? null : key.GetValue("InstallLocation") as string;
                return location != null && (key.GetValue("DisplayVersion") as string) == "1.0.0" &&
                    string.Equals(Path.GetFullPath(location).TrimEnd('\\'), dir.TrimEnd('\\'), StringComparison.OrdinalIgnoreCase) &&
                    File.Exists(Path.Combine(dir, Info.UninstallExeName));
            }
        }

        private static void ExtractPayload(string dir, Dictionary<string, string> ownedFiles, bool legacy)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream stream = asm.GetManifestResourceStream(Info.PayloadResource))
            {
                if (stream == null) throw new Exception("安装包损坏：缺少程序文件。");
                using (ZipArchive zip = new ZipArchive(stream, ZipArchiveMode.Read))
                {
                    var plan = new List<KeyValuePair<ZipArchiveEntry, string>>();
                    foreach (ZipArchiveEntry entry in zip.Entries)
                    {
                        if (entry.Name.Length == 0) continue;
                        string relative = entry.FullName.Replace('/', Path.DirectorySeparatorChar);
                        string target = InstalledFiles.Resolve(dir, relative);
                        if (File.Exists(target))
                        {
                            string hash;
                            bool matches = ownedFiles.TryGetValue(relative, out hash) && InstalledFiles.Hash(target) == hash;
                            bool runtime = relative.Equals(Info.ExeName, StringComparison.OrdinalIgnoreCase) ||
                                relative.StartsWith("_internal\\", StringComparison.OrdinalIgnoreCase);
                            if (!runtime && !matches) continue;
                            if (!matches && !legacy)
                                throw new IOException("安装文件与已有文件冲突：" + target);
                        }
                        plan.Add(new KeyValuePair<ZipArchiveEntry, string>(entry, relative));
                    }
                    string uninstaller = InstalledFiles.Resolve(dir, Info.UninstallExeName);
                    if (File.Exists(uninstaller) && !legacy && !File.Exists(InstalledFiles.Resolve(dir, InstalledFiles.Manifest)))
                        throw new IOException("安装目录中已有同名卸载程序：" + uninstaller);
                    foreach (var item in plan)
                    {
                        string target = InstalledFiles.Resolve(dir, item.Value);
                        Directory.CreateDirectory(Path.GetDirectoryName(target));
                        using (Stream input = item.Key.Open())
                            InstalledFiles.WriteFile(target, input.CopyTo);
                        ownedFiles[item.Value] = InstalledFiles.Hash(target);
                    }
                }
            }
        }

        private static void ExtractUninstaller(string dir)
        {
            Assembly asm = Assembly.GetExecutingAssembly();
            using (Stream stream = asm.GetManifestResourceStream(Info.UninstallResource))
            {
                if (stream == null) throw new IOException("安装包缺少卸载程序。");
                string target = InstalledFiles.Resolve(dir, Info.UninstallExeName);
                InstalledFiles.WriteFile(target, stream.CopyTo);
            }
        }

        public static void CreateShortcut(string linkPath, string targetPath, string workDir)
        {
            Type shellType = Type.GetTypeFromProgID("WScript.Shell");
            if (shellType == null) return;
            object shell = Activator.CreateInstance(shellType);
            object shortcut = shellType.InvokeMember(
                "CreateShortcut", BindingFlags.InvokeMethod, null, shell, new object[] { linkPath });
            Type t = shortcut.GetType();
            t.InvokeMember("TargetPath", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath });
            t.InvokeMember("WorkingDirectory", BindingFlags.SetProperty, null, shortcut, new object[] { workDir });
            t.InvokeMember("IconLocation", BindingFlags.SetProperty, null, shortcut, new object[] { targetPath + ",0" });
            t.InvokeMember("Description", BindingFlags.SetProperty, null, shortcut, new object[] { "把多份同格式 Excel 合并成一张标准表" });
            t.InvokeMember("Save", BindingFlags.InvokeMethod, null, shortcut, null);
        }

        private static void WriteRegistry(string dir)
        {
            using (RegistryKey key = Registry.CurrentUser.CreateSubKey(Info.UninstallKey))
            {
                string exe = Path.Combine(dir, Info.ExeName);
                string uninstall = Path.Combine(dir, Info.UninstallExeName);
                key.SetValue("DisplayName", Info.ProductName);
                key.SetValue("DisplayVersion", Info.Version);
                key.SetValue("Publisher", Info.Publisher);
                key.SetValue("DisplayIcon", exe);
                key.SetValue("InstallLocation", dir);
                key.SetValue("UninstallString", "\"" + uninstall + "\"");
                key.SetValue("QuietUninstallString", "\"" + uninstall + "\" /S");
                key.SetValue("InstallDate", DateTime.Now.ToString("yyyyMMdd"));
                key.SetValue("NoModify", 1, RegistryValueKind.DWord);
                key.SetValue("NoRepair", 1, RegistryValueKind.DWord);
                try { key.SetValue("EstimatedSize", EstimateSizeKb(dir), RegistryValueKind.DWord); }
                catch (Exception) { }
            }
            using (RegistryKey app = Registry.CurrentUser.CreateSubKey(@"Software\" + Info.ProductName))
            {
                app.SetValue("InstallPath", dir);
            }
        }

        private static int EstimateSizeKb(string dir)
        {
            long total = 0;
            try
            {
                foreach (string f in Directory.GetFiles(dir, "*", SearchOption.AllDirectories))
                {
                    try { total += new FileInfo(f).Length; }
                    catch (Exception) { }
                }
            }
            catch (Exception) { }
            return (int)(total / 1024);
        }
    }

    internal class SetupForm : Form
    {
        private TextBox _path;
        private CheckBox _desktop;
        private Button _install;
        private Button _cancel;
        private Label _status;
        private ProgressBar _bar;
        private readonly string _forcedDir;
        private readonly bool _noShortcut;

        public SetupForm(string forcedDir, bool noShortcut)
        {
            _forcedDir = forcedDir;
            _noShortcut = noShortcut;
            BuildUi();
        }

        private void BuildUi()
        {
            Text = Info.ProductName + " 安装程序";
            Font = new Font("Microsoft YaHei UI", 9F);
            FormBorderStyle = FormBorderStyle.FixedDialog;
            MaximizeBox = false;
            MinimizeBox = false;
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(560, 300);
            BackColor = Color.White;

            Label title = new Label();
            title.Text = Info.ProductName;
            title.Font = new Font("Microsoft YaHei UI", 15F, FontStyle.Bold);
            title.ForeColor = Color.FromArgb(31, 41, 55);
            title.Location = new Point(24, 20);
            title.AutoSize = true;
            Controls.Add(title);

            Label sub = new Label();
            sub.Text = "多份 Excel 合并成一张标准表 · 完全离线 · 版本 " + Info.Version;
            sub.ForeColor = Color.FromArgb(107, 114, 128);
            sub.Location = new Point(26, 56);
            sub.AutoSize = true;
            Controls.Add(sub);

            Label where = new Label();
            where.Text = "安装位置";
            where.Location = new Point(26, 96);
            where.AutoSize = true;
            Controls.Add(where);

            _path = new TextBox();
            _path.Text = _forcedDir != null ? _forcedDir : Info.DefaultDir();
            _path.Location = new Point(96, 93);
            _path.Width = 360;
            Controls.Add(_path);

            Button browse = new Button();
            browse.Text = "浏览…";
            browse.Location = new Point(462, 91);
            browse.Width = 72;
            browse.Height = 26;
            browse.Click += OnBrowse;
            Controls.Add(browse);

            _desktop = new CheckBox();
            _desktop.Text = "同时创建桌面快捷方式（开始菜单快捷方式总会创建）";
            _desktop.Checked = !_noShortcut;
            _desktop.Location = new Point(96, 128);
            _desktop.AutoSize = true;
            Controls.Add(_desktop);

            _status = new Label();
            _status.Text = "将安装到：" + _path.Text;
            _status.ForeColor = Color.FromArgb(107, 114, 128);
            _status.Location = new Point(26, 170);
            _status.AutoSize = true;
            Controls.Add(_status);
            _path.TextChanged += delegate { _status.Text = "将安装到：" + _path.Text; };

            _bar = new ProgressBar();
            _bar.Style = ProgressBarStyle.Marquee;
            _bar.MarqueeAnimationSpeed = 0;
            _bar.Location = new Point(26, 196);
            _bar.Width = 508;
            _bar.Height = 8;
            Controls.Add(_bar);

            _install = new Button();
            _install.Text = "开始安装";
            _install.Location = new Point(346, 232);
            _install.Width = 100;
            _install.Height = 34;
            _install.Click += OnInstall;
            Controls.Add(_install);

            _cancel = new Button();
            _cancel.Text = "取消";
            _cancel.Location = new Point(456, 232);
            _cancel.Width = 78;
            _cancel.Height = 34;
            _cancel.Click += delegate { Close(); };
            Controls.Add(_cancel);

            AcceptButton = _install;
        }

        private void OnBrowse(object sender, EventArgs e)
        {
            using (FolderBrowserDialog dialog = new FolderBrowserDialog())
            {
                dialog.Description = "选择安装位置";
                if (dialog.ShowDialog() == DialogResult.OK)
                    _path.Text = Path.Combine(dialog.SelectedPath, Info.ProductName);
            }
        }

        private void OnInstall(object sender, EventArgs e)
        {
            string dir = _path.Text.Trim();
            _install.Enabled = false;
            _cancel.Enabled = false;
            _bar.MarqueeAnimationSpeed = 30;
            Cursor = Cursors.WaitCursor;

            try
            {
                List<string> warnings = Installer.Install(dir, _desktop.Checked, delegate(string message)
                {
                    _status.Text = message;
                    Application.DoEvents();
                });
                _bar.MarqueeAnimationSpeed = 0;
                Cursor = Cursors.Default;
                _status.Text = "安装完成。";
                Hide();
                string extra = "";
                if (warnings.Count > 0)
                {
                    extra = "\n\n以下是未完成的步骤（不影响使用）：\n· " + string.Join("\n· ", warnings.ToArray());
                }
                DialogResult run = MessageBox.Show(
                    "「" + Info.ProductName + "」已安装完成。\n\n安装位置：" + dir +
                    "\n\n可以从开始菜单打开，现在要直接运行吗？" + extra,
                    Info.ProductName, MessageBoxButtons.YesNo, MessageBoxIcon.Information);
                if (run == DialogResult.Yes)
                {
                    try { System.Diagnostics.Process.Start(Path.Combine(dir, Info.ExeName)); }
                    catch (Exception) { }
                }
                Close();
            }
            catch (Exception ex)
            {
                _bar.MarqueeAnimationSpeed = 0;
                Cursor = Cursors.Default;
                _status.Text = "安装失败。";
                _install.Enabled = true;
                _cancel.Enabled = true;
                MessageBox.Show(
                    "安装失败：\n" + ex.Message + "\n\n如果是权限问题，请换一个安装位置（如 D 盘或桌面）。",
                    Info.ProductName, MessageBoxButtons.OK, MessageBoxIcon.Error);
            }
        }
    }

    internal static class Program
    {
        internal static void Log(string message)
        {
            try
            {
                string path = Path.Combine(Path.GetTempPath(), "ExcelMergerSetup.log");
                File.AppendAllText(path, DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss") + "  " + message + Environment.NewLine);
            }
            catch (Exception) { }
        }

        private static bool HasArg(string[] args, string key)
        {
            foreach (string a in args)
                if (string.Equals(a, key, StringComparison.OrdinalIgnoreCase)) return true;
            return false;
        }

        private static string ArgValue(string[] args, string prefix)
        {
            foreach (string a in args)
                if (a.StartsWith(prefix, StringComparison.OrdinalIgnoreCase))
                    return a.Substring(prefix.Length).Trim('"');
            return null;
        }

        [STAThread]
        public static void Main(string[] args)
        {
            // 自检用：只创建一个快捷方式然后退出，便于在受限环境里验证这段代码
            string testLink = ArgValue(args, "/TESTLNK=");
            if (testLink != null)
            {
                try
                {
                    string target = ArgValue(args, "/TARGET=");
                    Installer.CreateShortcut(testLink, target, Path.GetDirectoryName(target));
                    Log("testlnk ok -> " + testLink);
                    Environment.Exit(0);
                }
                catch (Exception ex)
                {
                    Log("testlnk FAILED: " + ex);
                    Environment.Exit(1);
                }
                return;
            }

            bool silent = HasArg(args, "/S");
            string dir = ArgValue(args, "/DIR=");
            bool noShortcut = HasArg(args, "/NOSHORTCUT");

            if (silent)
            {
                try
                {
                    string target = dir != null ? dir : Info.DefaultDir();
                    Log("install start -> " + target);
                    List<string> warnings = Installer.Install(target, !noShortcut, null);
                    foreach (string w in warnings)
                    {
                        Log("警告：" + w);
                        Console.Error.WriteLine("警告：" + w);
                    }
                    Log("install ok");
                    Environment.Exit(0);
                }
                catch (Exception ex)
                {
                    Log("install FAILED: " + ex);
                    Console.Error.WriteLine(ex.Message);
                    Environment.Exit(1);
                }
                return;
            }

            Application.EnableVisualStyles();
            Application.SetCompatibleTextRenderingDefault(false);
            Application.Run(new SetupForm(dir, noShortcut));
        }
    }
}
