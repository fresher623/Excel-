using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;

namespace ExcelMergerSetup
{
    internal static class InstalledFiles
    {
        public const string Manifest = "installed-files.txt";

        public static string Resolve(string directory, string relative)
        {
            string root = Path.GetFullPath(directory).TrimEnd(Path.DirectorySeparatorChar) + Path.DirectorySeparatorChar;
            string target = Path.GetFullPath(Path.Combine(root, relative));
            if (Path.IsPathRooted(relative) || !target.StartsWith(root, StringComparison.OrdinalIgnoreCase))
                throw new IOException("无效的安装文件路径：" + relative);
            for (string path = target; path.Length >= root.Length - 1; path = Path.GetDirectoryName(path))
            {
                if ((File.Exists(path) || Directory.Exists(path)) &&
                    (File.GetAttributes(path) & FileAttributes.ReparsePoint) != 0)
                    throw new IOException("安装目录含重定向路径：" + path);
                if (path.Length == root.Length - 1) break;
            }
            return target;
        }

        public static string Hash(string path)
        {
            using (SHA256 sha = SHA256.Create())
            using (Stream stream = File.OpenRead(path))
                return BitConverter.ToString(sha.ComputeHash(stream)).Replace("-", "");
        }

        public static Dictionary<string, string> Read(string directory)
        {
            var files = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
            string manifest = Resolve(directory, Manifest);
            if (!File.Exists(manifest)) return files;
            foreach (string line in File.ReadLines(manifest))
            {
                string[] entry = line.Split(new[] { '\t' }, 2);
                if (entry.Length != 2 || entry[0].Length != 64)
                    throw new IOException("安装文件清单损坏。");
                files.Add(entry[1], entry[0]);
            }
            return files;
        }

        public static void Save(string directory, Dictionary<string, string> files)
        {
            string target = Resolve(directory, Manifest);
            WriteFile(target, stream =>
            {
                using (var writer = new StreamWriter(stream))
                    foreach (var entry in files) writer.WriteLine(entry.Value + "\t" + entry.Key);
            });
        }

        public static void WriteFile(string target, Action<Stream> write)
        {
            string temporary = Path.Combine(Path.GetDirectoryName(target), Guid.NewGuid().ToString("N") + ".tmp");
            try
            {
                using (var stream = new FileStream(temporary, FileMode.CreateNew, FileAccess.Write))
                    write(stream);
                if (File.Exists(target)) File.Replace(temporary, target, null);
                else File.Move(temporary, target);
            }
            finally
            {
                if (File.Exists(temporary)) File.Delete(temporary);
            }
        }
    }
}
