using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace OfficeDrawIo
{
    public static class Util
    {
        public const string OfficeDrawIoPayloadPrexix = "office-drawio";
        public const string OfficeDrawIoLinkPrefix = "office-drawio-link";

        public static bool IsEmbeddedPayload(string title)
        {
            return !string.IsNullOrEmpty(title)
                && title.StartsWith($"{OfficeDrawIoPayloadPrexix}:", StringComparison.Ordinal);
        }

        public static bool IsLinkedPayload(string title)
        {
            return !string.IsNullOrEmpty(title)
                && title.StartsWith($"{OfficeDrawIoLinkPrefix}:", StringComparison.Ordinal);
        }

        public static bool IsDrawIoShapeTitle(string title)
        {
            return IsEmbeddedPayload(title) || IsLinkedPayload(title);
        }

        public static bool IsRawDrawIoFile(string path)
        {
            return !string.IsNullOrEmpty(path)
                && path.EndsWith(".drawio", StringComparison.OrdinalIgnoreCase);
        }

        public static bool IsSupportedDrawIoFile(string path)
        {
            return !string.IsNullOrEmpty(path)
                && (path.EndsWith(".drawio", StringComparison.OrdinalIgnoreCase)
                    || path.EndsWith(".drawio.png", StringComparison.OrdinalIgnoreCase));
        }

        public static string EncodeLinkedFile(string path)
        {
            return $"{OfficeDrawIoLinkPrefix}:{Path.GetFullPath(path)}";
        }

        public static string DecodeLinkedFile(string encoded)
        {
            return encoded.Substring($"{OfficeDrawIoLinkPrefix}:".Length);
        }

        public static string PromptSelectDrawIoFile(string dialogTitle)
        {
            using (var dlg = new OpenFileDialog())
            {
                dlg.Title = dialogTitle;
                dlg.Filter = "Draw.io Files (*.drawio;*.drawio.png)|*.drawio;*.drawio.png";
                dlg.CheckFileExists = true;
                dlg.Multiselect = false;

                if (dlg.ShowDialog() != DialogResult.OK)
                    return null;

                if (!IsSupportedDrawIoFile(dlg.FileName))
                {
                    MessageBox.Show(
                        "Only .drawio or .drawio.png files can be imported.",
                        dialogTitle,
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning);
                    return null;
                }

                return Path.GetFullPath(dlg.FileName);
            }
        }

        public static string PrepareDisplayPng(string drawIoExePath, string sourceFilePath, string renderDir, out bool isTransientPng)
        {
            if (!IsRawDrawIoFile(sourceFilePath))
            {
                isTransientPng = false;
                return sourceFilePath;
            }

            if (!Directory.Exists(renderDir))
                Directory.CreateDirectory(renderDir);

            var outPng = Path.Combine(renderDir, $"render_{Guid.NewGuid():N}.png");
            var psi = new ProcessStartInfo
            {
                FileName = drawIoExePath,
                Arguments = $"-x -f png -s 2 -o \"{outPng}\" \"{sourceFilePath}\"",
                UseShellExecute = false,
                CreateNoWindow = true,
                WindowStyle = ProcessWindowStyle.Hidden
            };

            using (var proc = Process.Start(psi))
            {
                if (proc == null || !proc.WaitForExit(30000) || proc.ExitCode != 0 || !File.Exists(outPng))
                    throw new IOException($"Failed to render PNG preview from '{sourceFilePath}' using draw.io CLI.");
            }

            isTransientPng = true;
            return outPng;
        }

        public static byte[] FileReadAllBytes(string path)
        {

            using (FileStream fileStream = new FileStream(
                path,
                FileMode.Open,
                FileAccess.Read,
                FileShare.ReadWrite))
            {
                return fileStream.ReadAllBytes();
            }

        }

        public static string EncodePngFile(string path)
        {
            var pngBytes = FileReadAllBytes(path);
            var encoder = new BasE91();
            var pngEncoded = encoder.Encode(pngBytes).ToString();

            var encoded = $"{OfficeDrawIoPayloadPrexix}:{pngEncoded}";

            return encoded;
        }

        public static byte[] DecodePngFile(string encoded)
        {
            encoded = encoded.Substring($"{OfficeDrawIoPayloadPrexix}:".Length);
            var encoder = new BasE91();
            var pngBytes = encoder.Decode(encoded).ToArray();

            return pngBytes;
        }
    }

    public class LinkedFileWatcher : IDisposable
    {
        private readonly object _lock = new object();
        private readonly Dictionary<string, FileSystemWatcher> _dirWatchers = new Dictionary<string, FileSystemWatcher>(StringComparer.OrdinalIgnoreCase);
        private readonly HashSet<string> _watchedFiles = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        private readonly Dictionary<string, DateTime> _lastTriggered = new Dictionary<string, DateTime>(StringComparer.OrdinalIgnoreCase);
        private readonly Action<string> _onChanged;

        public LinkedFileWatcher(Action<string> onChanged)
        {
            _onChanged = onChanged;
        }

        public void WatchFile(string filePath)
        {
            if (string.IsNullOrEmpty(filePath))
                return;

            var fullPath = Path.GetFullPath(filePath);
            var dir = Path.GetDirectoryName(fullPath);
            if (string.IsNullOrEmpty(dir) || !Directory.Exists(dir))
                return;

            lock (_lock)
            {
                _watchedFiles.Add(fullPath);

                if (!_dirWatchers.ContainsKey(dir))
                {
                    var watcher = new FileSystemWatcher(dir)
                    {
                        NotifyFilter = NotifyFilters.LastWrite | NotifyFilters.FileName | NotifyFilters.Size,
                        IncludeSubdirectories = false,
                        EnableRaisingEvents = true
                    };
                    watcher.Changed += HandleEvent;
                    watcher.Created += HandleEvent;
                    watcher.Renamed += HandleRenamedEvent;
                    _dirWatchers[dir] = watcher;
                }
            }
        }

        private void HandleEvent(object sender, FileSystemEventArgs e)
        {
            TryNotify(e.FullPath);
        }

        private void HandleRenamedEvent(object sender, RenamedEventArgs e)
        {
            TryNotify(e.FullPath);
        }

        private void TryNotify(string fullPath)
        {
            if (string.IsNullOrEmpty(fullPath))
                return;

            string normalized;
            try { normalized = Path.GetFullPath(fullPath); } catch { return; }

            lock (_lock)
            {
                if (!_watchedFiles.Contains(normalized))
                    return;

                var now = DateTime.UtcNow;
                if (_lastTriggered.TryGetValue(normalized, out var prev) && (now - prev).TotalMilliseconds < 800)
                    return;

                _lastTriggered[normalized] = now;
            }

            Task.Run(() =>
            {
                Thread.Sleep(300);
                if (File.Exists(normalized))
                    _onChanged?.Invoke(normalized);
            });
        }

        public void Dispose()
        {
            lock (_lock)
            {
                foreach (var w in _dirWatchers.Values)
                {
                    try { w.Dispose(); } catch { }
                }
                _dirWatchers.Clear();
                _watchedFiles.Clear();
                _lastTriggered.Clear();
            }
        }
    }
}
