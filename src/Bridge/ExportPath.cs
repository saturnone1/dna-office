using System;
using System.IO;

namespace AgentOffice.Bridge
{
/// <summary>Export target resolution shared by every app's export actions.</summary>
    internal static class ExportPath
    {
/// <summary>Resolve the output path for an export.</summary>
        internal static string Resolve(string explicitPath, string baseName, string extension)
        {
            if (!string.IsNullOrWhiteSpace(explicitPath))
            {
                var path = Path.GetFullPath(explicitPath);
                if (!string.Equals(Path.GetExtension(path), extension, StringComparison.OrdinalIgnoreCase))
                    throw new BridgeException("INVALID_PARAMS", "Use a " + extension + " output filename.");
                if (File.Exists(path))
                    throw new BridgeException("FILE_EXISTS", "The output file already exists. Choose another filename.");
                return path;
            }

            var dir = Taskpane.HostSettings.ExportDirectory;
            if (string.IsNullOrWhiteSpace(dir))
            {
                dir = Path.Combine(
                    Environment.GetFolderPath(Environment.SpecialFolder.MyDocuments),
                    "AgentOffice");
            }
            Directory.CreateDirectory(dir);

            var name = SanitizeFileName(baseName);
            if (name.Length == 0) name = "export";
            var output = Path.GetFullPath(Path.Combine(dir, name + extension));
            for (var i = 2; File.Exists(output); i++)
                output = Path.GetFullPath(Path.Combine(dir, name + " (" + i + ")" + extension));
            return output;
        }

        internal static void WriteNew(string path, Action<string> export)
        {
            var directory = Path.GetDirectoryName(path);
            if (!Directory.Exists(directory))
                throw new BridgeException("INVALID_PARAMS", "The output folder does not exist.");
            var temporary = Path.Combine(directory, "DnA-export-" + Guid.NewGuid().ToString("N") + Path.GetExtension(path));
            try
            {
                export(temporary);
                // File.Move on .NET Framework refuses to overwrite even if a
                // different process created the destination during the export.
                try { File.Move(temporary, path); }
                catch (IOException) when (File.Exists(path))
                {
                    throw new BridgeException("FILE_EXISTS", "The output file already exists. Choose another filename.");
                }
            }
            finally
            {
                try { File.Delete(temporary); }
                catch (IOException ex) { Log.Error("Could not remove a temporary PDF export.", ex); }
                catch (UnauthorizedAccessException ex) { Log.Error("Could not remove a temporary PDF export.", ex); }
            }
        }

        private static string SanitizeFileName(string name)
        {
            if (string.IsNullOrWhiteSpace(name)) return string.Empty;
            var invalid = Path.GetInvalidFileNameChars();
            var chars = name.Trim().ToCharArray();
            for (var i = 0; i < chars.Length; i++)
            {
                if (Array.IndexOf(invalid, chars[i]) >= 0) chars[i] = '_';
            }
            return new string(chars);
        }
    }
}
