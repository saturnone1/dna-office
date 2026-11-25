using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace AgentOffice.Taskpane
{
    // Office hosts share this file. Atomic writes and a per-user/path mutex
    // prevent partial reads and lost updates between PowerPoint, Word and Excel.
    internal static class SettingsStorage
    {
        internal static Dictionary<string, object> Read(string path)
        {
            using (var gate = CreateGate(path))
            {
                Enter(gate);
                try { return ReadOnce(path); }
                finally { gate.ReleaseMutex(); }
            }
        }
        private static Dictionary<string, object> ReadOnce(string path)
        {
            // File.Exists also returns false for access errors. Only a genuine
            // missing file may use the first-install COM default.
            FileStream source;
            try { source = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite | FileShare.Delete); }
            catch (FileNotFoundException) { return null; }
            catch (DirectoryNotFoundException) { return null; }
            using (var file = source)
            using (var reader = new StreamReader(file, Encoding.UTF8, true))
            {
                Dictionary<string, object> data;
                try { data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(reader.ReadToEnd()); }
                catch (Exception) { throw new InvalidOperationException("Settings file is invalid. Existing settings were preserved."); }
                if (data == null) throw new InvalidOperationException("Settings must contain a JSON object. Existing settings were preserved.");
                return data;
            }
        }
        internal static string EditEngine(Dictionary<string, object> data, string app = "powerpoint")
        {
            object value;
            if (data == null) return "com";
            object raw;
            if (data.TryGetValue("editEngines", out raw))
            {
                var modes = raw as Dictionary<string, object>;
                if (modes == null) throw new InvalidOperationException("Invalid per-app editing settings.");
                if (modes.TryGetValue(app, out value))
                {
                    if (Equals(value, "com") || Equals(value, "officejs")) return (string)value;
                    throw new InvalidOperationException("Invalid per-app editing mode.");
                }
            }
            if (app != "powerpoint" || !data.TryGetValue("editEngine", out value)) return "com";
            if (Equals(value, "com") || Equals(value, "officejs")) return (string)value;
            throw new InvalidOperationException("Invalid editing mode in settings. Select COM / VSTO or Office.js again.");
        }
        internal static void Update(string path, Action<Dictionary<string, object>> mutate)
        {
            using (var gate = CreateGate(path))
            {
                bool held = false;
                try
                {
                    Enter(gate); held = true;
                    var data = ReadOnce(path) ?? new Dictionary<string, object>();
                    mutate(data);
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                    try
                    {
                        File.WriteAllText(temporary, new JavaScriptSerializer().Serialize(data), new UTF8Encoding(false));
                        if (File.Exists(path)) File.Replace(temporary, path, null);
                        else File.Move(temporary, path);
                    }
                    finally { if (File.Exists(temporary)) File.Delete(temporary); }
                }
                finally { if (held) gate.ReleaseMutex(); }
            }
        }
        private static Mutex CreateGate(string path)
        {
            string hash;
            using (var sha = SHA256.Create()) hash = BitConverter.ToString(sha.ComputeHash(Encoding.UTF8.GetBytes(Path.GetFullPath(path).ToUpperInvariant()))).Replace("-", "");
            return new Mutex(false, "Local\\DnAOffice.Settings." + hash);
        }
        private static void Enter(Mutex gate)
        {
            try { if (!gate.WaitOne(TimeSpan.FromSeconds(10))) throw new IOException("Settings are busy. Try again."); }
            catch (AbandonedMutexException) { /* ownership transferred; the old file is still intact */ }
        }
    }
}
