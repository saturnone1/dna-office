using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Threading;
using System.Web.Script.Serialization;

namespace AgentOffice.Taskpane
{
    internal sealed class SettingsFormatException : InvalidOperationException
    {
        internal SettingsFormatException() : base("Settings must contain a JSON object.") { }
    }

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
                var text = reader.ReadToEnd().Trim();
                if (text.Length == 0 || text[0] != '{') throw new SettingsFormatException();
                Dictionary<string, object> data;
                try { data = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(text); }
                catch (ArgumentException) { throw new SettingsFormatException(); }
                catch (InvalidOperationException) { throw new SettingsFormatException(); }
                if (data == null) throw new SettingsFormatException();
                return data;
            }
        }
        internal static void Update(string path, Action<Dictionary<string, object>> mutate, bool recoverInvalid = false)
        {
            using (var gate = CreateGate(path))
            {
                bool held = false;
                try
                {
                    Enter(gate); held = true;
                    Dictionary<string, object> data;
                    string preserved = null;
                    try { data = ReadOnce(path); }
                    catch (SettingsFormatException) when (recoverInvalid)
                    {
                        preserved = path + ".invalid-" + Guid.NewGuid().ToString("N") + ".bak";
                        try { data = ReadOnce(path + ".bak"); }
                        catch (SettingsFormatException) { data = null; }
                    }
                    if (data == null) data = new Dictionary<string, object>();
                    mutate(data);
                    data.Remove("editEngine");
                    data.Remove("editEngines");
                    Directory.CreateDirectory(Path.GetDirectoryName(path));
                    var temporary = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
                    try
                    {
                        File.WriteAllText(temporary, new JavaScriptSerializer().Serialize(data), new UTF8Encoding(false));
                        if (preserved != null) File.Copy(path, preserved, false);
                        if (File.Exists(path))
                        {
                            try { File.Replace(temporary, path, null); }
                            catch (IOException ex)
                            {
                                // A reader/scanner can allow ordinary writes but deny rename/delete.
                                // Keep atomic replacement normally; use the pre-1.1.5 write operation
                                // only for these filesystem compatibility failures, with recovery data.
                                var code = ex.HResult & 0xffff;
                                if (code != 32 && code != 33 && code != 50 && code != 1) throw;
                                WriteWithRecovery(path, File.ReadAllBytes(temporary), preserved == null);
                            }
                            catch (PlatformNotSupportedException) { WriteWithRecovery(path, File.ReadAllBytes(temporary), preserved == null); }
                        }
                        else File.Move(temporary, path);
                    }
                    finally
                    {
                        // A cleanup lock must not turn a committed save into a false failure.
                        try { if (File.Exists(temporary)) File.Delete(temporary); }
                        catch (IOException) { }
                        catch (UnauthorizedAccessException) { }
                    }
                }
                finally { if (held) gate.ReleaseMutex(); }
            }
        }
        private static void WriteWithRecovery(string path, byte[] next, bool keepPrevious)
        {
            // Opening for write still respects read-only attributes and ACLs. Never
            // change permissions or retry a policy access denial as another user.
            using (var file = new FileStream(path, FileMode.Open, FileAccess.ReadWrite, FileShare.Read))
            {
                var previous = new byte[checked((int)file.Length)];
                int offset = 0;
                while (offset < previous.Length)
                {
                    var count = file.Read(previous, offset, previous.Length - offset);
                    if (count == 0) throw new EndOfStreamException("Settings changed during save.");
                    offset += count;
                }
                // Keep a last-known-good copy for power-loss recovery of this
                // compatibility path. It contains settings only, never a document.
                if (keepPrevious) File.WriteAllBytes(path + ".bak", previous);
                try
                {
                    file.Position = 0;
                    file.Write(next, 0, next.Length);
                    file.SetLength(next.Length);
                    file.Flush(true);
                }
                catch
                {
                    try
                    {
                        file.Position = 0;
                        file.Write(previous, 0, previous.Length);
                        file.SetLength(previous.Length);
                        file.Flush(true);
                    }
                    catch { /* The .bak file remains available; do not mask the save error. */ }
                    throw;
                }
            }
        }
        internal static string FailureCode(Exception error)
        {
            if (error is UnauthorizedAccessException) return "settings_access_denied";
            if (error is CryptographicException) return "settings_encryption_failed";
            if (error is SettingsFormatException) return "settings_invalid";
            if (error is IOException) return "settings_file_error";
            return "settings_error";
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
