using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using AgentOffice.Taskpane;

namespace AgentOffice.Tests
{
    internal static class PersistenceTests
    {
        internal static int SettingsWriter(string path, int count)
        {
            for (int i = 0; i < count; i++) SettingsStorage.Update(path, d => d["counter"] = Convert.ToInt32(d["counter"]) + 1);
            return 0;
        }
        public static void Run()
        {
            var directory = Path.Combine(Path.GetTempPath(), "DnA-tests-" + Guid.NewGuid().ToString("N"));
            Directory.CreateDirectory(directory);
            var settings = Path.Combine(directory, "settings.json");
            try
            {
                SettingsStorage.Update(settings, d => { d["compatibilityMarker"] = "saved"; d["unrelated"] = "보존"; d["counter"] = 0; d["confirmChanges"] = false; d["language"] = "ko"; });
                Program.Equal("existing settings survive an atomic write", "saved", SettingsStorage.Read(settings)["compatibilityMarker"]);
                string readerError = null;
                using (var stop = new CancellationTokenSource())
                {
                    var reader = Task.Run(() => { while (!stop.IsCancellationRequested) try { if (!Equals(SettingsStorage.Read(settings)["compatibilityMarker"], "saved")) throw new Exception("route changed during save"); } catch (Exception ex) { readerError = ex.GetType().Name + ": " + ex.Message; break; } });
                    var start = new ProcessStartInfo(Assembly.GetExecutingAssembly().Location, "--settings-writer \"" + settings + "\" 30") { UseShellExecute = false, CreateNoWindow = true };
                    using (var first = Process.Start(start))
                    using (var second = Process.Start(start))
                    {
                        Program.True("settings writers finish", first.WaitForExit(15000) && second.WaitForExit(15000));
                        Program.Equal("first settings writer succeeds", 0, first.ExitCode);
                        Program.Equal("second settings writer succeeds", 0, second.ExitCode);
                    }
                    stop.Cancel(); reader.GetAwaiter().GetResult();
                }
                Program.True("readers never see partial JSON" + (readerError == null ? "" : " (" + readerError + ")"), readerError == null);
                Program.Equal("separate Office processes do not lose updates", 60, SettingsStorage.Read(settings)["counter"]);
                Program.Equal("settings preserve unrelated fields", "보존", SettingsStorage.Read(settings)["unrelated"]);
                Program.Equal("settings preserve approval preference", false, SettingsStorage.Read(settings)["confirmChanges"]);
                Program.Equal("settings preserve Korean language", "ko", SettingsStorage.Read(settings)["language"]);
                File.WriteAllText(settings, "{broken");
                try { SettingsStorage.Update(settings, d => d["compatibilityMarker"] = "com"); Program.True("corrupt settings must not be overwritten", false); }
                catch (InvalidOperationException) { Program.True("corrupt settings must not be overwritten", true); }
                Program.Equal("corrupt settings preserved for recovery", "{broken", File.ReadAllText(settings));
                try { SettingsStorage.Read(settings); Program.True("failed settings read cannot imply COM", false); }
                catch (InvalidOperationException) { Program.True("failed settings read cannot imply COM", true); }

            }
            finally
            {
                // Only these explicitly named test files; never recursive cleanup.
                if (File.Exists(settings)) File.Delete(settings);
                Directory.Delete(directory);
            }
        }
    }
}
