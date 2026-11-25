using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.Reflection;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using AgentOffice.Taskpane;
using AgentOffice.Bridge.OfficeJs;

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
            var pdf = Path.Combine(directory, "export.pdf");
            try
            {
                Program.Equal("new settings default to COM", "com", SettingsStorage.EditEngine(null));
                var legacy = new Dictionary<string, object> { ["editEngine"] = "officejs" };
                Program.Equal("legacy PPT mode preserved", "officejs", SettingsStorage.EditEngine(legacy, "powerpoint"));
                Program.Equal("legacy PPT mode cannot opt Excel into JS", "com", SettingsStorage.EditEngine(legacy, "excel"));
                Program.Equal("legacy PPT mode cannot opt Word into JS", "com", SettingsStorage.EditEngine(legacy, "word"));
                legacy["editEngines"] = new Dictionary<string, object> { ["excel"] = "officejs", ["powerpoint"] = "com" };
                Program.Equal("Excel mode is independent", "officejs", SettingsStorage.EditEngine(legacy, "excel"));
                Program.Equal("per-app PPT mode overrides legacy", "com", SettingsStorage.EditEngine(legacy, "powerpoint"));
                Program.Equal("missing Word mode stays COM", "com", SettingsStorage.EditEngine(legacy, "word"));
                legacy["editEngines"] = "broken";
                try { SettingsStorage.EditEngine(legacy, "excel"); Program.True("broken per-app settings fail closed", false); }
                catch (InvalidOperationException) { Program.True("broken per-app settings fail closed", true); }

                SettingsStorage.Update(settings, d => { d["editEngine"] = "officejs"; d["unrelated"] = "보존"; d["counter"] = 0; d["confirmChanges"] = false; d["language"] = "ko"; });
                Program.Equal("Office.js survives an atomic settings write", "officejs", SettingsStorage.EditEngine(SettingsStorage.Read(settings)));
                string readerError = null;
                using (var stop = new CancellationTokenSource())
                {
                    var reader = Task.Run(() => { while (!stop.IsCancellationRequested) try { if (SettingsStorage.EditEngine(SettingsStorage.Read(settings)) != "officejs") throw new Exception("route changed during save"); } catch (Exception ex) { readerError = ex.GetType().Name + ": " + ex.Message; break; } });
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
                try { SettingsStorage.Update(settings, d => d["editEngine"] = "com"); Program.True("corrupt settings must not be overwritten", false); }
                catch (InvalidOperationException) { Program.True("corrupt settings must not be overwritten", true); }
                Program.Equal("corrupt settings preserved for recovery", "{broken", File.ReadAllText(settings));
                try { SettingsStorage.Read(settings); Program.True("failed settings read cannot imply COM", false); }
                catch (InvalidOperationException) { Program.True("failed settings read cannot imply COM", true); }
                try { SettingsStorage.EditEngine(new Dictionary<string, object> { ["editEngine"] = "typo" }); Program.True("unknown mode cannot imply COM", false); }
                catch (InvalidOperationException) { Program.True("unknown mode cannot imply COM", true); }

                var old = Encoding.ASCII.GetBytes("%PDF-old");
                var next = Encoding.ASCII.GetBytes("%PDF-new");
                File.WriteAllBytes(pdf, old);
                try { OfficeJsFiles.SavePdf(pdf, Convert.ToBase64String(Encoding.ASCII.GetBytes("invalid"))); Program.True("invalid PDF rejected", false); }
                catch (ArgumentException) { Program.True("invalid PDF rejected", true); }
                Program.Equal("invalid output preserves existing PDF", "%PDF-old", File.ReadAllText(pdf));
                using (var locked = new FileStream(pdf, FileMode.Open, FileAccess.Read, FileShare.None))
                {
                    try { OfficeJsFiles.SavePdf(pdf, Convert.ToBase64String(next)); Program.True("locked destination must fail", false); }
                    catch (IOException) { Program.True("locked destination must fail", true); }
                }
                Program.Equal("failed replacement preserves existing PDF", "%PDF-old", File.ReadAllText(pdf));
                Program.Equal("failed PDF write leaves no temporary export", 0, Directory.GetFiles(directory, ".dna-export-*.tmp").Length);
                OfficeJsFiles.SavePdf(pdf, Convert.ToBase64String(next));
                Program.Equal("successful PDF replacement", "%PDF-new", File.ReadAllText(pdf));
                try { OfficeJsFiles.SavePdf(Path.Combine(directory, "original.pptx"), Convert.ToBase64String(next)); Program.True("PDF cannot overwrite PPTX", false); }
                catch (ArgumentException) { Program.True("PDF cannot overwrite PPTX", true); }
                var tooLarge = Convert.ToBase64String(new byte[OfficeJsFiles.MaxBytes + 1]);
                try { OfficeJsFiles.Decode(tooLarge); Program.True("actual 8 MB limit enforced", false); }
                catch (ArgumentException) { Program.True("actual 8 MB limit enforced", true); }
                Program.Equal("data URL decoded without leaking header", 3, OfficeJsFiles.Decode("data:image/png;base64,YWJj").Length);
            }
            finally
            {
                // Only these explicitly named test files; never recursive cleanup.
                if (File.Exists(settings)) File.Delete(settings);
                if (File.Exists(pdf)) File.Delete(pdf);
                Directory.Delete(directory);
            }
        }
    }
}
