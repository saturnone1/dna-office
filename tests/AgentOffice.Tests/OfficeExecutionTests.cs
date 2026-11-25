using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Threading;
using System.Threading.Tasks;
using AgentOffice.Agent;
using AgentOffice.Bridge;
using AgentOffice.Bridge.OfficeJs;

namespace AgentOffice.Tests
{
    internal static class OfficeExecutionTests
    {
        public static void Run() { RunAsync().GetAwaiter().GetResult(); }
        private static async Task RunAsync()
        {
            AppContext.Current = HostApp.PowerPoint;
            Taskpane.HostSettings.FailRead = true;
            BridgeHost.Calls = 0;
            var broken = new OfficeExecution();
            try { await broken.CaptureAsync(CancellationToken.None); Program.True("settings failure stops the run", false); }
            catch (LlmException) { Program.True("settings failure stops the run", true); }
            Program.Equal("settings failure never captures or executes COM", 0, BridgeHost.Calls);
            Taskpane.HostSettings.FailRead = false;
            Taskpane.HostSettings.Mode = "com";
            var com = new OfficeExecution();
            Taskpane.HostSettings.Mode = "officejs";
            await com.CaptureAsync(CancellationToken.None);
            await com.ExecuteAsync("read_slide", new Dictionary<string, object>(), CancellationToken.None);
            Program.Equal("a running COM task ignores later mode changes", 2, BridgeHost.Calls);

            foreach (var app in new[] { HostApp.Excel, HostApp.Word })
            {
                AppContext.Current = app;
                Taskpane.HostSettings.Mode = "officejs";
                using (var appBroker = new OfficeJsBroker())
                {
                    AgentHost.Current = new AgentHost { OfficeJs = new FakeOfficeJs { Broker = appBroker } };
                    var action = app == HostApp.Excel ? "read_workbook_snapshot" : "read_document_snapshot";
                    var appClient = appBroker.Connect("paired document", new[] { action });
                    var route = new OfficeExecution();
                    await route.CaptureAsync(CancellationToken.None);
                    Taskpane.HostSettings.Mode = "com";
                    var request = route.ExecuteAsync(action, new Dictionary<string, object>(), CancellationToken.None);
                    var queued = (Dictionary<string, object>)appBroker.Poll(appClient);
                    Program.Equal(app + " uses the paired JS route", action, queued["action"]);
                    appBroker.Complete(appClient, (string)queued["id"], Protocol.Ok(null, "snapshot"));
                    await request;
                    var definitions = new ArrayList();
                    foreach (var name in new[] { action, "list_themes", "generate_image", "execute_mso" })
                        definitions.Add(new Dictionary<string, object> { ["function"] = new Dictionary<string, object> { ["name"] = name, ["description"] = "test" } });
                    Program.Equal(app + " exposes only its supported tools", 1, route.Filter(definitions).Count);
                    Program.Equal(app + " never touched COM", 2, BridgeHost.Calls);
                }
            }
            AppContext.Current = HostApp.PowerPoint;
            Taskpane.HostSettings.Mode = "officejs";

            using (var broker = new OfficeJsBroker())
            {
                AgentHost.Current = new AgentHost { OfficeJs = new FakeOfficeJs { Broker = broker } };
                var client = broker.Connect("원본.pptx", new[] { "export_pdf", "insert_picture", "read_slide" });
                var js = new OfficeExecution();
                Taskpane.HostSettings.Mode = "com";
                await js.CaptureAsync(CancellationToken.None);
                var invalid = await js.ExecuteAsync("insert_picture", new Dictionary<string, object> { ["path"] = Path.Combine(Path.GetTempPath(), Guid.NewGuid() + ".png") }, CancellationToken.None);
                Program.Equal("missing image is a local input error", "INVALID_PARAMS", ((Dictionary<string, object>)invalid["data"])["code"]);
                Program.True("missing image does not poison a healthy JS connection", !js.MustStop && broker.Poll(client) == null);
                var wrongPath = await js.ExecuteAsync("export_pdf", new Dictionary<string, object> { ["path"] = Path.Combine(Path.GetTempPath(), "original.pptx") }, CancellationToken.None);
                Program.Equal("bad PDF path rejected before export", "INVALID_PARAMS", ((Dictionary<string, object>)wrongPath["data"])["code"]);
                Program.True("invalid PDF path queues nothing", broker.Poll(client) == null);
                var requested = js.ExecuteAsync("read_slide", new Dictionary<string, object>(), CancellationToken.None);
                var command = (Dictionary<string, object>)broker.Poll(client);
                Program.Equal("JS task remains JS after settings change", "read_slide", command["action"]);
                broker.Complete(client, (string)command["id"], Protocol.Ok(null, "read"));
                await requested;
                Program.Equal("JS never falls back to COM", 2, BridgeHost.Calls);
                var missingDirectory = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString("N"), "export.pdf");
                var export = js.ExecuteAsync("export_pdf", new Dictionary<string, object> { ["path"] = missingDirectory }, CancellationToken.None);
                command = (Dictionary<string, object>)broker.Poll(client);
                broker.Complete(client, (string)command["id"], Protocol.Ok(null, "export", new Dictionary<string, object> { ["pdfBase64"] = Convert.ToBase64String(System.Text.Encoding.ASCII.GetBytes("%PDF-test")) }));
                var failedExport = await export;
                Program.Equal("disk failure is not misreported as lost connection", "EXPORT_FAILED", ((Dictionary<string, object>)failedExport["data"])["code"]);
                Program.True("disk failure does not disable the JS route", !js.MustStop);
                Program.True("binary PDF never enters a failed tool result", !new System.Web.Script.Serialization.JavaScriptSerializer().Serialize(failedExport).Contains("pdfBase64"));
            }
        }
    }
}

// Test adapters for OfficeExecution's host dependencies. No Office process,
// real settings, certificate store or production bridge is accessed.
namespace AgentOffice
{
    internal enum HostApp { Excel, Word, PowerPoint }
    internal static class AppContext { internal static HostApp Current; }
}
namespace AgentOffice.Taskpane
{
    internal static class HostSettings
    {
        internal static string Mode = "com";
        internal static bool FailRead;
        internal static string EditEngine { get { if (FailRead) throw new IOException("read failed"); return Mode; } }
        internal static string ExportDirectory { get { return null; } }
    }
}
namespace AgentOffice.Bridge
{
    internal sealed class BridgeHost
    {
        internal static readonly BridgeHost Current = new BridgeHost();
        internal static int Calls;
        internal Task<DocumentTarget> CaptureTargetAsync(CancellationToken ct) { Calls++; return Task.FromResult(new DocumentTarget("COM.pptx", () => true)); }
        internal Task<Dictionary<string, object>> ExecuteActionAsync(string action, Dictionary<string, object> args, DocumentTarget target, CancellationToken ct) { Calls++; return Task.FromResult(Protocol.Ok(null, "COM")); }
    }
}
namespace AgentOffice.Bridge.PowerPoint
{
    internal static class PowerPointActions { internal static Dictionary<string, object> ListThemes(object app, BridgeRequest req) { return Protocol.Ok(null, "themes"); } }
}
namespace AgentOffice.Agent
{
    internal sealed class LlmException : Exception { internal LlmException(int status, string message) : base(message) { } }
    internal sealed class AgentHost { internal static AgentHost Current; internal FakeOfficeJs OfficeJs; }
    internal sealed class FakeOfficeJs { internal OfficeJsBroker Broker; internal void Status(bool start) { } }
}
