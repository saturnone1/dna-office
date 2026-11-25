using System;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using AgentOffice.Bridge;
using AgentOffice.Bridge.OfficeJs;

namespace AgentOffice.Tests
{
    internal static class OfficeJsTests
    {
        private static readonly Dictionary<string, object> Args = new Dictionary<string, object>();
        public static void Run() { RunAsync().GetAwaiter().GetResult(); }
        private static string Connect(OfficeJsBroker broker) { return broker.Connect("회사 문서.pptx", new[] { "edit" }); }
        private static void Throws(string name, Action action)
        {
            try { action(); Program.True(name, false); }
            catch (InvalidOperationException) { Program.True(name, true); }
        }
        private static async Task RunAsync()
        {
            using (var broker = new OfficeJsBroker())
            {
                var client = Connect(broker);
                string name; HashSet<string> actions;
                Program.Equal("Office.js captures paired window", client, broker.Capture(out name, out actions));
                Program.Equal("Office.js preserves Korean document name", "회사 문서.pptx", name);
                Program.True("Office.js snapshots supported actions", actions.Contains("edit"));
                Throws("Office.js rejects another live worker", () => Connect(broker));
                var unsupported = await broker.ExecuteAsync(client, "other", Args, CancellationToken.None);
                Program.Equal("Office.js unsupported API queues nothing", "error", unsupported["status"]);
                Program.True("Office.js no unsupported command delivered", broker.Poll(client) == null);

                var task = broker.ExecuteAsync(client, "edit", Args, CancellationToken.None);
                Throws("Office.js cannot disconnect pending work", () => broker.Disconnect(client));
                var command = (Dictionary<string, object>)broker.Poll(client);
                Program.True("Office.js command claimed once", command != null && broker.Poll(client) == null);
                var id = (string)command["id"];
                broker.Complete(client, id, Protocol.Ok(id, "done"));
                Program.Equal("Office.js completion reaches caller", "success", (await task)["status"]);
                broker.Complete(client, id, Protocol.Ok(id, "duplicate"));
                Program.True("Office.js duplicate completion does not requeue", broker.Poll(client) == null);

                using (var cancel = new CancellationTokenSource())
                {
                    var queued = broker.ExecuteAsync(client, "edit", Args, cancel.Token);
                    cancel.Cancel();
                    try { await queued; Program.True("Office.js queued cancellation", false); }
                    catch (TaskCanceledException) { Program.True("Office.js queued cancellation", true); }
                    Program.True("Office.js cancelled work never delivered", broker.Poll(client) == null);
                }
                using (var cancel = new CancellationTokenSource())
                {
                    var claimed = broker.ExecuteAsync(client, "edit", Args, cancel.Token);
                    var work = (Dictionary<string, object>)broker.Poll(client);
                    cancel.Cancel();
                    Program.True("Office.js claimed edit is awaited after cancellation", !claimed.IsCompleted);
                    broker.Complete(client, (string)work["id"], Protocol.Ok(null, "finished"));
                    Program.Equal("Office.js cancellation retains actual edit result", "success", (await claimed)["status"]);
                }
                var expired = await broker.ExecuteAsync(client, "edit", Args, CancellationToken.None, 1, 1000);
                Program.Equal("Office.js queue expiry means no execution", "OFFICEJS_NOT_EXECUTED", ((Dictionary<string, object>)expired["data"])["code"]);
                Program.True("Office.js expired work cannot execute late", broker.Poll(client) == null);
                broker.Disconnect(client);
                var second = Connect(broker);
                Throws("Office.js old target cannot poll new connection", () => broker.Poll(client));
                Program.True("Office.js new runtime gets a new target", client != second);
            }
            using (var broker = new OfficeJsBroker())
            {
                var client = Connect(broker);
                var task = broker.ExecuteAsync(client, "edit", Args, CancellationToken.None, 1000, 1);
                var work = (Dictionary<string, object>)broker.Poll(client);
                var result = await task;
                Program.Equal("Office.js lost result is unknown, not a safe failure", "OFFICEJS_OUTCOME_UNKNOWN", ((Dictionary<string, object>)result["data"])["code"]);
                Throws("Office.js unknown outcome disarms future requests", () => Connect(broker));
                Throws("Office.js cannot accept late claimed results after disarm", () => broker.Complete(client, (string)work["id"], Protocol.Ok(null, "late")));
            }
        }
    }
}
