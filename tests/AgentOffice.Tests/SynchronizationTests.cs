using System;
using System.Threading;
using System.Windows.Forms;
using AgentOffice.Bridge;

namespace AgentOffice.Tests
{
    internal static class SynchronizationTests
    {
        internal static void Run()
        {
            using (var sync = new ExcelSynchronizer())
            {
                sync.Initialize();
                int changes = 0;
                var expired = sync.RunAsync(() => ++changes, TimeSpan.FromMilliseconds(25));
                Thread.Sleep(100);
                try { expired.GetAwaiter().GetResult(); Program.True("queued timeout expected", false); }
                catch (BridgeException ex) { Program.Equal("queue timeout", "TIMEOUT", ex.Code); }
                Application.DoEvents();
                Program.Equal("expired work never executes", 0, changes);

                using (var cancellation = new CancellationTokenSource())
                {
                    var cancelled = sync.RunAsync(() => ++changes, TimeSpan.FromSeconds(1), cancellation.Token);
                    cancellation.Cancel();
                    Application.DoEvents();
                    try { cancelled.GetAwaiter().GetResult(); Program.True("queued cancellation expected", false); }
                    catch (OperationCanceledException) { Program.True("queued cancellation", true); }
                    Program.Equal("cancelled work never executes", 0, changes);
                }

                var running = sync.RunAsync(() => { Thread.Sleep(100); return ++changes; },
                    TimeSpan.FromMilliseconds(50));
                Application.DoEvents();
                Program.Equal("started work reports actual completion", 1, running.GetAwaiter().GetResult());

                bool sameDocument = true;
                var target = new DocumentTarget("Original.pptx", () => sameDocument);
                var switched = sync.RunAsync(() => { target.Validate(); return ++changes; }, TimeSpan.FromSeconds(1));
                sameDocument = false;
                Application.DoEvents();
                try { switched.GetAwaiter().GetResult(); Program.True("document switch must fail", false); }
                catch (BridgeException ex) { Program.Equal("document switch refused", "DOCUMENT_CHANGED", ex.Code); }
                Program.Equal("switch does not mutate another document", 1, changes);
                Program.True("same name is not document identity", !DocumentTarget.SameObject(new object(), new object()));
                var identity = new object();
                Program.True("same document accepted", DocumentTarget.SameObject(identity, identity));
            }
        }
    }
}
