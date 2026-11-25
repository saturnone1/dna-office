using System;
using System.Threading;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace AgentOffice.Bridge
{
/// <summary>Marshals work items onto Excel's main (UI) thread.</summary>
    internal sealed class ExcelSynchronizer : IDisposable
    {
        private Control _invoker;
        private volatile bool _disposed;

/// <summary>Must be called on Excel's main thread (ThisAddIn_Startup).</summary>
        public void Initialize()
        {
            _invoker = new Control();
            // Force handle creation now, on the main thread.
            var forceHandle = _invoker.Handle;
            GC.KeepAlive(forceHandle);
        }

/// <summary>Queue on Excel's UI thread and await its result.</summary>
        public async Task<T> RunAsync<T>(Func<T> work, TimeSpan timeout,
            CancellationToken cancellationToken = default(CancellationToken))
        {
            if (_disposed) throw new ObjectDisposedException(nameof(ExcelSynchronizer));
            cancellationToken.ThrowIfCancellationRequested();
            // 0 = queued, 1 = started, 2 = expired/cancelled. Only a queued
            // action can be abandoned; a running COM call must finish before
            // we report its result, otherwise a retry could duplicate it.
            var state = 0;
            var tcs = new TaskCompletionSource<T>(TaskCreationOptions.RunContinuationsAsynchronously);
            using (var timer = new CancellationTokenSource())
            using (cancellationToken.Register(() =>
            {
                if (Interlocked.CompareExchange(ref state, 2, 0) == 0)
                    tcs.TrySetCanceled();
            }))
            {
            var delay = Task.Delay(timeout, timer.Token);
            try
            {
                _invoker.BeginInvoke(new Action(() =>
                {
                    if (Interlocked.CompareExchange(ref state, 1, 0) != 0) return;
                    try
                    {
                        if (_disposed) throw new ObjectDisposedException(nameof(ExcelSynchronizer));
                        tcs.TrySetResult(work());
                    }
                    catch (Exception ex)
                    {
                        tcs.TrySetException(ex);
                    }
                }));
            }
            catch (Exception ex)
            {
                tcs.TrySetException(ex);
            }
                var completed = await Task.WhenAny(tcs.Task, delay).ConfigureAwait(false);
                if (completed == delay && Interlocked.CompareExchange(ref state, 2, 0) == 0)
                {
                    throw new BridgeException("TIMEOUT",
                        "Office did not start the request within " + (int)timeout.TotalSeconds +
                        "s. The queued action was discarded; no change was made.");
                }
                timer.Cancel();
                return await tcs.Task.ConfigureAwait(false);
            }
        }

        public void Dispose()
        {
            _disposed = true;
            try
            {
                _invoker?.Dispose();
            }
            catch
            {
                // Ignore — the control may already be gone during Excel shutdown.
            }
        }
    }
}
