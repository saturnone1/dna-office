using System;
using System.Collections;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading;
using System.Threading.Tasks;

namespace AgentOffice.Bridge.OfficeJs
{
    // One paired Office runtime, one in-flight command. No COM dependency.
    internal sealed class OfficeJsBroker : IDisposable
    {
        private readonly object _sync = new object();
        private string _client, _name;
        private HashSet<string> _actions = new HashSet<string>(StringComparer.Ordinal);
        private long _seen;
        private Command _pending;
        private bool _closed;
        internal sealed class Command
        {
            public string Id = Guid.NewGuid().ToString("N");
            public string Action;
            public Dictionary<string, object> Args;
            public bool Claimed;
            public readonly TaskCompletionSource<Dictionary<string, object>> Done =
                new TaskCompletionSource<Dictionary<string, object>>(TaskCreationOptions.RunContinuationsAsynchronously);
        }
        public string Connect(string name, IEnumerable actions)
        {
            lock (_sync)
            {
                if (_closed || _pending != null) throw new InvalidOperationException("Office.js is busy or stopped. Restart the Office application after an unknown outcome.");
                if (Ready) throw new InvalidOperationException("Another Office.js window is connected. Disconnect it first.");
                _client = Guid.NewGuid().ToString("N");
                _name = string.IsNullOrWhiteSpace(name) ? "Office document (Office.js)" : name;
                _actions = new HashSet<string>(StringComparer.Ordinal);
                if (actions != null) foreach (var action in actions) if (action is string) _actions.Add((string)action);
                _seen = Stopwatch.GetTimestamp();
                return _client;
            }
        }
        private bool Ready { get { return !_closed && _client != null && ((_pending != null && _pending.Claimed) || (Stopwatch.GetTimestamp() - _seen) / (double)Stopwatch.Frequency < 15); } }
        public Dictionary<string, object> Status()
        {
            lock (_sync) return new Dictionary<string, object> { ["connected"] = Ready, ["document"] = Ready ? _name : "", ["stopped"] = _closed };
        }
        public string Capture(out string name, out HashSet<string> actions)
        {
            lock (_sync)
            {
                if (!Ready) throw new InvalidOperationException("편집할 문서에서 DnA Office · Office.js 추가 기능을 열면 자동 연결됩니다. / Open the DnA Office · Office.js task pane in the intended document to connect automatically.");
                name = _name;
                actions = new HashSet<string>(_actions, StringComparer.Ordinal);
                return _client;
            }
        }
        public object Poll(string client)
        {
            lock (_sync)
            {
                CheckClient(client);
                _seen = Stopwatch.GetTimestamp();
                if (_pending == null || _pending.Claimed) return null;
                _pending.Claimed = true;
                return new Dictionary<string, object> { ["id"] = _pending.Id, ["action"] = _pending.Action, ["args"] = _pending.Args };
            }
        }
        public void Complete(string client, string id, Dictionary<string, object> result)
        {
            lock (_sync)
            {
                CheckClient(client);
                _seen = Stopwatch.GetTimestamp();
                if (_pending == null || _pending.Id != id) return; // duplicate acknowledgement
                if (!_pending.Claimed || result == null) throw new InvalidOperationException("Invalid completion.");
                _pending.Done.TrySetResult(result);
                _pending = null;
            }
        }
        public void Disconnect(string client)
        {
            lock (_sync)
            {
                CheckClient(client);
                if (_pending != null) throw new InvalidOperationException("Wait for the current command to finish.");
                _client = null;
            }
        }
        private void CheckClient(string client)
        {
            if (_closed || string.IsNullOrEmpty(client) || client != _client) throw new InvalidOperationException("Office.js connection expired. Pair again.");
        }
        public async Task<Dictionary<string, object>> ExecuteAsync(string client, string action, Dictionary<string, object> args, CancellationToken ct,
            int queueTimeoutMs = 15000, int executionTimeoutMs = 120000)
        {
            Command cmd;
            lock (_sync)
            {
                CheckClient(client);
                if (!Ready) throw new InvalidOperationException("Office.js disconnected. No action was sent.");
                if (!_actions.Contains(action)) return Protocol.Fail(null, "This Office.js runtime does not support " + action, "UNSUPPORTED_API");
                if (_pending != null) throw new InvalidOperationException("Office.js is executing another request.");
                ct.ThrowIfCancellationRequested();
                cmd = _pending = new Command { Action = action, Args = args };
            }
            // Cancellation can remove queued work, never pretend a claimed edit was undone.
            using (ct.Register(() => CancelQueued(cmd)))
            {
                var elapsed = Stopwatch.StartNew();
                while (!cmd.Done.Task.IsCompleted)
                {
                    lock (_sync)
                    {
                        if (cmd.Claimed) break;
                        if (elapsed.ElapsedMilliseconds >= queueTimeoutMs && _pending == cmd)
                        {
                            _pending = null;
                            cmd.Done.TrySetResult(Protocol.Fail(null, "Office.js did not receive the command. Nothing executed.", "OFFICEJS_NOT_EXECUTED"));
                        }
                    }
                    await Task.WhenAny(cmd.Done.Task, Task.Delay(50)).ConfigureAwait(false);
                }
                if (!cmd.Done.Task.IsCompleted && await Task.WhenAny(cmd.Done.Task, Task.Delay(executionTimeoutMs)).ConfigureAwait(false) != cmd.Done.Task)
                {
                    lock (_sync)
                    {
                        if (!cmd.Done.Task.IsCompleted)
                        {
                            _closed = true; // disarm permanently: late edits must not race a new run
                            cmd.Done.TrySetResult(Protocol.Fail(null, "Office.js execution outcome is unknown. Check the document and restart the Office application. Do not repeat the edit.", "OFFICEJS_OUTCOME_UNKNOWN"));
                        }
                    }
                }
                return await cmd.Done.Task.ConfigureAwait(false);
            }
        }
        private void CancelQueued(Command cmd)
        {
            lock (_sync) if (_pending == cmd && !cmd.Claimed) { _pending = null; cmd.Done.TrySetCanceled(); }
        }
        public void Dispose()
        {
            lock (_sync)
            {
                _closed = true;
                if (_pending != null) _pending.Done.TrySetResult(Protocol.Fail(null, "Office.js host stopped. Check the document before repeating any edit.", "OFFICEJS_OUTCOME_UNKNOWN"));
            }
        }
    }
}
