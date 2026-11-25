using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
using System.Security.Authentication;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace AgentOffice.Bridge.OfficeJs
{
    // HTTPS is required by the Office add-in host. No URL ACL, external bind or TLS bypass.
    internal sealed class OfficeJsServer : IDisposable
    {
        public const int Port = 49377;
        private readonly int _port;
        private readonly string _host;
        public readonly OfficeJsBroker Broker = new OfficeJsBroker();
        private readonly object _sync = new object();
        private TcpListener _listener;
        private X509Certificate2 _certificate;
        private readonly SemaphoreSlim _connections = new SemaphoreSlim(8);
        private readonly HashSet<TcpClient> _clients = new HashSet<TcpClient>();
        private string _error;
        private bool _disposed;
        private readonly string _token;
        public OfficeJsServer() : this(AppContext.Current == HostApp.Excel ? 49378 : AppContext.Current == HostApp.Word ? 49379 : Port, AppContext.CurrentId) { }
        internal OfficeJsServer(int port) : this(port, "powerpoint") { }
        internal OfficeJsServer(int port, string host)
        {
            if (port < 1 || port > 65535) throw new ArgumentOutOfRangeException(nameof(port));
            _port = port;
            _host = host;
            var bytes = new byte[32];
            using (var rng = RandomNumberGenerator.Create()) rng.GetBytes(bytes);
            _token = BitConverter.ToString(bytes).Replace("-", "").ToLowerInvariant();
        }
        public Dictionary<string, object> Status(bool start)
        {
            lock (_sync)
            {
                if (start && !_disposed && _listener == null) Start();
                var state = Broker.Status();
                state["listening"] = _listener != null;
                state["error"] = _error ?? "";
                state["setupError"] = "";
                state["localRegistration"] = false;
                var setupFile = Path.Combine(Taskpane.HostSettings.DataDirectory, "officejs-installation.json");
                try
                {
                    if (File.Exists(setupFile))
                    {
                        var setup = new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(File.ReadAllText(setupFile));
                        object value;
                        state["localRegistration"] = setup.TryGetValue("registered", out value) && Equals(value, true);
                        if (_host != "powerpoint")
                        {
                            state["localRegistration"] = false;
                            object entries;
                            var expectedId = _host == "excel" ? "5507a456-212a-4e17-a16a-91c60448883b" : "6507a456-212a-4e17-a16a-91c60448883b";
                            if (setup.TryGetValue("registrations", out entries) && entries is IEnumerable)
                                foreach (var entry in (IEnumerable)entries)
                                {
                                    var record = entry as Dictionary<string, object>;
                                    if (record != null && Protocol.GetString(record, "id") == expectedId && Equals(setup["registered"], true)) state["localRegistration"] = true;
                                }
                        }
                        if (setup.TryGetValue("success", out value) && Equals(value, false)) state["setupError"] = Protocol.GetString(setup, "error") ?? "Office.js installation setup did not complete.";
                    }
                }
                catch (Exception) { state["setupError"] = "Office.js installation status could not be read. Repair the installation."; }
                state["url"] = "https://localhost:" + _port + "/officejs.html";
                return state;
            }
        }
        private void Start()
        {
            try
            {
                var thumbprintFile = Path.Combine(Taskpane.HostSettings.DataDirectory, "officejs-certificate.txt");
                if (!File.Exists(thumbprintFile)) throw new InvalidOperationException("Office.js 설치 준비가 완료되지 않았습니다. 설치 복구 또는 회사 정책 확인이 필요합니다. / Repair the installation or check company policy.");
                var thumbprint = File.ReadAllText(thumbprintFile).Trim();
                using (var store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
                {
                    store.Open(OpenFlags.ReadOnly);
                    var found = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, true);
                    // validOnly=false also permits a provisioned local certificate before trust is approved.
                    if (found.Count == 0) found = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, false);
                    if (found.Count == 0 || !found[0].HasPrivateKey || found[0].NotAfter <= DateTime.Now || found[0].NotBefore > DateTime.Now)
                        throw new InvalidOperationException("Office.js localhost certificate is missing or expired.");
                    _certificate = found[0];
                }
                var listener = new TcpListener(IPAddress.Loopback, _port);
                listener.ExclusiveAddressUse = true;
                listener.Start(8);
                _listener = listener;
                _error = null;
                Task.Run(() => AcceptAsync(listener));
            }
            catch (Exception ex)
            {
                _listener?.Stop(); _listener = null;
                _certificate?.Dispose(); _certificate = null;
                _error = ex.Message;
            }
        }
        private async Task AcceptAsync(TcpListener listener)
        {
            while (true)
            {
                TcpClient client;
                try { client = await listener.AcceptTcpClientAsync().ConfigureAwait(false); }
                catch (ObjectDisposedException) { return; }
                catch (SocketException) { return; }
                if (!_connections.Wait(0)) { client.Dispose(); continue; }
                lock (_sync)
                {
                    if (_disposed) { client.Dispose(); _connections.Release(); return; }
                    _clients.Add(client);
                }
                // HandleAsync always observes its own errors and releases its slot.
                _ = Task.Run(() => HandleAsync(client));
            }
        }
        private async Task HandleAsync(TcpClient client)
        {
            try
            {
                using (client)
                using (var ssl = new SslStream(client.GetStream(), false))
                using (var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(15)))
                using (timeout.Token.Register(() => client.Close()))
                {
                    await ssl.AuthenticateAsServerAsync(_certificate, false, SslProtocols.Tls12, false).ConfigureAwait(false);
                    var head = new List<byte>();
                    var one = new byte[1];
                    while (head.Count < 8192)
                    {
                        if (await ssl.ReadAsync(one, 0, 1).ConfigureAwait(false) == 0) return;
                        head.Add(one[0]);
                        var n = head.Count;
                        if (n >= 4 && head[n - 4] == 13 && head[n - 3] == 10 && head[n - 2] == 13 && head[n - 1] == 10) break;
                    }
                    if (head.Count >= 8192) return;
                    var lines = Encoding.ASCII.GetString(head.ToArray()).Split(new[] { "\r\n" }, StringSplitOptions.None);
                    var first = lines[0].Split(' ');
                    if (first.Length != 3) return;
                    var headers = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
                    for (var i = 1; i < lines.Length; i++)
                    {
                        var colon = lines[i].IndexOf(':');
                        if (colon > 0) headers.Add(lines[i].Substring(0, colon), lines[i].Substring(colon + 1).Trim());
                    }
                    string host, origin;
                    var authority = "localhost:" + _port;
                    if (!headers.TryGetValue("Host", out host) || !string.Equals(host, authority, StringComparison.OrdinalIgnoreCase)) return;
                    if (headers.TryGetValue("Origin", out origin) && origin != "https://" + authority) return;
                    if (headers.ContainsKey("Transfer-Encoding")) return;
                    // Office appends _host_Info and other bootstrap query parameters.
                    var path = first[1].Split('?')[0];
                    byte[] output;
                    string type;
                    int status = 200;
                    if (first[0] == "POST" && path.StartsWith("/api/", StringComparison.Ordinal))
                    {
                        string supplied, length;
                        int count;
                        if (!headers.TryGetValue("X-DnA-Pairing", out supplied) || !TokenEquals(supplied) ||
                            !headers.TryGetValue("Content-Length", out length) || !int.TryParse(length, out count) || count < 2 || count > 16 * 1024 * 1024) return;
                        var body = new byte[count];
                        for (var offset = 0; offset < count;)
                        {
                            var read = await ssl.ReadAsync(body, offset, count - offset).ConfigureAwait(false);
                            if (read == 0) return;
                            offset += read;
                        }
                        var json = new JavaScriptSerializer { MaxJsonLength = 16 * 1024 * 1024 };
                        try
                        {
                            var p = json.Deserialize<Dictionary<string, object>>(Encoding.UTF8.GetString(body));
                            var id = Protocol.GetString(p, "client");
                            object response;
                            if (path == "/api/connect") {
                                if (Protocol.GetString(p, "host") != _host) throw new InvalidOperationException("Office host mismatch. Open this add-in in the matching application.");
                                response = new { client = Broker.Connect(Protocol.GetString(p, "name"), p["actions"] as IEnumerable) };
                            }
                            else if (path == "/api/poll") response = new { command = Broker.Poll(id) };
                            else if (path == "/api/complete") { Broker.Complete(id, Protocol.GetString(p, "id"), p["result"] as Dictionary<string, object>); response = new { ok = true }; }
                            else if (path == "/api/disconnect") { Broker.Disconnect(id); response = new { ok = true }; }
                            else throw new InvalidOperationException("Unknown endpoint.");
                            output = Encoding.UTF8.GetBytes(json.Serialize(response));
                        }
                        catch (Exception ex) { status = 409; output = Encoding.UTF8.GetBytes(json.Serialize(new { error = ex.Message })); }
                        type = "application/json";
                    }
                    else if (first[0] == "GET")
                    {
                        var root = Path.GetFullPath(Taskpane.UiLocator.Find());
                        var local = Path.GetFullPath(Path.Combine(root, path.TrimStart('/').Replace('/', Path.DirectorySeparatorChar)));
                        var allowed = path == "/officejs.html" || path == "/officejs-icon.png" ||
                            (path.StartsWith("/assets/", StringComparison.Ordinal) && local.StartsWith(Path.Combine(root, "assets") + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase));
                        if (!allowed || !local.StartsWith(root + Path.DirectorySeparatorChar, StringComparison.OrdinalIgnoreCase) || !File.Exists(local)) return;
                        output = File.ReadAllBytes(local);
                        if (path == "/officejs.html") output = Encoding.UTF8.GetBytes(Encoding.UTF8.GetString(output).Replace("__DNA_OFFICEJS_BOOTSTRAP__", _token));
                        type = path.EndsWith(".html") ? "text/html; charset=utf-8" : path.EndsWith(".js") ? "text/javascript" : path.EndsWith(".css") ? "text/css" : "image/png";
                    }
                    else return;
                    var prefix = Encoding.ASCII.GetBytes("HTTP/1.1 " + status + (status == 200 ? " OK" : " Conflict") + "\r\nContent-Type: " + type + "\r\nContent-Length: " + output.Length + "\r\nCache-Control: no-store\r\nX-Content-Type-Options: nosniff\r\nReferrer-Policy: no-referrer\r\nConnection: close\r\n\r\n");
                    await ssl.WriteAsync(prefix, 0, prefix.Length).ConfigureAwait(false);
                    await ssl.WriteAsync(output, 0, output.Length).ConfigureAwait(false);
                }
            }
            catch (Exception ex) when (ex is IOException || ex is SocketException || ex is AuthenticationException || ex is ObjectDisposedException || ex is ArgumentException) { }
            catch (Exception ex) { Log.Info("Office.js request stopped: " + ex.GetType().Name); }
            finally { lock (_sync) _clients.Remove(client); _connections.Release(); }
        }
        private bool TokenEquals(string value)
        {
            if (value == null || value.Length != _token.Length) return false;
            var difference = 0;
            for (var i = 0; i < value.Length; i++) difference |= value[i] ^ _token[i];
            return difference == 0;
        }
        public void Dispose()
        {
            lock (_sync)
            {
                _disposed = true; Broker.Dispose(); _listener?.Stop(); _listener = null;
                foreach (var client in new List<TcpClient>(_clients)) client.Close();
                _certificate?.Dispose(); _certificate = null;
            }
        }
    }
}
