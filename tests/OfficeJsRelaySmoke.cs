// Compile with .NET Framework csc; uses a test-only in-memory listener and a pinned TLS certificate.
// Never installs certificates, changes Office settings or opens a document.
using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
using System.Reflection;
using System.Security.Authentication;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

internal static class OfficeJsRelaySmoke
{
    private static X509Certificate2 _certificate;
    private static readonly JavaScriptSerializer Json = new JavaScriptSerializer();
    private static int _passed;
    private static int _port;
    private static void Check(bool success, string name) { if (!success) throw new Exception(name); _passed++; }
    private static void Field(object obj, string name, object value) { obj.GetType().GetField(name, BindingFlags.NonPublic | BindingFlags.Instance).SetValue(obj, value); }
    private static object Call(object obj, string name, params object[] args) { return obj.GetType().GetMethod(name).Invoke(obj, args); }
    private static string Send(string path, string body, string token, string host, string origin)
    {
        using (var client = new TcpClient())
        {
            client.Connect(IPAddress.Loopback, _port);
            client.ReceiveTimeout = 5000;
            using (var ssl = new SslStream(client.GetStream(), false, (sender, cert, chain, errors) => cert != null && cert.GetCertHashString() == _certificate.Thumbprint))
            {
                ssl.ReadTimeout = 5000;
                ssl.AuthenticateAsClient("localhost", null, SslProtocols.Tls12, false);
                var bytes = body == null ? new byte[0] : Encoding.UTF8.GetBytes(body);
                var header = (body == null ? "GET " : "POST ") + path + " HTTP/1.1\r\nHost: " + host + "\r\nOrigin: " + origin + "\r\nX-DnA-Pairing: " + token + "\r\nContent-Length: " + bytes.Length + "\r\nConnection: close\r\n\r\n";
                var head = Encoding.ASCII.GetBytes(header);
                ssl.Write(head, 0, head.Length); if (bytes.Length > 0) ssl.Write(bytes, 0, bytes.Length);
                using (var memory = new MemoryStream())
                {
                    var buffer = new byte[4096]; int read;
                    try { while ((read = ssl.Read(buffer, 0, buffer.Length)) > 0) memory.Write(buffer, 0, read); }
                    catch (IOException) { }
                    return Encoding.UTF8.GetString(memory.ToArray());
                }
            }
        }
    }
    private static Dictionary<string, object> Body(string response)
    {
        Check(response.StartsWith("HTTP/1.1 200"), "HTTP success");
        return Json.Deserialize<Dictionary<string, object>>(response.Substring(response.IndexOf("\r\n\r\n") + 4));
    }
    private static int Main(string[] args)
    {
        object server = null;
        try
        {
            // .NET Framework SChannel needs a temporary key container (no PersistKeySet).
            _certificate = new X509Certificate2(args[1], "", X509KeyStorageFlags.UserKeySet);
            var assembly = Assembly.LoadFrom(Path.GetFullPath(args[0]));
            var officeHost = args.Length > 2 ? args[2] : "powerpoint";
            var listener = new TcpListener(IPAddress.Loopback, 0);
            listener.ExclusiveAddressUse = true; listener.Start();
            _port = ((IPEndPoint)listener.LocalEndpoint).Port;
            server = Activator.CreateInstance(assembly.GetType("AgentOffice.Bridge.OfficeJs.OfficeJsServer"), BindingFlags.Instance | BindingFlags.NonPublic, null, new object[] { _port, officeHost }, null);
            Field(server, "_certificate", _certificate); Field(server, "_listener", listener);
            var token = (string)server.GetType().GetField("_token", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(server);
            server.GetType().GetMethod("AcceptAsync", BindingFlags.NonPublic | BindingFlags.Instance).Invoke(server, new object[] { listener });
            var host = "localhost:" + _port;
            var origin = "https://" + host;
            var html = Send("/officejs.html", null, "", host, origin);
            Check(html.Contains("LIG"), "real companion HTML served over TLS");
            Check(html.Contains(token) && !html.Contains("__DNA_OFFICEJS_BOOTSTRAP__"), "automatic connection receives this process token");
            Check(html.Contains("Cache-Control: no-store"), "bootstrap token is never cached");
            Check(Send("/officejs.html?_host_Info=PowerPoint$Win32$16.01", null, "", host, origin).Contains("LIG"), "Office bootstrap query parameters accepted");
            Check(Send("/officejs-icon.png", null, "", host, origin).StartsWith("HTTP/1.1 200"), "LIG icon served");
            Check(Send("/../index.html", null, "", host, origin) == "", "path traversal rejected");
            Check(Send("/assets/../officejs.html", null, "", host, origin) == "", "assets cannot traverse into bootstrap HTML");
            Check(Send("/officejs.html", null, "", host, "https://evil.example") == "", "cross-origin bootstrap request rejected");
            Check(Send("/api/connect", "{}", "wrong", host, origin) == "", "wrong pairing token rejected");
            Check(Send("/api/connect", "{}", token, "evil.example", origin) == "", "wrong host rejected");
            Check(Send("/api/connect", "{}", token, host, "https://evil.example") == "", "wrong origin rejected");
            Check(Send("/api/connect", Json.Serialize(new { host = officeHost == "excel" ? "word" : "excel", name = "wrong.xlsx", actions = new[] { "edit" } }), token, host, origin).Contains("409 Conflict"), "wrong Office application cannot pair to this relay");
            var connected = Body(Send("/api/connect", Json.Serialize(new { host = officeHost, name = "테스트.pptx", actions = new[] { "edit" } }), token, host, origin));
            var clientId = (string)connected["client"];
            var broker = server.GetType().GetField("Broker").GetValue(server);
            var task = (Task<Dictionary<string, object>>)Call(broker, "ExecuteAsync", clientId, "edit", new Dictionary<string, object>(), CancellationToken.None, 5000, 5000);
            var polled = Body(Send("/api/poll", Json.Serialize(new { client = clientId }), token, host, origin));
            var command = (Dictionary<string, object>)polled["command"];
            Check((string)command["action"] == "edit", "native command crosses TLS boundary");
            var repeated = Body(Send("/api/poll", Json.Serialize(new { client = clientId }), token, host, origin));
            Check(repeated["command"] == null, "duplicate HTTP poll cannot claim twice");
            Body(Send("/api/complete", Json.Serialize(new { client = clientId, id = command["id"], result = new { status = "success", summary = "done" } }), token, host, origin));
            Check(task.Wait(5000) && (string)task.Result["status"] == "success", "HTTP completion reaches native caller");
            Body(Send("/api/disconnect", Json.Serialize(new { client = clientId }), token, host, origin));
            var sync = server.GetType().GetField("_sync", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(server);
            var clients = (ICollection<TcpClient>)server.GetType().GetField("_clients", BindingFlags.NonPublic | BindingFlags.Instance).GetValue(server);
            Check(SpinWait.SpinUntil(() => { lock (sync) return clients.Count == 0; }, 2000), "completed HTTPS connections are released");
            using (var idle = new TcpClient())
            {
                idle.Connect(IPAddress.Loopback, _port);
                Check(SpinWait.SpinUntil(() => { lock (sync) return clients.Count == 1; }, 2000), "idle TLS handshake is tracked");
                ((IDisposable)server).Dispose();
                Check(idle.Client.Poll(2000000, SelectMode.SelectRead), "shutdown closes a pending handshake without waiting for its timeout");
            }
            Check((bool)((Dictionary<string, object>)Call(broker, "Status"))["stopped"], "shutdown disarms the execution broker");
            Console.WriteLine(_passed + " Office.js HTTPS integration checks passed; no certificate trust changed.");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex.ToString()); return 1; }
        finally { if (server != null) ((IDisposable)server).Dispose(); if (_certificate != null) _certificate.Dispose(); }
    }
}
