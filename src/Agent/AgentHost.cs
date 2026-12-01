using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Threading;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace AgentOffice.Agent
{
/// <summary>In-proc agent host — replaces the external gateway.</summary>
    internal sealed class AgentHost : IDisposable
    {
        public static AgentHost Current { get; private set; }

        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer
        {
            MaxJsonLength = 32 * 1024 * 1024,
        };

        private readonly SessionStore _sessions =
            new SessionStore(Taskpane.HostSettings.DataDirectory);
        private readonly LlmClient _llm = new LlmClient();

/// <summary>Must be called on Excel's main thread (from ThisAddIn).</summary>
        public void Start()
        {
            Current = this;
            ModelRegistry.Warmup(); // background models.dev fetch (non-blocking)
            Bridge.Log.Info(
                "DnA Office in-proc agent ready (provider " +
                (ProviderSettings.Configured
                    ? "configured, model " + ProviderSettings.Model
                    : "NOT configured") +
                ", sessions " + (_sessions.IsPersistent ? "persisted" : "memory-only") + ")");
        }

        public void Dispose()
        {
            Current = null;
            _sessions.Dispose();
        }

        // ==================================================================
        // REST routing (RequestInterceptor → here)
        // ==================================================================

/// <summary>Answer a non-streaming /api/*, /v1/* or /health request in-process.</summary>
        public async Task<KeyValuePair<int, string>> HandleInProcAsync(
            string method, string pathAndQuery, string body)
        {
            string path, query;
            SplitPath(pathAndQuery, out path, out query);

            try
            {
                if (method == "GET" && path == "/health")
                    return Result(200, HandleHealth());
                if (method == "GET" && path == "/v1/toolsets")
                    return Result(200, HandleToolsets());
                if (TryHandleLocalSettings(method, path, body, out var settings))
                    return settings;
                if (method == "POST" && path == "/api/settings/provider/check")
                    return await CheckProviderAsync().ConfigureAwait(false);
                if (method == "GET" && path == "/api/settings/provider/models")
                    return await HandleProviderModelsAsync().ConfigureAwait(false);
                if (method == "GET" && path == "/api/sessions")
                    return Result(200, HandleListSessions(query));

                string sessionId, sub;
                if (TryParseSessionRoute(path, out sessionId, out sub))
                {
                    if (sub == null && (method == "GET" || method == "DELETE"))
                    {
                        if (method == "GET")
                        {
                            var session = _sessions.Get(sessionId);
                            return session == null
                                ? Result(404, ErrorJson("Session not found: " + sessionId, "not_found"))
                                : Result(200, HandleGetSession(session));
                        }
                        return Result(200, HandleDeleteSession(sessionId));
                    }
                    if (sub == "approval" && method == "POST")
                    {
                        var session = _sessions.Get(sessionId);
                        return session == null
                            ? Result(404, ErrorJson("Session not found: " + sessionId, "not_found"))
                            : HandleApproval(session, body);
                    }
                    if (sub == "messages" && method == "GET")
                    {
                        var session = _sessions.Get(sessionId);
                        return session == null
                            ? Result(404, ErrorJson("Session not found: " + sessionId, "not_found"))
                            : Result(200, HandleGetMessages(session, query));
                    }
                }

                if (method == "POST" && path == "/api/sessions")
                    return HandleCreateSession(body);

                return Result(404, ErrorJson("Not found: " + method + " " + path, "not_found"));
            }
            catch (AgentOffice.Agent.Storage.SqliteException ex)
            {
                Bridge.Log.Error("Conversation storage operation failed.", ex);
                return Result(503, ErrorJson("Conversation storage is temporarily unavailable. Try again shortly.", "storage_unavailable"));
            }
            catch (Bridge.BridgeException ex) when (ex.Code == "run_active" || ex.Code == "not_found" || ex.Code == "storage_unavailable")
            {
                return Result(ex.Code == "run_active" ? 409 : ex.Code == "storage_unavailable" ? 503 : 404, ErrorJson(ex.Message, ex.Code));
            }
            catch (Exception ex)
            {
                Bridge.Log.Error("AgentHost failed for " + method + " " + path, ex);
                if (path.StartsWith("/api/settings/", StringComparison.Ordinal))
                    return Result(500, ErrorJson("The settings request failed.", Taskpane.SettingsStorage.FailureCode(ex)));
                return Result(500, ErrorJson("Agent error: " + ex.Message, "internal"));
            }
        }

        private static KeyValuePair<int, string> Result(int status, string json)
        {
            return new KeyValuePair<int, string>(status, json);
        }

        internal static bool TryHandleLocalSettings(string method, string pathAndQuery, string body,
            out KeyValuePair<int, string> response)
        {
            SplitPath(pathAndQuery, out var path, out _);
            response = default;
            if (path != "/api/settings/provider" && path != "/api/settings/ui") return false;
            try
            {
                if (method == "GET")
                    response = Result(200, path.EndsWith("/provider") ? HandleGetProvider() : HandleGetUi());
                else if (method == "PUT" || method == "POST")
                {
                    var patch = ParseSettingsPatch(body);
                    response = patch == null
                        ? Result(400, ErrorJson("Expected a JSON settings object.", "settings_request_invalid"))
                        : Result(200, path.EndsWith("/provider") ? HandleSaveProvider(patch) : HandleSaveUi(patch));
                }
                else response = Result(405, ErrorJson("Unsupported settings method.", "invalid_request"));
            }
            catch (Exception ex)
            {
                Bridge.Log.SettingsFailure(ex);
                response = Result(500, ErrorJson("The local settings operation failed.", Taskpane.SettingsStorage.FailureCode(ex)));
            }
            return true;
        }

        private static Dictionary<string, object> ParseSettingsPatch(string body)
        {
            if (string.IsNullOrWhiteSpace(body) || body.TrimStart()[0] != '{') return null;
            try { return new JavaScriptSerializer().Deserialize<Dictionary<string, object>>(body); }
            catch (ArgumentException) { return null; }
            catch (InvalidOperationException) { return null; }
        }

        // ==================================================================
        // Chat stream (StreamBridge → here)
        // ==================================================================

/// <summary>Pre-flight for POST /api/sessions/{id}/chat/stream.</summary>
        public int ValidateChatStream(string path, out AgentSession session, out string errorJson)
        {
            session = null;
            errorJson = null;

            string sessionId, sub;
            if (!TryParseSessionRoute(path.Split('?')[0], out sessionId, out sub) || sub != "chat/stream")
                return 404;

            session = _sessions.Get(sessionId);
            if (session == null)
            {
                errorJson = ErrorJson("Session not found: " + sessionId, "not_found");
                return 404;
            }

            lock (session.Sync)
            {
                if (session.RunActive)
                {
                    errorJson = ErrorJson(
                        "A run is already active on this session.", "run_active");
                    return 409;
                }
            }

            if (!ProviderSettings.Configured)
            {
                errorJson = ErrorJson(
                    "LLM provider not configured — open Connection settings and enter an API key and model.",
                    "provider_not_configured");
                return 400;
            }
            return 200;
        }

/// <summary>Run one chat turn and emit the full SSE event sequence (run.started → … → done) as UTF-8 frames via .</summary>
        public async Task RunChatStreamAsync(
            AgentSession session, string bodyJson,
            Action<byte[]> write, CancellationToken ct)
        {
            var runId = "run_" + Guid.NewGuid().ToString("N");
            var emitter = new SseEmitter(session.Id, runId);
            ct.ThrowIfCancellationRequested();
            using (var lease = _sessions.BeginRun(session))
            try
            {
                using (ProviderSettings.BeginRequest())
                {
                    await ExecuteChatTurn(session, bodyJson, write, ct, emitter).ConfigureAwait(false);
                }
            }
            finally
            {
                lock (session.Sync) { session.RunActive = false; }
                emitter.Emit(write, "done", new Dictionary<string, object>());
            }
        }

        private async Task ExecuteChatTurn(AgentSession session, string bodyJson,
            Action<byte[]> write, CancellationToken ct, SseEmitter emitter)
        {
            var runner = new AgentRunner(session, _llm, emitter, write, ct,
                (s, usage, cost) => _sessions.AddUsage(s, usage, cost));
            try
            {
                // ---- Parse + persist the incoming turn ----
                object messageContent;
                string ephemeralSystem, responseLanguage;
                ParseChatBody(bodyJson, out messageContent, out ephemeralSystem, out responseLanguage);
                runner.UiLanguage = responseLanguage;

                AgentMessage userMessage;
                lock (session.Sync)
                {
                    userMessage = session.AppendMessage("user", messageContent);
                }
                runner.TrackUserMessage(userMessage);

                emitter.Emit(write, "run.started", new Dictionary<string, object>
                {
                    ["user_message"] = new Dictionary<string, object>
                    {
                        ["role"] = "user",
                        ["content"] = userMessage.FlattenContent(),
                    },
                });

                // ---- The agent loop (LLM ⇄ tools, multi-step) ----
                await runner.RunAsync().ConfigureAwait(false);

                EmitRunCompleted(write, emitter, session,
                    runner.LastAssistantId, completed: true,
                    usage: runner.TotalUsageJson(), turnMessages: runner.RunMessages);
            }
            catch (OperationCanceledException)
            {
                FlushPartial(session, runner, "cancelled");
                EmitRunCompleted(write, emitter, session,
                    messageId: null, completed: false,
                    usage: runner.TotalUsageJson(), turnMessages: runner.RunMessages);
            }
            catch (Exception ex)
            {
                var message = ex is LlmException ? ex.Message : "Agent error: " + ex.Message;
                if (!(ex is LlmException)) Bridge.Log.Error("Chat run failed", ex);

                FlushPartial(session, runner, "error");
                emitter.Emit(write, "error", new Dictionary<string, object>
                {
                    ["message"] = message,
                });
            }
        }

/// <summary>Persist text that streamed but never settled into an assistant message (cancel/failure mid-step).</summary>
        private static void FlushPartial(AgentSession session, AgentRunner runner, string reason)
        {
            var partial = runner.UnpersistedPartialText;
            if (string.IsNullOrEmpty(partial)) return;

            try
            {
                AgentMessage message;
                lock (session.Sync) { message = session.AppendMessage("assistant", partial, reason); }
                runner.TrackUserMessage(message);
            }
            catch (Exception ex)
            {
                Bridge.Log.Error("Could not persist an interrupted chat response.", ex);
            }
        }

        private void EmitRunCompleted(
            Action<byte[]> write, SseEmitter emitter, AgentSession session,
            string messageId, bool completed, object usage,
            System.Collections.Generic.IEnumerable<AgentMessage> turnMessages)
        {
            var messages = new ArrayList();
            foreach (var message in turnMessages)
            {
                if (message == null) continue;
                var metadata = AgentSession.MessageToApiJson(session, message);
                // Live user attachments and assistant images are already in the
                // view; the durable history endpoint serves their full data.
                metadata.Remove("content_parts");
                messages.Add(metadata);
            }

            emitter.Emit(write, "run.completed", new Dictionary<string, object>
            {
                ["message_id"] = messageId,
                ["completed"] = completed,
                ["messages"] = messages,
                ["usage"] = usage,
                // Footer metrics (opencode-style): the session's running spend
                // and the context window of the currently configured model.
                ["session_cost"] = session.Cost,
                ["context_window"] = ModelRegistry.EffectiveModel().ContextWindow,
            });
        }

/// <summary>Body: { message: string | ChatMessagePart[], system_message?</summary>
        private static void ParseChatBody(
            string bodyJson, out object messageContent, out string ephemeralSystem, out string responseLanguage)
        {
            messageContent = null;
            ephemeralSystem = null;
            responseLanguage = null;

            Dictionary<string, object> body = null;
            try
            {
                body = string.IsNullOrWhiteSpace(bodyJson)
                    ? null
                    : Json.Deserialize<Dictionary<string, object>>(bodyJson);
            }
            catch { /* handled below as empty message */ }
            if (body == null)
            {
                messageContent = string.Empty;
                return;
            }

            responseLanguage = GetStringOrNull(body, "response_language");
            object messageRaw;
            if (body.TryGetValue("message", out messageRaw))
            {
                if (messageRaw is string) messageContent = messageRaw;
                else if (messageRaw is ArrayList) messageContent = messageRaw;
            }
            if (messageContent == null) messageContent = string.Empty;

            object systemRaw;
            if (body.TryGetValue("system_message", out systemRaw) &&
                systemRaw is string && !string.IsNullOrWhiteSpace((string)systemRaw))
            {
                ephemeralSystem = ((string)systemRaw).Trim();
            }
        }

        // ==================================================================
        // Endpoint handlers
        // ==================================================================

        private static string HandleHealth()
        {
            var model = ModelRegistry.EffectiveModel();
            return Json.Serialize(new Dictionary<string, object>
            {
                ["status"] = "ok",
                ["platform"] = "agent-office",
                ["version"] = Bridge.Protocol.BridgeVersion,
                ["host_app"] = AppContext.CurrentId,
                ["configured"] = ProviderSettings.Configured,
                ["image_model"] = ProviderSettings.ImageModel,
                ["model"] = ProviderSettings.Model,
                ["model_context"] = model.ContextWindow,
                ["model_reasoning"] = model.Reasoning,
                ["model_vision"] = model.Vision,
                ["model_modalities_input"] = model.ToApiJson()["modalities_input"],
                ["model_modalities_output"] = model.ToApiJson()["modalities_output"],
            });
        }

/// <summary>GET /api/settings/provider/models — the provider's model list, enriched with catalog metadata (context window, output.</summary>
        private static async Task<KeyValuePair<int, string>> HandleProviderModelsAsync()
        {
            Bridge.Log.Info(
                "GET /api/settings/provider/models (baseUrl: " +
                ProviderSettings.BaseUrl + ")");
            try
            {
                var models = await ModelRegistry.ListProviderModelsAsync().ConfigureAwait(false);
                var data = new ArrayList();
                foreach (var model in models) data.Add(model.ToApiJson());

                return Result(200, Json.Serialize(new Dictionary<string, object>
                {
                    ["object"] = "list",
                    ["data"] = data,
                }));
            }
            catch (Exception ex)
            {
                var message = ex is LlmException ? ex.Message : "Could not load models: " + ex.Message;
                // Log ALL failures (LlmException included) — the picker needs
                // this trail when a provider's /models misbehaves.
                Bridge.Log.Error("Provider /models failed: " + message, ex);
                return Result(502, ErrorJson(message, "models_unavailable"));
            }
        }

        private static string HandleToolsets()
        {
            // All three hosts have toolsets now (Excel 34, Word 7, PowerPoint 11).
            var names = Bridge.BridgeHost.Current != null
                ? Bridge.BridgeHost.Current.ActionNames
                : new string[0];
            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "list",
                ["data"] = new ArrayList
                {
                    new Dictionary<string, object>
                    {
                        ["name"] = AppContext.CurrentId,
                        ["enabled"] = true,
                        ["configured"] = true,
                        ["tools"] = new ArrayList(names),
                    },
                },
            });
        }

        private static string HandleGetProvider()
        {
            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "agentoffice.provider.settings",
                ["provider"] = ProviderSettings.ToApiJson(),
            });
        }

        private static string HandleSaveProvider(Dictionary<string, object> parsed)
        {
            ProviderSettings.Save(
                GetSettingsString(parsed, "apiKey"),
                GetSettingsString(parsed, "baseUrl"),
                GetSettingsString(parsed, "model"),
                GetIntOrNull(parsed, "contextWindow"),
                GetIntOrNull(parsed, "maxTokens"),
                GetIntOrNull(parsed, "maxSteps"),
                GetSettingsString(parsed, "imageModel"),
                GetSettingsString(parsed, "imageBaseUrl"),
                GetSettingsString(parsed, "imageApiKey"),
                GetSettingsString(parsed, "imageProvider"),
                GetBoolOrNull(parsed, "imageEnabled"),
                recoverInvalid: GetBoolOrNull(parsed, "recoverInvalid") == true);

            Bridge.Log.Info("Provider settings updated.");
            return HandleGetProvider();
        }

        // Use the same request path as a real chat, without sending any Office content.
        internal static async Task<KeyValuePair<int, string>> CheckProviderAsync()
        {
            using (ProviderSettings.BeginRequest())
            using (var timeout = new CancellationTokenSource(TimeSpan.FromSeconds(20)))
            {
                var model = ProviderSettings.Model;
                if (string.IsNullOrWhiteSpace(model))
                    return Result(400, ErrorJson("Enter a model ID.", "provider_model_required"));
                if (!ProviderSettings.Configured)
                    return Result(400, ErrorJson("Enter an API key.", "provider_key_required"));
                try
                {
                    var messages = new List<Dictionary<string, object>>
                    {
                        new Dictionary<string, object> { ["role"] = "user", ["content"] = "Reply with OK." }
                    };
                    var result = await new LlmClient().StreamChatAsync(model, messages, null, timeout.Token,
                        maxTokens: ProviderSettings.MaxTokens)
                        .ConfigureAwait(false);
                    if (result.Content.Length == 0 && result.Reasoning.Length == 0)
                        return Result(502, ErrorJson("The provider returned no chat completion.", "provider_empty"));
                    _ = ModelRegistry.RefreshProviderCacheAsync();
                    return Result(200, "{\"connected\":true}");
                }
                catch (LlmException ex)
                {
                    Bridge.Log.Info("Provider check failed (HTTP " + ex.StatusCode + ").");
                    return Result(502, Json.Serialize(new { error = "provider_check_failed", providerStatus = ex.StatusCode }));
                }
                catch (OperationCanceledException)
                {
                    return Result(408, ErrorJson("Provider check timed out.", "provider_timeout"));
                }
            }
        }

/// <summary>GET /api/settings/ui — UI language and user-defined translation overrides.</summary>
        private static string HandleGetUi()
        {
            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "agentoffice.ui.settings",
                ["ui"] = new Dictionary<string, object>
                {
                    ["language"] = Taskpane.HostSettings.Language ?? string.Empty,
                    ["confirmChanges"] = Taskpane.HostSettings.ConfirmChanges,
                    ["translations"] = Taskpane.HostSettings.Translations,
                },
            });
        }

/// <summary>PUT /api/settings/ui — persist the fields present in the body.</summary>
        private static string HandleSaveUi(Dictionary<string, object> parsed)
        {
            var language = GetSettingsString(parsed, "language");
            var confirmChanges = GetBoolOrNull(parsed, "confirmChanges");
            if (language != null || confirmChanges.HasValue)
                Taskpane.HostSettings.SaveMutate(root => Taskpane.HostSettings.ApplyPreferences(root, language, confirmChanges));
            return HandleGetUi();
        }

        private static string GetSettingsString(Dictionary<string, object> patch, string key) =>
            patch.TryGetValue(key, out var value) && value is string text ? text.Trim() : null;

/// <summary>Resolve the session's pending tool approval; 409 when the call is no longer waiting.</summary>
        private static KeyValuePair<int, string> HandleApproval(AgentSession session, string body)
        {
            var parsed = !string.IsNullOrWhiteSpace(body)
                ? Json.Deserialize<Dictionary<string, object>>(body)
                : new Dictionary<string, object>();
            var callId = GetStringOrNull(parsed, "call_id");
            var decision = GetStringOrNull(parsed, "decision");
            if (decision != "approve" && decision != "approve_all" && decision != "reject")
                return Result(400, ErrorJson("Invalid decision.", "invalid_request"));

            System.Threading.Tasks.TaskCompletionSource<string> pending;
            lock (session.Sync)
            {
                pending = session.PendingApprovalCallId == callId ? session.PendingApproval : null;
            }
            if (pending == null || !pending.TrySetResult(decision))
                return Result(409, ErrorJson("No approval pending for this call.", "not_pending"));
            return Result(200, "{\"ok\":true}");
        }

        private string HandleListSessions(string query)
        {
            int limit, offset;
            ParsePaging(query, out limit, out offset);

            var page = _sessions.List(limit, offset);
            var data = new ArrayList();
            foreach (var session in page) data.Add(session.ToApiJson());

            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "list",
                ["data"] = data,
                ["limit"] = limit,
                ["offset"] = offset,
                ["has_more"] = offset + page.Count < _sessions.Count,
            });
        }

        private KeyValuePair<int, string> HandleCreateSession(string body)
        {
            var parsed = !string.IsNullOrWhiteSpace(body)
                ? Json.Deserialize<Dictionary<string, object>>(body)
                : new Dictionary<string, object>();

            var session = _sessions.Create(
                GetStringOrNull(parsed, "id"),
                GetStringOrNull(parsed, "model") ?? ProviderSettings.Model,
                GetStringOrNull(parsed, "system_prompt"),
                GetStringOrNull(parsed, "title"));

            if (session == null)
            {
                return Result(409, Json.Serialize(new Dictionary<string, object>
                {
                    ["message"] = "Session already exists",
                    ["error"] = "session_exists",
                }));
            }

            return Result(201, Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "agentoffice.session",
                ["session"] = session.ToApiJson(),
            }));
        }

        private static string HandleGetSession(AgentSession session)
        {
            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "agentoffice.session",
                ["session"] = session.ToApiJson(),
            });
        }

        private string HandleDeleteSession(string sessionId)
        {
            var deleted = _sessions.Delete(sessionId);
            return Json.Serialize(new Dictionary<string, object>
            {
                ["object"] = "agentoffice.session.deleted",
                ["id"] = sessionId,
                ["deleted"] = deleted,
            });
        }

        private static string HandleGetMessages(AgentSession session, string query)
        {
            ParsePaging(query, out var limit, out var offset);
            const int budget = 28 * 1024 * 1024;
            var data = new List<string>();
            var chars = 0;
            int next;
            int total;
            lock (session.Sync)
            {
                total = session.Messages.Count;
                for (next = Math.Min(offset, total); next < total && data.Count < limit; next++)
                {
                    var item = AgentSession.MessageToApiJson(session, session.Messages[next]);
                    string json;
                    try { json = Json.Serialize(item); }
                    catch (InvalidOperationException) { json = null; }
                    if (json == null || json.Length > budget)
                    {
                        item.Remove("content_parts");
                        item["content"] = "[A legacy message is too large to display in the history panel.]";
                        json = Json.Serialize(item);
                    }
                    if (chars + json.Length + 1 > budget && data.Count > 0) break;
                    data.Add(json);
                    chars += json.Length + 1;
                }
            }
            return "{\"object\":\"list\",\"session_id\":" + Json.Serialize(session.Id) +
                ",\"data\":[" + string.Join(",", data) + "],\"next_offset\":" +
                (next < total ? next.ToString(System.Globalization.CultureInfo.InvariantCulture) : "null") + "}";
        }

        // ==================================================================
        // Small helpers
        // ==================================================================

        private static void SplitPath(string pathAndQuery, out string path, out string query)
        {
            var q = (pathAndQuery ?? string.Empty).IndexOf('?');
            if (q < 0)
            {
                path = pathAndQuery ?? "/";
                query = string.Empty;
            }
            else
            {
                path = pathAndQuery.Substring(0, q);
                query = pathAndQuery.Substring(q + 1);
            }
        }

/// <summary>/api/sessions/{id}[/{sub}] — sub is null for the bare session route, or the trailing segment ("messages",</summary>
        private static bool TryParseSessionRoute(string path, out string sessionId, out string sub)
        {
            sessionId = null;
            sub = null;
            const string prefix = "/api/sessions/";
            if (string.IsNullOrEmpty(path) ||
                !path.StartsWith(prefix, StringComparison.Ordinal))
            {
                return false;
            }

            var rest = path.Substring(prefix.Length);
            var slash = rest.IndexOf('/');
            if (slash < 0)
            {
                sessionId = Uri.UnescapeDataString(rest);
            }
            else
            {
                sessionId = Uri.UnescapeDataString(rest.Substring(0, slash));
                sub = rest.Substring(slash + 1);
            }
            return sessionId.Length > 0;
        }

        private static void ParsePaging(string query, out int limit, out int offset)
        {
            limit = 50;
            offset = 0;
            if (string.IsNullOrEmpty(query)) return;

            foreach (var pair in query.Split('&'))
            {
                var eq = pair.IndexOf('=');
                if (eq <= 0) continue;
                var key = pair.Substring(0, eq);
                var value = Uri.UnescapeDataString(pair.Substring(eq + 1).Replace('+', ' '));
                int parsed;
                if (key == "limit" && int.TryParse(value, out parsed) && parsed > 0)
                    limit = Math.Min(parsed, 200);
                else if (key == "offset" && int.TryParse(value, out parsed) && parsed >= 0)
                    offset = parsed;
            }
        }

        private static string GetStringOrNull(Dictionary<string, object> dict, string key)
        {
            object raw;
            if (dict.TryGetValue(key, out raw) && raw is string)
            {
                var value = ((string)raw).Trim();
                if (value.Length > 0) return value;
            }
            return null;
        }

        private static int? GetIntOrNull(Dictionary<string, object> dict, string key)
        {
            object raw;
            if (!dict.TryGetValue(key, out raw) || raw == null) return null;
            if (raw is int) return (int)raw;
            if (raw is long) return (int)(long)raw;
            return null;
        }

        private static bool? GetBoolOrNull(Dictionary<string, object> dict, string key)
        {
            object raw;
            if (dict.TryGetValue(key, out raw) && raw is bool) return (bool)raw;
            return null;
        }

        private static string ErrorJson(string message, string code)
        {
            return Json.Serialize(new Dictionary<string, object>
            {
                ["message"] = message,
                ["error"] = code,
            });
        }
    }
}
