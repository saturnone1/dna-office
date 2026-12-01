using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Threading.Tasks;

namespace AgentOffice.Bridge
{
/// <summary>Composition root of the native host: owns the UI-thread synchronizer and the action router.</summary>
    internal sealed class BridgeHost : IDisposable
    {
        private ExcelSynchronizer _sync;
        private ActionRouter _router;
        private Word.WordActionRouter _wordRouter;
        private PowerPoint.PowerPointActionRouter _powerPointRouter;
        private string _appVersion = "unknown";

/// <summary>The single per-process instance, set during Start().</summary>
        public static BridgeHost Current { get; private set; }

/// <summary>Advertised action names (for /v1/toolsets in AgentHost).</summary>
        internal string[] ActionNames
        {
            get
            {
                if (_router != null) return _router.ActionNames;
                if (_wordRouter != null) return _wordRouter.ActionNames;
                if (_powerPointRouter != null) return _powerPointRouter.ActionNames;
                return new string[0];
            }
        }

/// <summary>Execute one action for the in-proc agent (Phase 4 tool calling).</summary>
        internal async Task<Dictionary<string, object>> ExecuteActionAsync(
            string action, Dictionary<string, object> args, DocumentTarget target = null,
            System.Threading.CancellationToken cancellationToken = default(System.Threading.CancellationToken))
        {
            if (target == null) target = await CaptureTargetAsync(cancellationToken).ConfigureAwait(false);
            var req = new BridgeRequest
            {
                Id = "agent_" + Guid.NewGuid().ToString("N"),
                Action = action,
                Params = args ?? new Dictionary<string, object>(),
                WorkbookHint = null,
                Target = target,
                CancellationToken = cancellationToken,
            };
            if (_router != null) return await _router.ExecuteAsync(req).ConfigureAwait(false);
            if (_wordRouter != null) return await _wordRouter.ExecuteAsync(req).ConfigureAwait(false);
            if (_powerPointRouter != null) return await _powerPointRouter.ExecuteAsync(req).ConfigureAwait(false);
            // No router for this host — should not happen (the agent is only
            // offered tools the host advertised), but guard anyway.
            return Protocol.Fail(req.Id,
                "This app has no tools yet — chat only.", "UNSUPPORTED_ACTION");
        }

        internal Task<DocumentTarget> CaptureTargetAsync(
            System.Threading.CancellationToken cancellationToken)
        {
            return _sync.RunAsync(() =>
            {
                if (AppContext.Current == HostApp.PowerPoint)
                {
                    var app = (Microsoft.Office.Interop.PowerPoint.Application)Globals.ThisAddIn.Application;
                    var document = app.ActivePresentation;
                    if (document == null) throw new BridgeException("NO_PRESENTATION", "Open a presentation first.");
                    var slideId = PowerPoint.PowerPointActions.ActiveSlideId(app);
                    return new DocumentTarget(document.Name,
                        () => DocumentTarget.SameObject(document, app.ActivePresentation),
                        req =>
                        {
                            if (!Agent.ToolPolicy.ChangesDocument(req.Action, req.Params) ||
                                req.Params.ContainsKey("slide")) return;
                            switch (req.Action)
                            {
                                case "add_slide": case "apply_theme": case "edit_slide_master": case "edit_master_layout": case "export_pdf": case "import_slides": case "edit_slide_sections": case "find_replace_deck": return;
                            }
                            if (PowerPoint.PowerPointActions.ActiveSlideId(app) != slideId)
                                throw new BridgeException("TARGET_CHANGED", "The selected slide changed. Specify its slide number or start a new request.");
                        });
                }
                if (AppContext.Current == HostApp.Word)
                {
                    var app = (Microsoft.Office.Interop.Word.Application)Globals.ThisAddIn.Application;
                    var document = app.ActiveDocument;
                    if (document == null) throw new BridgeException("NO_DOCUMENT", "Open a document first.");
                    var selected = app.Selection.Range.Duplicate;
                    var selectionStart = selected.Start;
                    var selectionEnd = selected.End;
                    var story = selected.StoryType;
                    return new DocumentTarget(document.Name,
                        () => DocumentTarget.SameObject(document, app.ActiveDocument),
                        req =>
                        {
                            var position = Protocol.GetString(req.Params, "position");
                            var operation = Protocol.GetString(req.Params, "operation");
                            var kind = Protocol.GetString(req.Params, "kind");
                            bool Is(string value, string expected) => string.Equals(value, expected, StringComparison.OrdinalIgnoreCase);
                            var usesSelection = Is(position, "selection") ||
                                (!req.Params.ContainsKey("startParagraph") &&
                                 (req.Action == "apply_style" || req.Action == "format_text" || req.Action == "edit_list" || req.Action == "add_comment" ||
                                  (req.Action == "edit_word_reference" && Is(operation, "add")) ||
                                  (req.Action == "edit_word_links" && (Is(operation, "add") || Is(operation, "update") && Is(kind, "bookmark"))) ||
                                  (req.Action == "edit_word_layout" && Is(operation, "insert_break")) ||
                                  (req.Action == "edit_content_control" && Is(operation, "add")) ||
                                  (req.Action == "edit_table_of_figures" && Is(operation, "add")) ||
                                  (req.Action == "edit_bibliography" && (Is(operation, "cite") || Is(operation, "insert_bibliography")))));
                            if (!usesSelection) return;
                            var current = app.Selection.Range;
                            if (current.Start != selectionStart || current.End != selectionEnd ||
                                current.StoryType != story || !current.InStory(selected))
                                throw new BridgeException("TARGET_CHANGED", "The Word selection changed. Select the intended text and start a new request.");
                        });
                }
                var excel = (Microsoft.Office.Interop.Excel.Application)Globals.ThisAddIn.Application;
                var workbook = excel.ActiveWorkbook;
                if (workbook == null) throw new BridgeException("NO_ACTIVE_WORKBOOK", "Open a workbook first.");
                var sheet = excel.ActiveSheet;
                return new DocumentTarget(workbook.Name,
                    () => DocumentTarget.SameObject(workbook, excel.ActiveWorkbook),
                    req =>
                    {
                        if (!Agent.ToolPolicy.ChangesDocument(req.Action, req.Params) ||
                            !string.IsNullOrWhiteSpace(Protocol.GetString(req.Params, "sheet"))) return;
                        var address = Protocol.GetString(req.Params, "range");
                        if (address != null && address.IndexOf('!') > 0) return;
                        switch (req.Action)
                        {
                            case "create_sheet": case "rename_sheet": case "delete_sheet": case "edit_worksheet":
                            case "checkpoint_workbook": case "protect_workbook": case "edit_power_query": return;
                        }
                        if (!DocumentTarget.SameObject(sheet, excel.ActiveSheet))
                            throw new BridgeException("TARGET_CHANGED", "The active worksheet changed. Specify its name or start a new request.");
                    });
            }, TimeSpan.FromSeconds(60), cancellationToken);
        }

/// <summary>Must be called on Excel's main thread.</summary>
        public void Start()
        {
            try
            {
                // Application is late-bound (multi-host): cast per app.
                if (AppContext.Current == HostApp.Excel)
                {
                    _appVersion = ((Microsoft.Office.Interop.Excel.Application)
                        Globals.ThisAddIn.Application).Version;
                }
                else if (AppContext.Current == HostApp.Word)
                {
                    _appVersion = ((Microsoft.Office.Interop.Word.Application)
                        Globals.ThisAddIn.Application).Version;
                }
                else if (AppContext.Current == HostApp.PowerPoint)
                {
                    _appVersion = ((Microsoft.Office.Interop.PowerPoint.Application)
                        Globals.ThisAddIn.Application).Version;
                }
            }
            catch
            {
                // Non-fatal — health simply reports "unknown".
            }

            _sync = new ExcelSynchronizer();
            _sync.Initialize();

            if (AppContext.Current == HostApp.Word)
            {
                _wordRouter = new Word.WordActionRouter(_sync,
                    () => (Microsoft.Office.Interop.Word.Application)Globals.ThisAddIn.Application);
            }
            else if (AppContext.Current == HostApp.PowerPoint)
            {
                _powerPointRouter = new PowerPoint.PowerPointActionRouter(_sync,
                    () => (Microsoft.Office.Interop.PowerPoint.Application)Globals.ThisAddIn.Application);
            }
            else
            {
                _router = new ActionRouter(_sync,
                    () => (Microsoft.Office.Interop.Excel.Application)Globals.ThisAddIn.Application);
            }
            Current = this;

            Log.Info(
                "DnA Office host v" + Protocol.BridgeVersion +
                " ready in-process (pid " + Process.GetCurrentProcess().Id +
                ", " + AppContext.CurrentId + " " + _appVersion + ", " +
                ActionNames.Length + " actions)");
        }

        // ------------------------------------------------------------------
        // In-proc routing (taskpane interception)
        // ------------------------------------------------------------------

/// <summary>Answer a /bridge/* request in-process.</summary>
        public async Task<KeyValuePair<int, string>> HandleInProcAsync(
            string method, string path, string body)
        {
            try
            {
                if (method == "GET" && path == "/bridge/v1/health")
                {
                    return Json(200, BuildHealth());
                }

                if (method == "GET" && path == "/bridge/v1/token")
                {
                    // Protocol compatibility with the web client; enforcement
                    // is pointless in-proc, so always answer a fixed token.
                    return Json(200, new Dictionary<string, object>
                    {
                        ["token"] = "in-proc",
                    });
                }

                if (path == "/bridge/v1/execute")
                {
                    if (method != "POST")
                    {
                        return Json(405, Protocol.Fail("",
                            "Use POST for /bridge/v1/execute", "METHOD_NOT_ALLOWED"));
                    }

                    BridgeRequest req;
                    string parseError;
                    if (!Protocol.TryParseRequest(body ?? "", out req, out parseError))
                    {
                        return Json(400, Protocol.Fail("",
                            "Invalid request: " + parseError, "INVALID_JSON"));
                    }

                    var result = await ExecuteActionAsync(req.Action, req.Params)
                        .ConfigureAwait(false);
                    result["id"] = req.Id;
                    return Json(200, result);
                }

                return Json(404, Protocol.Fail("", "Unknown route: " + path, "NOT_FOUND"));
            }
            catch (Exception ex)
            {
                Log.Error("In-proc request handling failed: " + method + " " + path, ex);
                return Json(500, Protocol.Fail("",
                    "Bridge internal error: " + ex.Message, "INTERNAL"));
            }
        }

        private static KeyValuePair<int, string> Json(int status, object payload)
        {
            return new KeyValuePair<int, string>(status, Protocol.Serialize(payload));
        }

        private object BuildHealth()
        {
            return new Dictionary<string, object>
            {
                ["name"] = Protocol.BridgeName,
                ["version"] = Protocol.BridgeVersion,
                ["protocol"] = Protocol.ProtocolVersion,
                ["instance"] = Process.GetCurrentProcess().ProcessName + ":" +
                    Process.GetCurrentProcess().Id,
                ["app"] = AppContext.CurrentId,
                ["app_version"] = _appVersion,
                ["excel"] = _appVersion, // legacy key — kept for older UIs
                ["actions"] = ActionNames,
            };
        }

        // ------------------------------------------------------------------

        public void Dispose()
        {
            Current = null;

            try
            {
                _sync?.Dispose();
                _sync = null;
            }
            catch
            {
                // Ignore.
            }

            Log.Info("DnA Office host stopped (pid " + Process.GetCurrentProcess().Id + ")");
        }
    }
}
