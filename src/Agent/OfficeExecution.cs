using System;
using System.Collections;
using System.Collections.Generic;
using System.Threading;
using System.Threading.Tasks;
using System.IO;
using AgentOffice.Bridge;

namespace AgentOffice.Agent
{
    // Selected once per run. Neither errors nor later settings changes change the route.
    internal sealed class OfficeExecution
    {
        private readonly bool _officeJs = AppContext.Current == HostApp.PowerPoint && Taskpane.HostSettings.EditEngine == "officejs";
        private string _client;
        private HashSet<string> _actions;
        public DocumentTarget Target { get; private set; }
        public bool MustStop { get; private set; }
        public string PromptNote { get { return _officeJs ? "\n\nEditing route for this entire run: Office.js. Only the provided tools are available. Never claim COM-only operations or speaker-note access. Use read_slide shape IDs to edit existing text/geometry. Default add_slide layout is blank. Missing tools reflect runtime API support; do not invent calls or suggest that they executed. Never retry an edit after an uncertain result." : ""; } }
        public async Task CaptureAsync(CancellationToken ct)
        {
            if (!_officeJs)
            {
                if (BridgeHost.Current != null) Target = await BridgeHost.Current.CaptureTargetAsync(ct).ConfigureAwait(false);
                return;
            }
            var server = AgentHost.Current.OfficeJs;
            server.Status(true);
            try
            {
                string name;
                _client = server.Broker.Capture(out name, out _actions);
                // Display only. The Office.js session token, not a COM identity, binds execution.
                Target = new DocumentTarget(name, () => false);
            }
            catch (InvalidOperationException ex) { throw new LlmException(0, ex.Message); }
        }
        public ArrayList Filter(ArrayList tools)
        {
            if (!_officeJs) return tools;
            var result = new ArrayList();
            foreach (Dictionary<string, object> tool in tools)
            {
                var function = (Dictionary<string, object>)tool["function"];
                var name = (string)function["name"];
                if (_actions.Contains(name) || name == "generate_image" || name == "list_themes")
                {
                    // Never mutate cached COM definitions or describe unsupported COM semantics.
                    var copy = new Dictionary<string, object>(function);
                    if (name == "read_slide") copy["description"] = "Read shape IDs, types, geometry and text on a slide. Speaker notes are not exposed. Use IDs for set_shape_text/set_shape_style.";
                    if (name == "add_slide") copy["description"] = "Append a slide. Default layout is blank, with optional title/body TEXTBOXES. Other layouts use the exact layout name (aliases title/titleAndContent/titleOnly/sectionHeader/twoContent supported). If title/body placeholders or a specific position are unsupported, omit those parameters, read the new slide and use set_shape_text by ID.";
                    if (name == "insert_picture") copy["description"] = "Insert a picture using the Office Common API, from a generated image or explicit image file path. asBackground requires PowerPointApi 1.10 and returns UNSUPPORTED_API on older runtimes. Optional coordinates and dimensions are points.";
                    if (name == "list_themes") copy["description"] = "List local .thmx file names. This does not apply a theme; Office.js theme application is unavailable.";
                    if (name == "insert_textbox" || name == "insert_shape" || name == "insert_table") copy["description"] = ((string)copy["description"]) + " Office.js defaults: left 72, top 120, width 480, height 140 points. Supply explicit dimensions for other placements.";
                    result.Add(new Dictionary<string, object> { ["type"] = "function", ["function"] = copy });
                }
            }
            if (_actions.Contains("set_shape_text")) result.Add(ShapeTool(false));
            if (_actions.Contains("set_shape_style")) result.Add(ShapeTool(true));
            return result;
        }
        private static Dictionary<string, object> ShapeTool(bool style)
        {
            var properties = new Dictionary<string, object>
            {
                ["slide"] = new { type = "number", description = "1-based slide number" },
                ["shapeId"] = new { type = "string", description = "Exact ID from read_slide, never a guessed name" },
            };
            if (!style) properties["text"] = new { type = "string", description = "Replacement text" };
            else
            {
                foreach (var key in new[] { "left", "top", "width", "height", "fontSize" }) properties[key] = new { type = "number" };
                properties["bold"] = new { type = "boolean" };
                properties["fill"] = new { type = "string", description = "Solid fill #RRGGBB" };
            }
            return new Dictionary<string, object> { ["type"] = "function", ["function"] = new Dictionary<string, object>
            {
                ["name"] = style ? "set_shape_style" : "set_shape_text",
                ["description"] = style ? "Edit a shape by its exact ID: position, size (points), font size/bold or solid fill." : "Replace the text of a textbox, shape or placeholder by its exact ID. Use this when set_slide_text is unavailable.",
                ["parameters"] = new { type = "object", properties, required = style ? new[] { "slide", "shapeId" } : new[] { "slide", "shapeId", "text" } },
            } };
        }
        public async Task<Dictionary<string, object>> ExecuteAsync(string action, Dictionary<string, object> args, CancellationToken ct)
        {
            if (!_officeJs)
            {
                var host = BridgeHost.Current;
                return host == null ? Protocol.Fail(null, "The app bridge is not running.", "NO_HOST") :
                    await host.ExecuteActionAsync(action, args, Target, ct).ConfigureAwait(false);
            }
            Dictionary<string, object> result;
            try
            {
                // This existing helper enumerates theme filenames only; it never touches COM.
                if (action == "list_themes") return Bridge.PowerPoint.PowerPointActions.ListThemes(null, new BridgeRequest { Params = args });
                if (action == "insert_picture" && (Protocol.GetString(args, "imageData") ?? "").Length > 12 * 1024 * 1024)
                    return Protocol.Fail(null, "Picture transfer exceeds the 8 MB image limit.", "INVALID_PARAMS");
                if (action == "insert_picture" && !string.IsNullOrWhiteSpace(Protocol.GetString(args, "path")))
                {
                    var path = Protocol.GetString(args, "path");
                    var info = new FileInfo(path);
                    if (!info.Exists || info.Length > 8 * 1024 * 1024) return Protocol.Fail(null, "Picture missing or larger than 8 MB.", "INVALID_PARAMS");
                    var imageBytes = File.ReadAllBytes(path);
                    using (var stream = new MemoryStream(imageBytes))
                    using (var image = System.Drawing.Image.FromStream(stream, false, true))
                    {
                        if ((long)image.Width * image.Height > 100000000) return Protocol.Fail(null, "Picture dimensions are too large.", "INVALID_PARAMS");
                    }
                    args = new Dictionary<string, object>(args);
                    args["imageData"] = Convert.ToBase64String(imageBytes);
                    args.Remove("path");
                }
                result = await AgentHost.Current.OfficeJs.Broker.ExecuteAsync(_client, action, args, ct).ConfigureAwait(false);
                if (action == "export_pdf" && Equals(result["status"], "success"))
                {
                    var payload = (Dictionary<string, object>)result["data"];
                    var bytes = Convert.FromBase64String((string)payload["pdfBase64"]);
                    // Do not persist binary document contents in conversation/tool history.
                    payload.Remove("pdfBase64");
                    var path = ExportPath.Resolve(Protocol.GetString(args, "path"), Path.GetFileNameWithoutExtension(Target.Name), ".pdf");
                    if (!string.Equals(Path.GetExtension(path), ".pdf", StringComparison.OrdinalIgnoreCase)) return Protocol.Fail(null, "PDF output path must end with .pdf", "INVALID_PARAMS");
                    if (bytes.Length < 5 || System.Text.Encoding.ASCII.GetString(bytes, 0, 5) != "%PDF-") return Protocol.Fail(null, "Office returned invalid PDF data.", "OFFICEJS_ERROR");
                    File.WriteAllBytes(path, bytes);
                    payload["path"] = path;
                }
            }
            catch (OperationCanceledException) { throw; }
            catch (Exception ex) { MustStop = true; return Protocol.Fail(null, ex.Message, "OFFICEJS_CONNECTION_LOST"); }
            object raw, code;
            var data = result.TryGetValue("data", out raw) ? raw as Dictionary<string, object> : null;
            if (data != null && data.TryGetValue("code", out code) &&
                (Equals(code, "OFFICEJS_OUTCOME_UNKNOWN") || Equals(code, "DOCUMENT_CHANGED") || Equals(code, "OFFICEJS_EDIT_FAILED") || Equals(code, "OFFICEJS_NOT_EXECUTED"))) MustStop = true;
            return result;
        }
    }
}
