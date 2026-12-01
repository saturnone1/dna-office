using System.Collections;
using System.Collections.Generic;
using System.Text;
using AgentOffice.Agent;

namespace AgentOffice.Tests
{
    internal static class AgentTests
    {
        internal static void Run()
        {
            var frames = new List<string>();
            var sse = new SseEmitter("s1", "r1");
            sse.Emit(b => frames.Add(Encoding.UTF8.GetString(b)), "delta",
                new Dictionary<string, object> { ["text"] = "hi" });
            sse.Emit(b => frames.Add(Encoding.UTF8.GetString(b)), "done",
                new Dictionary<string, object>());

            Program.True("frame header", frames[0].StartsWith("event: delta\ndata: {"));
            Program.True("frame terminator", frames[0].EndsWith("}\n\n"));
            Program.True("frame keeps payload", frames[0].Contains("\"text\":\"hi\""));
            Program.True("frame is stamped",
                frames[0].Contains("\"session_id\":\"s1\"") && frames[0].Contains("\"run_id\":\"r1\""));
            Program.True("seq starts at zero", frames[0].Contains("\"seq\":0"));
            Program.True("seq increments", frames[1].Contains("\"seq\":1"));

            var list = new ArrayList { 1, 2 };
            Program.True("ArrayList passes through", ReferenceEquals(list, JsonCompat.ToArrayList(list)));
            Program.Equal("array is wrapped", 3, JsonCompat.ToArrayList(new object[] { 1, 2, 3 }).Count);
            Program.Equal("other shapes rejected", null, JsonCompat.ToArrayList("x"));

            Program.True("writes need approval", ToolPolicy.ChangesDocument("write_range"));
            Program.True("deletes need approval", ToolPolicy.ChangesDocument("delete_slide"));
            Program.True("unknown tools need approval", ToolPolicy.ChangesDocument("future_tool"));
            Program.True("reads do not", !ToolPolicy.ChangesDocument("read_range"));
            Program.True("captures do not", !ToolPolicy.ChangesDocument("capture_range"));
            Program.True("exports do not change the open document", !ToolPolicy.ChangesDocument("export_pdf"));
            Program.True("PDF export requires approval because it creates a file", ToolPolicy.RequiresApproval("export_pdf"));
            Program.True("slide capture is read-only", !ToolPolicy.ChangesDocument("capture_slide"));
            Program.True("slide capture requires approval", ToolPolicy.RequiresApproval("capture_slide"));
            Program.True("shape edits require approval", ToolPolicy.RequiresApproval("edit_shape"));

            var operation = new Dictionary<string, object> { ["operation"] = "LiSt" };
            Program.True("listing conditional rules skips approval", !ToolPolicy.RequiresApproval("conditional_format", operation));
            Program.True("listing revisions skips approval", !ToolPolicy.RequiresApproval("edit_revisions", operation));
            Program.True("unknown commands cannot opt out of approval", ToolPolicy.RequiresApproval("unknown_tool", operation));
            operation["operation"] = "read";
            Program.True("reading existing validation is read-only", !ToolPolicy.RequiresApproval("edit_validation", operation));
            Program.True("reading master placeholders is read-only", !ToolPolicy.RequiresApproval("edit_master_layout", operation));
            Program.True("backup writes require approval", ToolPolicy.RequiresApproval("checkpoint_workbook", operation));
            operation["operation"] = "find";
            Program.True("deck search is read-only", !ToolPolicy.RequiresApproval("find_replace_deck", operation));
            operation["operation"] = "replace";
            Program.True("deck replacement requires approval", ToolPolicy.RequiresApproval("find_replace_deck", operation));
            operation["operation"] = "insert";
            Program.True("native caption commands require approval", ToolPolicy.RequiresApproval("edit_closed_captions", operation));
            operation["operation"] = "delete";
            Program.True("deleting a rule requires approval", ToolPolicy.RequiresApproval("conditional_format", operation));
            Program.True("writing chart data requires approval", ToolPolicy.RequiresApproval("edit_chart_data", operation));

            var request = new AgentOffice.Bridge.BridgeRequest();
            Program.Equal("missing editing index uses optional default", 1,
                AgentOffice.Bridge.Protocol.Index(request, "slide", 5, 1));
            request.Params["slide"] = 1.5;
            var indexError = "";
            try { AgentOffice.Bridge.Protocol.Index(request, "slide", 5, 1); }
            catch (AgentOffice.Bridge.BridgeException ex) { indexError = ex.Code; }
            Program.Equal("fractional editing index fails instead of targeting another object", "INVALID_PARAMS", indexError);
            var receivedContext = false;
            var target = new AgentOffice.Bridge.DocumentTarget("sample", () => true,
                actual => receivedContext = ReferenceEquals(actual, request));
            target.Validate(request);
            Program.True("target checks receive the actual editing request", receivedContext);

            var colors = new Dictionary<string, object> { ["fill"] = "#123456" };
            Program.Equal("RGB is converted to Office byte order", (int?)0x563412,
                AgentOffice.Bridge.Protocol.GetColor(colors, "fill"));
            Program.Equal("omitted color is optional", (int?)null,
                AgentOffice.Bridge.Protocol.GetColor(colors, "font_color"));
            colors["fill"] = "not-a-color";
            var colorError = "";
            try { AgentOffice.Bridge.Protocol.GetColor(colors, "fill"); }
            catch (AgentOffice.Bridge.BridgeException ex) { colorError = ex.Code; }
            Program.Equal("invalid color reports a tool parameter error", "INVALID_PARAMS", colorError);

            Program.Equal("OpenAI image model", "gpt-image-1",
                ImageDefaults.Model("https://api.openai.com/v1"));
            Program.Equal("OpenRouter image model", "google/gemini-2.5-flash-image",
                ImageDefaults.Model("https://openrouter.ai/api/v1"));
            Program.Equal("Gemini image model", "gemini-2.5-flash-image",
                ImageDefaults.Model("https://generativelanguage.googleapis.com/v1beta/openai"));
            Program.Equal("unknown provider has no image model", null,
                ImageDefaults.Model("https://api.deepseek.com/v1"));
            Program.Equal("Gemini image endpoint drops the compat path",
                "https://generativelanguage.googleapis.com/v1beta",
                ImageDefaults.BaseUrl("https://generativelanguage.googleapis.com/v1beta/openai/"));
            Program.Equal("other endpoints are kept", "https://api.openai.com/v1",
                ImageDefaults.BaseUrl("https://api.openai.com/v1/"));
        }
    }
}
