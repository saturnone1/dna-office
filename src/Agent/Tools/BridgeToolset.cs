using System;
using System.Collections;
using System.Collections.Generic;
using System.Text;
using System.Threading.Tasks;
using System.Web.Script.Serialization;

namespace AgentOffice.Agent.Tools
{
/// <summary>The agent-facing tool surface: every Excel bridge action exposed as an OpenAI function tool.</summary>
    internal static class BridgeToolset
    {
/// <summary>Cap on tool-result text fed to the model (opencode: ~50KB).</summary>
        private const int MaxResultChars = 50000;

        private static readonly JavaScriptSerializer Json = new JavaScriptSerializer
        {
            // Tool args are small, but results carry capture_range data URLs.
            MaxJsonLength = 64 * 1024 * 1024,
        };

        // ==================================================================
        // Execution
        // ==================================================================

/// <summary>Execute one model-requested tool call.</summary>
        public static async Task<Dictionary<string, object>> ExecuteAsync(
            LlmToolCall call, AgentSession session = null,
            System.Threading.CancellationToken ct = default(System.Threading.CancellationToken),
            Bridge.DocumentTarget target = null)
        {
            ct.ThrowIfCancellationRequested();
            Dictionary<string, object> args;
            try
            {
                args = string.IsNullOrWhiteSpace(call.Arguments)
                    ? new Dictionary<string, object>()
                    : Json.Deserialize<Dictionary<string, object>>(call.Arguments);
            }
            catch (Exception ex)
            {
                return ErrorPayload(call, "Invalid JSON arguments: " + ex.Message +
                    " — fix the arguments and call the tool again.", "INVALID_PARAMS");
            }
            if (args == null)
            {
                return ErrorPayload(call, "Invalid arguments: expected a JSON object.",
                    "INVALID_PARAMS");
            }

            // Host-side tool: feeds the session image buffer, never reaches the app bridge.
            if (call.Name == "generate_image")
            {
                return await ExecuteGenerateImageAsync(call, args, session, ct)
                    .ConfigureAwait(false);
            }
            var replacePicture = call.Name == "edit_picture" && string.Equals(
                Bridge.Protocol.GetString(args, "operation"), "replace", StringComparison.OrdinalIgnoreCase);
            if ((call.Name == "insert_picture" || replacePicture) && session != null)
            {
                var injectError = InjectGeneratedImage(session, args, call);
                if (injectError != null) return injectError;
            }

            var host = Bridge.BridgeHost.Current;
            if (host == null)
            {
                return ErrorPayload(call, "The app bridge is not running.", "NO_HOST");
            }

            try
            {
                return await host.ExecuteActionAsync(call.Name, args, target, ct).ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                // ExecuteActionAsync is designed not to throw — belt and braces.
                return ErrorPayload(call, "Tool execution failed: " + ex.Message, "INTERNAL");
            }
        }

/// <summary>Generate_image execution.</summary>
        private static async Task<Dictionary<string, object>> ExecuteGenerateImageAsync(
            LlmToolCall call, Dictionary<string, object> args, AgentSession session,
            System.Threading.CancellationToken ct)
        {
            if (!ProviderSettings.ImageConfigured)
            {
                return ErrorPayload(call,
                    "Image generation is off or has no model — turn it on in Settings.",
                    "NOT_CONFIGURED");
            }

            object promptRaw;
            var prompt = args.TryGetValue("prompt", out promptRaw)
                ? promptRaw as string : null;
            if (string.IsNullOrWhiteSpace(prompt))
            {
                return ErrorPayload(call, "Missing required param 'prompt'", "INVALID_PARAMS");
            }

            List<string> images;
            try
            {
                images = await ImageGeneration
                    .GenerateAsync(prompt, ct)
                    .ConfigureAwait(false);
            }
            catch (Exception ex)
            {
                return ErrorPayload(call,
                    "Image generation failed: " + ex.Message, "PROVIDER_ERROR");
            }

            if (images == null || images.Count == 0)
            {
                return ErrorPayload(call,
                    "The image provider (" + ImageGeneration.ResolveProvider() +
                    ") returned no images — check the image model in Settings.",
                    "NO_IMAGE");
            }

            if (session != null)
            {
                lock (session.Sync)
                {
                    foreach (var image in images)
                    {
                        session.GeneratedImages.Add(new AgentSession.GeneratedImage
                        {
                            DataUrl = image,
                        });
                        while (session.GeneratedImages.Count > AgentSession.MaxGeneratedImages)
                            session.GeneratedImages.RemoveAt(0);
                    }
                }
            }

            return new Dictionary<string, object>
            {
                ["id"] = call.Id,
                ["status"] = "success",
                ["summary"] = "Generated " + images.Count + " image(s) with " +
                    ProviderSettings.ImageModel +
                    " — place them with insert_picture (source \"last\"" +
                    (images.Count > 1 ? " or a recency index" : "") + ").",
                ["data"] = new Dictionary<string, object>
                {
                    ["image"] = images[0],
                    ["count"] = images.Count,
                },
            };
        }

/// <summary>Insert_picture arg resolution: an explicit file "path" passes through untouched.</summary>
        private static Dictionary<string, object> InjectGeneratedImage(
            AgentSession session, Dictionary<string, object> args, LlmToolCall call)
        {
            object pathRaw;
            if (args.TryGetValue("path", out pathRaw) &&
                pathRaw is string && !string.IsNullOrWhiteSpace((string)pathRaw))
            {
                return null; // explicit file path — the action uses it directly
            }

            string dataUrl = null;
            lock (session.Sync)
            {
                var source = Bridge.Protocol.GetString(args, "source") ?? "last";
                var recency = 1;
                if (!string.Equals(source, "last", StringComparison.OrdinalIgnoreCase) &&
                    (!int.TryParse(source, out recency) || recency < 1))
                    return ErrorPayload(call, "Use 'last' or a positive image index.", "INVALID_PARAMS");
                var count = session.GeneratedImages.Count;
                if (recency <= count) dataUrl = session.GeneratedImages[count - recency].DataUrl;
                else
                {
                    var seen = new HashSet<string>(StringComparer.Ordinal);
                    foreach (var image in session.GeneratedImages) seen.Add(image.DataUrl);
                    recency -= count;
                    for (int i = session.Messages.Count - 1; i >= 0 && dataUrl == null; i--)
                    {
                        var message = session.Messages[i];
                        if ((message.Role != "assistant" && message.ToolName != "generate_image") ||
                            !(message.Content is ArrayList parts)) continue;
                        for (int j = parts.Count - 1; j >= 0; j--)
                        {
                            var item = parts[j] as Dictionary<string, object>;
                            if (item == null || ModelRegistry.GetStr(item, "type") != "image_url") continue;
                            var image = ModelRegistry.GetDict(item, "image_url");
                            var url = image == null ? null : ModelRegistry.GetStr(image, "url");
                            if (url == null || !url.StartsWith("data:image/", StringComparison.OrdinalIgnoreCase) || !seen.Add(url))
                                continue;
                            if (--recency == 0) { dataUrl = url; break; }
                        }
                    }
                }
            }

            if (dataUrl == null)
            {
                return ErrorPayload(call,
                    "No image available in this session — generate one first, " +
                    "or pass an explicit file 'path'.",
                    "NO_IMAGE");
            }
            args["imageData"] = dataUrl;
            return null;
        }

/// <summary>Serialize a StepResult for the model's tool message: the summary plus truncated data.</summary>
        public static string FormatResultContent(Dictionary<string, object> result)
        {
            var status = GetString(result, "status") ?? "error";
            var summary = GetString(result, "summary") ?? string.Empty;

            object dataRaw;
            var data = result.TryGetValue("data", out dataRaw) ? dataRaw : null;
            if (data is Dictionary<string, object> &&
                ((Dictionary<string, object>)data).ContainsKey("image"))
            {
                // Never inline a base64 PNG into text content.
                data = StripImage((Dictionary<string, object>)data);
            }

            var sb = new StringBuilder(summary);
            if (data != null)
            {
                var dataJson = Json.Serialize(data);
                if (sb.Length > 0) sb.Append('\n');
                if (dataJson.Length > MaxResultChars)
                {
                    dataJson = dataJson.Substring(0, MaxResultChars) +
                        "\n…[truncated " + (dataJson.Length - MaxResultChars) +
                        " chars — read a smaller range]";
                }
                sb.Append(dataJson);
            }

            var text = sb.ToString();
            if (status == "error") return "ERROR: " + text;
            return text.Length > 0 ? text : "OK";
        }

/// <summary>Extract image data as an OpenAI image_url part for the next model request.</summary>
        public static ArrayList ExtractImagePart(Dictionary<string, object> result)
        {
            object dataRaw;
            var data = result.TryGetValue("data", out dataRaw)
                ? dataRaw as Dictionary<string, object> : null;
            if (data == null) return null;

            object imageRaw;
            var image = data.TryGetValue("image", out imageRaw) ? imageRaw as string : null;
            if (string.IsNullOrEmpty(image) || !image.StartsWith("data:image/")) return null;

            return new ArrayList
            {
                new Dictionary<string, object>
                {
                    ["type"] = "image_url",
                    ["image_url"] = new Dictionary<string, object> { ["url"] = image },
                },
            };
        }

/// <summary>A short, human-readable line for the UI's tool bubble.</summary>
        public static string ResultPreview(Dictionary<string, object> result)
        {
            var summary = GetString(result, "summary") ?? "(no summary)";
            if (GetString(result, "status") == "error") return "Error: " + summary;
            return summary;
        }

        public static bool IsError(Dictionary<string, object> result)
        {
            return GetString(result, "status") != "success";
        }

        private static Dictionary<string, object> ErrorPayload(
            LlmToolCall call, string summary, string code)
        {
            return new Dictionary<string, object>
            {
                ["id"] = call.Id ?? string.Empty,
                ["status"] = "error",
                ["summary"] = summary,
                ["data"] = new Dictionary<string, object> { ["code"] = code },
            };
        }

        private static Dictionary<string, object> StripImage(Dictionary<string, object> data)
        {
            var copy = new Dictionary<string, object>(data);
            copy.Remove("image");
            copy["image_attached"] = true;
            return copy;
        }

        private static string GetString(Dictionary<string, object> dict, string key)
        {
            object raw;
            return dict.TryGetValue(key, out raw) ? raw as string : null;
        }

        // ==================================================================
        // Tool definitions (OpenAI function schemas)
        // ==================================================================

        private static ArrayList _definitions;
        private static ArrayList _wordDefinitions;
        private static ArrayList _powerPointDefinitions;

/// <summary>The OpenAI `tools` array — all 34 bridge actions.</summary>
        public static ArrayList Definitions
        {
            get { return _definitions ?? (_definitions = Build()); }
        }

/// <summary>Tool surface for a host app.</summary>
        public static ArrayList DefinitionsFor(HostApp app)
        {
            ArrayList baseList;
            if (app == HostApp.Excel) baseList = Definitions;
            else if (app == HostApp.Word)
                baseList = _wordDefinitions ?? (_wordDefinitions = BuildWord());
            else
                baseList = _powerPointDefinitions ?? (_powerPointDefinitions = BuildPowerPoint());

            if (!ProviderSettings.ImageConfigured) return baseList;
            return new ArrayList(baseList) { GenerateImageDefinition() };
        }

/// <summary>Generate_image — the text model orchestrates, the configured image model draws.</summary>
        private static Dictionary<string, object> GenerateImageDefinition()
        {
            var function = new Dictionary<string, object>
            {
                ["name"] = "generate_image",
                ["description"] =
                    "Generate an image with the configured image model. Write a detailed, " +
                    "visual prompt (subject, style, colors, composition, aspect). The image " +
                    "is stored in the session — place it with insert_picture (source \"last\").",
                ["parameters"] = new Dictionary<string, object>
                {
                    ["type"] = "object",
                    ["properties"] = new Dictionary<string, object>
                    {
                        ["prompt"] = new Dictionary<string, object>
                        {
                            ["type"] = "string",
                            ["description"] = "Detailed visual description of the image to generate",
                        },
                    },
                    ["required"] = new ArrayList { "prompt" },
                },
            };
            return new Dictionary<string, object>
            {
                ["type"] = "function",
                ["function"] = function,
            };
        }

        // ==================================================================
        // PowerPoint toolset (Fase 10) — mirrors src/Bridge/PowerPoint/
        // ==================================================================

        private static ArrayList BuildPowerPoint()
        {
            var list = new ArrayList();

            Add(list, "set_slide_layout",
                "Apply a master custom layout to an existing slide. List layouts with edit_master_layout first.",
                Props(
                    P("slide", "integer", "Target slide, defaults to current"),
                    P("design", "integer", "Design index"),
                    P("layout", "integer", "Layout index within that design")),
                Required("design", "layout"));
            Add(list, "edit_slide_sections",
                "List, add, rename, move or delete slide sections. Deleting a section keeps its slides.",
                Props(
                    P("operation", "string", "list, add, rename, move, or delete"),
                    P("section", "integer", "Existing section index"),
                    P("beforeSlide", "integer", "First slide of a new section"),
                    P("name", "string", "Section name"),
                    P("destination", "integer", "Destination section position for move")),
                Required("operation"));
            Add(list, "find_replace_deck",
                "Find or replace literal text in slide shapes, grouped shapes and table cells, optionally including speaker notes.",
                Props(
                    P("operation", "string", "find or replace"),
                    P("find", "string", "Literal search text"),
                    P("replace", "string", "Replacement, may be empty"),
                    P("firstSlide", "integer", "First slide, defaults to 1"),
                    P("lastSlide", "integer", "Last slide, defaults to deck end"),
                    P("matchCase", "boolean", "Match case"),
                    P("wholeWord", "boolean", "Match whole words"),
                    P("notes", "boolean", "Include speaker notes")),
                Required("operation", "find"));
            Add(list, "edit_slide_playback",
                "Read or set autoplay, loop, hiding while stopped and rewind for an audio/video shape.",
                Props(
                    P("operation", "string", "read or format"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Audio/video shape ID"),
                    P("autoPlay", "boolean", "Play on slide entry"),
                    P("loop", "boolean", "Loop until stopped"),
                    P("hideWhenStopped", "boolean", "Hide while not playing"),
                    P("rewind", "boolean", "Rewind after playback")),
                Required("operation", "shapeId"));
            Add(list, "edit_closed_captions",
                "Invoke PowerPoint's native caption command for the selected media. Insert opens the file dialog for the user; remove_all removes every caption track.",
                Props(
                    P("operation", "string", "insert (opens native file chooser) or remove_all"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Audio/video shape ID")),
                Required("operation", "shapeId"));

            Add(list, "edit_shape_action",
                "Set a shape's safe slide-show action for click or hover, including web links and slide navigation.",
                Props(
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Shape ID from read_slide"),
                    P("trigger", "string", "click or hover"),
                    P("action", "string", "none, link, slide, next, previous, first, or last"),
                    P("address", "string", "http, https or mailto destination for link"),
                    P("targetSlide", "integer", "Destination slide number for slide")),
                Required("shapeId", "trigger", "action"));
            Add(list, "edit_smartart",
                "List SmartArt layouts, insert SmartArt or list/edit its nodes.",
                Props(
                    P("operation", "string", "layouts, create, read, set_text, add_node, or delete_node"),
                    P("layout", "integer", "SmartArt layout index for create or first index for layouts"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "SmartArt ID"),
                    P("node", "integer", "Node index from read"),
                    P("position", "string", "child or after for add_node"),
                    P("text", "string", "New node text")),
                Required("operation"));
            Add(list, "edit_slide_media",
                "Embed audio/video from a local path, trim it, or delete a media shape.",
                Props(
                    P("operation", "string", "insert, trim, or delete"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Existing media shape ID"),
                    P("path", "string", "Existing audio/video path for insert"),
                    P("startMs", "integer", "Trim start in milliseconds (zero based)"),
                    P("endMs", "integer", "Trim end in milliseconds"),
                    P("left", "number", "Left position"),
                    P("top", "number", "Top position"),
                    P("width", "number", "Width in points"),
                    P("height", "number", "Height in points")),
                Required("operation"));
            Add(list, "import_slides",
                "Copy a range of slides into the active presentation from a .pptx file.",
                Props(
                    P("path", "string", "Existing source PPTX file path"),
                    P("afterSlide", "integer", "Insert after this destination slide (default last)"),
                    P("start", "integer", "First source slide"),
                    P("end", "integer", "Last source slide (default first)")),
                Required("path", "start"));
            Add(list, "format_slide_table",
                "Split a merged table cell, set a column width, or format a specific cell border.",
                Props(
                    P("operation", "string", "split, width, or border"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Table ID"),
                    P("row", "integer", "Cell row for split or border"),
                    P("column", "integer", "Table cell or width column"),
                    P("rows", "integer", "Number of rows for split"),
                    P("columns", "integer", "Number of columns for split"),
                    P("width", "number", "Column width in points"),
                    P("edge", "string", "Border constant e.g. ppBorderTop"),
                    P("color", "string", "Border color in #RRGGBB"),
                    P("weight", "number", "Border weight in points"),
                    P("visible", "boolean", "Show or hide border")),
                Required("operation", "shapeId", "column"));
            Add(list, "format_slide_chart",
                "Format a chart series, its data labels, or the primary axis scale, tick labels and gridlines.",
                Props(
                    P("operation", "string", "series, axis, or labels"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Chart ID"),
                    P("series", "integer", "Series index"),
                    P("fill", "string", "Series fill color in #RRGGBB"),
                    P("line", "string", "Series line color"),
                    P("weight", "number", "Line width in points"),
                    P("axis", "string", "category or value"),
                    P("numberFormat", "string", "Tick labels number format"),
                    P("min", "number", "Value-axis minimum"),
                    P("max", "number", "Value-axis maximum"),
                    P("majorUnit", "number", "Value-axis tick spacing"),
                    P("majorGridlines", "boolean", "Set major gridline visibility"),
                    P("minorGridlines", "boolean", "Set minor gridline visibility"),
                    P("visible", "boolean", "Show or hide data labels"),
                    P("showValue", "boolean", "Show values in data labels"),
                    P("showCategory", "boolean", "Show categories in data labels"),
                    P("showSeries", "boolean", "Show series names in data labels")),
                Required("operation", "shapeId"));

            Add(list, "edit_chart",
                "Create a chart or edit an existing chart's title, primary axis titles and legend. Set its embedded values with edit_chart_data.",
                Props(
                    P("operation", "string", "create or format"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Chart ID for format"),
                    P("chartType", "string", "Office chart constant e.g. xlColumnClustered, xlLine or xlPie"),
                    P("title", "string", "Title (empty clears)"),
                    P("xTitle", "string", "Primary category axis title"),
                    P("yTitle", "string", "Primary value axis title"),
                    P("legend", "boolean", "Show or hide legend"),
                    P("legendPosition", "string", "Office constant e.g. xlLegendPositionRight"),
                    P("left", "number", "Left in points"),
                    P("top", "number", "Top in points"),
                    P("width", "number", "Width in points"),
                    P("height", "number", "Height in points")),
                Required("operation"));
            Add(list, "edit_slide_table",
                "Insert or delete a row/column or merge rectangular cells in an existing slide table.",
                Props(
                    P("operation", "string", "insert, delete, or merge"),
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Table shape ID"),
                    P("axis", "string", "rows or columns"),
                    P("index", "integer", "Position, insert before or count + 1 to append"),
                    P("row", "integer", "First merge row"),
                    P("column", "integer", "First merge column"),
                    P("endRow", "integer", "Last merge row"),
                    P("endColumn", "integer", "Last merge column")),
                Required("operation", "shapeId"));
            Add(list, "format_shape_paragraphs",
                "Align or set bullets/numbering in a shape's paragraphs. Shape may be inside a group.",
                Props(
                    P("slide", "integer", "Target slide"),
                    P("shapeId", "integer", "Shape ID from read_slide"),
                    P("first", "integer", "First paragraph (default 1)"),
                    P("last", "integer", "Last paragraph (default first)"),
                    P("alignment", "string", "Office constant e.g. ppAlignCenter"),
                    P("bullet", "string", "none, bullet, or number")),
                Required("shapeId"));
            Add(list, "edit_master_layout",
                "List/add/rename/delete layouts, read placeholders, edit or remove a placeholder, or restore a removed built-in placeholder when supported by PowerPoint.",
                Props(
                    P("operation", "string", "list, read, add, rename, delete, edit_placeholder, or restore_placeholder"),
                    P("design", "integer", "Design index from edit_slide_master list"),
                    P("layout", "integer", "Layout index"),
                    P("name", "string", "Layout name for add/rename"),
                    P("shapeId", "integer", "Existing placeholder ID"),
                    P("placeholderType", "string", "Office constant e.g. ppPlaceholderTitle for restore"),
                    P("remove", "boolean", "Delete the specified placeholder"),
                    P("left", "number", "Left in points"),
                    P("top", "number", "Top in points"),
                    P("width", "number", "Width in points"),
                    P("height", "number", "Height in points")),
                Required("operation", "design"));

            Add(list, "arrange_shapes",
                "Arrange top-level shapes by IDs returned by read_slide. Grouping changes IDs.",
                Props(
                    P("operation", "string", "align, distribute, group, or ungroup"),
                    PArray("shapeIds", "integer", "Distinct shape IDs"),
                    P("slide", "integer", "Slide number, defaults to current"),
                    P("alignment", "string", "Align: msoAlignLefts, msoAlignCenters, msoAlignRights, msoAlignTops, msoAlignMiddles, or msoAlignBottoms"),
                    P("direction", "string", "Distribute: msoDistributeHorizontally or msoDistributeVertically"),
                    P("relativeToSlide", "boolean", "Use the slide edges instead of the selection bounds")),
                Required("operation", "shapeIds"));
            Add(list, "edit_picture",
                "Crop a standalone embedded picture or replace it with a file or generated picture. Replacement preserves crop framing, layer and supported formatting, and creates a new shape ID. Animated slides and linked pictures are restricted.",
                Props(
                    P("operation", "string", "crop or replace"),
                    P("shapeId", "integer", "Picture shape ID"),
                    P("slide", "integer", "Slide number, defaults to current"),
                    P("cropLeft", "number", "Left crop in points"),
                    P("cropRight", "number", "Right crop in points"),
                    P("cropTop", "number", "Top crop in points"),
                    P("cropBottom", "number", "Bottom crop in points"),
                    P("path", "string", "Replacement image file path"),
                    P("source", "string", "Generated image selection, last by default or recency index")),
                Required("operation", "shapeId"));
            Add(list, "edit_chart_data",
                "Read or write a range in a PowerPoint chart's embedded data workbook. The Office editor may open the embedded data window. Read before writing.",
                Props(
                    P("operation", "string", "read or write"),
                    P("shapeId", "integer", "Chart shape ID from read_slide"),
                    P("slide", "integer", "Slide number, defaults to current"),
                    P("worksheet", "integer", "Embedded worksheet index, defaults to 1"),
                    P("range", "string", "Contiguous A1 range such as A1:C5, at most 1000 cells"),
                    PRows("values", "New cell values in rows matching the range. Numbers as numbers, text as literal text, null clears.", allowNull: true)),
                Required("operation", "shapeId", "range"));
            Add(list, "edit_animation",
                "List, add, change timing or remove main-sequence shape animations. Read the list before updating or removing an effect.",
                Props(
                    P("operation", "string", "list, add, update, or remove"),
                    P("slide", "integer", "Slide number, defaults to current"),
                    P("shapeId", "integer", "Target shape ID for add"),
                    P("effect", "string", "Office effect for add, e.g. msoAnimEffectAppear or msoAnimEffectFade"),
                    P("trigger", "string", "msoAnimTriggerOnPageClick, msoAnimTriggerWithPrevious, or msoAnimTriggerAfterPrevious"),
                    P("seconds", "number", "Duration in seconds, optional"),
                    P("delaySeconds", "number", "Delay before the effect in seconds"),
                    P("index", "integer", "Existing animation index for update or remove")),
                Required("operation"));
            Add(list, "edit_transition",
                "Set or clear the entry transition for one slide.",
                Props(
                    P("slide", "integer", "Slide number, defaults to current"),
                    P("effect", "string", "Office transition constant such as ppEffectFade or ppEffectNone"),
                    P("advanceSeconds", "number", "Optional automatic advance time in seconds"),
                    P("advanceOnClick", "boolean", "Optional click-to-advance setting")),
                Required("effect"));
            Add(list, "edit_slide_master",
                "List master designs or edit the master background and title font. Edits can affect all slides inheriting the selected design.",
                Props(
                    P("operation", "string", "list or edit"),
                    P("design", "integer", "Design index from list"),
                    P("background", "string", "Solid background color in #RRGGBB"),
                    P("titleColor", "string", "Master title font color in #RRGGBB"),
                    P("titleSize", "number", "Master title font size in points"),
                    P("bodyColor", "string", "Master body level-1 font color in #RRGGBB"),
                    P("bodySize", "number", "Master body level-1 font size in points")),
                Required("operation"));

            Add(list, "read_presentation_snapshot",
                "Overview of the active presentation: name, slide count, slide size, current slide, and a per-slide outline (layout, title, shape count). Cheap — call it to orient yourself before reading or editing.",
                Props(), NoRequired());
            Add(list, "read_slide",
                "Read one slide in detail: every shape with its type and text, tables with dimensions, and the speaker notes.",
                Props(
                    P("slide", "number", "Slide number, 1-based (default: the current slide)")),
                NoRequired());
            Add(list, "capture_slide",
                "Render a slide to PNG for visual inspection, including pictures and formatting. Only use when the user's request calls for inspecting the slide visually.",
                Props(P("slide", "number", "Slide number, 1-based (default: current slide)")),
                NoRequired());
            Add(list, "edit_shape",
                "Edit an existing shape by the ID returned by read_slide. Also edits text/font/fill of a table cell when row and column are supplied. Set only the properties the user wants changed.",
                Props(
                    P("slide", "number", "Slide number, 1-based (default: current slide)"),
                    P("shapeId", "number", "Shape ID from read_slide"),
                    P("row", "number", "Table cell row (1-based, requires column)"),
                    P("column", "number", "Table cell column (1-based, requires row)"),
                    P("delete", "boolean", "Delete the shape instead of editing it; destructive, confirm with the user"),
                    P("text", "string", "Replacement text; empty clears text"),
                    P("fill", "string", "Solid fill, e.g. #163A63"),
                    P("lineColor", "string", "Outline color, e.g. #163A63"),
                    P("fontColor", "string", "Text color, e.g. #FFFFFF"),
                    P("fontSize", "number", "Font size in points"),
                    P("left", "number", "Left edge in points"),
                    P("top", "number", "Top edge in points"),
                    P("width", "number", "Width in points"),
                    P("height", "number", "Height in points")),
                Required("shapeId"));
            Add(list, "set_slide_background",
                "Set the solid background color of one slide.",
                Props(P("slide", "number", "Slide number, 1-based (default: current slide)"),
                      P("color", "string", "Solid background color, e.g. #163A63")),
                Required("color"));
            Add(list, "move_slide",
                "Move a slide to a different position in the active presentation.",
                Props(P("slide", "number", "Slide number, 1-based (default: current slide)"),
                      P("position", "number", "Destination slide number, 1-based")),
                Required("position"));
            Add(list, "add_slide",
                "Add a slide with a layout, optionally setting its title and body text.",
                Props(
                    P("layout", "string", "\"titleAndContent\" (default), \"titleOnly\", \"title\", \"sectionHeader\", \"twoContent\", \"blank\""),
                    P("title", "string", "Title text (when the layout has a title placeholder)"),
                    P("body", "string", "Body text (when the layout has a body placeholder; newlines = bullet lines)"),
                    P("position", "number", "Insert position, 1-based (default: at the end)")),
                NoRequired());
            Add(list, "duplicate_slide",
                "Duplicate a slide (copy lands right after it).",
                Props(
                    P("slide", "number", "Slide to duplicate, 1-based (default: the current slide)")),
                NoRequired());
            Add(list, "delete_slide",
                "Delete a slide. Destructive — confirm with the user first.",
                Props(
                    P("slide", "number", "Slide to delete, 1-based (default: the current slide)")),
                NoRequired());
            Add(list, "set_slide_text",
                "Set the title and/or body text of an existing slide (the layout must have those placeholders).",
                Props(
                    P("slide", "number", "Slide number, 1-based (default: the current slide)"),
                    P("title", "string", "New title text"),
                    P("body", "string", "New body text (newlines = bullet lines)")),
                NoRequired());
            Add(list, "insert_textbox",
                "Insert a text box on a slide. Positions/sizes are in points (1/72 inch); defaults center a block on the slide.",
                Props(
                    P("text", "string", "Text content (newlines = new lines)"),
                    P("slide", "number", "Slide number, 1-based (default: the current slide)"),
                    P("left", "number", "Left edge in points (default: centered)"),
                    P("top", "number", "Top edge in points (default: ~35% down)"),
                    P("width", "number", "Width in points (default: 60% of slide width)"),
                    P("height", "number", "Height in points (default: 25% of slide height)"),
                    P("fontSize", "number", "Font size in points (optional)"),
                    P("bold", "boolean", "Bold text (default: false)")),
                Required("text"));
            Add(list, "insert_shape",
                "Insert an auto shape on a slide, optionally with text inside.",
                Props(
                    P("shape", "string", "\"rectangle\" (default), \"roundedRectangle\", \"oval\", \"triangle\", \"rightArrow\", \"star\""),
                    P("text", "string", "Optional text inside the shape"),
                    P("slide", "number", "Slide number, 1-based (default: the current slide)"),
                    P("left", "number", "Left edge in points (default: centered)"),
                    P("top", "number", "Top edge in points (default: ~35% down)"),
                    P("width", "number", "Width in points (default: 60% of slide width)"),
                    P("height", "number", "Height in points (default: 25% of slide height)")),
                NoRequired());
            Add(list, "insert_table",
                "Insert a table on a slide, optionally pre-filled with 2D data and a bold header row.",
                Props(
                    P("rows", "number", "Row count (max 50)"),
                    P("cols", "number", "Column count (max 10)"),
                    P("slide", "number", "Slide number, 1-based (default: the current slide)"),
                    PRows("data", "Optional 2D array of cell values, one inner array per row, e.g. [[\"Name\",\"Qty\"],[\"Apple\",3]]"),
                    P("headerRow", "boolean", "Bold the first row (default: false)"),
                    P("left", "number", "Left edge in points (default: centered)"),
                    P("top", "number", "Top edge in points (default: ~35% down)"),
                    P("width", "number", "Width in points (default: 60% of slide width)"),
                    P("height", "number", "Height in points (default: 25% of slide height)")),
                Required("rows", "cols"));
            Add(list, "insert_picture",
                "Insert a picture on a slide — either an image YOU generated earlier this session (via 'source') or a file from disk (via 'path'). As a slide background it fills the whole slide; otherwise it is centered and aspect-fit (explicit left/top/width/height in points win).",
                Props(
                    P("source", "string", "Which generated image: \"last\" (default, most recent) or a recency index (\"2\" = the one before last)"),
                    P("path", "string", "Explicit image file path (overrides 'source')"),
                    P("slide", "number", "Slide number, 1-based (default: the current slide)"),
                    P("asBackground", "boolean", "Set the picture as the slide's background fill (default: false)"),
                    P("left", "number", "Left edge in points (default: centered)"),
                    P("top", "number", "Top edge in points (default: centered)"),
                    P("width", "number", "Width in points (default: aspect-fit within 80% of the slide)"),
                    P("height", "number", "Height in points (default: aspect-fit)")),
                NoRequired());
            Add(list, "list_themes",
                "List the Office design themes (.thmx) available on this machine — built-in ones (Facet, Ion, …) plus the user's custom themes.",
                Props(), NoRequired());
            Add(list, "apply_theme",
                "Apply an Office design theme to the WHOLE deck — instant professional look (colors, fonts, backgrounds). Strongly recommended before/after building slides.",
                Props(
                    P("theme", "string", "Theme name from list_themes (e.g. \"Facet\", \"Ion\")"),
                    P("path", "string", "Explicit .thmx/.potx path (overrides 'theme')")),
                NoRequired());
            Add(list, "set_speaker_notes",
                "Set the speaker notes of a slide.",
                Props(
                    P("notes", "string", "Notes text (newlines = new lines)"),
                    P("slide", "number", "Slide number, 1-based (default: the current slide)")),
                Required("notes"));
            Add(list, "export_pdf",
                "Export the presentation as PDF. Default target: the configured exportDir, else the user's Documents\\AgentOffice folder, named after the presentation.",
                Props(
                    P("path", "string", "Output .pdf path (optional — overrides the default export folder)")),
                NoRequired());

            return list;
        }

        // ==================================================================
        // Word toolset (Fase 9) — mirrors src/Bridge/Word/WordActions.cs
        // ==================================================================

        private static ArrayList BuildWord()
        {
            var list = new ArrayList();

            Add(list, "edit_word_style",
                "List Word styles or create and update custom paragraph/character styles.",
                Props(
                    P("operation", "string", "list, add, or update"),
                    P("start", "integer", "First list index"),
                    P("name", "string", "Custom style name"),
                    P("type", "string", "paragraph or character when adding"),
                    P("fontName", "string", "Font family"),
                    P("fontSize", "number", "Font size in points"),
                    P("fontColor", "string", "Hex font color"),
                    P("bold", "boolean", "Set bold"),
                    P("alignment", "string", "Paragraph alignment constant for paragraph styles")),
                Required("operation"));
            Add(list, "edit_word_picture",
                "List existing pictures or change size, cropping and floating position/wrapping.",
                Props(
                    P("operation", "string", "list or format"),
                    P("scope", "string", "inline or floating"),
                    P("index", "integer", "Picture index from list"),
                    P("width", "number", "Width in points"),
                    P("height", "number", "Height in points"),
                    P("left", "number", "Floating left position"),
                    P("top", "number", "Floating top position"),
                    P("cropLeft", "number", "Left crop in points"),
                    P("cropTop", "number", "Top crop in points"),
                    P("cropRight", "number", "Right crop in points"),
                    P("cropBottom", "number", "Bottom crop in points"),
                    P("wrap", "string", "Floating wrap constant such as wdWrapSquare")),
                Required("operation", "scope"));
            Add(list, "compare_word_documents",
                "Compare or merge two open Word documents and create a new result with tracked changes. The active document is the original.",
                Props(
                    P("operation", "string", "compare or merge"),
                    P("revision", "string", "Name or full path of the other open Word document")),
                Required("operation", "revision"));
            Add(list, "edit_table_of_figures",
                "List or insert a table of figures/tables, or update/delete an existing one.",
                Props(
                    P("operation", "string", "list, add, update, or delete"),
                    P("kind", "string", "figure or table for add"),
                    P("index", "integer", "Existing index for update/delete"),
                    P("startParagraph", "integer", "Insertion paragraph, defaults to selection")),
                Required("operation"));
            Add(list, "edit_bibliography",
                "Manage document-local book/article sources and insert or refresh citations and bibliography fields.",
                Props(
                    P("operation", "string", "list, add_source, delete_source, cite, insert_bibliography, or refresh"),
                    P("tag", "string", "Unique source tag"),
                    P("type", "string", "book or article for add_source"),
                    P("title", "string", "Book or article title"),
                    P("authorLast", "string", "Author surname"),
                    P("authorFirst", "string", "Author given name"),
                    P("year", "integer", "Publication year"),
                    P("venue", "string", "Publisher or journal name"),
                    P("startParagraph", "integer", "Insertion paragraph for cite or insert_bibliography, defaults to selection")),
                Required("operation"));

            Add(list, "edit_word_links",
                "Manage bookmarks, web links, bookmark-backed cross-references and endnotes.",
                Props(
                    P("kind", "string", "bookmark, hyperlink, cross_reference, or endnote"),
                    P("operation", "string", "list, add, update, or delete"),
                    P("name", "string", "Bookmark name"),
                    P("index", "integer", "Existing link, cross-reference or endnote index"),
                    P("address", "string", "http, https or mailto destination"),
                    P("text", "string", "Link display text or endnote text"),
                    P("startParagraph", "integer", "First paragraph or insertion anchor (default selection)"),
                    P("endParagraph", "integer", "Last selected paragraph"),
                    P("hyperlink", "boolean", "Make a cross-reference clickable")),
                Required("kind", "operation"));
            Add(list, "edit_word_layout",
                "Read or format one section, or insert a section break at a paragraph/selection.",
                Props(
                    P("operation", "string", "read, format, or insert_break"),
                    P("section", "integer", "Section number for read or format"),
                    P("orientation", "string", "wdOrientPortrait or wdOrientLandscape"),
                    P("top", "number", "Top margin in points"),
                    P("bottom", "number", "Bottom margin in points"),
                    P("left", "number", "Left margin in points"),
                    P("right", "number", "Right margin in points"),
                    P("columns", "integer", "Number of text columns"),
                    P("breakType", "string", "next_page, continuous, even_page or odd_page"),
                    P("startParagraph", "integer", "Anchor paragraph for insert_break, defaults to selection")),
                Required("operation"));
            Add(list, "edit_content_control",
                "List or edit Word content controls. Supports adding plain text, rich text and checkboxes. Delete leaves the content intact.",
                Props(
                    P("operation", "string", "list, add, update, or delete"),
                    P("index", "integer", "Existing control index"),
                    P("type", "string", "text, rich_text, or checkbox for a new control"),
                    P("title", "string", "Control title"),
                    P("tag", "string", "Control tag"),
                    P("text", "string", "Text control content"),
                    P("checked", "boolean", "Checkbox state"),
                    P("startParagraph", "integer", "First paragraph for add, defaults to selection"),
                    P("endParagraph", "integer", "Last selected paragraph")),
                Required("operation"));

            Add(list, "manage_comments",
                "List existing comments, reply, resolve, reopen or delete one comment.",
                Props(
                    P("operation", "string", "list, reply, resolve, reopen, or delete"),
                    P("start", "integer", "First comment to list"),
                    P("index", "integer", "Current comment index from list"),
                    P("text", "string", "Reply text")),
                Required("operation"));
            Add(list, "format_word_table",
                "Split a cell, change a column width or set table borders.",
                Props(
                    P("operation", "string", "split, width, or borders"),
                    P("table", "integer", "Table index in document order"),
                    P("row", "integer", "Cell row for split"),
                    P("column", "integer", "Column for split or width"),
                    P("rows", "integer", "Number of new rows"),
                    P("columns", "integer", "Number of new columns"),
                    P("width", "number", "Column width in points"),
                    P("style", "string", "Border style constant e.g. wdLineStyleSingle"),
                    P("edge", "string", "outer, inner, or all"),
                    P("color", "string", "Border color in #RRGGBB")),
                Required("operation", "table"));
            Add(list, "edit_word_reference",
                "Add/read/update/delete a table of contents, caption or footnote. Updating a TOC refreshes it. Captions use a body paragraph number.",
                Props(
                    P("operation", "string", "add, read, update, or delete"),
                    P("kind", "string", "toc, caption, or footnote"),
                    P("index", "integer", "Existing TOC or footnote index"),
                    P("start", "integer", "First footnote to list"),
                    P("startParagraph", "integer", "Caption paragraph or insertion anchor. TOC and footnote insert at current selection if omitted."),
                    P("firstLevel", "integer", "First TOC heading level (default 1)"),
                    P("lastLevel", "integer", "Last TOC heading level (default 3)"),
                    P("label", "string", "Caption label constant wdCaptionFigure, wdCaptionTable or wdCaptionEquation"),
                    P("above", "boolean", "Place caption above target"),
                    P("text", "string", "Caption or footnote text")),
                Required("operation", "kind"));

            Add(list, "edit_table_structure",
                "Insert or delete one Word table row/column or merge rectangular cells in a uniform table.",
                Props(
                    P("operation", "string", "insert, delete, or merge"),
                    P("table", "integer", "Table number in document order"),
                    P("axis", "string", "rows or columns for insert/delete"),
                    P("index", "integer", "One-based position. Insert before this position, or count+1 to append"),
                    P("row", "integer", "Top row for merge"),
                    P("column", "integer", "Left column for merge"),
                    P("endRow", "integer", "Bottom row for merge"),
                    P("endColumn", "integer", "Right column for merge")),
                Required("operation", "table"));
            Add(list, "edit_list",
                "Apply or remove a basic bulleted or numbered list.",
                Props(
                    P("kind", "string", "bullets, numbering, remove, multilevel, or restart"),
                    P("level", "integer", "Multilevel list or restart level (defaults to 1)"),
                    P("startParagraph", "integer", "First paragraph, defaults to selection"),
                    P("endParagraph", "integer", "Last paragraph, defaults to first")),
                Required("kind"));
            Add(list, "edit_header_footer",
                "Read a section header/footer, replace its contents with plain text, or add a page number. Replacing text removes existing fields and objects in the specified story.",
                Props(
                    P("operation", "string", "read, enable, replace_text, or add_page_number"),
                    P("area", "string", "header or footer"),
                    P("variant", "string", "primary, first, or even"),
                    P("section", "integer", "One-based section number"),
                    P("text", "string", "New plain text for replace_text"),
                    P("alignment", "string", "Optional page number alignment, e.g. wdAlignPageNumberCenter"),
                    P("unlink", "boolean", "Break previous section link explicitly before editing")),
                Required("operation", "area", "variant", "section"));
            Add(list, "add_comment",
                "Add a comment anchored to the selected text or specified paragraphs.",
                Props(
                    P("text", "string", "Comment text"),
                    P("startParagraph", "integer", "First paragraph, defaults to selection"),
                    P("endParagraph", "integer", "Last paragraph, defaults to first")),
                Required("text"));
            Add(list, "edit_revisions",
                "List main-document revisions, turn Track Changes on/off, or accept/reject one selected revision.",
                Props(
                    P("operation", "string", "list, enable, disable, accept, or reject"),
                    P("start", "integer", "Start listing at this index, defaults to 1"),
                    P("index", "integer", "Current revision index for accept/reject")),
                Required("operation"));

            Add(list, "read_document_snapshot",
                "Overview of the active Word document: name, word/paragraph counts, current selection and the heading outline. Cheap — call it to orient yourself before reading or editing.",
                Props(), NoRequired());
            Add(list, "read_text",
                "Read document paragraphs as numbered lines ([n] text). Use startParagraph/maxParagraphs to window into long documents.",
                Props(
                    P("startParagraph", "number", "First paragraph to read, 1-based (default: 1)"),
                    P("maxParagraphs", "number", "How many paragraphs to read (default: 100, max: 300)")),
                NoRequired());
            Add(list, "insert_text",
                "Insert text into the document. Newlines become Word paragraphs. Optionally apply a style to the inserted text.",
                Props(
                    P("text", "string", "Text to insert (newlines = new paragraphs)"),
                    P("position", "string", "Where to insert: \"end\" (default), \"start\", or \"selection\" (replaces the current selection)"),
                    P("style", "string", "Optional style for the inserted text: \"Title\", \"Subtitle\", \"Heading 1\"-\"Heading 6\", \"Quote\", \"Normal\", or a custom style name")),
                Required("text"));
            Add(list, "replace_text",
                "Find and replace text across the whole document.",
                Props(
                    P("find", "string", "Text to find"),
                    P("replace", "string", "Replacement text (may be empty to delete)"),
                    P("matchCase", "boolean", "Case-sensitive search (default: false)"),
                    P("all", "boolean", "Replace every occurrence (default: true) or just the first")),
                Required("find", "replace"));
            Add(list, "insert_picture",
                "Insert an inline picture in Word from a generated image or a file.",
                Props(P("source", "string", "Generated image selector, last (default) or recency index"),
                      P("path", "string", "Existing image file path (overrides source)"),
                      P("position", "string", "end (default) or at the start of the current selection")),
                NoRequired());
            Add(list, "edit_table_cell",
                "Read or edit one existing Word table cell. With no edit arguments, returns the current text.",
                Props(P("table", "number", "Table number, 1-based in document order"),
                      P("row", "number", "Row number, 1-based"),
                      P("column", "number", "Column number, 1-based"),
                      P("text", "string", "Replacement cell text"),
                      P("fill", "string", "Cell background color, e.g. #163A63"),
                      P("fontColor", "string", "Cell text color, e.g. #FFFFFF")),
                Required("table", "row", "column"));
            Add(list, "format_text",
                "Format selected text or paragraphs with color, shading, fonts, alignment or line spacing.",
                Props(
                    P("fontColor", "string", "Text color, e.g. #163A63"),
                    P("shading", "string", "Background shading color, e.g. #FFF2CC"),
                    P("fontName", "string", "Font family"),
                    P("fontSize", "number", "Font size in points"),
                    P("bold", "boolean", "Set or clear bold"),
                    P("alignment", "string", "Word paragraph alignment e.g. wdAlignParagraphCenter"),
                    P("lineSpacing", "number", "Exact line spacing in points"),
                    P("startParagraph", "number", "First paragraph, 1-based (default: current selection)"),
                    P("endParagraph", "number", "Last paragraph, inclusive (default: same as startParagraph)")),
                NoRequired());
            Add(list, "apply_style",
                "Apply a paragraph style to a paragraph range, or to the current selection when no range is given.",
                Props(
                    P("style", "string", "Style name: \"Title\", \"Subtitle\", \"Heading 1\"-\"Heading 6\", \"Quote\", \"Normal\", or a custom style name"),
                    P("startParagraph", "number", "First paragraph, 1-based (default: current selection)"),
                    P("endParagraph", "number", "Last paragraph, 1-based inclusive (default: same as startParagraph)")),
                Required("style"));
            Add(list, "insert_table",
                "Insert a table with borders, optionally pre-filled with 2D data and a bold header row.",
                Props(
                    P("rows", "number", "Row count (max 100)"),
                    P("cols", "number", "Column count (max 20)"),
                    P("position", "string", "Where to insert: \"end\" (default) or \"selection\""),
                    PRows("data", "Optional 2D array of cell values, one inner array per row, e.g. [[\"Name\",\"Qty\"],[\"Apple\",3]]"),
                    P("headerRow", "boolean", "Bold the first row (default: false)")),
                Required("rows", "cols"));
            Add(list, "export_pdf",
                "Export the active document as PDF. Default target: the configured exportDir, else the user's Documents\\AgentOffice folder, named after the document.",
                Props(
                    P("path", "string", "Output .pdf path (optional — overrides the default export folder)")),
                NoRequired());

            return list;
        }

        private static ArrayList Build()
        {
            var list = new ArrayList();

            Add(list, "split_cell_text",
                "Split literal text from one column into separate columns. Refuses to overwrite existing data unless explicitly requested.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "Source range in one column"),
                    P("delimiter", "string", "Literal delimiter character or string"),
                    P("destination", "string", "Top-left output cell on the same sheet"),
                    P("trim", "boolean", "Trim whitespace from pieces"),
                    P("overwrite", "boolean", "Allow replacement of existing destination data")),
                Required("range", "delimiter", "destination"));
            Add(list, "fill_range",
                "Fill from the top row or left column, or generate a linear, growth or date series.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "Entire range to fill including source"),
                    P("operation", "string", "down, right, or series"),
                    P("direction", "string", "down or right for series"),
                    P("seriesType", "string", "linear, growth, or date"),
                    P("step", "number", "Series step, defaults to 1"),
                    P("stop", "number", "Optional series stop value"),
                    P("dateUnit", "string", "Date interval constant xlDay, xlWeekday, xlMonth, or xlYear")),
                Required("range", "operation"));
            Add(list, "edit_range_outline",
                "Group, ungroup, hide or show whole rows/columns, or show a worksheet outline level.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "Contiguous range selecting the rows or columns"),
                    P("operation", "string", "group, ungroup, hide, show, or show_level"),
                    P("axis", "string", "rows or columns"),
                    P("level", "integer", "Outline depth for show_level, 1 to 8")),
                Required("operation", "axis"));
            Add(list, "edit_table_columns",
                "List table columns, resize a table without moving its header, or add, rename and delete columns.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("table", "string", "Existing Excel table name"),
                    P("operation", "string", "list, resize, add_column, rename_column, or delete_column"),
                    P("range", "string", "New contiguous range for resize"),
                    P("index", "integer", "Column position for add/rename/delete"),
                    P("name", "string", "New column name")),
                Required("operation", "table"));
            Add(list, "edit_sheet_link",
                "Read, set, or remove the native hyperlink of one cell.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "Hyperlink cell"),
                    P("operation", "string", "read, set, or delete"),
                    P("address", "string", "Web or mailto URL (external link)"),
                    P("targetSheet", "string", "Destination worksheet for internal link"),
                    P("targetCell", "string", "Destination cell for internal link"),
                    P("text", "string", "Optional display text")),
                Required("operation", "range"));

            Add(list, "copy_range",
                "Copy a contiguous range to a top-left destination. Formula mode uses relative references and includes source constants.",
                Props(
                    P("range", "string", "Source A1 range"),
                    P("sheet", "string", "Source worksheet"),
                    P("destination", "string", "Destination top-left cell"),
                    P("destinationSheet", "string", "Destination worksheet, defaults to source"),
                    P("mode", "string", "all, values, formulas, or formats")),
                Required("range", "destination", "mode"));
            Add(list, "manage_names",
                "List workbook names or add, update, or delete a workbook-level range name.",
                Props(
                    P("operation", "string", "list, add, update, or delete"),
                    P("name", "string", "Workbook-level defined name"),
                    P("sheet", "string", "Worksheet for named range"),
                    P("range", "string", "A1 range for add or update"),
                    P("start", "integer", "First result index for listing")),
                Required("operation"));
            Add(list, "find_replace_range",
                "Find or replace literal text constants. Set scope to formulas explicitly to search or edit formula expressions.",
                Props(
                    P("operation", "string", "find or replace"),
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "A1 range"),
                    P("find", "string", "Literal search text"),
                    P("scope", "string", "text (default, text constants only) or formulas (formula expressions)"),
                    P("replace", "string", "Replacement text, can be empty"),
                    P("wholeCell", "boolean", "Match whole cell"),
                    P("matchCase", "boolean", "Match case")),
                Required("operation", "range", "find"));
            Add(list, "remove_duplicates",
                "Remove duplicate records within a contiguous range using selected key columns.",
                Props(
                    P("sheet", "string", "Worksheet name"),
                    P("range", "string", "A1 range"),
                    PArray("columns", "integer", "Relative column positions, defaults to all columns"),
                    P("header", "boolean", "First row is a header")),
                Required("range"));
            Add(list, "freeze_worksheet",
                "Freeze a specified number of top rows and/or left columns, or unfreeze panes. Requires that worksheet to be active.",
                Props(
                    P("operation", "string", "freeze or unfreeze"),
                    P("sheet", "string", "Active worksheet name"),
                    P("rows", "integer", "Number of top rows"),
                    P("columns", "integer", "Number of left columns")),
                Required("operation"));

            Add(list, "sort_range",
                "Sort a contiguous range by one column, keeping each row together.",
                Props(
                    P("range", "string", "A1 range"),
                    P("sheet", "string", "Worksheet name"),
                    P("column", "integer", "Relative column index within range"),
                    P("order", "string", "ascending or descending"),
                    P("column2", "integer", "Optional second sort key"),
                    P("order2", "string", "Second order: ascending or descending"),
                    P("column3", "integer", "Optional third sort key"),
                    P("order3", "string", "Third order: ascending or descending"),
                    P("header", "boolean", "First row is a header")),
                Required("range", "column", "order"));
            Add(list, "filter_range",
                "Apply or clear a filter in a specific AutoFilter range.",
                Props(
                    P("operation", "string", "apply or clear"),
                    P("range", "string", "A1 range including headers"),
                    P("sheet", "string", "Worksheet name"),
                    P("column", "integer", "Column position within range"),
                    P("criteria", "string", "Excel filter criterion e.g. >10"),
                    P("criteria2", "string", "Optional second criterion for this column"),
                    P("join", "string", "and or or, if criteria2 is provided")),
                Required("operation", "range"));
            Add(list, "clear_range",
                "Clear specific data from a range. Use a recovery copy first for important data.",
                Props(
                    P("range", "string", "A1 range"),
                    P("sheet", "string", "Worksheet name"),
                    P("mode", "string", "contents, values (constants only), formulas, or formats")),
                Required("range", "mode"));
            Add(list, "edit_worksheet",
                "Duplicate, move, hide or show a worksheet in the same workbook.",
                Props(
                    P("operation", "string", "copy, move, hide, or show"),
                    P("sheet", "string", "Source worksheet name"),
                    P("anchor", "string", "Destination worksheet for copy/move"),
                    P("after", "boolean", "Place after instead of before anchor")),
                Required("operation", "sheet"));
            Add(list, "visual_conditional_format",
                "Add/update a color scale, data bar or icon set. Use conditional_format to list/delete rules.",
                Props(
                    P("operation", "string", "add or update"),
                    P("kind", "string", "scale, bar, or icons"),
                    P("range", "string", "Full A1 range of rule"),
                    P("sheet", "string", "Worksheet name"),
                    P("index", "integer", "Existing rule index for update"),
                    P("low", "string", "Low scale color in #RRGGBB"),
                    P("mid", "string", "Midpoint color (3-color scale)"),
                    P("high", "string", "High scale color"),
                    P("color", "string", "Data bar color"),
                    P("iconSet", "string", "Office icon set constant e.g. xl3TrafficLights1"),
                    P("showValue", "boolean", "Show values alongside bars or icons"),
                    P("reverse", "boolean", "Reverse icon order")),
                Required("operation", "kind", "range"));
            Add(list, "edit_pivot",
                "List or refresh existing pivot tables, change field orientation or change a data field aggregation.",
                Props(
                    P("operation", "string", "list, refresh, field, or aggregate"),
                    P("sheet", "string", "Worksheet name"),
                    P("name", "string", "Pivot table name"),
                    P("field", "string", "Field name or data field caption"),
                    P("orientation", "string", "Office pivot orientation e.g. xlRowField or xlHidden"),
                    P("function", "string", "Office aggregation e.g. xlSum or xlCount")),
                Required("operation"));
            Add(list, "edit_power_query",
                "List, read, replace the M definition or request refresh of a named Power Query.",
                Props(
                    P("operation", "string", "list, read, update, or refresh"),
                    P("name", "string", "Existing query name"),
                    P("formula", "string", "Complete updated Power Query M expression")),
                Required("operation"));
            Add(list, "checkpoint_workbook",
                "Save a separate recovery copy without changing the active workbook. Only use a destination the user provided.",
                Props(
                    P("path", "string", "User-chosen absolute path with same Excel file extension. Must not exist.")),
                Required("path"));

            Add(list, "merge_cells",
                "Merge a contiguous cell range or undo its merges. Merge is refused if other cells contain data.",
                Props(
                    P("operation", "string", "merge or unmerge"),
                    P("range", "string", "Contiguous A1 range"),
                    P("sheet", "string", "Worksheet name, defaults to active")),
                Required("operation", "range"));
            Add(list, "edit_sheet_axis",
                "Insert or delete entire worksheet rows or columns selected by the given A1 range.",
                Props(
                    P("operation", "string", "insert or delete"),
                    P("axis", "string", "rows or columns"),
                    P("range", "string", "Contiguous A1 range selecting the rows/columns, e.g. A4:A6"),
                    P("sheet", "string", "Worksheet name, defaults to active")),
                Required("operation", "axis", "range"));
            Add(list, "conditional_format",
                "List conditional format rules, add/update a formula or cell-value rule, or delete one selected rule. For update/delete use the full appliesTo range.",
                Props(
                    P("operation", "string", "list, add, update, or delete"),
                    P("range", "string", "Contiguous A1 range"),
                    P("sheet", "string", "Worksheet name, defaults to active"),
                    P("index", "integer", "Rule index from list, for update/delete"),
                    P("type", "string", "xlExpression or xlCellValue when adding or changing formula; omit to update formatting/stopIfTrue only"),
                    P("comparison", "string", "For cell values e.g. xlGreater, xlEqual, or xlBetween"),
                    P("formula1", "string", "Formula or first threshold"),
                    P("formula2", "string", "Second threshold for between comparisons"),
                    P("stopIfTrue", "boolean", "Stop after this matching rule (new rules default false)"),
                    P("fill", "string", "Optional matching fill in #RRGGBB"),
                    P("fontColor", "string", "Optional matching font color in #RRGGBB")),
                Required("operation", "range"));
            Add(list, "edit_validation",
                "Add, update, or remove a data validation rule on a range.",
                Props(
                    P("operation", "string", "read, add, update, or delete"),
                    P("range", "string", "Contiguous A1 range"),
                    P("sheet", "string", "Worksheet name, defaults to active"),
                    P("type", "string", "xlValidateList, xlValidateCustom, xlValidateWholeNumber, xlValidateDecimal, xlValidateDate, xlValidateTime, or xlValidateTextLength"),
                    P("comparison", "string", "Required for numeric/date/time/length rules, e.g. xlBetween or xlGreaterEqual"),
                    P("formula1", "string", "List values or range, formula, or first threshold"),
                    P("formula2", "string", "Second threshold when comparison is xlBetween or xlNotBetween")),
                Required("operation", "range"));

            // ---- Core (17) ----
            Add(list, "read_range",
                "Read cell values from a range (2D array). Omit sheet/range to read the active sheet's used range.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "A1-style range, e.g. \"A1:D20\" (default: used range)"),
                    P("includeFormulas", "boolean", "Also return the formula expressions or original constants")),
                NoRequired());
            Add(list, "read_sheet_names",
                "List all worksheet names in the active workbook.",
                Props(), NoRequired());
            Add(list, "read_table",
                "Read the rows of a named Excel table.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("tableName", "string", "Name of the table to read")),
                Required("tableName"));
            Add(list, "read_selection",
                "Read the currently selected cells (values + address).",
                Props(), NoRequired());
            Add(list, "write_range",
                "Write a 2D array of values into a range (dimensions must match).",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "Target range, e.g. \"B2:E5\""),
                    PRows("values", "2D array of values, one inner array per row, e.g. [[\"Name\",\"Qty\"],[\"Apple\",3]]; a single cell is [[\"text\"]]")),
                Required("range", "values"));
            Add(list, "write_formula",
                "Set a formula in a single cell.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("cell", "string", "Cell address, e.g. \"B10\""),
                    P("formula", "string", "Excel formula, e.g. \"=SUM(A1:A9)\"")),
                Required("cell", "formula"));
            Add(list, "create_sheet",
                "Add a new worksheet.",
                Props(P("name", "string", "Name for the new sheet (optional)")),
                NoRequired());
            Add(list, "rename_sheet",
                "Rename a worksheet.",
                Props(
                    P("currentName", "string", "Current sheet name (default: active sheet)"),
                    P("newName", "string", "New name for the sheet")),
                Required("newName"));
            Add(list, "delete_sheet",
                "Remove a worksheet. Destructive — confirm with the user first.",
                Props(P("name", "string", "Name of the sheet to delete")),
                Required("name"));
            Add(list, "insert_picture",
                "Insert an embedded picture anchored to a cell in Excel from a generated image or a file.",
                Props(P("source", "string", "Generated image selector, last (default) or recency index"),
                      P("path", "string", "Existing image file path (overrides source)"),
                      P("sheet", "string", "Worksheet name (default: active worksheet)"),
                      P("cell", "string", "Anchor cell, e.g. B2 (default: A1)")),
                NoRequired());
            Add(list, "format_range",
                "Apply formatting to a range (any combination of the options).",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "Target range, e.g. \"A1:F1\""),
                    P("bold", "boolean", "Bold on/off"),
                    P("italic", "boolean", "Italic on/off"),
                    P("fill", "string", "Fill color as hex, e.g. \"#FFFF00\""),
                    P("font_color", "string", "Font color as hex, e.g. \"#FF0000\""),
                    P("font_size", "number", "Font size in points"),
                    P("number_format", "string", "Excel number format, e.g. \"0.00%\" or \"#,##0\"")),
                Required("range"));
            Add(list, "create_table",
                "Convert a range into a named Excel table.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "Range to convert (first row = headers when has_headers)"),
                    P("name", "string", "Table name (optional)"),
                    P("has_headers", "boolean", "First row holds headers (default true)")),
                Required("range"));
            Add(list, "add_table_row",
                "Append row(s) to a named table.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("tableName", "string", "Target table"),
                    PRows("values", "2D array of rows to append, one inner array per row, e.g. [[\"Apple\",3]]")),
                Required("tableName", "values"));
            Add(list, "sort_table",
                "Sort a table by one column.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("tableName", "string", "Table to sort"),
                    P("column", "string", "Column name to sort by"),
                    P("ascending", "boolean", "Sort ascending (default true)")),
                Required("tableName", "column"));
            Add(list, "create_chart",
                "Create a chart from a data range.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("type", "string", "bar | column | line | pie | doughnut | area | scatter | radar"),
                    P("data_range", "string", "Source range including headers, e.g. \"A1:B10\""),
                    P("title", "string", "Chart title (optional)"),
                    P("position", "string", "Anchor range for the chart, e.g. \"H1:N15\"")),
                Required("type", "data_range"));
            Add(list, "configure_chart",
                "Basic chart tweaks (title, legend).",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("chartName", "string", "Chart name"),
                    P("title", "string", "New title (optional)"),
                    P("legend", "boolean", "Show/hide the legend (optional)")),
                Required("chartName"));
            Add(list, "auto_fit",
                "Auto-fit column widths / row heights of a range.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "Range to auto-fit")),
                Required("range"));
            Add(list, "calculate",
                "Force a full recalculation of the workbook.",
                Props(), NoRequired());

            // ---- Context readers (2) ----
            Add(list, "read_workbook_context",
                "Lightweight workbook context (active sheet, selection, names).",
                Props(), NoRequired());
            Add(list, "read_workbook_snapshot",
                "Text snapshot of the active workbook (sheets, used ranges, value previews). Use it to orient yourself before choosing ranges.",
                Props(), NoRequired());

            // ---- Pro (15) ----
            Add(list, "ping",
                "Check the Excel bridge is alive.",
                Props(), NoRequired());
            Add(list, "undo",
                "Undo Excel's last user-interface action. This does not undo edits made by DnA Office; recover those from a saved recovery copy or version.",
                Props(), NoRequired());
            Add(list, "evaluate",
                "Evaluate any Excel expression with the full desktop engine and return its value.",
                Props(P("expression", "string", "Excel expression, e.g. \"SUM(A1:A10)\"")),
                Required("expression"));
            Add(list, "insert_equation",
                "Insert a REAL native Excel equation (Office Math) anchored at a cell. Provide LaTeX (auto-converted) or Word UnicodeMath linear format. Uses the clipboard once.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("cell", "string", "Anchor cell, e.g. \"B2\""),
                    P("latex", "string", "LaTeX source, e.g. \"x=\\\\frac{-b\\\\pm\\\\sqrt{b^2-4ac}}{2a}\". Prefer conventional textbook form; nested fractions are fine."),
                    P("linear", "string", "Word UnicodeMath, e.g. \"E=mc^2\"")),
                NoRequired());
            Add(list, "execute_mso",
                "Run any built-in Excel Ribbon command by its idMso. Escape hatch for advanced operations; fails gracefully if unavailable in context.",
                Props(P("idMso", "string", "Ribbon command id, e.g. \"CalculateNow\"")),
                Required("idMso"));
            Add(list, "goal_seek",
                "Solve for the input value that makes a formula cell reach a numeric target (e.g. make profit B10 hit 50000 by changing price B5).",
                Props(
                    P("sheet", "string", "Sheet of the formula cell (default: active)"),
                    P("cell", "string", "Formula cell, e.g. \"B10\""),
                    P("goal", "number", "Target value"),
                    P("changingCell", "string", "Input cell to vary, e.g. \"B5\""),
                    P("changingSheet", "string", "Sheet of the input cell (default: same as formula cell)")),
                Required("cell", "goal", "changingCell"));
            Add(list, "export_pdf",
                "Export the whole workbook (or one sheet) to PDF. Default target: the configured exportDir, else the user's Documents\\AgentOffice folder, named after the workbook.",
                Props(
                    P("path", "string", "Output .pdf path (optional — overrides the default export folder)"),
                    P("sheet", "string", "Export only this sheet (optional)")),
                NoRequired());
            Add(list, "create_pivot_table",
                "Create a REAL PivotTable from a range whose first row holds the headers. Omitting destSheet creates a new sheet.",
                Props(
                    P("sourceSheet", "string", "Source worksheet (default: active sheet)"),
                    P("sourceRange", "string", "Source range, e.g. \"A1:D500\""),
                    P("destSheet", "string", "Destination sheet (optional)"),
                    P("destCell", "string", "Destination top-left cell (default \"A3\")"),
                    P("name", "string", "PivotTable name (optional)"),
                    PStrings("rows", "Row field names"),
                    PStrings("columns", "Column field names"),
                    PObjects("values", "Value fields: [{field, function?}] with function sum|count|countnums|average|max|min|product|stdev|stdevp|var|varp (default sum)",
                        Props(
                            P("field", "string", "Source field name"),
                            P("function", "string", "Aggregation (default: sum)")),
                        Required("field")),
                    PStrings("filters", "Filter field names")),
                Required("sourceRange"));
            Add(list, "capture_range",
                "Capture a screenshot of cells as a PNG you can SEE (formatting, drawn shapes, embedded images). Default mode covers values plus drawn shapes capped at maxRows×maxCols (80×30); or pass an explicit range, or selection:true. Capture generously — drawn entities extend further than values. Uses the clipboard once.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("range", "string", "Explicit range to capture"),
                    P("selection", "boolean", "Capture the user's current selection"),
                    P("maxRows", "number", "Max rows in default mode (default 80)"),
                    P("maxCols", "number", "Max columns in default mode (default 30)")),
                NoRequired());
            Add(list, "add_power_query",
                "Create a REAL Power Query from M code. loadTo \"table\" (default) materializes into a sheet; \"connection\" stores the definition only. On load failure everything is rolled back and the M error returned so you can fix and retry.",
                Props(
                    P("name", "string", "Query name"),
                    P("formula", "string", "M code, e.g. \"let Source = Excel.CurrentWorkbook(){[Name=\"\"Sales\"\"]}[Content] in Source\""),
                    P("loadTo", "string", "table | connection (default table)"),
                    P("destSheet", "string", "Load destination sheet (default: new sheet)"),
                    P("destCell", "string", "Load destination cell (default \"A1\")")),
                Required("name", "formula"));
            Add(list, "configure_chart_pro",
                "Advanced chart options beyond create/configure_chart: combo charts (per-series type), secondary axis, trendlines. `chart` is name or 1-based index (omittable when the sheet has exactly one); `series` is a 1-based index or series name.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("chart", "string", "Chart name or 1-based index"),
                    PObjects("seriesTypes", "Per-series type: [{series, type}] with type line|lineMarkers|column|bar|area|pie|scatter",
                        Props(
                            PAny("series", "Series name or 1-based index", "string", "number"),
                            P("type", "string", "Chart type for the series")),
                        Required("series", "type")),
                    PStrings("secondaryAxis", "Series to move to the secondary axis"),
                    PObjects("trendlines", "[{series, type, order?, period?, forward?, backward?, displayEquation?, displayRSquared?, name?}] with type linear|exponential|logarithmic|polynomial|power|movingAverage",
                        Props(
                            PAny("series", "Series name or 1-based index", "string", "number"),
                            P("type", "string", "Trendline type"),
                            P("order", "number", "Polynomial order"),
                            P("period", "number", "Moving-average period"),
                            P("forward", "number", "Periods to forecast forward"),
                            P("backward", "number", "Periods to forecast backward"),
                            P("displayEquation", "boolean", "Show the equation on the chart"),
                            P("displayRSquared", "boolean", "Show R squared on the chart"),
                            P("name", "string", "Trendline name")),
                        Required("series", "type"))),
                NoRequired());
            Add(list, "create_slicer",
                "Add a REAL slicer filtering a table column (default) or a PivotTable field. Default placement: on the source sheet, one column right of the source range.",
                Props(
                    P("sourceType", "string", "table | pivot (default table)"),
                    P("sourceName", "string", "Table or PivotTable name"),
                    P("field", "string", "Column/field to filter"),
                    P("sourceSheet", "string", "Sheet holding the source (default: active)"),
                    P("destSheet", "string", "Sheet to place the slicer (default: source sheet)"),
                    P("destCell", "string", "Placement cell (default: right of source)"),
                    P("name", "string", "Slicer name (optional)"),
                    P("caption", "string", "Slicer caption (optional)"),
                    P("width", "number", "Width in points (optional)"),
                    P("height", "number", "Height in points (optional)")),
                Required("sourceName", "field"));
            Add(list, "protect_sheet",
                "Protect (or unprotect) a worksheet with granular allowances. Without a password the protection is casual.",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("password", "string", "Protection password (optional)"),
                    PStrings("allow", "Allowances: formatCells|formatColumns|formatRows|insertColumns|insertRows|insertHyperlinks|deleteColumns|deleteRows|sort|autofilter|pivottables"),
                    P("unprotect", "boolean", "Set true to remove protection")),
                NoRequired());
            Add(list, "protect_workbook",
                "Protect the workbook structure (blocks adding/moving/deleting sheets) or its window layout.",
                Props(
                    P("password", "string", "Protection password (optional)"),
                    P("structure", "boolean", "Protect structure (default true)"),
                    P("windows", "boolean", "Protect windows (default false)"),
                    P("unprotect", "boolean", "Set true to remove protection")),
                NoRequired());
            Add(list, "page_setup",
                "Print/page layout settings (pairs with export_pdf).",
                Props(
                    P("sheet", "string", "Worksheet name (default: active sheet)"),
                    P("orientation", "string", "portrait | landscape"),
                    P("printArea", "string", "Print area, e.g. \"A1:F50\" (empty string clears)"),
                    P("fitToPagesWide", "number", "Scale to N pages wide"),
                    P("fitToPagesTall", "number", "Scale to N pages tall"),
                    P("paperSize", "string", "letter | legal | a4 | a3 | a5"),
                    P("margins", "object", "{left?, right?, top?, bottom?} in centimeters"),
                    P("printGridlines", "boolean", "Print gridlines"),
                    P("printHeadings", "boolean", "Print row/column headings"),
                    P("centerHorizontally", "boolean", "Center horizontally on the page")),
                NoRequired());

            return list;
        }

        // ==================================================================
        // Schema-building helpers
        // ==================================================================

        private static void Add(
            ArrayList list, string name, string description,
            Dictionary<string, object> properties, ArrayList required)
        {
            var function = new Dictionary<string, object>
            {
                ["name"] = name,
                ["description"] = description,
                ["parameters"] = new Dictionary<string, object>
                {
                    ["type"] = "object",
                    ["properties"] = properties,
                    ["required"] = required,
                },
            };
            list.Add(new Dictionary<string, object>
            {
                ["type"] = "function",
                ["function"] = function,
            });
        }

        private static Dictionary<string, object> PArray(string key, string type, string description)
        {
            var property = P(key, "array", description);
            ((Dictionary<string, object>)property[key])["items"] =
                new Dictionary<string, object> { ["type"] = type };
            return property;
        }

        private static Dictionary<string, object> Props(
            params Dictionary<string, object>[] props)
        {
            var dict = new Dictionary<string, object>();
            foreach (var prop in props)
            {
                foreach (var kvp in prop) dict[kvp.Key] = kvp.Value;
            }
            return dict;
        }

        private static Dictionary<string, object> P(
            string name, string type, string description)
        {
            return new Dictionary<string, object>
            {
                [name] = new Dictionary<string, object>
                {
                    ["type"] = type,
                    ["description"] = description,
                },
            };
        }

/// <summary>A property that accepts any of the given primitive types.</summary>
        private static Dictionary<string, object> PAny(
            string name, string description, params string[] types)
        {
            return new Dictionary<string, object>
            {
                [name] = new Dictionary<string, object>
                {
                    ["anyOf"] = AnyOf(types),
                    ["description"] = description,
                },
            };
        }

/// <summary>An array property with an explicit item schema; without one, grammar-constrained models can only emit an empty array.</summary>
        private static Dictionary<string, object> PArray(
            string name, string description, Dictionary<string, object> items)
        {
            return new Dictionary<string, object>
            {
                [name] = new Dictionary<string, object>
                {
                    ["type"] = "array",
                    ["description"] = description,
                    ["items"] = items,
                },
            };
        }

        private static Dictionary<string, object> PStrings(string name, string description)
        {
            return PArray(name, description,
                new Dictionary<string, object> { ["type"] = "string" });
        }

/// <summary>A 2D array property: rows of cell values (text, number or boolean).</summary>
        private static Dictionary<string, object> PRows(string name, string description, bool allowNull = false)
        {
            return PArray(name, description, new Dictionary<string, object>
            {
                ["type"] = "array",
                ["items"] = new Dictionary<string, object>
                {
                    ["anyOf"] = allowNull ? AnyOf("string", "number", "boolean", "null") : AnyOf("string", "number", "boolean"),
                },
            });
        }

        private static Dictionary<string, object> PObjects(
            string name, string description,
            Dictionary<string, object> properties, ArrayList required)
        {
            return PArray(name, description, new Dictionary<string, object>
            {
                ["type"] = "object",
                ["properties"] = properties,
                ["required"] = required,
            });
        }

        private static ArrayList AnyOf(params string[] types)
        {
            var list = new ArrayList();
            foreach (var type in types)
                list.Add(new Dictionary<string, object> { ["type"] = type });
            return list;
        }

        private static ArrayList Required(params string[] names)
        {
            return new ArrayList(names);
        }

        private static ArrayList NoRequired()
        {
            return new ArrayList();
        }
    }
}
