using System.Collections.Generic;

namespace AgentOffice.Agent
{
/// <summary>Classifies tools by whether they modify the open document.</summary>
    internal static class ToolPolicy
    {
        private static readonly HashSet<string> ReadOnly = new HashSet<string>
        {
            "ping", "evaluate", "calculate", "capture_range",
            "read_range", "read_selection", "read_sheet_names", "read_table",
            "read_workbook_context", "read_workbook_snapshot",
            "read_document_snapshot", "read_text",
            "read_presentation_snapshot", "read_slide", "list_themes", "capture_slide",
            "export_pdf", "generate_image",
        };

/// <summary>True unless the tool is known to leave the document untouched; unknown tools count as changes.</summary>
        internal static bool RequiresApproval(string toolName, IDictionary<string, object> args = null)
        {
            // Slide capture exports document pixels to be sent to the provider.
            return toolName == "capture_slide" || toolName == "export_pdf" || ChangesDocument(toolName, args);
        }

        internal static bool ChangesDocument(string toolName, IDictionary<string, object> args = null)
        {
            var operation = Bridge.Protocol.GetString(args, "operation");
            if ((toolName == "find_replace_range" || toolName == "find_replace_deck") && string.Equals(operation, "find", System.StringComparison.OrdinalIgnoreCase))
                return false;
            if (toolName == "edit_smartart" && string.Equals(operation, "layouts", System.StringComparison.OrdinalIgnoreCase))
                return false;
            if (string.Equals(operation, "list", System.StringComparison.OrdinalIgnoreCase) &&
                (toolName == "edit_animation" || toolName == "edit_slide_master" ||
                 toolName == "edit_revisions" || toolName == "conditional_format" || toolName == "manage_comments" ||
                 toolName == "edit_master_layout" || toolName == "edit_pivot" || toolName == "edit_power_query" ||
                 toolName == "manage_names" || toolName == "edit_word_links" || toolName == "edit_content_control" ||
                 toolName == "edit_table_columns" || toolName == "edit_word_style" || toolName == "edit_word_picture" ||
                 toolName == "edit_table_of_figures" || toolName == "edit_bibliography" || toolName == "edit_slide_sections")) return false;
            if (string.Equals(operation, "read", System.StringComparison.OrdinalIgnoreCase) &&
                (toolName == "edit_header_footer" || toolName == "edit_chart_data" || toolName == "edit_master_layout" ||
                 toolName == "edit_word_reference" || toolName == "edit_validation" || toolName == "edit_power_query" ||
                 toolName == "edit_smartart" || toolName == "edit_word_layout" || toolName == "edit_sheet_link" || toolName == "edit_slide_playback")) return false;
            return string.IsNullOrEmpty(toolName) || !ReadOnly.Contains(toolName);
        }
    }
}
