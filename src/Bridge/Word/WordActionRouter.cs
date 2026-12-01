using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Interop = Microsoft.Office.Interop.Word;

namespace AgentOffice.Bridge.Word
{
/// <summary>Word counterpart of : dispatches the Fase 9 toolset against the live Word COM object model.</summary>
    internal sealed class WordActionRouter
    {
        private static readonly TimeSpan ActionTimeout = TimeSpan.FromSeconds(60);

        private readonly ExcelSynchronizer _sync;
        private readonly Func<Interop.Application> _getApp;

        public WordActionRouter(ExcelSynchronizer sync, Func<Interop.Application> getApp)
        {
            _sync = sync;
            _getApp = getApp;
        }

/// <summary>Advertised in /v1/toolsets and /bridge/v1/health.</summary>
        public string[] ActionNames
        {
            get
            {
                return new[]
                {
                    "edit_word_style", "edit_word_picture", "compare_word_documents",
                    "edit_table_of_figures", "edit_bibliography",
                    "edit_word_links", "edit_word_layout", "edit_content_control",
                    "manage_comments", "format_word_table", "edit_word_reference",
                    "edit_table_structure", "edit_list", "edit_header_footer",
                    "add_comment", "edit_revisions",
                    "format_text", "insert_picture", "edit_table_cell",
                    "read_document_snapshot", "read_text", "insert_text",
                    "replace_text", "apply_style", "insert_table", "export_pdf",
                };
            }
        }

/// <summary>Execute a bridge request; always resolves to a StepResult-shaped dictionary.</summary>
        public async Task<Dictionary<string, object>> ExecuteAsync(BridgeRequest req)
        {
            try
            {
                return await _sync.RunAsync(() =>
                {
                    req.Target?.Validate(req);
                    return Dispatch(req);
                }, ActionTimeout, req.CancellationToken).ConfigureAwait(false);
            }
            catch (BridgeException bex)
            {
                return Protocol.Fail(req.Id, bex.Message, bex.Code);
            }
            catch (Exception ex)
            {
                Log.Error("WordActionRouter: unexpected failure for action '" + req.Action + "'", ex);
                return Protocol.Fail(req.Id, "Bridge internal error: " + ex.Message, "INTERNAL");
            }
        }

        // ------------------------------------------------------------------
        // Dispatch (runs on Word's UI thread)
        // ------------------------------------------------------------------

        private Dictionary<string, object> Dispatch(BridgeRequest req)
        {
            switch (req.Action)
            {
                case "edit_word_style":
                    return Guarded(req, WordActions.EditWordStyle);
                case "edit_word_picture":
                    return Guarded(req, WordActions.EditWordPicture);
                case "compare_word_documents":
                    return Guarded(req, WordActions.CompareWordDocuments);
                case "edit_table_of_figures":
                    return Guarded(req, WordActions.EditTableOfFigures);
                case "edit_bibliography":
                    return Guarded(req, WordActions.EditBibliography);
                case "edit_word_links":
                    return Guarded(req, WordActions.EditLinks);
                case "edit_word_layout":
                    return Guarded(req, WordActions.EditWordLayout);
                case "edit_content_control":
                    return Guarded(req, WordActions.EditContentControl);
                case "manage_comments":
                    return Guarded(req, WordActions.ManageComments);
                case "format_word_table":
                    return Guarded(req, WordActions.FormatTableStructure);
                case "edit_word_reference":
                    return Guarded(req, WordActions.EditReference);
                case "edit_table_structure":
                    return Guarded(req, WordActions.EditTableStructure);
                case "edit_list":
                    return Guarded(req, WordActions.EditList);
                case "edit_header_footer":
                    return Guarded(req, WordActions.EditHeaderFooter);
                case "add_comment":
                    return Guarded(req, WordActions.AddComment);
                case "edit_revisions":
                    return Guarded(req, WordActions.EditRevisions);
                case "insert_picture":
                    return Guarded(req, WordActions.InsertPicture);
                case "edit_table_cell":
                    return Guarded(req, WordActions.EditTableCell);
                case "format_text":
                    return Guarded(req, WordActions.FormatText);
                case "read_document_snapshot":
                    return Guarded(req, WordActions.ReadDocumentSnapshot);
                case "read_text":
                    return Guarded(req, WordActions.ReadText);
                case "insert_text":
                    return Guarded(req, WordActions.InsertText);
                case "replace_text":
                    return Guarded(req, WordActions.ReplaceText);
                case "apply_style":
                    return Guarded(req, WordActions.ApplyStyle);
                case "insert_table":
                    return Guarded(req, WordActions.InsertTable);
                case "export_pdf":
                    return Guarded(req, WordActions.ExportPdf);
                default:
                    return Protocol.Fail(req.Id,
                        "Unsupported bridge action: '" + req.Action + "'", "UNSUPPORTED_ACTION");
            }
        }

/// <summary>Active-document guard + invoke — the shared prelude of every action.</summary>
        private Dictionary<string, object> Guarded(
            BridgeRequest req,
            Func<Interop.Application, BridgeRequest, Dictionary<string, object>> handler)
        {
            Interop.Application app;
            try
            {
                app = _getApp();
                if (app.ActiveDocument == null)
                {
                    return Protocol.Fail(req.Id,
                        "No document is open in Word — open or create one first.",
                        "NO_DOCUMENT");
                }
            }
            catch (COMException com)
            {
                // Word throws COMException when no document window exists.
                return Protocol.Fail(req.Id,
                    "No document is open in Word — open or create one first. (" +
                    com.Message + ")", "NO_DOCUMENT");
            }

            try { return handler(app, req); }
            catch (COMException com)
            {
                return Protocol.Fail(req.Id, "Word could not execute " + req.Action + ": " + com.Message, "COM_ERROR");
            }
        }
    }
}
