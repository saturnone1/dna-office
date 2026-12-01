using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Threading.Tasks;
using Interop = Microsoft.Office.Interop.PowerPoint;

namespace AgentOffice.Bridge.PowerPoint
{
/// <summary>PowerPoint counterpart of : dispatches the Fase 10 toolset against the live PowerPoint COM object model.</summary>
    internal sealed class PowerPointActionRouter
    {
        private static readonly TimeSpan ActionTimeout = TimeSpan.FromSeconds(60);

        private readonly ExcelSynchronizer _sync;
        private readonly Func<Interop.Application> _getApp;

        public PowerPointActionRouter(ExcelSynchronizer sync, Func<Interop.Application> getApp)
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
                    "set_slide_layout", "edit_slide_sections", "find_replace_deck",
                    "edit_slide_playback", "edit_closed_captions",
                    "edit_shape_action", "edit_smartart", "edit_slide_media",
                    "import_slides", "format_slide_table", "format_slide_chart",
                    "edit_chart", "edit_slide_table", "format_shape_paragraphs",
                    "edit_master_layout",
                    "arrange_shapes", "edit_picture", "edit_chart_data",
                    "edit_animation", "edit_transition", "edit_slide_master",
                    "capture_slide", "edit_shape", "set_slide_background", "move_slide",
                    "read_presentation_snapshot", "read_slide",
                    "add_slide", "duplicate_slide", "delete_slide",
                    "set_slide_text", "insert_textbox", "insert_shape",
                    "insert_table", "insert_picture", "list_themes",
                    "apply_theme", "set_speaker_notes", "export_pdf",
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
                    if (Agent.ToolPolicy.ChangesDocument(req.Action, req.Params)) _getApp().StartNewUndoEntry();
                    return Dispatch(req);
                }, ActionTimeout, req.CancellationToken).ConfigureAwait(false);
            }
            catch (BridgeException bex)
            {
                return Protocol.Fail(req.Id, bex.Message, bex.Code);
            }
            catch (Exception ex)
            {
                Log.Error("PowerPointActionRouter: unexpected failure for action '" + req.Action + "'", ex);
                return Protocol.Fail(req.Id, "Bridge internal error: " + ex.Message, "INTERNAL");
            }
        }

        // ------------------------------------------------------------------
        // Dispatch (runs on PowerPoint's UI thread)
        // ------------------------------------------------------------------

        private Dictionary<string, object> Dispatch(BridgeRequest req)
        {
            switch (req.Action)
            {
                case "set_slide_layout":
                    return Guarded(req, PowerPointActions.SetSlideLayout);
                case "edit_slide_sections":
                    return Guarded(req, PowerPointActions.EditSlideSections);
                case "find_replace_deck":
                    return Guarded(req, PowerPointActions.FindReplaceDeck);
                case "edit_slide_playback":
                    return Guarded(req, PowerPointActions.EditSlidePlayback);
                case "edit_closed_captions":
                    return Guarded(req, PowerPointActions.EditClosedCaptions);
                case "edit_shape_action":
                    return Guarded(req, PowerPointActions.EditShapeAction);
                case "edit_smartart":
                    return Guarded(req, PowerPointActions.EditSmartArt);
                case "edit_slide_media":
                    return Guarded(req, PowerPointActions.EditSlideMedia);
                case "import_slides":
                    return Guarded(req, PowerPointActions.ImportSlides);
                case "format_slide_table":
                    return Guarded(req, PowerPointActions.FormatSlideTable);
                case "format_slide_chart":
                    return Guarded(req, PowerPointActions.FormatSlideChart);
                case "edit_chart":
                    return Guarded(req, PowerPointActions.EditChart);
                case "edit_slide_table":
                    return Guarded(req, PowerPointActions.EditSlideTable);
                case "format_shape_paragraphs":
                    return Guarded(req, PowerPointActions.FormatShapeParagraphs);
                case "edit_master_layout":
                    return Guarded(req, PowerPointActions.EditMasterLayout);
                case "arrange_shapes":
                    return Guarded(req, PowerPointActions.ArrangeShapes);
                case "edit_picture":
                    return Guarded(req, PowerPointActions.EditPicture);
                case "edit_chart_data":
                    return Guarded(req, PowerPointActions.EditChartData);
                case "edit_animation":
                    return Guarded(req, PowerPointActions.EditAnimation);
                case "edit_transition":
                    return Guarded(req, PowerPointActions.EditTransition);
                case "edit_slide_master":
                    return Guarded(req, PowerPointActions.EditSlideMaster);
                case "capture_slide":
                    return Guarded(req, PowerPointActions.CaptureSlide);
                case "move_slide":
                    return Guarded(req, PowerPointActions.MoveSlide);
                case "edit_shape":
                    return Guarded(req, PowerPointActions.EditShape);
                case "set_slide_background":
                    return Guarded(req, PowerPointActions.SetSlideBackground);
                case "read_presentation_snapshot":
                    return Guarded(req, PowerPointActions.ReadPresentationSnapshot);
                case "read_slide":
                    return Guarded(req, PowerPointActions.ReadSlide);
                case "add_slide":
                    return Guarded(req, PowerPointActions.AddSlide);
                case "duplicate_slide":
                    return Guarded(req, PowerPointActions.DuplicateSlide);
                case "delete_slide":
                    return Guarded(req, PowerPointActions.DeleteSlide);
                case "set_slide_text":
                    return Guarded(req, PowerPointActions.SetSlideText);
                case "insert_textbox":
                    return Guarded(req, PowerPointActions.InsertTextbox);
                case "insert_shape":
                    return Guarded(req, PowerPointActions.InsertShape);
                case "insert_table":
                    return Guarded(req, PowerPointActions.InsertTable);
                case "insert_picture":
                    return Guarded(req, PowerPointActions.InsertPicture);
                case "list_themes":
                    return Guarded(req, PowerPointActions.ListThemes);
                case "apply_theme":
                    return Guarded(req, PowerPointActions.ApplyTheme);
                case "set_speaker_notes":
                    return Guarded(req, PowerPointActions.SetSpeakerNotes);
                case "export_pdf":
                    return Guarded(req, PowerPointActions.ExportPdf);
                default:
                    return Protocol.Fail(req.Id,
                        "Unsupported bridge action: '" + req.Action + "'", "UNSUPPORTED_ACTION");
            }
        }

/// <summary>Active-presentation guard + invoke — the shared prelude of every action.</summary>
        private Dictionary<string, object> Guarded(
            BridgeRequest req,
            Func<Interop.Application, BridgeRequest, Dictionary<string, object>> handler)
        {
            Interop.Application app;
            try
            {
                app = _getApp();
                if (app.Presentations.Count == 0 || app.ActivePresentation == null)
                {
                    return Protocol.Fail(req.Id,
                        "No presentation is open in PowerPoint — open or create one first.",
                        "NO_PRESENTATION");
                }
            }
            catch (COMException com)
            {
                // PowerPoint throws COMException when no presentation window exists.
                return Protocol.Fail(req.Id,
                    "No presentation is open in PowerPoint — open or create one first. (" +
                    com.Message + ")", "NO_PRESENTATION");
            }

            try { return handler(app, req); }
            catch (COMException com)
            {
                return Protocol.Fail(req.Id, "PowerPoint could not execute " + req.Action + ": " + com.Message, "COM_ERROR");
            }
        }
    }
}
