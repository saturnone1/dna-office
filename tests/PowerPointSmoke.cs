// Compile together with the product's PowerPoint actions and protocol. This
// creates only disposable presentations. It never opens an existing document.
using System;
using System.Collections;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using AgentOffice.Bridge;
using AgentOffice.Bridge.PowerPoint;
using Ppt = Microsoft.Office.Interop.PowerPoint;
using Office = Microsoft.Office.Core;

namespace AgentOffice.Taskpane
{
    internal static class HostSettings { internal static string ExportDirectory { get { return null; } } }
}

internal static class PowerPointSmoke
{
    [ComImport, Guid("00000016-0000-0000-C000-000000000046"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    interface IOleMessageFilter
    {
        [PreserveSig] int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info);
        [PreserveSig] int RetryRejectedCall(IntPtr callee, int tick, int rejectType);
        [PreserveSig] int MessagePending(IntPtr callee, int tick, int pendingType);
    }
    sealed class MessageFilter : IOleMessageFilter
    {
        public int HandleInComingCall(int type, IntPtr caller, int tick, IntPtr info) { return 0; }
        public int RetryRejectedCall(IntPtr callee, int tick, int rejectType) { return tick < 5000 && (rejectType == 1 || rejectType == 2) ? 100 : -1; }
        public int MessagePending(IntPtr callee, int tick, int pendingType) { return 2; }
    }
    [DllImport("ole32.dll")] static extern int CoRegisterMessageFilter(IOleMessageFilter filter, out IOleMessageFilter previous);
    static int passed;
    static void Check(bool ok, string name)
    {
        if (!ok) throw new Exception("FAIL " + name);
        Console.WriteLine("PASS " + name); passed++;
    }
    static BridgeRequest Request(params object[] pairs)
    {
        var req = new BridgeRequest { Id = "compatibility-smoke" };
        for (int i = 0; i < pairs.Length; i += 2) req.Params[(string)pairs[i]] = pairs[i + 1];
        return req;
    }
    static void Result(Dictionary<string, object> result, string name)
    {
        Check((string)result["status"] == "success", name + ": " + result["summary"]);
    }
    [STAThread]
    static int Main(string[] args)
    {
        Ppt.Application app = null;
        Ppt.Presentation first = null, second = null;
        bool ownProcess = System.Diagnostics.Process.GetProcessesByName("POWERPNT").Length == 0;
        var output = Path.GetFullPath(args.Length == 0 ? "powerpoint-smoke-output" : args[0]);
        Directory.CreateDirectory(output);
        IOleMessageFilter previous;
        var filter = new MessageFilter();
        CoRegisterMessageFilter(filter, out previous);
        try
        {
            app = new Ppt.Application();
            first = app.Presentations.Add(Office.MsoTriState.msoTrue);
            Console.WriteLine("PowerPoint COM version: " + app.Version + "; test process: " + (IntPtr.Size * 8) + " bit");
            app.StartNewUndoEntry();
            Result(PowerPointActions.AddSlide(app, Request("title", "호환성 점검", "body", "한글 본문\n둘째 줄")), "add_slide");
            Result(PowerPointActions.ReadPresentationSnapshot(app, Request()), "snapshot");
            Result(PowerPointActions.ReadSlide(app, Request("slide", 1)), "read_slide");
            Result(PowerPointActions.SetSlideText(app, Request("slide", 1, "title", "수정된 제목", "body", "수정된 본문")), "set_slide_text");
            Check(first.Slides[1].Shapes.Title.TextFrame.TextRange.Text == "수정된 제목", "Korean title roundtrip");
            Result(PowerPointActions.InsertTextbox(app, Request("slide", 1, "text", "한글 텍스트 상자")), "insert_textbox");
            Result(PowerPointActions.InsertShape(app, Request("slide", 1, "shape", "rectangle")), "insert_shape");
            Result(PowerPointActions.InsertTable(app, Request("slide", 1, "rows", 2, "cols", 2,
                "data", new ArrayList { new ArrayList { "항목", "값" }, new ArrayList { "테스트", 42 } })), "insert_table");
            Result(PowerPointActions.SetSpeakerNotes(app, Request("slide", 1, "notes", "발표자 노트 테스트")), "set_speaker_notes");
            var picture = Path.Combine(output, "smoke-image.png");
            using (var bitmap = new System.Drawing.Bitmap(16, 16)) bitmap.Save(picture, System.Drawing.Imaging.ImageFormat.Png);
            Result(PowerPointActions.InsertPicture(app, Request("slide", 1, "path", picture)), "insert_picture");
            Result(PowerPointActions.ListThemes(app, Request()), "list_themes");
            var themeDirs = new[] {
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "root", "Document Themes 16"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFiles), "Microsoft Office", "Document Themes 16"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "root", "Document Themes 16"),
                Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ProgramFilesX86), "Microsoft Office", "Document Themes 16") };
            foreach (var themeDir in themeDirs)
            {
                if (!Directory.Exists(themeDir)) continue;
                var themes = Directory.GetFiles(themeDir, "*.thmx");
                if (themes.Length == 0) continue;
                Result(PowerPointActions.ApplyTheme(app, Request("path", themes[0])), "apply_theme");
                break;
            }
            Result(PowerPointActions.DuplicateSlide(app, Request("slide", 1)), "duplicate_slide");
            Result(PowerPointActions.DeleteSlide(app, Request("slide", 2)), "delete_slide");
            Check(first.Slides.Count == 1, "slide count after duplicate/delete");
            Result(PowerPointActions.ExportPdf(app, Request("path", Path.Combine(output, "smoke.pdf"))), "export_pdf");
            first.SaveAs(Path.Combine(output, "smoke.pptx"), Ppt.PpSaveAsFileType.ppSaveAsOpenXMLPresentation, Office.MsoTriState.msoFalse);
            var target = new DocumentTarget(first.Name, () => DocumentTarget.SameObject(first, app.ActivePresentation));
            target.Validate();
            second = app.Presentations.Add(Office.MsoTriState.msoTrue);
            try { target.Validate(); Check(false, "different presentation refused"); }
            catch (BridgeException ex) { Check(ex.Code == "DOCUMENT_CHANGED", "different presentation refused"); }
            Check(second.Slides.Count == 0, "other presentation unchanged");
            Console.WriteLine(passed + " PowerPoint checks passed");
            return 0;
        }
        catch (Exception ex) { Console.Error.WriteLine(ex); return 1; }
        finally
        {
            try { if (second != null) { second.Saved = Office.MsoTriState.msoTrue; second.Close(); Marshal.ReleaseComObject(second); } } catch (Exception ex) { Console.Error.WriteLine("Test deck cleanup: " + ex.Message); }
            try { if (first != null) { first.Saved = Office.MsoTriState.msoTrue; first.Close(); Marshal.ReleaseComObject(first); } } catch (Exception ex) { Console.Error.WriteLine("Test deck cleanup: " + ex.Message); }
            try { if (app != null) { if (ownProcess) app.Quit(); Marshal.ReleaseComObject(app); } } catch (Exception ex) { Console.Error.WriteLine("Test process cleanup: " + ex.Message); }
            IOleMessageFilter ignored;
            CoRegisterMessageFilter(previous, out ignored);
            GC.KeepAlive(filter);
        }
    }
}
