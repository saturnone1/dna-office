using System;
using System.Collections;
using System.Collections.Generic;
using System.Text.RegularExpressions;
using Excel = Microsoft.Office.Interop.Excel;
using Office = Microsoft.Office.Core;
using PPT = Microsoft.Office.Interop.PowerPoint;

namespace AgentOffice.Bridge.PowerPoint
{
    internal static partial class PowerPointActions
    {
        private static PPT.Slide EditingSlide(PPT.Application app, BridgeRequest req)
        {
            var slides = app.ActivePresentation.Slides;
            return slides[Protocol.Index(req, "slide", slides.Count, CurrentSlideIndex(app))];
        }

        private static PPT.Shape FindShape(PPT.Slide slide, int id)
        {
            foreach (PPT.Shape shape in slide.Shapes)
                if (shape.Id == id) return shape;
            throw new BridgeException("INVALID_PARAMS", "Shape " + id + " is not on the slide. Use read_slide to get current IDs.");
        }

        private static PPT.Shape FindShapeInGroups(PPT.Shapes shapes, int id)
        {
            foreach (PPT.Shape shape in shapes)
            {
                var match = FindInGroup(shape, id);
                if (match != null) return match;
            }
            return null;
        }

        private static PPT.Shape FindInGroup(PPT.Shape shape, int id)
        {
            if (shape.Id == id) return shape;
            if (shape.Type != Office.MsoShapeType.msoGroup) return null;
            var children = shape.GroupItems;
            for (int i = 1; i <= children.Count; i++)
            {
                var match = FindInGroup(children[i], id);
                if (match != null) return match;
            }
            return null;
        }

        private static void DescribeGroupChildren(PPT.Shape shape, System.Text.StringBuilder text, int depth)
        {
            if (shape.Type != Office.MsoShapeType.msoGroup || depth > 12) return;
            for (int i = 1; i <= shape.GroupItems.Count; i++)
            {
                var child = shape.GroupItems[i];
                text.Append(' ', depth * 2 + 2).Append("Group member #").Append(child.Id)
                    .Append(": ").Append(child.Name).Append(" (").Append(child.Type).Append(")");
                var content = ShapeText(child);
                if (!string.IsNullOrEmpty(content)) text.Append(" ").Append(Truncate(content, MaxShapeTextChars));
                text.AppendLine();
                DescribeGroupChildren(child, text, depth + 1);
            }
        }

        internal static Dictionary<string, object> ArrangeShapes(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "align", "distribute", "group", "ungroup");
            var slide = EditingSlide(app, req);
            var ids = Protocol.GetStringList(req.Params, "shapeIds");
            var minimum = operation == "group" ? 2 : operation == "distribute" ? 3 : 1;
            if (ids == null || ids.Count < minimum || (operation == "ungroup" && ids.Count != 1))
                return Protocol.Fail(req.Id, "Provide the required distinct shape IDs from read_slide.", "INVALID_PARAMS");

            var seen = new HashSet<int>();
            for (int i = 0; i < ids.Count; i++)
            {
                if (!int.TryParse(ids[i], out var id) || !seen.Add(id))
                    return Protocol.Fail(req.Id, "Shape IDs must be distinct integers.", "INVALID_PARAMS");
                var shape = FindShape(slide, id);
                if (operation == "group" && shape.Type == Office.MsoShapeType.msoPlaceholder)
                    return Protocol.Fail(req.Id, "PowerPoint placeholders cannot be grouped.", "INVALID_PARAMS");
            }
            // Resolve the IDs to collection positions. Shape names can be duplicated.
            var indexes = new List<object>();
            for (int i = 1; i <= slide.Shapes.Count; i++)
                if (seen.Contains(slide.Shapes[i].Id)) indexes.Add(i);
            var range = slide.Shapes.Range(indexes.ToArray());
            var reference = Protocol.GetBool(req.Params, "relativeToSlide")
                ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
            switch (operation)
            {
                case "align":
                    if (ids.Count < 2 && reference == Office.MsoTriState.msoFalse)
                        return Protocol.Fail(req.Id, "Align at least two shapes, or align one relative to the slide.", "INVALID_PARAMS");
                    range.Align(Protocol.OfficeEnum<Office.MsoAlignCmd>(req, "alignment", "msoAlign"), reference);
                    break;
                case "distribute":
                    range.Distribute(Protocol.OfficeEnum<Office.MsoDistributeCmd>(req, "direction", "msoDistribute"), reference);
                    break;
                case "group":
                    var group = range.Group();
                    return Protocol.Ok(req.Id, "Grouped shapes.",
                        new Dictionary<string, object> { ["shapeId"] = group.Id });
                case "ungroup":
                    if (range[1].Type != Office.MsoShapeType.msoGroup)
                        return Protocol.Fail(req.Id, "Select one grouped shape.", "INVALID_PARAMS");
                    range.Ungroup();
                    break;
            }
            return Protocol.Ok(req.Id, operation + " completed on slide " + slide.SlideIndex + ".");
        }

        internal static Dictionary<string, object> EditPicture(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "crop", "replace");
            var slide = EditingSlide(app, req);
            var shape = FindShape(slide, Protocol.Index(req, "shapeId"));
            if (shape.Type != Office.MsoShapeType.msoPicture)
                return Protocol.Fail(req.Id, "Select a standalone embedded picture.", "UNSUPPORTED_TARGET");
            var picture = shape.PictureFormat;
            if (operation == "crop")
            {
                var left = NonnegativeNumber(req, "cropLeft");
                var right = NonnegativeNumber(req, "cropRight");
                var top = NonnegativeNumber(req, "cropTop");
                var bottom = NonnegativeNumber(req, "cropBottom");
                if (!left.HasValue && !right.HasValue && !top.HasValue && !bottom.HasValue)
                    return Protocol.Fail(req.Id, "Specify at least one crop edge in points.", "INVALID_PARAMS");
                if (left.HasValue) picture.CropLeft = left.Value;
                if (right.HasValue) picture.CropRight = right.Value;
                if (top.HasValue) picture.CropTop = top.Value;
                if (bottom.HasValue) picture.CropBottom = bottom.Value;
                return Protocol.Ok(req.Id, "Cropped the picture.");
            }

            // Inserting a new Shape changes the ID. Do not silently break effects or action links.
            if (slide.TimeLine.MainSequence.Count != 0 || slide.TimeLine.InteractiveSequences.Count != 0 ||
                shape.ActionSettings[PPT.PpMouseActivation.ppMouseClick].Action != PPT.PpActionType.ppActionNone ||
                shape.ActionSettings[PPT.PpMouseActivation.ppMouseOver].Action != PPT.PpActionType.ppActionNone)
                return Protocol.Fail(req.Id, "This replacement requires a slide without animations and a picture without click or hover actions.", "UNSUPPORTED_TARGET");

            return PictureSource.Use(req, path =>
            {
                var zOrder = shape.ZOrderPosition;
                var originalName = shape.Name;
                var replacement = slide.Shapes.AddPicture(path, Office.MsoTriState.msoFalse, Office.MsoTriState.msoTrue,
                    shape.Left, shape.Top, shape.Width, shape.Height);
                try
                {
                    shape.PickUp();
                    replacement.Apply();
                    CopyPictureFormatting(picture, replacement.PictureFormat);
                    replacement.Rotation = shape.Rotation;
                    replacement.LockAspectRatio = shape.LockAspectRatio;
                    replacement.AlternativeText = shape.AlternativeText;
                    replacement.Title = shape.Title;
                    while (replacement.ZOrderPosition > zOrder + 1)
                    {
                        var previous = replacement.ZOrderPosition;
                        replacement.ZOrder(Office.MsoZOrderCmd.msoSendBackward);
                        if (replacement.ZOrderPosition >= previous)
                            throw new BridgeException("COM_ERROR", "Could not preserve the original picture's layer.");
                    }
                    replacement.Name = originalName;
                    shape.Delete();
                }
                catch
                {
                    replacement.Delete();
                    throw;
                }
                return Protocol.Ok(req.Id, "Replaced the picture, retaining its crop framing, supported formatting and layer.",
                    new Dictionary<string, object> { ["shapeId"] = replacement.Id });
            });
        }

        private static void CopyPictureFormatting(PPT.PictureFormat original, PPT.PictureFormat target)
        {
            target.Brightness = original.Brightness;
            target.Contrast = original.Contrast;
            target.ColorType = original.ColorType;
            var source = original.Crop;
            var destination = target.Crop;
            destination.ShapeWidth = source.ShapeWidth;
            destination.ShapeHeight = source.ShapeHeight;
            destination.PictureWidth = source.PictureWidth;
            destination.PictureHeight = source.PictureHeight;
            destination.PictureOffsetX = source.PictureOffsetX;
            destination.PictureOffsetY = source.PictureOffsetY;
        }

        private static float? NonnegativeNumber(BridgeRequest req, string key)
        {
            var value = GetShapeNumber(req, key, false);
            if (value < 0) throw new BridgeException("INVALID_PARAMS", "Use a nonnegative value for " + key + ".");
            return value;
        }

        internal static Dictionary<string, object> EditChartData(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "read", "write");
            var shape = FindShape(EditingSlide(app, req), Protocol.Index(req, "shapeId"));
            if (shape.HasChart != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a chart shape.", "INVALID_PARAMS");
            var chart = shape.Chart;
            var data = chart.ChartData;
            if (data.IsLinked)
                return Protocol.Fail(req.Id, "Linked charts must be edited in their source workbook.", "LINKED_CHART");
            if (app.ActivePresentation.Permission.Enabled)
                return Protocol.Fail(req.Id, "Office rights management is enabled for this presentation.", "RESTRICTED");

            var address = Protocol.Text(req, "range");
            if (!Regex.IsMatch(address, @"^\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}(:\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6})?$"))
                return Protocol.Fail(req.Id, "Use a contiguous A1 address within one chart worksheet.", "INVALID_PARAMS");

            if (operation == "write" && !req.Params.ContainsKey("values"))
                return Protocol.Fail(req.Id, "Provide the values matrix for the chart range.", "INVALID_PARAMS");
            data.Activate();
            var workbook = (Excel.Workbook)data.Workbook;
            var sheet = (Excel.Worksheet)workbook.Worksheets[Protocol.Index(req, "worksheet", workbook.Worksheets.Count, 1)];
            var range = sheet.Range[address];
            var rows = range.Rows.Count;
            var columns = range.Columns.Count;
            if ((long)rows * columns > 1000)
                return Protocol.Fail(req.Id, "Select at most 1,000 chart data cells.", "INVALID_PARAMS");
            if (operation == "read")
            {
                var raw = range.Value2 as Array;
                var result = new List<object>();
                for (int row = 1; row <= rows; row++)
                {
                    var line = new List<object>();
                    for (int column = 1; column <= columns; column++)
                        line.Add(raw == null ? range.Value2 : raw.GetValue(row, column));
                    result.Add(line);
                }
                return Protocol.Ok(req.Id, "Read embedded chart data.",
                    new Dictionary<string, object> { ["worksheet"] = sheet.Name, ["values"] = result });
            }

            if (!(req.Params["values"] is IList matrix) || matrix.Count != rows)
                return Protocol.Fail(req.Id, "The values matrix must match the range dimensions.", "INVALID_PARAMS");
            var values = new object[rows, columns];
            for (int row = 0; row < rows; row++)
            {
                if (!(matrix[row] is IList line) || line.Count != columns)
                    return Protocol.Fail(req.Id, "The values matrix must match the range dimensions.", "INVALID_PARAMS");
                for (int column = 0; column < columns; column++)
                {
                    var value = line[column];
                    if (value is string text) values[row, column] = "'" + text;
                    else if (value == null || value is bool || value is int || value is long ||
                             value is double || value is decimal) values[row, column] = value;
                    else return Protocol.Fail(req.Id, "Chart cells accept only numbers, text, booleans or null.", "INVALID_PARAMS");
                }
            }
            range.Value2 = rows == 1 && columns == 1 ? values[0, 0] : values;
            try { chart.Refresh(); }
            catch (System.Runtime.InteropServices.COMException ex)
            {
                return Protocol.Ok(req.Id, "Embedded values were written; PowerPoint could not refresh the chart display.",
                    new Dictionary<string, object> { ["warning"] = ex.Message });
            }
            return Protocol.Ok(req.Id, "Updated embedded chart data.");
        }

        internal static Dictionary<string, object> EditChart(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "create", "format");
            var slide = EditingSlide(app, req);
            var title = req.Params.ContainsKey("title") ? Protocol.Text(req, "title", true) : null;
            var xTitle = req.Params.ContainsKey("xTitle") ? Protocol.Text(req, "xTitle", true) : null;
            var yTitle = req.Params.ContainsKey("yTitle") ? Protocol.Text(req, "yTitle", true) : null;
            PPT.XlLegendPosition? legendPosition = req.Params.ContainsKey("legendPosition")
                ? Protocol.OfficeEnum<PPT.XlLegendPosition>(req, "legendPosition", "xlLegendPosition")
                : (PPT.XlLegendPosition?)null;
            PPT.Shape shape;
            if (operation == "create")
            {
                var type = Protocol.OfficeEnum<Office.XlChartType>(req, "chartType", "xl");
                var left = GetShapeNumber(req, "left", false);
                var top = GetShapeNumber(req, "top", false);
                var width = GetShapeNumber(req, "width", true);
                var height = GetShapeNumber(req, "height", true);
                var setup = app.ActivePresentation.PageSetup;
                shape = slide.Shapes.AddChart2(-1, type, left ?? setup.SlideWidth * .1f, top ?? setup.SlideHeight * .15f,
                    width ?? setup.SlideWidth * .8f, height ?? setup.SlideHeight * .7f, true);
            }
            else
            {
                shape = FindShape(slide, Protocol.Index(req, "shapeId"));
                if (shape.HasChart != Office.MsoTriState.msoTrue)
                    return Protocol.Fail(req.Id, "Select a chart shape.", "INVALID_PARAMS");
            }
            try
            {
                var chart = shape.Chart;
                var horizontal = xTitle != null ? FindChartAxis(chart, PPT.XlAxisType.xlCategory) : null;
                var vertical = yTitle != null ? FindChartAxis(chart, PPT.XlAxisType.xlValue) : null;
                if (title != null)
                {
                    chart.HasTitle = title.Length != 0;
                    if (chart.HasTitle) chart.ChartTitle.Text = title;
                }
                if (horizontal != null) ApplyChartAxisTitle(horizontal, xTitle);
                if (vertical != null) ApplyChartAxisTitle(vertical, yTitle);
                if (req.Params.ContainsKey("legend")) chart.HasLegend = Protocol.GetBool(req.Params, "legend");
                if (legendPosition.HasValue)
                {
                    chart.HasLegend = true;
                    chart.Legend.Position = legendPosition.Value;
                }
            }
            catch
            {
                if (operation == "create") shape.Delete();
                throw;
            }
            return Protocol.Ok(req.Id, "Saved chart. Use edit_chart_data to set the embedded chart values.",
                new Dictionary<string, object> { ["shapeId"] = shape.Id });
        }

        private static PPT.Axis FindChartAxis(PPT.Chart chart, PPT.XlAxisType type)
        {
            try
            {
                var axis = chart.Axes(type, PPT.XlAxisGroup.xlPrimary) as PPT.Axis;
                if (axis != null) return axis;
            }
            catch (System.Runtime.InteropServices.COMException) { }
            throw new BridgeException("INVALID_PARAMS", "This chart has no primary " + type + " axis.");
        }

        private static void ApplyChartAxisTitle(PPT.Axis axis, string title)
        {
            axis.HasTitle = title.Length != 0;
            if (axis.HasTitle) axis.AxisTitle.Text = title;
        }

        internal static Dictionary<string, object> EditSlideTable(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "insert", "delete", "merge");
            var shape = FindShape(EditingSlide(app, req), Protocol.Index(req, "shapeId"));
            if (shape.HasTable != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a PowerPoint table shape.", "INVALID_PARAMS");
            var table = shape.Table;
            if (operation == "merge")
            {
                var row = Protocol.Index(req, "row", table.Rows.Count);
                var column = Protocol.Index(req, "column", table.Columns.Count);
                var endRow = Protocol.Index(req, "endRow", table.Rows.Count);
                var endColumn = Protocol.Index(req, "endColumn", table.Columns.Count);
                if (endRow < row || endColumn < column || (row == endRow && column == endColumn))
                    return Protocol.Fail(req.Id, "Provide a rectangular range of at least two cells.", "INVALID_PARAMS");
                table.Cell(row, column).Merge(table.Cell(endRow, endColumn));
            }
            else
            {
                var axis = Protocol.Choice(req, "axis", "rows", "columns");
                var add = operation == "insert";
                var count = axis == "rows" ? table.Rows.Count : table.Columns.Count;
                var index = Protocol.Index(req, "index", add ? count + 1 : count);
                if (!add && count == 1)
                    return Protocol.Fail(req.Id, "Deleting the final row or column would remove the table.", "DATA_LOSS");
                if (axis == "rows")
                {
                    if (add) { if (index == count + 1) table.Rows.Add(); else table.Rows.Add(index); }
                    else table.Rows[index].Delete();
                }
                else
                {
                    if (add) { if (index == count + 1) table.Columns.Add(); else table.Columns.Add(index); }
                    else table.Columns[index].Delete();
                }
            }
            return Protocol.Ok(req.Id, "Updated the PowerPoint table structure.");
        }

        internal static Dictionary<string, object> FormatShapeParagraphs(PPT.Application app, BridgeRequest req)
        {
            var slide = EditingSlide(app, req);
            var shape = FindShapeInGroups(slide.Shapes, Protocol.Index(req, "shapeId"));
            if (shape == null || shape.HasTextFrame != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a shape with a text frame.", "INVALID_PARAMS");
            var text = shape.TextFrame.TextRange;
            var first = Protocol.Index(req, "first", text.Paragraphs().Count, 1);
            var last = Protocol.Index(req, "last", text.Paragraphs().Count, first);
            if (last < first) return Protocol.Fail(req.Id, "Paragraphs must be in ascending order.", "INVALID_PARAMS");
            var paragraph = text.Paragraphs(first, last - first + 1).ParagraphFormat;
            PPT.PpParagraphAlignment? alignment = req.Params.ContainsKey("alignment")
                ? Protocol.OfficeEnum<PPT.PpParagraphAlignment>(req, "alignment", "ppAlign") : (PPT.PpParagraphAlignment?)null;
            var bullet = req.Params.ContainsKey("bullet") ? Protocol.Choice(req, "bullet", "none", "bullet", "number") : null;
            if (!alignment.HasValue && bullet == null)
                return Protocol.Fail(req.Id, "Provide alignment or bullet formatting.", "INVALID_PARAMS");
            if (alignment.HasValue) paragraph.Alignment = alignment.Value;
            if (bullet == "none") paragraph.Bullet.Visible = Office.MsoTriState.msoFalse;
            else if (bullet != null)
            {
                paragraph.Bullet.Visible = Office.MsoTriState.msoTrue;
                paragraph.Bullet.Type = bullet == "number" ? PPT.PpBulletType.ppBulletNumbered : PPT.PpBulletType.ppBulletUnnumbered;
            }
            return Protocol.Ok(req.Id, "Updated the shape's paragraph formatting.");
        }

        internal static Dictionary<string, object> EditMasterLayout(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "read", "add", "rename", "delete", "edit_placeholder", "restore_placeholder");
            var presentation = app.ActivePresentation;
            var designs = presentation.Designs;
            var master = designs[Protocol.Index(req, "design", designs.Count)].SlideMaster;
            var layouts = master.CustomLayouts;
            if (operation == "list")
            {
                var items = new List<object>();
                for (int i = 1; i <= layouts.Count; i++)
                    items.Add(new Dictionary<string, object> { ["index"] = i, ["name"] = layouts[i].Name });
                return Protocol.Ok(req.Id, "Listed master layouts.", new Dictionary<string, object> { ["layouts"] = items });
            }
            if (operation == "add")
            {
                var name = Protocol.Text(req, "name");
                var layout = layouts.Add(Protocol.Index(req, "layout", layouts.Count + 1, layouts.Count + 1));
                try { layout.Name = name; }
                catch { layout.Delete(); throw; }
                return Protocol.Ok(req.Id, "Added master layout.", new Dictionary<string, object> { ["layout"] = layout.Index });
            }
            var target = layouts[Protocol.Index(req, "layout", layouts.Count)];
            if (operation == "read")
            {
                var items = new List<object>();
                foreach (PPT.Shape shape in target.Shapes)
                    if (shape.Type == Office.MsoShapeType.msoPlaceholder)
                        items.Add(new Dictionary<string, object> { ["shapeId"] = shape.Id, ["name"] = shape.Name,
                            ["placeholderType"] = shape.PlaceholderFormat.Type.ToString(), ["left"] = shape.Left,
                            ["top"] = shape.Top, ["width"] = shape.Width, ["height"] = shape.Height });
                return Protocol.Ok(req.Id, "Read layout placeholders.", new Dictionary<string, object> { ["placeholders"] = items });
            }
            if (operation == "rename") target.Name = Protocol.Text(req, "name");
            else if (operation == "delete")
            {
                foreach (PPT.Slide slide in presentation.Slides)
                    if (DocumentTarget.SameObject(slide.CustomLayout, target))
                        return Protocol.Fail(req.Id, "Move slides using this layout to another layout before deleting it.", "LAYOUT_IN_USE");
                target.Delete();
            }
            else
            {
                var left = GetShapeNumber(req, "left", false);
                var top = GetShapeNumber(req, "top", false);
                var width = GetShapeNumber(req, "width", true);
                var height = GetShapeNumber(req, "height", true);
                if (operation == "restore_placeholder")
                    target.Shapes.AddPlaceholder(Protocol.OfficeEnum<PPT.PpPlaceholderType>(req, "placeholderType", "ppPlaceholder"),
                        left ?? -1, top ?? -1, width ?? -1, height ?? -1);
                else
                {
                    var shape = FindShapeInGroups(target.Shapes, Protocol.Index(req, "shapeId"));
                    if (shape == null || shape.Type != Office.MsoShapeType.msoPlaceholder)
                        return Protocol.Fail(req.Id, "Select a placeholder ID from the layout.", "INVALID_PARAMS");
                    if (Protocol.GetBool(req.Params, "remove")) shape.Delete();
                    else
                    {
                        if (left.HasValue) shape.Left = left.Value;
                        if (top.HasValue) shape.Top = top.Value;
                        if (width.HasValue) shape.Width = width.Value;
                        if (height.HasValue) shape.Height = height.Value;
                    }
                }
            }
            return Protocol.Ok(req.Id, "Updated master layout.");
        }

        internal static Dictionary<string, object> SetSlideLayout(PPT.Application app, BridgeRequest req)
        {
            var slide = EditingSlide(app, req);
            var designs = app.ActivePresentation.Designs;
            var design = designs[Protocol.Index(req, "design", designs.Count)];
            var layouts = design.SlideMaster.CustomLayouts;
            var layout = layouts[Protocol.Index(req, "layout", layouts.Count)];
            slide.CustomLayout = layout;
            return Protocol.Ok(req.Id, "Applied layout " + layout.Name + " to slide " + slide.SlideIndex + ".");
        }

        internal static Dictionary<string, object> EditSlideSections(PPT.Application app, BridgeRequest req)
        {
            var deck = app.ActivePresentation;
            var sections = deck.SectionProperties;
            var operation = Protocol.Choice(req, "operation", "list", "add", "rename", "move", "delete");
            if (operation == "list")
            {
                var items = new List<object>();
                for (int i = 1; i <= sections.Count; i++)
                    items.Add(new Dictionary<string, object>
                    {
                        ["index"] = i, ["name"] = sections.Name(i), ["firstSlide"] = sections.FirstSlide(i),
                        ["slideCount"] = sections.SlidesCount(i)
                    });
                return Protocol.Ok(req.Id, "Listed slide sections.", new Dictionary<string, object> { ["sections"] = items });
            }
            if (operation == "add")
            {
                var index = Protocol.Index(req, "beforeSlide", deck.Slides.Count);
                var created = sections.AddBeforeSlide(index, Protocol.Text(req, "name"));
                return Protocol.Ok(req.Id, "Added section " + created + ".", new Dictionary<string, object> { ["index"] = created });
            }
            var section = Protocol.Index(req, "section", sections.Count);
            if (operation == "rename") sections.Rename(section, Protocol.Text(req, "name"));
            else if (operation == "move")
            {
                var to = Protocol.Index(req, "destination", sections.Count);
                if (section != to) sections.Move(section, to);
            }
            else sections.Delete(section, false);
            return Protocol.Ok(req.Id, "Updated slide sections. Section deletion keeps the slides.");
        }

        private sealed class DeckTextMatch
        {
            internal PPT.TextRange Range;
            internal string Text;
            internal string Shape;
            internal int Slide;
            internal System.Text.RegularExpressions.MatchCollection Matches;
        }

        internal static Dictionary<string, object> FindReplaceDeck(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "find", "replace");
            var needle = Protocol.Text(req, "find");
            var replacement = operation == "replace" ? Protocol.Text(req, "replace", true) : null;
            var deck = app.ActivePresentation;
            var first = Protocol.Index(req, "firstSlide", deck.Slides.Count, 1);
            var last = Protocol.Index(req, "lastSlide", deck.Slides.Count, deck.Slides.Count);
            if (last < first) return Protocol.Fail(req.Id, "Last slide precedes first slide.", "INVALID_PARAMS");
            var pattern = System.Text.RegularExpressions.Regex.Escape(needle);
            if (Protocol.GetBool(req.Params, "wholeWord")) pattern = @"(?<![\p{L}\p{N}_])" + pattern + @"(?![\p{L}\p{N}_])";
            var options = System.Text.RegularExpressions.RegexOptions.CultureInvariant;
            if (!Protocol.GetBool(req.Params, "matchCase")) options |= System.Text.RegularExpressions.RegexOptions.IgnoreCase;
            var matcher = new System.Text.RegularExpressions.Regex(pattern, options);
            var edits = new List<DeckTextMatch>();
            for (int i = first; i <= last; i++)
            {
                var slide = deck.Slides[i];
                foreach (PPT.Shape shape in slide.Shapes) CollectDeckText(shape, i, matcher, edits);
                if (Protocol.GetBool(req.Params, "notes"))
                    foreach (PPT.Shape shape in slide.NotesPage.Shapes)
                        if (shape.Type == Office.MsoShapeType.msoPlaceholder &&
                            shape.PlaceholderFormat.Type == PPT.PpPlaceholderType.ppPlaceholderBody)
                            CollectDeckText(shape, i, matcher, edits);
            }

            var items = new List<object>();
            var total = 0;
            foreach (var edit in edits)
            {
                total += edit.Matches.Count;
                if (items.Count < 100)
                    items.Add(new Dictionary<string, object>
                    { ["slide"] = edit.Slide, ["shape"] = edit.Shape, ["matches"] = edit.Matches.Count,
                      ["preview"] = Truncate(edit.Text, 150) });
            }
            if (operation == "replace")
            {
                if (total > 5000)
                    return Protocol.Fail(req.Id, "Use a smaller slide range to replace at most 5,000 matches.", "RANGE_TOO_LARGE");
                var applied = 0;
                try
                {
                    foreach (var edit in edits)
                        for (int i = edit.Matches.Count - 1; i >= 0; i--)
                        {
                            var match = edit.Matches[i];
                            edit.Range.Characters(match.Index + 1, match.Length).Text = replacement;
                            applied++;
                        }
                }
                catch (System.Runtime.InteropServices.COMException) when (applied > 0)
                {
                    return Protocol.Fail(req.Id, "PowerPoint stopped after replacing " + applied +
                        " matches. Inspect the slides before retrying.", "PARTIAL_EDIT");
                }
            }
            return Protocol.Ok(req.Id, CountSummary(operation, total),
                new Dictionary<string, object> { ["count"] = total, ["matches"] = items });
        }

        private static string CountSummary(string operation, int count)
        {
            return (operation == "replace" ? "Replaced " : "Found ") + count + " text matches.";
        }

        private static void CollectDeckText(PPT.Shape shape, int slide,
            System.Text.RegularExpressions.Regex matcher, List<DeckTextMatch> edits)
        {
            if (shape.Type == Office.MsoShapeType.msoGroup)
            {
                for (int i = 1; i <= shape.GroupItems.Count; i++) CollectDeckText(shape.GroupItems[i], slide, matcher, edits);
            }
            else if (shape.HasTable == Office.MsoTriState.msoTrue)
            {
                var table = shape.Table;
                // PowerPoint returns the same COM object for all coordinates of a merged cell.
                // Cell shapes do not implement the normal Shape.Id and Shape.Name properties.
                var seen = new Dictionary<IntPtr, PPT.Shape>();
                for (int row = 1; row <= table.Rows.Count; row++)
                    for (int column = 1; column <= table.Columns.Count; column++)
                    {
                        var cell = table.Cell(row, column).Shape;
                        var identity = System.Runtime.InteropServices.Marshal.GetIUnknownForObject(cell);
                        try
                        {
                            if (seen.ContainsKey(identity)) continue;
                            seen.Add(identity, cell);
                        }
                        finally
                        {
                            System.Runtime.InteropServices.Marshal.Release(identity);
                        }
                        CollectTextFrame(cell, shape.Name + " [" + row + "," + column + "]", slide, matcher, edits);
                    }
            }
            else if (shape.HasTextFrame == Office.MsoTriState.msoTrue)
                CollectTextFrame(shape, shape.Name, slide, matcher, edits);
        }

        private static void CollectTextFrame(PPT.Shape shape, string label, int slide,
            System.Text.RegularExpressions.Regex matcher, List<DeckTextMatch> edits)
        {
            if (shape.TextFrame.HasText == Office.MsoTriState.msoTrue)
            {
                var range = shape.TextFrame.TextRange;
                var text = range.Text ?? "";
                var matches = matcher.Matches(text);
                if (matches.Count != 0)
                    edits.Add(new DeckTextMatch { Range = range, Text = text, Matches = matches, Shape = label, Slide = slide });
            }
        }

        internal static Dictionary<string, object> EditSlidePlayback(PPT.Application app, BridgeRequest req)
        {
            var shape = FindShape(EditingSlide(app, req), Protocol.Index(req, "shapeId"));
            if (shape.Type != Office.MsoShapeType.msoMedia)
                return Protocol.Fail(req.Id, "Select an audio or video shape.", "INVALID_PARAMS");
            var settings = shape.AnimationSettings.PlaySettings;
            var operation = Protocol.Choice(req, "operation", "read", "format");
            if (operation == "format")
            {
                if (req.Params.ContainsKey("autoPlay")) settings.PlayOnEntry = Tri(req, "autoPlay");
                if (req.Params.ContainsKey("loop")) settings.LoopUntilStopped = Tri(req, "loop");
                if (req.Params.ContainsKey("hideWhenStopped")) settings.HideWhileNotPlaying = Tri(req, "hideWhenStopped");
                if (req.Params.ContainsKey("rewind")) settings.RewindMovie = Tri(req, "rewind");
            }
            return Protocol.Ok(req.Id, operation == "read" ? "Read media playback settings." : "Updated media playback settings.",
                new Dictionary<string, object> { ["autoPlay"] = settings.PlayOnEntry == Office.MsoTriState.msoTrue,
                    ["loop"] = settings.LoopUntilStopped == Office.MsoTriState.msoTrue,
                    ["hideWhenStopped"] = settings.HideWhileNotPlaying == Office.MsoTriState.msoTrue,
                    ["rewind"] = settings.RewindMovie == Office.MsoTriState.msoTrue });
        }

        internal static Dictionary<string, object> EditClosedCaptions(PPT.Application app, BridgeRequest req)
        {
            var slide = EditingSlide(app, req);
            var shape = FindShape(slide, Protocol.Index(req, "shapeId"));
            if (shape.Type != Office.MsoShapeType.msoMedia)
                return Protocol.Fail(req.Id, "Select an audio or video shape.", "INVALID_PARAMS");
            var action = Protocol.Choice(req, "operation", "insert", "remove_all");
            var window = app.ActiveWindow;
            if (window == null || window.ViewType != PPT.PpViewType.ppViewNormal)
                return Protocol.Fail(req.Id, "Use PowerPoint Normal view to edit captions.", "UNSUPPORTED_VIEW");
            window.View.GotoSlide(slide.SlideIndex);
            shape.Select(Office.MsoTriState.msoTrue);
            var control = action == "insert" ? "InsertClosedCaption" : "RemoveClosedCaption";
            // Microsoft's published video/audio Ribbon command IDs.
            bool enabled;
            try { enabled = app.CommandBars.GetEnabledMso(control); }
            catch (System.Runtime.InteropServices.COMException) { enabled = false; }
            if (!enabled)
                return Protocol.Fail(req.Id, "The PowerPoint caption command is unavailable for this media or Office build.", "UNSUPPORTED_CAPTIONS");
            app.CommandBars.ExecuteMso(control);
            return Protocol.Ok(req.Id, action == "insert"
                ? "Invoked PowerPoint's caption file dialog. Only the native dialog can confirm which file was inserted."
                : "Invoked PowerPoint's Remove All Captions command.");
        }

        private static Office.MsoTriState Tri(BridgeRequest req, string key)
        {
            return Protocol.GetBool(req.Params, key) ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
        }

        internal static Dictionary<string, object> EditShapeAction(PPT.Application app, BridgeRequest req)
        {
            var presentation = app.ActivePresentation;
            var slide = EditingSlide(app, req);
            var shape = FindShapeInGroups(slide.Shapes, Protocol.Index(req, "shapeId"));
            if (shape == null) return Protocol.Fail(req.Id, "Select a known shape ID.", "INVALID_PARAMS");
            var trigger = Protocol.Choice(req, "trigger", "click", "hover");
            var settings = shape.ActionSettings[trigger == "click" ? PPT.PpMouseActivation.ppMouseClick : PPT.PpMouseActivation.ppMouseOver];
            var action = Protocol.Choice(req, "action", "none", "link", "slide", "next", "previous", "first", "last");
            var actions = new Dictionary<string, PPT.PpActionType>
            {
                ["none"] = PPT.PpActionType.ppActionNone, ["link"] = PPT.PpActionType.ppActionHyperlink,
                ["slide"] = PPT.PpActionType.ppActionHyperlink, ["next"] = PPT.PpActionType.ppActionNextSlide,
                ["previous"] = PPT.PpActionType.ppActionPreviousSlide, ["first"] = PPT.PpActionType.ppActionFirstSlide,
                ["last"] = PPT.PpActionType.ppActionLastSlide
            };
            var address = "";
            var subAddress = "";
            if (action == "link")
            {
                address = Protocol.Text(req, "address");
                if (!Uri.TryCreate(address, UriKind.Absolute, out var link) ||
                    (link.Scheme != "https" && link.Scheme != "http" && link.Scheme != "mailto"))
                    return Protocol.Fail(req.Id, "Use an http, https or mailto link.", "INVALID_PARAMS");
            }
            if (action == "slide")
            {
                var target = presentation.Slides[Protocol.Index(req, "targetSlide", presentation.Slides.Count)];
                subAddress = target.SlideID + "," + target.SlideIndex + "," + target.Name.Replace(",", " ");
            }
            settings.Action = actions[action];
            if (action == "link" || action == "slide")
            {
                settings.Hyperlink.Address = address;
                settings.Hyperlink.SubAddress = subAddress;
            }
            return Protocol.Ok(req.Id, "Updated shape action.");
        }

        internal static Dictionary<string, object> EditSmartArt(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "layouts", "create", "read", "set_text", "add_node", "delete_node");
            if (operation == "layouts")
            {
                var layouts = app.SmartArtLayouts;
                var start = Protocol.Index(req, "layout", Math.Max(1, layouts.Count), 1);
                var items = new List<object>();
                for (int i = start; i <= Math.Min(layouts.Count, start + 49); i++)
                    items.Add(new Dictionary<string, object> { ["layout"] = i, ["name"] = layouts[i].Name });
                return Protocol.Ok(req.Id, "Listed SmartArt layouts.", new Dictionary<string, object> { ["layouts"] = items, ["total"] = layouts.Count });
            }
            var slide = EditingSlide(app, req);
            if (operation == "create")
            {
                var layouts = app.SmartArtLayouts;
                var index = Protocol.Index(req, "layout", layouts.Count);
                var setup = app.ActivePresentation.PageSetup;
                var shape = slide.Shapes.AddSmartArt(layouts[index], setup.SlideWidth * .1f, setup.SlideHeight * .1f,
                    setup.SlideWidth * .8f, setup.SlideHeight * .8f);
                return Protocol.Ok(req.Id, "Inserted SmartArt.", new Dictionary<string, object> { ["shapeId"] = shape.Id });
            }
            var target = FindShapeInGroups(slide.Shapes, Protocol.Index(req, "shapeId"));
            if (target == null || target.HasSmartArt != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a SmartArt shape.", "INVALID_PARAMS");
            var nodes = target.SmartArt.AllNodes;
            if (operation == "read")
            {
                var items = new List<object>();
                for (int i = 1; i <= Math.Min(100, nodes.Count); i++)
                    items.Add(new Dictionary<string, object> { ["node"] = i, ["text"] = Truncate(nodes[i].TextFrame2.TextRange.Text ?? "", 300) });
                return Protocol.Ok(req.Id, "Read SmartArt nodes.", new Dictionary<string, object> { ["nodes"] = items });
            }
            var node = nodes[Protocol.Index(req, "node", nodes.Count)];
            if (operation == "delete_node") node.Delete();
            else
            {
                var text = Protocol.Text(req, "text", true);
                if (operation == "add_node")
                {
                    var position = Protocol.Choice(req, "position", "child", "after");
                    node = node.AddNode(position == "child" ? Office.MsoSmartArtNodePosition.msoSmartArtNodeBelow :
                        Office.MsoSmartArtNodePosition.msoSmartArtNodeAfter);
                }
                node.TextFrame2.TextRange.Text = text;
            }
            return Protocol.Ok(req.Id, "Updated SmartArt. Read the new node indices before another edit.");
        }

        internal static Dictionary<string, object> EditSlideMedia(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "insert", "trim", "delete");
            var slide = EditingSlide(app, req);
            if (operation == "insert")
            {
                var path = Protocol.Text(req, "path");
                if (!System.IO.File.Exists(path) || !new HashSet<string>(StringComparer.OrdinalIgnoreCase)
                    { ".mp4", ".m4v", ".mov", ".wmv", ".mp3", ".wav", ".m4a", ".wma" }.Contains(System.IO.Path.GetExtension(path)))
                    return Protocol.Fail(req.Id, "Provide an existing audio or video file supported by PowerPoint.", "INVALID_PARAMS");
                var left = GetShapeNumber(req, "left", false);
                var top = GetShapeNumber(req, "top", false);
                var width = GetShapeNumber(req, "width", true);
                var height = GetShapeNumber(req, "height", true);
                var media = slide.Shapes.AddMediaObject2(System.IO.Path.GetFullPath(path), Office.MsoTriState.msoFalse,
                    Office.MsoTriState.msoTrue, left ?? -1, top ?? -1, width ?? -1, height ?? -1);
                return Protocol.Ok(req.Id, "Embedded media.", new Dictionary<string, object> { ["shapeId"] = media.Id });
            }
            var shape = FindShape(slide, Protocol.Index(req, "shapeId"));
            if (shape.Type != Office.MsoShapeType.msoMedia)
                return Protocol.Fail(req.Id, "Select an audio or video shape.", "INVALID_PARAMS");
            if (operation == "delete") shape.Delete();
            else
            {
                var media = shape.MediaFormat;
                var duration = media.Length;
                var rawStart = req.Params.ContainsKey("startMs") ? Protocol.GetDouble(req.Params, "startMs") : media.StartPoint;
                if (!rawStart.HasValue || rawStart.Value < 0 || rawStart.Value >= duration || rawStart.Value != Math.Truncate(rawStart.Value))
                    return Protocol.Fail(req.Id, "Provide an integer trim start in milliseconds within the clip.", "INVALID_PARAMS");
                var start = (int)rawStart.Value;
                var end = Protocol.Index(req, "endMs", duration, media.EndPoint);
                if (start >= end) return Protocol.Fail(req.Id, "Trim start must precede the end.", "INVALID_PARAMS");
                if (start >= media.EndPoint)
                {
                    media.EndPoint = end;
                    media.StartPoint = start;
                }
                else
                {
                    media.StartPoint = start;
                    media.EndPoint = end;
                }
            }
            return Protocol.Ok(req.Id, "Updated slide media.");
        }

        internal static Dictionary<string, object> ImportSlides(PPT.Application app, BridgeRequest req)
        {
            var path = Protocol.Text(req, "path");
            var extension = System.IO.Path.GetExtension(path);
            if (!System.IO.File.Exists(path) || !string.Equals(extension, ".pptx", StringComparison.OrdinalIgnoreCase))
                return Protocol.Fail(req.Id, "Specify an existing .pptx presentation.", "INVALID_PARAMS");
            var slides = app.ActivePresentation.Slides;
            var index = req.Params.ContainsKey("afterSlide") ? Protocol.GetDouble(req.Params, "afterSlide") : slides.Count;
            if (!index.HasValue || index.Value != Math.Truncate(index.Value) || index.Value < 0 || index.Value > slides.Count)
                return Protocol.Fail(req.Id, "afterSlide must be between 0 and the slide count.", "INVALID_PARAMS");
            var after = (int)index.Value;
            var start = Protocol.Index(req, "start");
            var end = Protocol.Index(req, "end", int.MaxValue, start);
            if (end < start) return Protocol.Fail(req.Id, "Slide range must be in ascending order.", "INVALID_PARAMS");
            var count = slides.InsertFromFile(System.IO.Path.GetFullPath(path), after, start, end);
            return Protocol.Ok(req.Id, "Imported " + count + " slide(s).", new Dictionary<string, object> { ["count"] = count });
        }

        internal static Dictionary<string, object> FormatSlideTable(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "split", "width", "border");
            var shape = FindShape(EditingSlide(app, req), Protocol.Index(req, "shapeId"));
            if (shape.HasTable != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a table shape.", "INVALID_PARAMS");
            var table = shape.Table;
            var column = Protocol.Index(req, "column", table.Columns.Count);
            if (operation == "width")
            {
                var width = GetShapeNumber(req, "width", true);
                if (!width.HasValue) return Protocol.Fail(req.Id, "Provide column width in points.", "INVALID_PARAMS");
                table.Columns[column].Width = width.Value;
            }
            else
            {
                var row = Protocol.Index(req, "row", table.Rows.Count);
                var cell = table.Cell(row, column);
                if (operation == "split")
                {
                    var rows = Protocol.Index(req, "rows", 20, 1);
                    var columns = Protocol.Index(req, "columns", 20, 1);
                    if (rows == 1 && columns == 1)
                        return Protocol.Fail(req.Id, "Specify at least two cells in the split.", "INVALID_PARAMS");
                    cell.Split(rows, columns);
                }
                else
                {
                    var edge = Protocol.OfficeEnum<PPT.PpBorderType>(req, "edge", "ppBorder");
                    var color = Protocol.GetColor(req.Params, "color");
                    var weight = GetShapeNumber(req, "weight", true);
                    var border = cell.Borders[edge];
                    if (req.Params.ContainsKey("visible")) border.Visible = Protocol.GetBool(req.Params, "visible")
                        ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
                    if (color.HasValue) border.ForeColor.RGB = color.Value;
                    if (weight.HasValue) border.Weight = weight.Value;
                }
            }
            return Protocol.Ok(req.Id, "Updated the slide table.");
        }

        internal static Dictionary<string, object> FormatSlideChart(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "series", "axis", "labels");
            var shape = FindShape(EditingSlide(app, req), Protocol.Index(req, "shapeId"));
            if (shape.HasChart != Office.MsoTriState.msoTrue)
                return Protocol.Fail(req.Id, "Select a chart shape.", "INVALID_PARAMS");
            var chart = shape.Chart;
            if (operation == "series" || operation == "labels")
            {
                dynamic series = chart.SeriesCollection();
                var target = (PPT.Series)series.Item(Protocol.Index(req, "series", (int)series.Count));
                if (operation == "labels")
                {
                    var visible = !req.Params.ContainsKey("visible") || Protocol.GetBool(req.Params, "visible");
                    var format = req.Params.ContainsKey("numberFormat") ? Protocol.Text(req, "numberFormat") : null;
                    target.HasDataLabels = visible;
                    if (visible)
                    {
                        var labels = (PPT.DataLabels)target.DataLabels();
                        if (req.Params.ContainsKey("showValue")) labels.ShowValue = Protocol.GetBool(req.Params, "showValue");
                        if (req.Params.ContainsKey("showCategory")) labels.ShowCategoryName = Protocol.GetBool(req.Params, "showCategory");
                        if (req.Params.ContainsKey("showSeries")) labels.ShowSeriesName = Protocol.GetBool(req.Params, "showSeries");
                        if (format != null) labels.NumberFormat = format;
                    }
                    return Protocol.Ok(req.Id, "Updated series data labels.");
                }
                var fill = Protocol.GetColor(req.Params, "fill");
                var line = Protocol.GetColor(req.Params, "line");
                var width = GetShapeNumber(req, "weight", true);
                if (fill.HasValue) { target.Format.Fill.Solid(); target.Format.Fill.ForeColor.RGB = fill.Value; }
                if (line.HasValue) target.Format.Line.ForeColor.RGB = line.Value;
                if (width.HasValue) target.Format.Line.Weight = width.Value;
            }
            else
            {
                var kind = Protocol.Choice(req, "axis", "category", "value");
                var axis = FindChartAxis(chart, kind == "value" ? PPT.XlAxisType.xlValue : PPT.XlAxisType.xlCategory);
                var minimum = GetShapeNumber(req, "min", false);
                var maximum = GetShapeNumber(req, "max", false);
                var unit = GetShapeNumber(req, "majorUnit", true);
                var format = req.Params.ContainsKey("numberFormat") ? Protocol.Text(req, "numberFormat") : null;
                if (kind == "category" && (minimum.HasValue || maximum.HasValue || unit.HasValue))
                    return Protocol.Fail(req.Id, "Numeric limits and unit are supported on the value axis.", "INVALID_PARAMS");
                if ((minimum.HasValue || maximum.HasValue) &&
                    (minimum ?? axis.MinimumScale) >= (maximum ?? axis.MaximumScale))
                    return Protocol.Fail(req.Id, "Minimum scale must be below maximum scale.", "INVALID_PARAMS");
                if (minimum.HasValue && maximum.HasValue && minimum >= axis.MaximumScale)
                    axis.MaximumScale = maximum.Value;
                if (minimum.HasValue) axis.MinimumScale = minimum.Value;
                if (maximum.HasValue) axis.MaximumScale = maximum.Value;
                if (unit.HasValue) axis.MajorUnit = unit.Value;
                if (format != null) axis.TickLabels.NumberFormat = format;
                if (req.Params.ContainsKey("majorGridlines")) axis.HasMajorGridlines = Protocol.GetBool(req.Params, "majorGridlines");
                if (req.Params.ContainsKey("minorGridlines")) axis.HasMinorGridlines = Protocol.GetBool(req.Params, "minorGridlines");
            }
            return Protocol.Ok(req.Id, "Updated chart formatting.");
        }

        internal static Dictionary<string, object> EditAnimation(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "remove");
            var slide = EditingSlide(app, req);
            var sequence = slide.TimeLine.MainSequence;
            if (operation == "list")
            {
                var effects = new List<object>();
                for (int i = 1; i <= sequence.Count; i++)
                {
                    var effect = sequence[i];
                    effects.Add(new Dictionary<string, object>
                    {
                        ["index"] = i, ["shapeId"] = effect.Shape.Id, ["effect"] = effect.EffectType.ToString(),
                        ["trigger"] = effect.Timing.TriggerType.ToString(), ["seconds"] = effect.Timing.Duration
                    });
                }
                return Protocol.Ok(req.Id, "Read the main animation sequence.",
                    new Dictionary<string, object> { ["effects"] = effects });
            }
            if (operation == "remove")
            {
                sequence[Protocol.Index(req, "index", sequence.Count)].Delete();
                return Protocol.Ok(req.Id, "Removed the selected animation.");
            }

            PPT.MsoAnimTriggerType? trigger = req.Params.ContainsKey("trigger")
                ? Protocol.OfficeEnum<PPT.MsoAnimTriggerType>(req, "trigger", "msoAnimTrigger")
                : (PPT.MsoAnimTriggerType?)null;
            if (trigger.HasValue && trigger != PPT.MsoAnimTriggerType.msoAnimTriggerOnPageClick &&
                trigger != PPT.MsoAnimTriggerType.msoAnimTriggerWithPrevious &&
                trigger != PPT.MsoAnimTriggerType.msoAnimTriggerAfterPrevious)
                return Protocol.Fail(req.Id, "Use an on-click, with-previous or after-previous trigger.", "INVALID_PARAMS");
            var seconds = GetShapeNumber(req, "seconds", true);
            if (seconds > 60)
                return Protocol.Fail(req.Id, "Duration must be no more than 60 seconds.", "INVALID_PARAMS");
            var delay = NonnegativeNumber(req, "delaySeconds");
            if (delay > 60)
                return Protocol.Fail(req.Id, "Delay must be no more than 60 seconds.", "INVALID_PARAMS");
            if (operation == "update")
            {
                var existing = sequence[Protocol.Index(req, "index", sequence.Count)];
                if (!seconds.HasValue && !delay.HasValue && !trigger.HasValue)
                    return Protocol.Fail(req.Id, "Provide seconds, delaySeconds or trigger.", "INVALID_PARAMS");
                SetEffectTiming(existing, seconds, delay, trigger);
                return Protocol.Ok(req.Id, "Updated the selected animation timing.");
            }
            var shape = FindShape(slide, Protocol.Index(req, "shapeId"));
            var animation = Protocol.OfficeEnum<PPT.MsoAnimEffect>(req, "effect", "msoAnimEffect");
            var added = sequence.AddEffect(shape, animation, PPT.MsoAnimateByLevel.msoAnimateLevelNone,
                trigger ?? PPT.MsoAnimTriggerType.msoAnimTriggerOnPageClick);
            try { SetEffectTiming(added, seconds, delay, null); }
            catch { added.Delete(); throw; }
            return Protocol.Ok(req.Id, "Added the shape animation.");
        }

        private static void SetEffectTiming(PPT.Effect effect, float? seconds, float? delay, PPT.MsoAnimTriggerType? trigger)
        {
            if (trigger.HasValue) effect.Timing.TriggerType = trigger.Value;
            if (seconds.HasValue) effect.Timing.Duration = seconds.Value;
            if (delay.HasValue) effect.Timing.TriggerDelayTime = delay.Value;
        }

        internal static Dictionary<string, object> EditTransition(PPT.Application app, BridgeRequest req)
        {
            var effect = Protocol.OfficeEnum<PPT.PpEntryEffect>(req, "effect", "ppEffect");
            var advance = GetShapeNumber(req, "advanceSeconds", false);
            if (advance < 0 || advance > 86400)
                return Protocol.Fail(req.Id, "Advance time must be between 0 and 86400 seconds.", "INVALID_PARAMS");
            var transition = EditingSlide(app, req).SlideShowTransition;
            transition.EntryEffect = effect;
            if (advance.HasValue)
            {
                transition.AdvanceTime = advance.Value;
                transition.AdvanceOnTime = Office.MsoTriState.msoTrue;
            }
            if (req.Params.ContainsKey("advanceOnClick"))
                transition.AdvanceOnClick = Protocol.GetBool(req.Params, "advanceOnClick")
                    ? Office.MsoTriState.msoTrue : Office.MsoTriState.msoFalse;
            return Protocol.Ok(req.Id, "Set the slide transition to " + effect + ".");
        }

        internal static Dictionary<string, object> EditSlideMaster(PPT.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "edit");
            var designs = app.ActivePresentation.Designs;
            if (operation == "list")
            {
                var items = new List<object>();
                for (int i = 1; i <= designs.Count; i++)
                    items.Add(new Dictionary<string, object> { ["design"] = i, ["name"] = designs[i].Name });
                return Protocol.Ok(req.Id, "Listed slide master designs.", new Dictionary<string, object> { ["designs"] = items });
            }
            var master = designs[Protocol.Index(req, "design", designs.Count)].SlideMaster;
            var background = Protocol.GetColor(req.Params, "background");
            var titleColor = Protocol.GetColor(req.Params, "titleColor");
            var titleSize = GetShapeNumber(req, "titleSize", true);
            var bodyColor = Protocol.GetColor(req.Params, "bodyColor");
            var bodySize = GetShapeNumber(req, "bodySize", true);
            if (!background.HasValue && !titleColor.HasValue && !titleSize.HasValue &&
                !bodyColor.HasValue && !bodySize.HasValue)
                return Protocol.Fail(req.Id, "Specify a master background or title/body font property.", "INVALID_PARAMS");
            if (titleColor.HasValue || titleSize.HasValue)
            {
                var font = master.TextStyles[PPT.PpTextStyleType.ppTitleStyle].Levels[1].Font;
                if (titleColor.HasValue) font.Color.RGB = titleColor.Value;
                if (titleSize.HasValue) font.Size = titleSize.Value;
            }
            if (bodyColor.HasValue || bodySize.HasValue)
            {
                var font = master.TextStyles[PPT.PpTextStyleType.ppBodyStyle].Levels[1].Font;
                if (bodyColor.HasValue) font.Color.RGB = bodyColor.Value;
                if (bodySize.HasValue) font.Size = bodySize.Value;
            }
            if (background.HasValue) SetSolidFill(master.Background.Fill, background.Value);
            return Protocol.Ok(req.Id, "Updated the selected master. Slides inheriting its styles may change.");
        }
    }
}
