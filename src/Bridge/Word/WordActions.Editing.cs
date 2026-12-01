using System;
using System.Collections.Generic;
using Interop = Microsoft.Office.Interop.Word;

namespace AgentOffice.Bridge.Word
{
    internal static partial class WordActions
    {
        internal static Dictionary<string, object> EditTableStructure(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "insert", "delete", "merge");
            var tables = app.ActiveDocument.Tables;
            var table = tables[Protocol.Index(req, "table", tables.Count)];
            if (operation == "merge")
            {
                if (!table.Uniform)
                    return Protocol.Fail(req.Id, "Use an unmerged, uniform table for a rectangular merge.", "UNSUPPORTED_TABLE");
                var row = Protocol.Index(req, "row", table.Rows.Count);
                var column = Protocol.Index(req, "column", table.Columns.Count);
                var endRow = Protocol.Index(req, "endRow", table.Rows.Count);
                var endColumn = Protocol.Index(req, "endColumn", table.Columns.Count);
                if (endRow < row || endColumn < column || (endRow == row && endColumn == column))
                    return Protocol.Fail(req.Id, "Select at least two cells in a top-left to bottom-right range.", "INVALID_PARAMS");
                table.Cell(row, column).Merge(table.Cell(endRow, endColumn));
                return Protocol.Ok(req.Id, "Merged the specified Word table cells.");
            }

            var axis = Protocol.Choice(req, "axis", "rows", "columns");
            var insert = operation == "insert";
            if (axis == "rows")
            {
                var rows = table.Rows;
                var count = rows.Count;
                var index = Protocol.Index(req, "index", insert ? count + 1 : count);
                if (insert) rows.Add(index <= count ? (object)rows[index] : Type.Missing);
                else if (count > 1) rows[index].Delete();
                else return Protocol.Fail(req.Id, "Deleting the final row would remove the entire table.", "DATA_LOSS");
            }
            else
            {
                var columns = table.Columns;
                var count = columns.Count;
                var index = Protocol.Index(req, "index", insert ? count + 1 : count);
                if (insert) columns.Add(index <= count ? (object)columns[index] : Type.Missing);
                else if (count > 1) columns[index].Delete();
                else return Protocol.Fail(req.Id, "Deleting the final column would remove the entire table.", "DATA_LOSS");
            }
            return Protocol.Ok(req.Id, operation + " Word table " + axis);
        }

        internal static Dictionary<string, object> EditList(Interop.Application app, BridgeRequest req)
        {
            var kind = Protocol.Choice(req, "kind", "bullets", "numbering", "remove", "multilevel", "restart");
            var range = ResolveFormattingRange(app, req, out var target);
            switch (kind)
            {
                case "bullets": range.ListFormat.ApplyBulletDefault(Interop.WdDefaultListBehavior.wdWord10ListBehavior); break;
                case "numbering": range.ListFormat.ApplyNumberDefault(Interop.WdDefaultListBehavior.wdWord10ListBehavior); break;
                case "remove": range.ListFormat.RemoveNumbers(); break;
                case "multilevel":
                case "restart":
                    var gallery = app.ListGalleries[kind == "multilevel" ?
                        Interop.WdListGalleryType.wdOutlineNumberGallery : Interop.WdListGalleryType.wdNumberGallery];
                    var level = Protocol.Index(req, "level", 9, 1);
                    var template = kind == "restart" ? range.ListFormat.ListTemplate : null;
                    if (template == null) template = gallery.ListTemplates[1];
                    range.ListFormat.ApplyListTemplateWithLevel(template, ContinuePreviousList: false,
                        ApplyTo: Interop.WdListApplyTo.wdListApplyToSelection,
                        DefaultListBehavior: Interop.WdDefaultListBehavior.wdWord10ListBehavior, ApplyLevel: level);
                    break;
            }
            return Protocol.Ok(req.Id, "Updated list formatting in " + target);
        }

        internal static Dictionary<string, object> EditHeaderFooter(Interop.Application app, BridgeRequest req)
        {
            var area = Protocol.Choice(req, "area", "header", "footer");
            var variant = Protocol.Choice(req, "variant", "primary", "first", "even");
            var operation = Protocol.Choice(req, "operation", "read", "enable", "replace_text", "add_page_number");
            var sections = app.ActiveDocument.Sections;
            var sectionIndex = Protocol.Index(req, "section", sections.Count);
            var section = sections[sectionIndex];
            var index = variant == "first" ? Interop.WdHeaderFooterIndex.wdHeaderFooterFirstPage :
                variant == "even" ? Interop.WdHeaderFooterIndex.wdHeaderFooterEvenPages : Interop.WdHeaderFooterIndex.wdHeaderFooterPrimary;
            var story = (area == "header" ? section.Headers : section.Footers)[index];
            if (operation == "enable")
            {
                if (variant == "first") section.PageSetup.DifferentFirstPageHeaderFooter = -1;
                if (variant == "even") section.PageSetup.OddAndEvenPagesHeaderFooter = -1;
                return Protocol.Ok(req.Id, "Enabled the " + variant + " header/footer variant.");
            }
            if (!story.Exists)
                return Protocol.Fail(req.Id, "This header/footer variant is disabled in the selected section.", "UNSUPPORTED_TARGET");
            if (operation == "read")
                return Protocol.Ok(req.Id, "Read section " + sectionIndex + " " + variant + " " + area,
                    new Dictionary<string, object> { ["text"] = story.Range.Text, ["linkedToPrevious"] = story.LinkToPrevious });

            var replacement = operation == "replace_text" ? Protocol.Text(req, "text", true) : null;
            var alignment = req.Params.ContainsKey("alignment")
                ? Protocol.OfficeEnum<Interop.WdPageNumberAlignment>(req, "alignment", "wdAlignPageNumber")
                : Interop.WdPageNumberAlignment.wdAlignPageNumberRight;
            if (operation == "add_page_number" && story.PageNumbers.Count > 0)
                return Protocol.Fail(req.Id, "The selected header or footer already has a page number.", "INVALID_PARAMS");
            if (sectionIndex > 1 && story.LinkToPrevious)
            {
                if (!Protocol.GetBool(req.Params, "unlink"))
                    return Protocol.Fail(req.Id, "The header/footer is linked to the previous section. Set unlink to edit this section independently.", "LINKED_SECTION");
                story.LinkToPrevious = false;
            }

            if (operation == "replace_text")
            {
                var range = story.Range;
                range.End--;
                range.Text = NormalizeNewlines(replacement);
            }
            else story.PageNumbers.Add(alignment, true);
            return Protocol.Ok(req.Id, "Updated the " + variant + " " + area + " in section " + sectionIndex + ".");
        }

        internal static Dictionary<string, object> AddComment(Interop.Application app, BridgeRequest req)
        {
            var text = Protocol.Text(req, "text");
            var range = ResolveFormattingRange(app, req, out var target);
            if (range.Start == range.End)
                return Protocol.Fail(req.Id, "Select text or provide a paragraph range for the comment.", "INVALID_PARAMS");
            app.ActiveDocument.Comments.Add(range, text);
            return Protocol.Ok(req.Id, "Added a comment to " + target + ".");
        }

        internal static Dictionary<string, object> ManageComments(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "reply", "resolve", "reopen", "delete");
            var comments = app.ActiveDocument.Comments;
            if (operation == "list")
            {
                var items = new List<object>();
                var start = Protocol.Index(req, "start", Math.Max(1, comments.Count), 1);
                for (int i = start; i <= Math.Min(comments.Count, start + 39); i++)
                {
                    var entry = comments[i];
                    items.Add(new Dictionary<string, object>
                    {
                        ["index"] = i, ["author"] = entry.Author, ["text"] = Truncate(entry.Range.Text ?? "", 450),
                        ["resolved"] = entry.Done, ["replies"] = entry.Replies.Count
                    });
                }
                return Protocol.Ok(req.Id, "Listed document comments.",
                    new Dictionary<string, object> { ["total"] = comments.Count, ["comments"] = items });
            }
            var target = comments[Protocol.Index(req, "index", comments.Count)];
            if (operation == "reply") target.Replies.Add(target.Scope, Protocol.Text(req, "text"));
            else if (operation == "delete") target.Delete();
            else target.Done = operation == "resolve";
            return Protocol.Ok(req.Id, operation + " completed for the selected comment.");
        }

        internal static Dictionary<string, object> FormatTableStructure(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "split", "width", "borders");
            var tables = app.ActiveDocument.Tables;
            var table = tables[Protocol.Index(req, "table", tables.Count)];
            if (operation == "split")
            {
                var row = Protocol.Index(req, "row");
                var column = Protocol.Index(req, "column");
                var rows = Protocol.Index(req, "rows", 20, 1);
                var columns = Protocol.Index(req, "columns", 20, 1);
                if (rows == 1 && columns == 1)
                    return Protocol.Fail(req.Id, "Specify at least two cells in the split.", "INVALID_PARAMS");
                table.Cell(row, column).Split(rows, columns);
            }
            else if (operation == "width")
            {
                var width = Protocol.GetDouble(req.Params, "width");
                if (!width.HasValue || double.IsNaN(width.Value) || width <= 0 || width > 1584)
                    return Protocol.Fail(req.Id, "Width must be greater than 0 and at most 1584 points.", "INVALID_PARAMS");
                table.Columns[Protocol.Index(req, "column", table.Columns.Count)].SetWidth(
                    (float)width.Value, Interop.WdRulerStyle.wdAdjustNone);
            }
            else
            {
                var style = Protocol.OfficeEnum<Interop.WdLineStyle>(req, "style", "wdLineStyle");
                var color = Protocol.GetColor(req.Params, "color");
                var edge = Protocol.Choice(req, "edge", "outer", "inner", "all");
                var borders = table.Borders;
                if (edge != "inner")
                {
                    borders.OutsideLineStyle = style;
                    if (color.HasValue) borders.OutsideColor = (Interop.WdColor)color.Value;
                }
                if (edge != "outer")
                {
                    borders.InsideLineStyle = style;
                    if (color.HasValue) borders.InsideColor = (Interop.WdColor)color.Value;
                }
            }
            return Protocol.Ok(req.Id, "Updated Word table formatting.");
        }

        internal static Dictionary<string, object> EditReference(Interop.Application app, BridgeRequest req)
        {
            var doc = app.ActiveDocument;
            var kind = Protocol.Choice(req, "kind", "toc", "caption", "footnote");
            var operation = Protocol.Choice(req, "operation", "add", "read", "update", "delete");
            if (kind == "toc")
            {
                var items = doc.TablesOfContents;
                if (operation == "read")
                {
                    var result = new List<object>();
                    for (int i = 1; i <= items.Count; i++)
                        result.Add(new Dictionary<string, object> { ["index"] = i, ["text"] = Truncate(items[i].Range.Text ?? "", 1500) });
                    return Protocol.Ok(req.Id, "Listed tables of contents.", new Dictionary<string, object> { ["items"] = result });
                }
                if (operation == "add")
                {
                    var first = Protocol.Index(req, "firstLevel", 9, 1);
                    var last = Protocol.Index(req, "lastLevel", 9, 3);
                    if (first > last) return Protocol.Fail(req.Id, "Heading levels must be in ascending order.", "INVALID_PARAMS");
                    var insertion = ReferenceRange(app, req);
                    items.Add(insertion, UseHeadingStyles: true, UpperHeadingLevel: first, LowerHeadingLevel: last);
                }
                else
                {
                    var target = items[Protocol.Index(req, "index", items.Count)];
                    if (operation == "update") target.Update();
                    else target.Delete();
                }
            }
            else if (kind == "footnote")
            {
                var items = doc.Footnotes;
                if (operation == "read")
                {
                    var notes = new List<object>();
                    var start = Protocol.Index(req, "start", Math.Max(1, items.Count), 1);
                    for (int i = start; i <= Math.Min(items.Count, start + 39); i++)
                        notes.Add(new Dictionary<string, object> { ["index"] = i, ["text"] = Truncate(items[i].Range.Text ?? "", 450) });
                    return Protocol.Ok(req.Id, "Listed footnotes.", new Dictionary<string, object> { ["items"] = notes });
                }
                if (operation == "add")
                {
                    var text = Protocol.Text(req, "text");
                    items.Add(ReferenceRange(app, req), Text: NormalizeNewlines(text));
                }
                else
                {
                    var target = items[Protocol.Index(req, "index", items.Count)];
                    if (operation == "update") target.Range.Text = NormalizeNewlines(Protocol.Text(req, "text", true));
                    else target.Delete();
                }
            }
            else
            {
                var paragraph = Protocol.Index(req, "startParagraph", doc.Paragraphs.Count);
                var range = doc.Paragraphs[paragraph].Range;
                if (operation == "add")
                {
                    var label = Protocol.OfficeEnum<Interop.WdCaptionLabelID>(req, "label", "wdCaption");
                    var text = NormalizeNewlines(Protocol.Text(req, "text", true));
                    range.InsertCaption(Label: label, Title: text,
                        Position: Protocol.GetBool(req.Params, "above") ? Interop.WdCaptionPosition.wdCaptionPositionAbove :
                            Interop.WdCaptionPosition.wdCaptionPositionBelow);
                }
                else
                {
                    var style = range.get_Style() as Interop.Style;
                    if (style == null || style.NameLocal != doc.Styles[Interop.WdBuiltinStyle.wdStyleCaption].NameLocal)
                        return Protocol.Fail(req.Id, "The specified paragraph is not a Word caption.", "INVALID_PARAMS");
                    if (operation == "read")
                        return Protocol.Ok(req.Id, "Read caption.",
                            new Dictionary<string, object> { ["text"] = range.Text });
                    if (operation == "delete") range.Delete();
                    else
                    {
                        var text = NormalizeNewlines(Protocol.Text(req, "text", true));
                        if (range.Fields.Count > 0)
                            range.Start = Math.Min(range.End - 1, range.Fields[range.Fields.Count].Result.End + 1);
                        range.End--;
                        range.Text = text;
                    }
                }
            }
            return Protocol.Ok(req.Id, operation + " completed for " + kind + ".");
        }

        private static Interop.Range ReferenceRange(Interop.Application app, BridgeRequest req)
        {
            var range = ResolveFormattingRange(app, req, out _);
            range.Collapse(Interop.WdCollapseDirection.wdCollapseStart);
            return range;
        }

        internal static Dictionary<string, object> EditWordStyle(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "add", "update");
            var styles = app.ActiveDocument.Styles;
            if (operation == "list")
            {
                var values = new List<object>();
                var start = Protocol.Index(req, "start", Math.Max(1, styles.Count), 1);
                for (int i = start; i <= Math.Min(styles.Count, start + 99); i++)
                    values.Add(new Dictionary<string, object> { ["name"] = styles[i].NameLocal,
                        ["builtIn"] = styles[i].BuiltIn, ["type"] = styles[i].Type.ToString() });
                return Protocol.Ok(req.Id, "Listed Word styles.", new Dictionary<string, object> { ["styles"] = values });
            }

            var name = Protocol.Text(req, "name");
            var fontName = req.Params.ContainsKey("fontName") ? Protocol.Text(req, "fontName") : null;
            var color = Protocol.GetColor(req.Params, "fontColor");
            var size = Margin(req, "fontSize");
            if (size.HasValue && size < 1) return Protocol.Fail(req.Id, "Font size must be positive.", "INVALID_PARAMS");
            Interop.WdParagraphAlignment? alignment = req.Params.ContainsKey("alignment")
                ? Protocol.OfficeEnum<Interop.WdParagraphAlignment>(req, "alignment", "wdAlignParagraph") : (Interop.WdParagraphAlignment?)null;
            Interop.Style existing = null;
            foreach (Interop.Style candidate in styles)
                if (string.Equals(candidate.NameLocal, name, StringComparison.OrdinalIgnoreCase)) { existing = candidate; break; }
            if (operation == "add" && existing != null || operation == "update" && existing == null)
                return Protocol.Fail(req.Id, "The style name already exists or was not found for this operation.", "NAME_CONFLICT");
            if (existing != null && existing.BuiltIn)
                return Protocol.Fail(req.Id, "This tool edits custom styles only.", "UNSUPPORTED_TARGET");

            var paragraph = existing == null
                ? !req.Params.ContainsKey("type") || Protocol.Choice(req, "type", "paragraph", "character") == "paragraph"
                : existing.Type == Interop.WdStyleType.wdStyleTypeParagraph;
            if (alignment.HasValue && !paragraph)
                return Protocol.Fail(req.Id, "Alignment applies to paragraph styles.", "INVALID_PARAMS");
            var style = existing ?? styles.Add(name, paragraph
                ? Interop.WdStyleType.wdStyleTypeParagraph : Interop.WdStyleType.wdStyleTypeCharacter);
            try
            {
                if (fontName != null) { style.Font.Name = fontName; style.Font.NameFarEast = fontName; }
                if (size.HasValue) style.Font.Size = size.Value;
                if (color.HasValue) style.Font.Color = (Interop.WdColor)color.Value;
                if (req.Params.ContainsKey("bold")) style.Font.Bold = Protocol.GetBool(req.Params, "bold") ? -1 : 0;
                if (alignment.HasValue) style.ParagraphFormat.Alignment = alignment.Value;
            }
            catch
            {
                if (existing == null) style.Delete();
                throw;
            }
            return Protocol.Ok(req.Id, "Saved custom style " + name + ".");
        }

        internal static Dictionary<string, object> EditWordPicture(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "format");
            var scope = Protocol.Choice(req, "scope", "inline", "floating");
            var doc = app.ActiveDocument;
            if (operation == "list")
            {
                var items = new List<object>();
                if (scope == "inline")
                {
                    for (int i = 1; i <= Math.Min(100, doc.InlineShapes.Count); i++)
                    {
                        var item = doc.InlineShapes[i];
                        if (IsInlinePicture(item)) items.Add(new Dictionary<string, object>
                        { ["index"] = i, ["altText"] = item.AlternativeText, ["width"] = item.Width, ["height"] = item.Height });
                    }
                }
                else
                {
                    for (int i = 1; i <= Math.Min(100, doc.Shapes.Count); i++)
                    {
                        var item = doc.Shapes[i];
                        if (IsFloatingPicture(item)) items.Add(new Dictionary<string, object>
                        { ["index"] = i, ["name"] = item.Name, ["width"] = item.Width, ["height"] = item.Height });
                    }
                }
                return Protocol.Ok(req.Id, "Listed document pictures.", new Dictionary<string, object> { ["pictures"] = items });
            }

            var width = Margin(req, "width");
            var height = Margin(req, "height");
            if (width == 0 || height == 0)
                return Protocol.Fail(req.Id, "Width and height must be positive.", "INVALID_PARAMS");
            var crops = new[] { Margin(req, "cropLeft"), Margin(req, "cropTop"), Margin(req, "cropRight"), Margin(req, "cropBottom") };
            var left = Margin(req, "left");
            var top = Margin(req, "top");
            Interop.WdWrapType? wrap = req.Params.ContainsKey("wrap")
                ? Protocol.OfficeEnum<Interop.WdWrapType>(req, "wrap", "wdWrap") : (Interop.WdWrapType?)null;
            if (scope == "inline")
            {
                if (left.HasValue || top.HasValue || wrap.HasValue)
                    return Protocol.Fail(req.Id, "Position and wrapping apply to floating pictures.", "INVALID_PARAMS");
                var picture = doc.InlineShapes[Protocol.Index(req, "index", doc.InlineShapes.Count)];
                if (!IsInlinePicture(picture)) return Protocol.Fail(req.Id, "Select an inline picture.", "INVALID_PARAMS");
                CropPicture(picture.PictureFormat, crops);
                if (width.HasValue) picture.Width = width.Value;
                if (height.HasValue) picture.Height = height.Value;
            }
            else
            {
                var picture = doc.Shapes[Protocol.Index(req, "index", doc.Shapes.Count)];
                if (!IsFloatingPicture(picture)) return Protocol.Fail(req.Id, "Select a floating picture.", "INVALID_PARAMS");
                CropPicture(picture.PictureFormat, crops);
                if (width.HasValue) picture.Width = width.Value;
                if (height.HasValue) picture.Height = height.Value;
                if (left.HasValue) picture.Left = left.Value;
                if (top.HasValue) picture.Top = top.Value;
                if (wrap.HasValue) picture.WrapFormat.Type = wrap.Value;
            }
            return Protocol.Ok(req.Id, "Updated document picture.");
        }

        private static bool IsInlinePicture(Interop.InlineShape item)
        {
            return item.Type == Interop.WdInlineShapeType.wdInlineShapePicture ||
                   item.Type == Interop.WdInlineShapeType.wdInlineShapeLinkedPicture;
        }

        private static bool IsFloatingPicture(Interop.Shape item)
        {
            return item.Type == Microsoft.Office.Core.MsoShapeType.msoPicture ||
                   item.Type == Microsoft.Office.Core.MsoShapeType.msoLinkedPicture;
        }

        private static void CropPicture(Interop.PictureFormat format, float?[] crops)
        {
            if (crops[0].HasValue) format.CropLeft = crops[0].Value;
            if (crops[1].HasValue) format.CropTop = crops[1].Value;
            if (crops[2].HasValue) format.CropRight = crops[2].Value;
            if (crops[3].HasValue) format.CropBottom = crops[3].Value;
        }

        internal static Dictionary<string, object> CompareWordDocuments(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "compare", "merge");
            var original = app.ActiveDocument;
            var revisionName = Protocol.Text(req, "revision");
            Interop.Document revision = null;
            foreach (Interop.Document opened in app.Documents)
                if (string.Equals(opened.FullName, revisionName, StringComparison.OrdinalIgnoreCase) ||
                    string.Equals(opened.Name, revisionName, StringComparison.OrdinalIgnoreCase))
                {
                    if (revision != null)
                        return Protocol.Fail(req.Id, "More than one document has that name. Use the full path.", "AMBIGUOUS_DOCUMENT");
                    revision = opened;
                }
            if (revision == null || DocumentTarget.SameObject(original, revision))
                return Protocol.Fail(req.Id, "Open both Word documents. Activate the original and specify the other document as the revision.", "INVALID_PARAMS");
            var result = operation == "compare"
                ? app.CompareDocuments(original, revision, Interop.WdCompareDestination.wdCompareDestinationNew)
                : app.MergeDocuments(original, revision, Interop.WdCompareDestination.wdCompareDestinationNew);
            return Protocol.Ok(req.Id, "Created a new document with tracked differences.",
                new Dictionary<string, object> { ["document"] = result.Name });
        }

        internal static Dictionary<string, object> EditTableOfFigures(Interop.Application app, BridgeRequest req)
        {
            var tables = app.ActiveDocument.TablesOfFigures;
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "delete");
            if (operation == "list")
            {
                var values = new List<object>();
                for (int i = 1; i <= Math.Min(50, tables.Count); i++)
                    values.Add(new Dictionary<string, object> { ["index"] = i, ["text"] = Truncate(tables[i].Range.Text ?? "", 450) });
                return Protocol.Ok(req.Id, "Listed tables of figures.", new Dictionary<string, object> { ["items"] = values });
            }
            if (operation == "add")
            {
                var kind = Protocol.Choice(req, "kind", "figure", "table");
                var label = app.CaptionLabels[kind == "figure" ?
                    Interop.WdCaptionLabelID.wdCaptionFigure : Interop.WdCaptionLabelID.wdCaptionTable].Name;
                tables.Add(ReferenceRange(app, req), Caption: label, UseHyperlinks: true);
            }
            else
            {
                var table = tables[Protocol.Index(req, "index", tables.Count)];
                if (operation == "delete") table.Delete();
                else table.Update();
            }
            return Protocol.Ok(req.Id, "Updated the table of figures or tables.");
        }

        internal static Dictionary<string, object> EditBibliography(Interop.Application app, BridgeRequest req)
        {
            var doc = app.ActiveDocument;
            var sources = doc.Bibliography.Sources;
            var operation = Protocol.Choice(req, "operation", "list", "add_source", "delete_source", "cite", "insert_bibliography", "refresh");
            if (operation == "list")
            {
                var values = new List<object>();
                for (int i = 1; i <= Math.Min(100, sources.Count); i++)
                    values.Add(new Dictionary<string, object> { ["tag"] = sources[i].Tag });
                return Protocol.Ok(req.Id, "Listed bibliography source tags.", new Dictionary<string, object> { ["sources"] = values });
            }
            if (operation == "insert_bibliography")
                doc.Fields.Add(ReferenceRange(app, req), Interop.WdFieldType.wdFieldBibliography);
            else if (operation == "refresh")
            {
                var updated = 0;
                foreach (Interop.Field field in doc.Fields)
                    if ((field.Type == Interop.WdFieldType.wdFieldCitation || field.Type == Interop.WdFieldType.wdFieldBibliography) &&
                        field.Update()) updated++;
                return Protocol.Ok(req.Id, "Updated " + updated + " citation or bibliography fields.");
            }
            else
            {
                var tag = Protocol.Text(req, "tag");
                if (!System.Text.RegularExpressions.Regex.IsMatch(tag, @"^[A-Za-z][A-Za-z0-9_-]{0,49}$"))
                    return Protocol.Fail(req.Id, "Use a simple citation tag starting with a letter.", "INVALID_PARAMS");
                Interop.Source target = null;
                foreach (Interop.Source item in sources)
                    if (string.Equals(item.Tag, tag, StringComparison.OrdinalIgnoreCase)) { target = item; break; }
                if (operation == "add_source")
                {
                    if (target != null) return Protocol.Fail(req.Id, "That citation tag already exists.", "NAME_CONFLICT");
                    sources.Add(CreateBibliographySource(req, tag));
                }
                else
                {
                    if (target == null) return Protocol.Fail(req.Id, "Citation source not found.", "INVALID_PARAMS");
                    if (operation == "delete_source") target.Delete();
                    else doc.Fields.Add(ReferenceRange(app, req), Interop.WdFieldType.wdFieldCitation, target.Tag);
                }
            }
            return Protocol.Ok(req.Id, "Updated the document bibliography.");
        }

        private static string CreateBibliographySource(BridgeRequest req, string tag)
        {
            var type = Protocol.Choice(req, "type", "book", "article");
            var title = Protocol.Text(req, "title");
            var family = Protocol.Text(req, "authorLast");
            var given = Protocol.GetString(req.Params, "authorFirst") ?? "";
            var year = Protocol.Index(req, "year", 9999);
            var venue = Protocol.Text(req, "venue");
            const string ns = "http://schemas.openxmlformats.org/officeDocument/2006/bibliography";
            var text = new System.Text.StringBuilder();
            using (var xml = System.Xml.XmlWriter.Create(text, new System.Xml.XmlWriterSettings { OmitXmlDeclaration = true }))
            {
                xml.WriteStartElement("b", "Source", ns);
                xml.WriteElementString("b", "Tag", ns, tag);
                xml.WriteElementString("b", "SourceType", ns, type == "book" ? "Book" : "JournalArticle");
                xml.WriteStartElement("b", "Author", ns);
                xml.WriteStartElement("b", "Author", ns);
                xml.WriteStartElement("b", "NameList", ns);
                xml.WriteStartElement("b", "Person", ns);
                xml.WriteElementString("b", "Last", ns, family);
                xml.WriteElementString("b", "First", ns, given);
                for (int i = 0; i < 4; i++) xml.WriteEndElement();
                xml.WriteElementString("b", "Title", ns, title);
                xml.WriteElementString("b", "Year", ns, year.ToString(System.Globalization.CultureInfo.InvariantCulture));
                xml.WriteElementString("b", type == "book" ? "Publisher" : "JournalName", ns, venue);
                xml.WriteEndElement();
            }
            return text.ToString();
        }

        internal static Dictionary<string, object> EditLinks(Interop.Application app, BridgeRequest req)
        {
            var doc = app.ActiveDocument;
            var kind = Protocol.Choice(req, "kind", "bookmark", "hyperlink", "cross_reference", "endnote");
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "delete");
            var result = new List<object>();
            if (kind == "bookmark")
            {
                var bookmarks = doc.Bookmarks;
                if (operation == "list")
                {
                    for (int i = 1; i <= Math.Min(bookmarks.Count, 100); i++)
                    {
                        var item = bookmarks[i];
                        result.Add(new Dictionary<string, object> { ["name"] = item.Name, ["text"] = Truncate(item.Range.Text, 150) });
                    }
                }
                else
                {
                    var name = Protocol.Text(req, "name");
                    var exists = bookmarks.Exists(name);
                    if (operation == "add" && exists || operation != "add" && !exists)
                        return Protocol.Fail(req.Id, "Bookmark already exists or is missing for this operation.", "NAME_CONFLICT");
                    if (operation == "delete") bookmarks[name].Delete();
                    else bookmarks.Add(name, ResolveFormattingRange(app, req, out _));
                }
            }
            else if (kind == "hyperlink")
            {
                var links = doc.Hyperlinks;
                if (operation == "list")
                {
                    for (int i = 1; i <= Math.Min(links.Count, 100); i++)
                    {
                        var item = links[i];
                        result.Add(new Dictionary<string, object> { ["index"] = i, ["address"] = item.Address,
                            ["bookmark"] = item.SubAddress, ["text"] = item.TextToDisplay });
                    }
                }
                else if (operation == "delete") links[Protocol.Index(req, "index", links.Count)].Delete();
                else
                {
                    var address = Protocol.GetString(req.Params, "address");
                    var bookmark = Protocol.GetString(req.Params, "name");
                    ValidateLink(doc, address, bookmark);
                    var caption = Protocol.GetString(req.Params, "text");
                    if (operation == "update")
                    {
                        var target = links[Protocol.Index(req, "index", links.Count)];
                        target.Address = address ?? "";
                        target.SubAddress = bookmark ?? "";
                        if (!string.IsNullOrEmpty(caption)) target.TextToDisplay = caption;
                    }
                    else
                    {
                        var range = ResolveFormattingRange(app, req, out _);
                        if (range.Start == range.End && string.IsNullOrWhiteSpace(caption))
                            return Protocol.Fail(req.Id, "Provide display text for an empty selection.", "INVALID_PARAMS");
                        links.Add(range, Address: address ?? "", SubAddress: bookmark ?? "",
                            TextToDisplay: (object)caption ?? Type.Missing);
                    }
                }
            }
            else if (kind == "cross_reference")
            {
                // This editor manages bookmark-backed REF fields.
                var fields = new List<Interop.Field>();
                foreach (Interop.Field field in doc.Fields)
                    if (field.Type == Interop.WdFieldType.wdFieldRef) fields.Add(field);
                if (operation == "list")
                {
                    for (int i = 0; i < Math.Min(fields.Count, 100); i++)
                        result.Add(new Dictionary<string, object> { ["index"] = i + 1, ["code"] = fields[i].Code.Text,
                            ["text"] = fields[i].Result.Text });
                }
                else if (operation == "delete") fields[Protocol.Index(req, "index", fields.Count) - 1].Delete();
                else if (operation == "update")
                {
                    var field = fields[Protocol.Index(req, "index", fields.Count) - 1];
                    if (req.Params.ContainsKey("name"))
                    {
                        var bookmark = Protocol.Text(req, "name");
                        ValidateLink(doc, null, bookmark);
                        field.Code.Text = " REF " + bookmark + " " + (Protocol.GetBool(req.Params, "hyperlink") ? "\\h" : "");
                    }
                    field.Update();
                }
                else
                {
                    var name = Protocol.Text(req, "name");
                    ValidateLink(doc, null, name);
                    var range = ReferenceRange(app, req);
                    doc.Fields.Add(range, Interop.WdFieldType.wdFieldRef,
                        name + (Protocol.GetBool(req.Params, "hyperlink") ? " \\h" : ""), true);
                }
            }
            else
            {
                var notes = doc.Endnotes;
                if (operation == "list")
                {
                    for (int i = 1; i <= Math.Min(notes.Count, 100); i++)
                        result.Add(new Dictionary<string, object> { ["index"] = i, ["text"] = Truncate(notes[i].Range.Text, 450) });
                }
                else if (operation == "add")
                    notes.Add(ReferenceRange(app, req), Text: NormalizeNewlines(Protocol.Text(req, "text")));
                else
                {
                    var note = notes[Protocol.Index(req, "index", notes.Count)];
                    if (operation == "delete") note.Delete();
                    else note.Range.Text = NormalizeNewlines(Protocol.Text(req, "text", true));
                }
            }
            return Protocol.Ok(req.Id, operation + " completed for " + kind + ".",
                operation == "list" ? new Dictionary<string, object> { ["items"] = result } : null);
        }

        private static void ValidateLink(Interop.Document doc, string address, string bookmark)
        {
            if (string.IsNullOrEmpty(address) && string.IsNullOrEmpty(bookmark))
                throw new BridgeException("INVALID_PARAMS", "Provide a web address or an existing bookmark.");
            if (!string.IsNullOrEmpty(address) && (!Uri.TryCreate(address, UriKind.Absolute, out var uri) ||
                (uri.Scheme != "https" && uri.Scheme != "http" && uri.Scheme != "mailto")))
                throw new BridgeException("INVALID_PARAMS", "Use an http, https or mailto link.");
            if (!string.IsNullOrEmpty(bookmark) && (!System.Text.RegularExpressions.Regex.IsMatch(bookmark, @"^[\p{L}_][\p{L}\p{N}_]{0,39}$") ||
                !doc.Bookmarks.Exists(bookmark)))
                throw new BridgeException("INVALID_PARAMS", "Use an existing Word bookmark.");
        }

        internal static Dictionary<string, object> EditWordLayout(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "read", "format", "insert_break");
            if (operation == "insert_break")
            {
                var kind = Protocol.Choice(req, "breakType", "next_page", "continuous", "even_page", "odd_page");
                var types = new Dictionary<string, Interop.WdBreakType>
                {
                    ["next_page"] = Interop.WdBreakType.wdSectionBreakNextPage, ["continuous"] = Interop.WdBreakType.wdSectionBreakContinuous,
                    ["even_page"] = Interop.WdBreakType.wdSectionBreakEvenPage, ["odd_page"] = Interop.WdBreakType.wdSectionBreakOddPage
                };
                ReferenceRange(app, req).InsertBreak(types[kind]);
                return Protocol.Ok(req.Id, "Inserted the section break.");
            }
            var sections = app.ActiveDocument.Sections;
            var setup = sections[Protocol.Index(req, "section", sections.Count)].PageSetup;
            if (operation == "read")
                return Protocol.Ok(req.Id, "Read section layout.", new Dictionary<string, object>
                {
                    ["orientation"] = setup.Orientation.ToString(), ["columns"] = setup.TextColumns.Count,
                    ["top"] = setup.TopMargin, ["bottom"] = setup.BottomMargin, ["left"] = setup.LeftMargin, ["right"] = setup.RightMargin
                });

            var left = Margin(req, "left");
            var right = Margin(req, "right");
            var top = Margin(req, "top");
            var bottom = Margin(req, "bottom");
            Interop.WdOrientation? orientation = req.Params.ContainsKey("orientation")
                ? Protocol.OfficeEnum<Interop.WdOrientation>(req, "orientation", "wdOrient") : (Interop.WdOrientation?)null;
            var columns = req.Params.ContainsKey("columns") ? Protocol.Index(req, "columns", 12) : 0;
            var swapping = orientation.HasValue && orientation.Value != setup.Orientation;
            if ((left ?? setup.LeftMargin) + (right ?? setup.RightMargin) >= (swapping ? setup.PageHeight : setup.PageWidth) ||
                (top ?? setup.TopMargin) + (bottom ?? setup.BottomMargin) >= (swapping ? setup.PageWidth : setup.PageHeight))
                return Protocol.Fail(req.Id, "Those margins leave no printable area.", "INVALID_PARAMS");
            if (orientation.HasValue) setup.Orientation = orientation.Value;
            if (left.HasValue) setup.LeftMargin = left.Value;
            if (right.HasValue) setup.RightMargin = right.Value;
            if (top.HasValue) setup.TopMargin = top.Value;
            if (bottom.HasValue) setup.BottomMargin = bottom.Value;
            if (columns != 0) setup.TextColumns.SetCount(columns);
            return Protocol.Ok(req.Id, "Updated the selected section layout.");
        }

        private static float? Margin(BridgeRequest req, string key)
        {
            if (!req.Params.ContainsKey(key)) return null;
            var value = Protocol.GetDouble(req.Params, key);
            if (!value.HasValue || double.IsNaN(value.Value) || value < 0 || value > 1584)
                throw new BridgeException("INVALID_PARAMS", "Use a nonnegative margin in points for " + key + ".");
            return (float)value.Value;
        }

        internal static Dictionary<string, object> EditContentControl(Interop.Application app, BridgeRequest req)
        {
            var doc = app.ActiveDocument;
            var controls = doc.ContentControls;
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "delete");
            if (operation == "list")
            {
                var result = new List<object>();
                for (int i = 1; i <= Math.Min(controls.Count, 100); i++)
                {
                    var control = controls[i];
                    result.Add(new Dictionary<string, object> { ["index"] = i, ["id"] = control.ID, ["tag"] = control.Tag,
                        ["title"] = control.Title, ["type"] = control.Type.ToString(), ["text"] = Truncate(control.Range.Text, 200) });
                }
                return Protocol.Ok(req.Id, "Listed content controls.", new Dictionary<string, object> { ["controls"] = result });
            }
            if (operation == "delete")
            {
                controls[Protocol.Index(req, "index", controls.Count)].Delete(false);
                return Protocol.Ok(req.Id, "Removed the control and kept its content.");
            }

            var title = req.Params.ContainsKey("title") ? Protocol.Text(req, "title", true) : null;
            var tag = req.Params.ContainsKey("tag") ? Protocol.Text(req, "tag", true) : null;
            var text = req.Params.ContainsKey("text") ? NormalizeNewlines(Protocol.Text(req, "text", true)) : null;
            Interop.ContentControl target;
            if (operation == "add")
            {
                var kind = Protocol.Choice(req, "type", "text", "rich_text", "checkbox");
                if (kind == "checkbox" && text != null || kind != "checkbox" && req.Params.ContainsKey("checked"))
                    return Protocol.Fail(req.Id, "Use text for text controls or checked for a checkbox.", "INVALID_PARAMS");
                var type = kind == "checkbox" ? Interop.WdContentControlType.wdContentControlCheckBox :
                    kind == "rich_text" ? Interop.WdContentControlType.wdContentControlRichText : Interop.WdContentControlType.wdContentControlText;
                target = controls.Add(type, ResolveFormattingRange(app, req, out _));
            }
            else target = controls[Protocol.Index(req, "index", controls.Count)];

            if (text != null && (target.LockContents || (target.Type != Interop.WdContentControlType.wdContentControlText &&
                target.Type != Interop.WdContentControlType.wdContentControlRichText)) ||
                req.Params.ContainsKey("checked") && (target.LockContents || target.Type != Interop.WdContentControlType.wdContentControlCheckBox))
                return Protocol.Fail(req.Id, "The selected control type or lock does not allow this edit.", "UNSUPPORTED_TARGET");
            if (title != null) target.Title = title;
            if (tag != null) target.Tag = tag;
            if (text != null) target.Range.Text = text;
            if (req.Params.ContainsKey("checked")) target.Checked = Protocol.GetBool(req.Params, "checked");
            return Protocol.Ok(req.Id, "Saved the content control.", new Dictionary<string, object> { ["id"] = target.ID });
        }

        internal static Dictionary<string, object> EditRevisions(Interop.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "enable", "disable", "accept", "reject");
            var doc = app.ActiveDocument;
            if (operation == "enable" || operation == "disable")
            {
                doc.TrackRevisions = operation == "enable";
                return Protocol.Ok(req.Id, "Track Changes is " + (doc.TrackRevisions ? "on." : "off."));
            }
            var revisions = doc.Revisions;
            if (operation == "list")
            {
                var items = new List<object>();
                var start = Protocol.Index(req, "start", Math.Max(1, revisions.Count), 1);
                for (int i = start; i <= Math.Min(revisions.Count, start + 39); i++)
                {
                    var revision = revisions[i];
                    items.Add(new Dictionary<string, object>
                    {
                        ["index"] = i, ["type"] = revision.Type.ToString(), ["author"] = revision.Author,
                        ["text"] = Truncate(revision.Range.Text ?? "", 240)
                    });
                }
                return Protocol.Ok(req.Id, "Listed revisions. Indices change after accepting or rejecting.",
                    new Dictionary<string, object> { ["tracking"] = doc.TrackRevisions, ["total"] = revisions.Count, ["revisions"] = items });
            }
            var target = revisions[Protocol.Index(req, "index", revisions.Count)];
            if (operation == "accept") target.Accept();
            else target.Reject();
            return Protocol.Ok(req.Id, operation + " completed for the selected revision.");
        }
    }
}
