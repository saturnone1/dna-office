using System;
using System.Collections.Generic;
using System.Data.Common;
using System.IO;
using System.Runtime.InteropServices;
using Excel = Microsoft.Office.Interop.Excel;

namespace AgentOffice.Bridge
{
    internal static partial class CoreActions
    {
        private static Excel.Range EditingRange(Excel.Application app, BridgeRequest req)
        {
            var sheet = ResolveSheet(app, Protocol.GetString(req.Params, "sheet"));
            var range = ResolveRange(app, sheet, Protocol.Text(req, "range"), !string.IsNullOrWhiteSpace(Protocol.GetString(req.Params, "sheet")));
            if (range.Areas.Count != 1)
                throw new BridgeException("INVALID_PARAMS", "Specify one contiguous range.");
            return range;
        }

        internal static Dictionary<string, object> MergeCells(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "merge", "unmerge");
            var range = EditingRange(app, req);
            if (operation == "unmerge")
            {
                if (range.MergeCells is bool merged && !merged)
                    return Protocol.Ok(req.Id, "The range has no merged cells.");
                if (range.CountLarge > 10000)
                    return Protocol.Fail(req.Id, "Select at most 10,000 cells for a checked unmerge.", "INVALID_PARAMS");
                foreach (Excel.Range cell in range.Cells)
                {
                    if (!(cell.MergeCells is bool isMerged) || !isMerged) continue;
                    var area = cell.MergeArea;
                    var overlap = app.Intersect(range, area);
                    if (overlap == null || overlap.CountLarge != area.CountLarge)
                        return Protocol.Fail(req.Id, "Include the complete merged area " + FriendlyAddress(area) + ".", "INVALID_RANGE");
                }
                range.UnMerge();
            }
            else
            {
                if (!(range.MergeCells is bool merged) || merged)
                    return Protocol.Fail(req.Id, "Unmerge existing merged cells before creating a new merge.", "INVALID_PARAMS");
                var first = (Excel.Range)range.Cells[1, 1];
                if (app.WorksheetFunction.CountA(range) != app.WorksheetFunction.CountA(first))
                    return Protocol.Fail(req.Id, "Other cells contain data. Move or clear them before merging.", "DATA_LOSS");
                range.Merge();
            }
            return Protocol.Ok(req.Id, operation + " " + FriendlyAddress(range));
        }

        internal static Dictionary<string, object> EditSheetAxis(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "insert", "delete");
            var axis = Protocol.Choice(req, "axis", "rows", "columns");
            var range = EditingRange(app, req);
            var target = axis == "rows" ? range.EntireRow : range.EntireColumn;
            var address = FriendlyAddress(target);
            if (operation == "insert") target.Insert();
            else target.Delete();
            return Protocol.Ok(req.Id, operation + " " + address);
        }

        internal static Dictionary<string, object> ConditionalFormat(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "delete");
            var range = EditingRange(app, req);
            var rules = range.FormatConditions;
            if (operation == "list")
            {
                var items = new List<object>();
                for (int i = 1; i <= rules.Count; i++)
                {
                    dynamic item = rules.Item(i);
                    Excel.Range appliesTo = item.AppliesTo;
                    var details = new Dictionary<string, object>
                    {
                        ["index"] = i, ["type"] = item.Type, ["appliesTo"] = FriendlyAddress(appliesTo)
                    };
                    if (item is Excel.FormatCondition standard)
                    {
                        details["stopIfTrue"] = standard.StopIfTrue;
                        details["priority"] = standard.Priority;
                        details["formula1"] = standard.Formula1;
                    }
                    items.Add(details);
                }
                return Protocol.Ok(req.Id, "Listed " + rules.Count + " conditional format rules.",
                    new Dictionary<string, object> { ["rules"] = items });
            }

            Excel.FormatCondition existing = null;
            if (operation != "add")
            {
                dynamic rule = rules.Item(Protocol.Index(req, "index", rules.Count));
                Excel.Range appliesTo = rule.AppliesTo;
                if (FriendlyAddress(appliesTo) != FriendlyAddress(range))
                    return Protocol.Fail(req.Id, "Use the rule's full appliesTo range.", "INVALID_PARAMS");
                if (operation == "delete")
                {
                    rule.Delete();
                    return Protocol.Ok(req.Id, "Removed the selected conditional format.");
                }
                existing = rule as Excel.FormatCondition;
                if (existing == null)
                    return Protocol.Fail(req.Id, "Only formula and cell value rules can be updated here.", "UNSUPPORTED_RULE");
            }

            if (existing != null && !req.Params.ContainsKey("type"))
            {
                var existingFill = Protocol.GetColor(req.Params, "fill");
                var existingFont = Protocol.GetColor(req.Params, "fontColor");
                var changeStop = req.Params.ContainsKey("stopIfTrue");
                if (!existingFill.HasValue && !existingFont.HasValue && !changeStop)
                    return Protocol.Fail(req.Id, "Provide a rule type or a formatting property to update.", "INVALID_PARAMS");
                SetRuleColors(existing, existingFill, existingFont);
                if (changeStop) existing.StopIfTrue = Protocol.GetBool(req.Params, "stopIfTrue");
                return Protocol.Ok(req.Id, "Updated the conditional format without replacing its formula.");
            }

            var type = Protocol.OfficeEnum<Excel.XlFormatConditionType>(req, "type", "xl");
            if (type != Excel.XlFormatConditionType.xlExpression && type != Excel.XlFormatConditionType.xlCellValue)
                return Protocol.Fail(req.Id, "Use xlExpression or xlCellValue.", "INVALID_PARAMS");
            var comparison = type == Excel.XlFormatConditionType.xlCellValue
                ? (object)Protocol.OfficeEnum<Excel.XlFormatConditionOperator>(req, "comparison", "xl") : Type.Missing;
            var formula1 = Protocol.Text(req, "formula1");
            var formula2 = Protocol.GetString(req.Params, "formula2");
            if ((Equals(comparison, Excel.XlFormatConditionOperator.xlBetween) ||
                Equals(comparison, Excel.XlFormatConditionOperator.xlNotBetween)) && string.IsNullOrWhiteSpace(formula2))
                return Protocol.Fail(req.Id, "This comparison requires formula2.", "INVALID_PARAMS");
            var fill = Protocol.GetColor(req.Params, "fill");
            var font = Protocol.GetColor(req.Params, "fontColor");
            if (!fill.HasValue && !font.HasValue && existing == null)
                return Protocol.Fail(req.Id, "Provide a fill or font color for the new rule.", "INVALID_PARAMS");

            var second = (object)formula2 ?? Type.Missing;
            if (existing == null)
            {
                var added = (Excel.FormatCondition)rules.Add(type, comparison, formula1, second);
                try
                {
                    added.StopIfTrue = req.Params.ContainsKey("stopIfTrue") && Protocol.GetBool(req.Params, "stopIfTrue");
                    SetRuleColors(added, fill, font);
                }
                catch { added.Delete(); throw; }
            }
            else
            {
                existing.Modify(type, comparison, formula1, second);
                if (req.Params.ContainsKey("stopIfTrue")) existing.StopIfTrue = Protocol.GetBool(req.Params, "stopIfTrue");
                SetRuleColors(existing, fill, font);
            }
            return Protocol.Ok(req.Id, "Saved the conditional format.");
        }

        private static void SetRuleColors(Excel.FormatCondition rule, int? fill, int? font)
        {
            if (fill.HasValue) rule.Interior.Color = fill.Value;
            if (font.HasValue) rule.Font.Color = font.Value;
        }

        internal static Dictionary<string, object> SplitCellText(Excel.Application app, BridgeRequest req)
        {
            var source = EditingRange(app, req);
            if (source.Columns.Count != 1 || source.Rows.Count > 5000)
                return Protocol.Fail(req.Id, "Use a single column of at most 5,000 rows.", "INVALID_PARAMS");
            var delimiter = Protocol.Text(req, "delimiter", true);
            if (delimiter.Length == 0 || delimiter.Length > 16)
                return Protocol.Fail(req.Id, "Use a literal delimiter of 1 to 16 characters.", "INVALID_PARAMS");
            var anchor = ResolveRange(app, (Excel.Worksheet)source.Worksheet, Protocol.Text(req, "destination"), true);
            if (anchor.CountLarge != 1) return Protocol.Fail(req.Id, "Use a single destination cell.", "INVALID_PARAMS");
            var lines = new List<string[]>();
            var width = 1;
            foreach (Excel.Range cell in source.Cells)
            {
                object value = cell.Value2;
                if (value != null && !(value is string))
                    return Protocol.Fail(req.Id, "Every nonempty source cell must contain text.", "INVALID_PARAMS");
                var pieces = (value as string ?? "").Split(new[] { delimiter }, StringSplitOptions.None);
                width = Math.Max(width, pieces.Length);
                lines.Add(pieces);
            }
            if ((long)lines.Count * width > 50000)
                return Protocol.Fail(req.Id, "Split a smaller range (at most 50,000 output cells).", "RANGE_TOO_LARGE");
            var output = anchor.Resize[lines.Count, width];
            if (!Equals(output.MergeCells, false))
                return Protocol.Fail(req.Id, "Choose an output range without merged cells.", "OUTPUT_MERGED");
            if (!Protocol.GetBool(req.Params, "overwrite") && app.WorksheetFunction.CountA(output) != 0)
                return Protocol.Fail(req.Id, "The output range contains data. Select an empty destination.", "OUTPUT_NOT_EMPTY");
            var values = new object[lines.Count, width];
            var trim = Protocol.GetBool(req.Params, "trim");
            for (int row = 0; row < lines.Count; row++)
                for (int column = 0; column < lines[row].Length; column++)
                {
                    var text = lines[row][column];
                    if (trim) text = text.Trim();
                    values[row, column] = text.Length == 0 ? null : "'" + text;
                }
            output.Value2 = values;
            return Protocol.Ok(req.Id, "Split text into " + FriendlyAddress(output) + ".");
        }

        internal static Dictionary<string, object> FillRange(Excel.Application app, BridgeRequest req)
        {
            var range = EditingRange(app, req);
            var operation = Protocol.Choice(req, "operation", "down", "right", "series");
            if (operation == "down") range.FillDown();
            else if (operation == "right") range.FillRight();
            else
            {
                var direction = Protocol.Choice(req, "direction", "down", "right");
                var type = Protocol.Choice(req, "seriesType", "linear", "growth", "date");
                var step = Protocol.GetDouble(req.Params, "step") ?? 1;
                var stop = Protocol.GetDouble(req.Params, "stop");
                if (double.IsNaN(step) || double.IsInfinity(step) || step == 0 ||
                    (stop.HasValue && (double.IsNaN(stop.Value) || double.IsInfinity(stop.Value))) ||
                    (req.Params.ContainsKey("step") && !Protocol.GetDouble(req.Params, "step").HasValue) ||
                    (req.Params.ContainsKey("stop") && !stop.HasValue))
                    return Protocol.Fail(req.Id, "Use finite series numbers and a nonzero step.", "INVALID_PARAMS");
                var series = type == "growth" ? Excel.XlDataSeriesType.xlGrowth :
                    type == "date" ? Excel.XlDataSeriesType.xlChronological : Excel.XlDataSeriesType.xlDataSeriesLinear;
                var unit = type == "date" && req.Params.ContainsKey("dateUnit")
                    ? Protocol.OfficeEnum<Excel.XlDataSeriesDate>(req, "dateUnit", "xl") : Excel.XlDataSeriesDate.xlDay;
                range.DataSeries(direction == "down" ? Excel.XlRowCol.xlColumns : Excel.XlRowCol.xlRows,
                    series, unit, step, (object)stop ?? Type.Missing, false);
            }
            return Protocol.Ok(req.Id, "Filled " + FriendlyAddress(range) + ".");
        }

        internal static Dictionary<string, object> EditRangeOutline(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "group", "ungroup", "hide", "show", "show_level");
            var axis = Protocol.Choice(req, "axis", "rows", "columns");
            if (operation == "show_level")
            {
                var sheet = ResolveSheet(app, Protocol.GetString(req.Params, "sheet"));
                var level = Protocol.Index(req, "level", 8);
                if (axis == "rows") sheet.Outline.ShowLevels(RowLevels: level);
                else sheet.Outline.ShowLevels(ColumnLevels: level);
                return Protocol.Ok(req.Id, "Set the worksheet outline depth.");
            }
            var range = EditingRange(app, req);
            var target = axis == "rows" ? range.EntireRow : range.EntireColumn;
            if (operation == "group") target.Group();
            else if (operation == "ungroup") target.Ungroup();
            else target.Hidden = operation == "hide";
            return Protocol.Ok(req.Id, operation + " completed on " + FriendlyAddress(target) + ".");
        }

        internal static Dictionary<string, object> EditTableColumns(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "resize", "add_column", "rename_column", "delete_column");
            var table = ResolveTable(app, Protocol.GetString(req.Params, "sheet"), Protocol.Text(req, "table"));
            var columns = table.ListColumns;
            if (operation == "list")
            {
                var items = new List<object>();
                for (int i = 1; i <= columns.Count; i++)
                    items.Add(new Dictionary<string, object> { ["index"] = i, ["name"] = columns[i].Name });
                return Protocol.Ok(req.Id, "Read the table columns.", new Dictionary<string, object>
                { ["columns"] = items, ["range"] = FriendlyAddress(table.Range) });
            }
            if (table.SourceType != Excel.XlListObjectSourceType.xlSrcRange)
                return Protocol.Fail(req.Id, "Edit the structure of linked or query tables at their source.", "UNSUPPORTED_TABLE");
            if (operation == "resize")
            {
                var area = ResolveRange(app, (Excel.Worksheet)table.Parent, Protocol.Text(req, "range"), true);
                var current = table.Range;
                if (area.Areas.Count != 1 || area.Row != current.Row || area.Column != current.Column ||
                    area.Rows.Count < 2 || table.ShowTotals && area.Rows.Count < 3)
                    return Protocol.Fail(req.Id, "Keep the current header anchor and include a body row.", "INVALID_PARAMS");
                table.Resize(area);
            }
            else if (operation == "add_column")
            {
                var name = Protocol.Text(req, "name");
                EnsureAvailableTableColumn(columns, name);
                var index = Protocol.Index(req, "index", columns.Count + 1, columns.Count + 1);
                var area = table.Range;
                var sheet = (Excel.Worksheet)table.Parent;
                var right = area.Column + area.Columns.Count;
                var lastColumn = sheet.Columns.Count;
                if (right > lastColumn)
                    return Protocol.Fail(req.Id, "The table already reaches the last worksheet column.", "RANGE_TOO_LARGE");

                // ListColumns.Add can shift non-adjacent cells in every row of the table.
                var shiftArea = sheet.Range[sheet.Cells[area.Row, right],
                    sheet.Cells[area.Row + area.Rows.Count - 1, lastColumn]];
                // UsedRange also covers cells that are empty but carry formatting.
                var affected = app.Intersect(shiftArea, sheet.UsedRange);
                if (affected != null || !Equals(shiftArea.MergeCells, false))
                    return Protocol.Fail(req.Id, "Adding a column may shift cells or formatting outside the table in " +
                        FriendlyAddress(affected ?? shiftArea) + ". Add the column manually in Excel if that shift is intended.", "TABLE_COLUMN_SHIFT");
                var added = index <= columns.Count ? columns.Add(index) : columns.Add();
                added.Name = name;
            }
            else
            {
                var target = columns[Protocol.Index(req, "index", columns.Count)];
                if (operation == "delete_column")
                {
                    if (columns.Count == 1) return Protocol.Fail(req.Id, "The table must keep one column.", "INVALID_PARAMS");
                    target.Delete();
                }
                else
                {
                    var name = Protocol.Text(req, "name");
                    if (!string.Equals(target.Name, name, StringComparison.OrdinalIgnoreCase))
                        EnsureAvailableTableColumn(columns, name);
                    target.Name = name;
                }
            }
            return Protocol.Ok(req.Id, "Updated table " + table.Name + ".");
        }

        private static void EnsureAvailableTableColumn(Excel.ListColumns columns, string name)
        {
            if (name.Length > 255)
                throw new BridgeException("INVALID_PARAMS", "Use a table column name of at most 255 characters.");
            foreach (Excel.ListColumn column in columns)
                if (string.Equals(column.Name, name, StringComparison.OrdinalIgnoreCase))
                    throw new BridgeException("NAME_CONFLICT", "A column already has that name.");
        }

        internal static Dictionary<string, object> EditSheetLink(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "read", "set", "delete");
            var cell = EditingRange(app, req);
            if (cell.CountLarge != 1)
                return Protocol.Fail(req.Id, "Specify one hyperlink cell.", "INVALID_PARAMS");
            var links = cell.Hyperlinks;
            Excel.Hyperlink existing = links.Count == 0 ? null : links[1];
            if (operation == "read")
                return Protocol.Ok(req.Id, existing == null ? "No native hyperlink in the cell." : "Read the hyperlink.",
                    existing == null ? null : new Dictionary<string, object>
                    { ["address"] = existing.Address, ["subAddress"] = existing.SubAddress, ["text"] = existing.TextToDisplay });
            if (operation == "delete")
            {
                existing?.Delete();
                return Protocol.Ok(req.Id, "Removed the cell hyperlink.");
            }

            var address = Protocol.GetString(req.Params, "address");
            var destination = Protocol.GetString(req.Params, "targetSheet");
            var subAddress = "";
            if (!string.IsNullOrEmpty(destination))
            {
                if (!string.IsNullOrEmpty(address))
                    return Protocol.Fail(req.Id, "Choose a web link or a worksheet destination.", "INVALID_PARAMS");
                var targetSheet = ResolveSheet(app, destination);
                var target = ResolveRange(app, targetSheet, Protocol.Text(req, "targetCell"), true);
                if (target.CountLarge != 1)
                    return Protocol.Fail(req.Id, "Use a single link destination cell.", "INVALID_PARAMS");
                subAddress = "'" + targetSheet.Name.Replace("'", "''") + "'!" + target.get_Address();
            }
            else if (!Uri.TryCreate(address, UriKind.Absolute, out var uri) ||
                     (uri.Scheme != "https" && uri.Scheme != "http" && uri.Scheme != "mailto"))
                return Protocol.Fail(req.Id, "Provide an http, https or mailto destination.", "INVALID_PARAMS");
            var text = req.Params.ContainsKey("text") ? Protocol.Text(req, "text") : null;
            if (existing == null)
                ((Excel.Worksheet)cell.Worksheet).Hyperlinks.Add(cell, address ?? "", subAddress, Type.Missing, (object)text ?? Type.Missing);
            else
            {
                existing.Address = address ?? "";
                existing.SubAddress = subAddress;
                if (text != null) existing.TextToDisplay = text;
            }
            return Protocol.Ok(req.Id, "Saved cell hyperlink.");
        }

        internal static Dictionary<string, object> CopyRange(Excel.Application app, BridgeRequest req)
        {
            var source = EditingRange(app, req);
            var operation = Protocol.Choice(req, "mode", "all", "values", "formulas", "formats");
            var targetSheet = ResolveSheet(app, Protocol.GetString(req.Params, "destinationSheet") ?? ((Excel.Worksheet)source.Worksheet).Name);
            var anchor = ResolveRange(app, targetSheet, Protocol.Text(req, "destination"), true);
            if (anchor.CountLarge != 1)
                return Protocol.Fail(req.Id, "Use one destination cell as the top-left anchor.", "INVALID_PARAMS");
            var target = anchor.Resize[source.Rows.Count, source.Columns.Count];
            if (operation == "all") source.Copy(target);
            else
            {
                var type = operation == "values" ? Excel.XlPasteType.xlPasteValues :
                    operation == "formulas" ? Excel.XlPasteType.xlPasteFormulas : Excel.XlPasteType.xlPasteFormats;
                source.Copy();
                try { target.PasteSpecial(type); }
                finally { app.CutCopyMode = (Excel.XlCutCopyMode)0; }
            }
            return Protocol.Ok(req.Id, "Copied " + operation + " to " + FriendlyAddress(target) + ".");
        }

        internal static Dictionary<string, object> ManageNames(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "add", "update", "delete");
            var names = RequireWorkbook(app).Names;
            if (operation == "list")
            {
                var items = new List<object>();
                var start = Protocol.Index(req, "start", Math.Max(1, names.Count), 1);
                for (int i = start; i <= Math.Min(names.Count, start + 99); i++)
                {
                    var item = names.Item(i);
                    items.Add(new Dictionary<string, object> { ["name"] = item.Name, ["refersTo"] = item.RefersTo });
                }
                return Protocol.Ok(req.Id, "Listed defined names.", new Dictionary<string, object> { ["names"] = items, ["total"] = names.Count });
            }
            var name = Protocol.Text(req, "name");
            if (!System.Text.RegularExpressions.Regex.IsMatch(name, @"^[\p{L}_][\p{L}\p{N}_.]{0,253}$"))
                return Protocol.Fail(req.Id, "Use a workbook-level name starting with a letter or underscore.", "INVALID_PARAMS");
            Excel.Name target = null;
            try { target = names.Item(name); }
            catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800A03EC)) { }
            if (operation == "add" && target != null || operation != "add" && target == null)
                return Protocol.Fail(req.Id, "The name already exists or was not found for this operation.", "NAME_CONFLICT");
            if (operation == "delete") target.Delete();
            else
            {
                var range = EditingRange(app, req);
                var address = "='" + ((Excel.Worksheet)range.Worksheet).Name.Replace("'", "''") + "'!" + range.get_Address(true, true);
                if (operation == "add") names.Add(Name: name, RefersTo: address);
                else target.RefersTo = address;
            }
            return Protocol.Ok(req.Id, "Updated defined name " + name + ".");
        }

        internal static Dictionary<string, object> FindReplaceRange(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "find", "replace");
            var range = EditingRange(app, req);
            var scope = req.Params.ContainsKey("scope") ? Protocol.Choice(req, "scope", "text", "formulas") : "text";
            var needle = Protocol.Text(req, "find");
            var pattern = System.Text.RegularExpressions.Regex.Escape(needle);
            if (Protocol.GetBool(req.Params, "wholeCell")) pattern = "\\A(?:" + pattern + ")\\z";
            var config = System.Text.RegularExpressions.RegexOptions.CultureInvariant;
            if (!Protocol.GetBool(req.Params, "matchCase"))
                config |= System.Text.RegularExpressions.RegexOptions.IgnoreCase;
            var matcher = new System.Text.RegularExpressions.Regex(pattern, config);
            var replacement = operation == "replace" ? Protocol.Text(req, "replace", true) : null;
            Excel.Range matching = null;
            try
            {
                matching = scope == "formulas" ? range.SpecialCells(Excel.XlCellType.xlCellTypeFormulas) :
                    range.SpecialCells(Excel.XlCellType.xlCellTypeConstants, Excel.XlSpecialCellsValue.xlTextValues);
            }
            catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800A03EC)) { }
            if (matching != null) matching = app.Intersect(range, matching);
            if (matching != null && Convert.ToInt64(matching.CountLarge) > 50000)
                return Protocol.Fail(req.Id, "Select no more than 50,000 candidate cells per call.", "RANGE_TOO_LARGE");
            var addresses = new List<string>();
            var edits = new List<KeyValuePair<Excel.Range, string>>();
            if (matching != null)
            {
                foreach (Excel.Range cell in matching.Cells)
                {
                    object content = scope == "formulas" ? cell.Formula : cell.Value2;
                    if (!(content is string text) || !matcher.IsMatch(text)) continue;
                    addresses.Add(FriendlyAddress(cell));
                    if (operation == "find" && addresses.Count >= 100) break;
                    if (replacement == null) continue;
                    var updated = matcher.Replace(text, _ => replacement);
                    if (scope == "formulas" && !updated.StartsWith("=", StringComparison.Ordinal))
                        return Protocol.Fail(req.Id, "The replacement must keep the leading equals sign in each formula.", "INVALID_PARAMS");
                    edits.Add(new KeyValuePair<Excel.Range, string>(cell, updated));
                }
            }
            int applied = 0;
            try
            {
                foreach (var edit in edits)
                {
                    if (scope == "formulas") edit.Key.Formula = edit.Value;
                    else edit.Key.Value2 = edit.Value.Length == 0 ? "" : "'" + edit.Value;
                    applied++;
                }
            }
            catch (COMException ex) when (applied > 0)
            {
                return Protocol.Fail(req.Id, "Excel stopped after changing " + applied + " cells. Inspect the range before retrying. " +
                    ex.Message, "PARTIAL_EDIT");
            }
            return Protocol.Ok(req.Id, operation == "find" ? "Listed up to 100 matches in " + scope + "." : "Updated " + applied + " matching cells.",
                new Dictionary<string, object> { ["matches"] = addresses, ["applied"] = applied, ["scope"] = scope });
        }

        internal static Dictionary<string, object> RemoveRangeDuplicates(Excel.Application app, BridgeRequest req)
        {
            var range = EditingRange(app, req);
            var fields = Protocol.GetStringList(req.Params, "columns");
            var indexes = new List<int>();
            if (fields == null)
            {
                for (int i = 1; i <= range.Columns.Count; i++) indexes.Add(i);
            }
            else
            {
                foreach (var field in fields)
                {
                    if (!int.TryParse(field, out var index) || index < 1 || index > range.Columns.Count || indexes.Contains(index))
                        return Protocol.Fail(req.Id, "Provide distinct column positions inside the range.", "INVALID_PARAMS");
                    indexes.Add(index);
                }
            }
            range.RemoveDuplicates(indexes.ConvertAll<object>(index => index).ToArray(), Protocol.GetBool(req.Params, "header")
                ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo);
            return Protocol.Ok(req.Id, "Removed duplicates within " + FriendlyAddress(range) + ".");
        }

        internal static Dictionary<string, object> FreezeWorksheet(Excel.Application app, BridgeRequest req)
        {
            var sheet = ResolveSheet(app, Protocol.GetString(req.Params, "sheet"));
            if (!DocumentTarget.SameObject(sheet, app.ActiveSheet))
                return Protocol.Fail(req.Id, "Activate the worksheet to change its panes.", "TARGET_CHANGED");
            var mode = Protocol.Choice(req, "operation", "freeze", "unfreeze");
            var rows = req.Params.ContainsKey("rows") ? Protocol.Index(req, "rows", sheet.Rows.Count - 1) : 0;
            var columns = req.Params.ContainsKey("columns") ? Protocol.Index(req, "columns", sheet.Columns.Count - 1) : 0;
            if (mode == "freeze" && rows == 0 && columns == 0)
                return Protocol.Fail(req.Id, "Specify rows or columns to freeze.", "INVALID_PARAMS");
            var window = app.ActiveWindow;
            window.FreezePanes = false;
            window.SplitRow = mode == "freeze" ? rows : 0;
            window.SplitColumn = mode == "freeze" ? columns : 0;
            if (mode == "freeze") window.FreezePanes = true;
            return Protocol.Ok(req.Id, "Updated frozen panes on " + sheet.Name + ".");
        }

        internal static Dictionary<string, object> SortRange(Excel.Application app, BridgeRequest req)
        {
            var range = EditingRange(app, req);
            var column = Protocol.Index(req, "column", range.Columns.Count);
            var order = SortDirection(req, "order");
            var second = req.Params.ContainsKey("column2") ? Protocol.Index(req, "column2", range.Columns.Count) : 0;
            var third = req.Params.ContainsKey("column3") ? Protocol.Index(req, "column3", range.Columns.Count) : 0;
            if ((third != 0 && second == 0) || column == second || column == third || (second != 0 && second == third))
                return Protocol.Fail(req.Id, "Use distinct sort columns with no gaps.", "INVALID_PARAMS");
            var secondOrder = second == 0 ? Excel.XlSortOrder.xlAscending : SortDirection(req, "order2");
            var thirdOrder = third == 0 ? Excel.XlSortOrder.xlAscending : SortDirection(req, "order3");
            range.Sort(Key1: range.Cells[1, column], Order1: order,
                Key2: second == 0 ? Type.Missing : (object)range.Cells[1, second], Order2: secondOrder,
                Key3: third == 0 ? Type.Missing : (object)range.Cells[1, third], Order3: thirdOrder,
                Header: Protocol.GetBool(req.Params, "header") ? Excel.XlYesNoGuess.xlYes : Excel.XlYesNoGuess.xlNo);
            return Protocol.Ok(req.Id, "Sorted " + FriendlyAddress(range) + ".");
        }

        private static Excel.XlSortOrder SortDirection(BridgeRequest req, string key)
        {
            return Protocol.Choice(req, key, "ascending", "descending") == "ascending"
                ? Excel.XlSortOrder.xlAscending : Excel.XlSortOrder.xlDescending;
        }

        internal static Dictionary<string, object> FilterRange(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "apply", "clear");
            var range = EditingRange(app, req);
            var sheet = (Excel.Worksheet)range.Worksheet;
            Excel.ListObject table = null;
            var address = FriendlyAddress(range);
            foreach (Excel.ListObject candidate in sheet.ListObjects)
            {
                if (FriendlyAddress(candidate.Range) == address) { table = candidate; break; }
                if (app.Intersect(candidate.Range, range) != null)
                    return Protocol.Fail(req.Id, "Filter the full table range when a selection overlaps a table.", "FILTER_CONFLICT");
            }

            var filter = table == null ? sheet.AutoFilter : table.AutoFilter;
            if (table == null && filter != null && FriendlyAddress(filter.Range) != address)
                return Protocol.Fail(req.Id, "Another AutoFilter range is active. Use its exact range first.", "FILTER_CONFLICT");
            if (operation == "clear")
            {
                if (filter == null || !filter.FilterMode)
                    return Protocol.Ok(req.Id, "No filter criteria are active in " + address + ".");
                filter.ShowAllData();
                return Protocol.Ok(req.Id, "Cleared filters in " + address + ".");
            }
            var field = Protocol.Index(req, "column", range.Columns.Count);
            var criteria = Protocol.Text(req, "criteria");
            if (req.Params.ContainsKey("criteria2"))
            {
                var second = Protocol.Text(req, "criteria2");
                var join = Protocol.Choice(req, "join", "and", "or");
                range.AutoFilter(field, criteria, join == "and" ? Excel.XlAutoFilterOperator.xlAnd : Excel.XlAutoFilterOperator.xlOr, second);
            }
            else range.AutoFilter(field, criteria);
            return Protocol.Ok(req.Id, "Applied a range filter.");
        }

        internal static Dictionary<string, object> ClearRange(Excel.Application app, BridgeRequest req)
        {
            var mode = Protocol.Choice(req, "mode", "contents", "values", "formulas", "formats");
            var range = EditingRange(app, req);
            if (mode == "contents") range.ClearContents();
            else if (mode == "formats") range.ClearFormats();
            else
            {
                Excel.Range matching = null;
                try
                {
                    matching = range.SpecialCells(mode == "values"
                        ? Excel.XlCellType.xlCellTypeConstants : Excel.XlCellType.xlCellTypeFormulas);
                }
                catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800A03EC)) { }
                if (matching != null) app.Intersect(range, matching)?.ClearContents();
            }
            return Protocol.Ok(req.Id, "Cleared " + mode + " in " + FriendlyAddress(range) + ".");
        }

        internal static Dictionary<string, object> EditWorksheet(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "copy", "move", "hide", "show");
            var sheet = ResolveSheet(app, Protocol.Text(req, "sheet"));
            var name = sheet.Name;
            if (operation == "hide" || operation == "show")
            {
                sheet.Visible = operation == "hide" ? Excel.XlSheetVisibility.xlSheetHidden : Excel.XlSheetVisibility.xlSheetVisible;
                return Protocol.Ok(req.Id, operation + " " + name + ".");
            }
            var workbook = RequireWorkbook(app);
            var destination = ResolveSheet(app, Protocol.Text(req, "anchor"));
            if (operation == "move" && destination.Name == name)
                return Protocol.Fail(req.Id, "Choose a different anchor worksheet.", "INVALID_PARAMS");
            if (operation == "move")
            {
                if (Protocol.GetBool(req.Params, "after")) sheet.Move(After: destination);
                else sheet.Move(Before: destination);
            }
            else
            {
                var oldNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
                foreach (Excel.Worksheet previous in workbook.Worksheets) oldNames.Add(previous.Name);
                if (Protocol.GetBool(req.Params, "after")) sheet.Copy(After: destination);
                else sheet.Copy(Before: destination);
                if (!DocumentTarget.SameObject(workbook, app.ActiveWorkbook))
                    return Protocol.Fail(req.Id, "Excel changed the active workbook during the copy.", "DOCUMENT_CHANGED");
                string copyName = null;
                foreach (Excel.Worksheet candidate in workbook.Worksheets)
                {
                    if (oldNames.Contains(candidate.Name)) continue;
                    if (copyName != null)
                        return Protocol.Ok(req.Id, "The worksheet was copied. Read the current sheet names before a follow-up edit.");
                    copyName = candidate.Name;
                }
                if (copyName == null)
                    return Protocol.Ok(req.Id, "Excel completed the copy. Read the current sheet names before a follow-up edit.");
                name = copyName;
            }
            return Protocol.Ok(req.Id, operation + " " + name + ".");
        }

        internal static Dictionary<string, object> VisualConditionalFormat(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "add", "update");
            var kind = Protocol.Choice(req, "kind", "scale", "bar", "icons");
            var range = EditingRange(app, req);
            var workbook = RequireWorkbook(app);
            var rules = range.FormatConditions;
            var low = Protocol.GetColor(req.Params, "low");
            var mid = Protocol.GetColor(req.Params, "mid");
            var high = Protocol.GetColor(req.Params, "high");
            var color = Protocol.GetColor(req.Params, "color");
            var set = req.Params.ContainsKey("iconSet")
                ? (Excel.XlIconSet?)Protocol.OfficeEnum<Excel.XlIconSet>(req, "iconSet", "xl") : null;
            Excel.IconSet selectedIconSet = set.HasValue ? (Excel.IconSet)workbook.IconSets[set.Value] : null;
            dynamic rule = null;
            if (operation == "update")
            {
                rule = rules.Item(Protocol.Index(req, "index", rules.Count));
                Excel.Range applies = rule.AppliesTo;
                if (FriendlyAddress(applies) != FriendlyAddress(range))
                    return Protocol.Fail(req.Id, "Use the rule's full appliesTo range.", "INVALID_PARAMS");
            }
            try
            {
                switch (kind)
                {
                    case "scale":
                        var scale = operation == "add" ? rules.AddColorScale(mid.HasValue ? 3 : 2) : rule as Excel.ColorScale;
                        if (scale == null || (mid.HasValue && scale.ColorScaleCriteria.Count != 3))
                            return Protocol.Fail(req.Id, "Select a matching color scale rule.", "INVALID_PARAMS");
                        rule = scale;
                        if (low.HasValue) scale.ColorScaleCriteria[1].FormatColor.Color = low.Value;
                        if (mid.HasValue) scale.ColorScaleCriteria[2].FormatColor.Color = mid.Value;
                        if (high.HasValue) scale.ColorScaleCriteria[scale.ColorScaleCriteria.Count].FormatColor.Color = high.Value;
                        break;
                    case "bar":
                        var bar = operation == "add" ? rules.AddDatabar() : rule as Excel.Databar;
                        if (bar == null) return Protocol.Fail(req.Id, "Select a data bar rule.", "INVALID_PARAMS");
                        rule = bar;
                        if (color.HasValue) bar.BarColor.Color = color.Value;
                        if (req.Params.ContainsKey("showValue")) bar.ShowValue = Protocol.GetBool(req.Params, "showValue");
                        break;
                    case "icons":
                        var icons = operation == "add" ? rules.AddIconSetCondition() : rule as Excel.IconSetCondition;
                        if (icons == null) return Protocol.Fail(req.Id, "Select an icon set rule.", "INVALID_PARAMS");
                        rule = icons;
                        if (selectedIconSet != null) icons.IconSet = selectedIconSet;
                        if (req.Params.ContainsKey("showValue")) icons.ShowIconOnly = !Protocol.GetBool(req.Params, "showValue");
                        if (req.Params.ContainsKey("reverse")) icons.ReverseOrder = Protocol.GetBool(req.Params, "reverse");
                        break;
                }
            }
            catch
            {
                if (operation == "add" && rule != null) rule.Delete();
                throw;
            }
            return Protocol.Ok(req.Id, "Saved the visual conditional formatting rule.");
        }

        internal static Dictionary<string, object> EditPivot(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "refresh", "field", "aggregate");
            var sheet = ResolveSheet(app, Protocol.GetString(req.Params, "sheet"));
            var tables = (Excel.PivotTables)sheet.PivotTables();
            if (operation == "list")
            {
                var items = new List<object>();
                foreach (Excel.PivotTable p in tables)
                    items.Add(new Dictionary<string, object> { ["name"] = p.Name, ["range"] = FriendlyAddress(p.TableRange2) });
                return Protocol.Ok(req.Id, "Listed pivot tables.", new Dictionary<string, object> { ["tables"] = items });
            }
            var table = tables.Item(Protocol.Text(req, "name"));
            if (operation == "refresh")
                return table.RefreshTable() ? Protocol.Ok(req.Id, "Refreshed pivot table.") :
                    Protocol.Fail(req.Id, "Excel did not refresh the pivot table.", "COM_ERROR");
            var name = Protocol.Text(req, "field");
            if (operation == "aggregate")
            {
                var aggregation = Protocol.OfficeEnum<Excel.XlConsolidationFunction>(req, "function", "xl");
                ((Excel.PivotField)((Excel.PivotFields)table.DataFields).Item(name)).Function = aggregation;
            }
            else
            {
                var area = Protocol.OfficeEnum<Excel.XlPivotFieldOrientation>(req, "orientation", "xl");
                ((Excel.PivotField)((Excel.PivotFields)table.PivotFields()).Item(name)).Orientation = area;
            }
            return Protocol.Ok(req.Id, "Updated pivot table field.");
        }

        internal static Dictionary<string, object> EditPowerQuery(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "list", "read", "update", "refresh");
            var workbook = RequireWorkbook(app);
            dynamic book = workbook;
            dynamic queries = book.Queries;
            if (operation == "list")
            {
                var names = new List<string>();
                foreach (dynamic query in queries) names.Add((string)query.Name);
                return Protocol.Ok(req.Id, "Listed Power Query definitions.",
                    new Dictionary<string, object> { ["names"] = names });
            }
            var name = Protocol.Text(req, "name");
            dynamic target = queries.Item(name);
            if (operation == "read")
                return Protocol.Ok(req.Id, "Read the query definition.",
                    new Dictionary<string, object> { ["formula"] = (string)target.Formula });
            if (operation == "update")
            {
                target.Formula = Protocol.Text(req, "formula");
                return Protocol.Ok(req.Id, "Saved the query definition.");
            }
            try
            {
                target.Refresh();
                return Protocol.Ok(req.Id, "Requested refresh for the selected query.");
            }
            catch (Microsoft.CSharp.RuntimeBinder.RuntimeBinderException) { }
            catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x80020003) ||
                                          ex.ErrorCode == unchecked((int)0x80020006)) { }

            // Older hosts expose the connection refresh, but not WorkbookQuery.Refresh.
            var matched = new List<Excel.WorkbookConnection>();
            foreach (Excel.WorkbookConnection connection in workbook.Connections)
            {
                if (connection.Type != Excel.XlConnectionType.xlConnectionTypeOLEDB) continue;
                if (IsQueryConnection(connection.OLEDBConnection.Connection as string, name))
                    matched.Add(connection);
            }
            if (matched.Count == 0)
                return Protocol.Fail(req.Id, "Load this query to an Excel connection or table before refreshing it on this version of Excel.", "NO_QUERY_CONNECTION");
            if (matched.Count != 1)
                return Protocol.Fail(req.Id, "More than one connection matches the query. Refresh the intended connection in Excel.", "AMBIGUOUS_QUERY_CONNECTION");
            matched[0].Refresh();
            return Protocol.Ok(req.Id, "Requested refresh for the selected query connection.");
        }

        private static bool IsQueryConnection(string connection, string name)
        {
            if (string.IsNullOrWhiteSpace(connection)) return false;
            if (connection.StartsWith("OLEDB;", StringComparison.OrdinalIgnoreCase))
                connection = connection.Substring(6);
            var options = new DbConnectionStringBuilder();
            try { options.ConnectionString = connection; }
            catch (ArgumentException) { return false; }

            return options.TryGetValue("Provider", out var provider) &&
                   string.Equals(provider as string, "Microsoft.Mashup.OleDb.1", StringComparison.OrdinalIgnoreCase) &&
                   options.TryGetValue("Data Source", out var source) &&
                   string.Equals(source as string, "$Workbook$", StringComparison.OrdinalIgnoreCase) &&
                   options.TryGetValue("Location", out var location) &&
                   string.Equals(location as string, name, StringComparison.OrdinalIgnoreCase);
        }

        internal static Dictionary<string, object> CheckpointWorkbook(Excel.Application app, BridgeRequest req)
        {
            var book = RequireWorkbook(app);
            try
            {
                if (book.Permission.Enabled)
                    return Protocol.Fail(req.Id, "Workbook rights management is enabled.", "RESTRICTED");
            }
            catch (COMException)
            {
                return Protocol.Fail(req.Id, "Excel could not verify workbook rights. Use the organization-approved recovery or backup workflow.", "RIGHTS_UNVERIFIED");
            }
            var raw = Protocol.Text(req, "path");
            if (!Path.IsPathRooted(raw))
                return Protocol.Fail(req.Id, "Provide an absolute backup path.", "INVALID_PARAMS");
            var path = Path.GetFullPath(raw);
            var extension = Path.GetExtension(path);
            var expected = Path.GetExtension(book.Name);
            if (string.IsNullOrEmpty(expected) && book.FileFormat == Excel.XlFileFormat.xlOpenXMLWorkbook)
                expected = ".xlsx";
            if (!string.Equals(extension, expected, StringComparison.OrdinalIgnoreCase) ||
                !new HashSet<string>(StringComparer.OrdinalIgnoreCase) { ".xlsx", ".xlsm", ".xlsb", ".xls" }.Contains(extension))
                return Protocol.Fail(req.Id, "Use a backup filename with the current Excel workbook format.", "INVALID_PARAMS");
            if (File.Exists(path))
                return Protocol.Fail(req.Id, "The backup path already exists. Choose a new filename.", "FILE_EXISTS");
            book.SaveCopyAs(path);
            return Protocol.Ok(req.Id, "Saved a recovery copy. Open this copy to recover the workbook state before subsequent edits.",
                new Dictionary<string, object> { ["path"] = path });
        }

        internal static Dictionary<string, object> EditValidation(Excel.Application app, BridgeRequest req)
        {
            var operation = Protocol.Choice(req, "operation", "read", "add", "update", "delete");
            var range = EditingRange(app, req);
            var rule = range.Validation;
            if (operation == "read")
            {
                if (range.CountLarge > 100)
                    return Protocol.Fail(req.Id, "Read validation on at most 100 cells per call.", "INVALID_PARAMS");
                var items = new List<object>();
                foreach (Excel.Range cell in range.Cells)
                {
                    var cellRule = cell.Validation;
                    Excel.XlDVType cellType;
                    try { cellType = (Excel.XlDVType)cellRule.Type; }
                    catch (COMException ex) when (ex.ErrorCode == unchecked((int)0x800A03EC)) { continue; }
                    items.Add(new Dictionary<string, object> { ["address"] = FriendlyAddress(cell), ["type"] = cellType.ToString(),
                        ["formula1"] = cellRule.Formula1, ["formula2"] = cellRule.Formula2,
                        ["showError"] = cellRule.ShowError });
                }
                return Protocol.Ok(req.Id, "Read validation rules.",
                    new Dictionary<string, object> { ["rules"] = items });
            }
            if (operation == "delete")
            {
                rule.Delete();
                return Protocol.Ok(req.Id, "Removed validation from " + FriendlyAddress(range));
            }

            var type = Protocol.OfficeEnum<Excel.XlDVType>(req, "type", "xlValidate");
            var formula1 = Protocol.Text(req, "formula1");
            var formula2 = Protocol.GetString(req.Params, "formula2");
            var usesComparison = type != Excel.XlDVType.xlValidateList && type != Excel.XlDVType.xlValidateCustom;
            var comparison = usesComparison
                ? (object)Protocol.OfficeEnum<Excel.XlFormatConditionOperator>(req, "comparison", "xl") : Type.Missing;
            if ((Equals(comparison, Excel.XlFormatConditionOperator.xlBetween) ||
                Equals(comparison, Excel.XlFormatConditionOperator.xlNotBetween)) && string.IsNullOrWhiteSpace(formula2))
                return Protocol.Fail(req.Id, "This comparison requires formula2.", "INVALID_PARAMS");
            var second = (object)formula2 ?? Type.Missing;
            if (operation == "add") rule.Add(type, Excel.XlDVAlertStyle.xlValidAlertStop, comparison, formula1, second);
            else rule.Modify(type, Excel.XlDVAlertStyle.xlValidAlertStop, comparison, formula1, second);
            if (type == Excel.XlDVType.xlValidateList) rule.InCellDropdown = true;
            rule.ShowError = true;
            return Protocol.Ok(req.Id, "Saved validation for " + FriendlyAddress(range));
        }
    }
}
