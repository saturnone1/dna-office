/// <reference types="office-js" />
import { fail, type Args, type Result } from "./actions"
import {
  ok,
  text,
  num,
  integer,
  bool,
  choice,
  matrix,
  pdf,
  boundedJson,
  InputError,
  errorResult,
} from "./shared"
const supports = (v: string) =>
  Office.context.requirements.isSetSupported("ExcelApi", v)
export function capabilities(): string[] {
  const names = supports("1.1")
    ? [
        "ping",
        "read_range",
        "read_sheet_names",
        "read_table",
        "read_selection",
        "read_workbook_context",
        "read_workbook_snapshot",
        "write_range",
        "write_formula",
        "create_sheet",
        "rename_sheet",
        "delete_sheet",
        "format_range",
        "create_table",
        "add_table_row",
        "create_chart",
        "configure_chart",
        "calculate",
      ]
    : []
  if (supports("1.2")) names.push("protect_sheet", "sort_table", "auto_fit")
  if (supports("1.7")) names.push("protect_workbook", "configure_chart_pro")
  if (supports("1.8")) names.push("create_pivot_table")
  if (supports("1.9")) names.push("capture_range", "page_setup")
  if (supports("1.10")) names.push("create_slicer")
  if (Office.context.requirements.isSetSupported("ExcelApiDesktop", "1.1"))
    names.push("evaluate")
  if (Office.context.requirements.isSetSupported("PdfFile", "1.1"))
    names.push("export_pdf")
  return names
}
const readActions = new Set([
  "ping",
  "read_range",
  "read_sheet_names",
  "read_table",
  "read_selection",
  "read_workbook_context",
  "read_workbook_snapshot",
  "capture_range",
  "evaluate",
  "export_pdf",
])
function address(value: string): string {
  // Deliberately accept one local A1 rectangle only. Never resolve external books, names or entire columns.
  const m =
    /^\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6})(?::\$?([A-Za-z]{1,3})\$?([1-9]\d{0,6}))?$/.exec(
      value
    )
  const col = (s: string) =>
    [...s.toUpperCase()].reduce((v, c) => v * 26 + c.charCodeAt(0) - 64, 0)
  if (!m) throw new InputError("Use a single local A1 range, e.g. A1:C20")
  const c1 = col(m[1]),
    r1 = Number(m[2]),
    c2 = col(m[3] ?? m[1]),
    r2 = Number(m[4] ?? m[2])
  if (
    c2 < c1 ||
    r2 < r1 ||
    c2 > 16384 ||
    r2 > 1048576 ||
    (c2 - c1 + 1) * (r2 - r1 + 1) > 20000
  )
    throw new InputError("Range is invalid or exceeds 20,000 cells")
  return value
}
function sheetName(value: string): string {
  if (
    !value ||
    value.length > 31 ||
    /[\\/?*[\]:]/.test(value) ||
    /^'|'$/.test(value)
  )
    throw new InputError("Invalid worksheet name")
  return value
}
function color(a: Args, key: string): string {
  const value = text(a, key)
  if (!/^#[0-9a-f]{6}$/i.test(value))
    throw new InputError(`Use #RRGGBB for ${key}`)
  return value
}
const chartTypes: Record<string, Excel.ChartType> = {
  bar: "BarClustered" as Excel.ChartType,
  column: "ColumnClustered" as Excel.ChartType,
  line: "Line" as Excel.ChartType,
  lineMarkers: "LineMarkers" as Excel.ChartType,
  pie: "Pie" as Excel.ChartType,
  doughnut: "Doughnut" as Excel.ChartType,
  area: "Area" as Excel.ChartType,
  scatter: "XYScatter" as Excel.ChartType,
  radar: "Radar" as Excel.ChartType,
}
function chartType(value: string): Excel.ChartType {
  if (!chartTypes[value]) throw new InputError("Invalid chart type")
  return chartTypes[value]
}
async function readRange(
  ctx: Excel.RequestContext,
  range: Excel.Range
): Promise<Record<string, unknown>> {
  range.load("address,rowCount,columnCount")
  await ctx.sync()
  if (range.rowCount * range.columnCount > 20000)
    throw new InputError("Read exceeds 20,000 cells; specify a smaller range")
  range.load("values,formulas,numberFormat")
  await ctx.sync()
  return {
    address: range.address,
    values: range.values,
    formulas: range.formulas,
    numberFormat: range.numberFormat,
  }
}
async function preview(
  ctx: Excel.RequestContext,
  sheet: Excel.Worksheet,
  rows = 80,
  cols = 30
): Promise<Excel.Range> {
  const used = sheet.getUsedRange()
  used.load("rowIndex,columnIndex,rowCount,columnCount")
  await ctx.sync()
  const column = (index: number) => {
    let n = index + 1,
      result = ""
    while (n) {
      n--
      result = String.fromCharCode(65 + (n % 26)) + result
      n = Math.floor(n / 26)
    }
    return result
  }
  return sheet.getRange(
    `${column(used.columnIndex)}${used.rowIndex + 1}:${column(used.columnIndex + Math.min(cols, used.columnCount) - 1)}${used.rowIndex + Math.min(rows, used.rowCount)}`
  )
}
export async function execute(
  action: string,
  a: Args,
  verify: () => Promise<void>
): Promise<Result> {
  try {
    if (!capabilities().includes(action))
      return fail(
        `Unsupported Excel Office.js API: ${action}`,
        "UNSUPPORTED_API"
      )
    await verify()
    if (action === "export_pdf") {
      if (a.sheet !== undefined)
        throw new InputError(
          "Office.js PDF export exports the complete workbook; omit sheet"
        )
      return await pdf(verify)
    }
    return await Excel.run(async (ctx) => {
      const book = ctx.workbook
      const sheet = () =>
        a.sheet === undefined
          ? book.worksheets.getActiveWorksheet()
          : book.worksheets.getItem(text(a, "sheet"))
      const range = (key = "range") => sheet().getRange(address(text(a, key)))
      const done = async (summary: string) => {
        await verify()
        await ctx.sync()
        return ok(summary)
      }
      if (action === "ping") return ok("Excel Office.js connected")
      if (
        action === "read_sheet_names" ||
        action === "read_workbook_context" ||
        action === "read_workbook_snapshot"
      ) {
        book.worksheets.load("items/name,items/id,items/visibility")
        const active = book.worksheets.getActiveWorksheet()
        active.load("name")
        await ctx.sync()
        const sheets: Record<string, unknown>[] = []
        for (const s of book.worksheets.items) {
          const item: Record<string, unknown> = {
            name: s.name,
            id: s.id,
            visibility: s.visibility,
          }
          if (action === "read_workbook_snapshot" && sheets.length < 20)
            item.preview = await readRange(ctx, await preview(ctx, s, 20, 15))
          sheets.push(item)
        }
        await verify()
        return ok("Workbook context read", {
          text: boundedJson({
            activeSheet: active.name,
            sheets,
            previewSheetLimit: 20,
          }),
        })
      }
      if (["read_range", "read_selection", "read_table"].includes(action)) {
        const r =
          action === "read_selection"
            ? book.getSelectedRange()
            : action === "read_table"
              ? sheet().tables.getItem(text(a, "tableName")).getRange()
              : a.range === undefined
                ? await preview(ctx, sheet())
                : range()
        const data = await readRange(ctx, r)
        await verify()
        return ok("Cells read", { text: boundedJson(data) })
      }
      if (action === "write_range" || action === "write_formula") {
        const r = range(action === "write_formula" ? "cell" : "range")
        const values = action === "write_range" ? matrix(a) : null
        const formula = action === "write_formula" ? text(a, "formula") : ""
        if (action === "write_formula" && !formula.startsWith("="))
          throw new InputError("formula must start with =")
        r.load("rowCount,columnCount")
        await ctx.sync()
        if (
          values
            ? r.rowCount !== values.length || r.columnCount !== values[0].length
            : r.rowCount !== 1 || r.columnCount !== 1
        )
          throw new InputError(
            "Values must exactly match the target range; formula requires one cell"
          )
        await verify()
        if (values)
          r.values = values.map((row) =>
            row.map((v) =>
              typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v
            )
          )
        else r.formulas = [[formula]]
        return await done("Cells updated")
      }
      if (action === "create_sheet") {
        const name =
          a.name === undefined ? undefined : sheetName(text(a, "name"))
        book.worksheets.add(name)
        return await done("Worksheet created")
      }
      if (action === "rename_sheet") {
        const name = sheetName(text(a, "newName"))
        const s =
          a.currentName === undefined
            ? book.worksheets.getActiveWorksheet()
            : book.worksheets.getItem(text(a, "currentName"))
        s.name = name
        return await done("Worksheet renamed")
      }
      if (action === "delete_sheet") {
        const name = text(a, "name")
        book.worksheets.load("items/name,items/visibility")
        await ctx.sync()
        const target = book.worksheets.items.find((s) => s.name === name)
        if (!target) throw new InputError("Worksheet not found")
        if (
          target.visibility === "Visible" &&
          book.worksheets.items.filter((s) => s.visibility === "Visible")
            .length <= 1
        )
          throw new InputError("Cannot delete the last visible worksheet")
        target.delete()
        return await done("Worksheet deleted")
      }
      if (action === "format_range") {
        const r = range()
        // Validate every optional property before queueing any mutation.
        const bold = a.bold === undefined ? undefined : bool(a, "bold"),
          italic = a.italic === undefined ? undefined : bool(a, "italic")
        const fill = a.fill === undefined ? undefined : color(a, "fill"),
          font = a.font_color === undefined ? undefined : color(a, "font_color")
        const size =
          a.font_size === undefined
            ? undefined
            : num(a, "font_size", 11, 1, 409)
        const format =
          a.number_format === undefined ? undefined : text(a, "number_format")
        r.load("rowCount,columnCount")
        await ctx.sync()
        await verify()
        if (bold !== undefined) r.format.font.bold = bold
        if (italic !== undefined) r.format.font.italic = italic
        if (fill !== undefined) r.format.fill.color = fill
        if (font !== undefined) r.format.font.color = font
        if (size !== undefined) r.format.font.size = size
        if (format !== undefined) {
          r.numberFormat = Array.from({ length: r.rowCount }, () =>
            Array(r.columnCount).fill(format)
          )
        }
        return await done("Range formatted")
      }
      if (action === "create_table") {
        const r = range(),
          headers = bool(a, "has_headers", true),
          name = a.name === undefined ? "" : text(a, "name")
        if (name && !/^[A-Za-z_][A-Za-z0-9_]{0,254}$/.test(name))
          throw new InputError("Invalid table name")
        const table = sheet().tables.add(r, headers)
        if (name) table.name = name
        return await done("Table created")
      }
      if (action === "add_table_row") {
        const values = matrix(a),
          table = sheet().tables.getItem(text(a, "tableName"))
        table.columns.load("items")
        await ctx.sync()
        if (table.columns.items.length !== values[0].length)
          throw new InputError("Row width does not match table")
        table.rows.add(
          undefined,
          values.map((row) =>
            row.map((v) =>
              typeof v === "string" && /^[=+\-@]/.test(v) ? "'" + v : v
            )
          )
        )
        return await done("Table rows appended")
      }
      if (action === "sort_table") {
        const table = sheet().tables.getItem(text(a, "tableName")),
          name = text(a, "column"),
          ascending = bool(a, "ascending", true)
        table.columns.load("items/name,items/index")
        await ctx.sync()
        const column = table.columns.items.find((c) => c.name === name)
        if (!column) throw new InputError("Table column not found")
        table.sort.apply([{ key: column.index, ascending }])
        return await done("Table sorted")
      }
      if (action === "create_chart") {
        const type = chartType(text(a, "type")),
          data = range("data_range"),
          title = a.title === undefined ? undefined : text(a, "title")
        const pos =
          a.position === undefined ? undefined : address(text(a, "position"))
        const chart = sheet().charts.add(type, data, "Auto")
        if (title !== undefined) {
          chart.title.text = title
          chart.title.visible = true
        }
        if (pos) {
          const [start, end] = pos.split(":")
          chart.setPosition(start, end)
        }
        return await done("Chart created")
      }
      if (action === "configure_chart") {
        const chart = sheet().charts.getItem(text(a, "chartName")),
          title = a.title === undefined ? undefined : text(a, "title"),
          legend = a.legend === undefined ? undefined : bool(a, "legend")
        if (title !== undefined) {
          chart.title.text = title
          chart.title.visible = true
        }
        if (legend !== undefined) chart.legend.visible = legend
        return await done("Chart configured")
      }
      if (action === "auto_fit") {
        const r = range()
        r.format.autofitColumns()
        r.format.autofitRows()
        return await done("Range fitted")
      }
      if (action === "calculate") {
        book.application.calculate("Full")
        return await done("Workbook recalculated")
      }
      if (action === "evaluate") {
        const expression = text(a, "expression")
        const result = sheet().evaluate(
          expression.startsWith("=") ? expression : "=" + expression
        )
        await ctx.sync()
        await verify()
        return ok("Expression evaluated", {
          text: boundedJson({ value: result.value }),
        })
      }
      if (action === "capture_range") {
        const r = bool(a, "selection")
          ? book.getSelectedRange()
          : a.range === undefined
            ? await preview(
                ctx,
                sheet(),
                integer(a, "maxRows", 80, 1, 300),
                integer(a, "maxCols", 30, 1, 100)
              )
            : range()
        r.load("rowCount,columnCount")
        await ctx.sync()
        if (r.rowCount * r.columnCount > 20000)
          throw new InputError("Capture exceeds 20,000 cells")
        const image = r.getImage()
        await ctx.sync()
        await verify()
        if (image.value.length > 8 * 1024 * 1024)
          throw new InputError("Captured image is too large")
        return ok("Cell image captured (cell rendering only)", {
          image: `data:image/png;base64,${image.value}`,
        })
      }
      if (action === "protect_workbook") {
        const password = text(a, "password", ""),
          unprotect = bool(a, "unprotect")
        if (bool(a, "windows") || !bool(a, "structure", true))
          throw new InputError(
            "Office.js supports workbook structure protection only"
          )
        if (unprotect) book.protection.unprotect(password)
        else book.protection.protect(password)
        return await done("Workbook protection updated")
      }
      if (action === "protect_sheet") {
        const password = text(a, "password", ""),
          unprotect = bool(a, "unprotect")
        const keys: Record<string, keyof Excel.WorksheetProtectionOptions> = {
          formatCells: "allowFormatCells",
          formatColumns: "allowFormatColumns",
          formatRows: "allowFormatRows",
          insertColumns: "allowInsertColumns",
          insertRows: "allowInsertRows",
          insertHyperlinks: "allowInsertHyperlinks",
          deleteColumns: "allowDeleteColumns",
          deleteRows: "allowDeleteRows",
          sort: "allowSort",
          autofilter: "allowAutoFilter",
          pivottables: "allowPivotTables",
        }
        const allow = a.allow ?? []
        if (
          !Array.isArray(allow) ||
          allow.some((k) => typeof k !== "string" || !keys[k])
        )
          throw new InputError("Invalid protection allowance")
        if (password && !supports("1.7"))
          throw new InputError("Password protection requires ExcelApi 1.7")
        const options: Excel.WorksheetProtectionOptions = {}
        for (const key of allow) Object.assign(options, { [keys[key]]: true })
        if (unprotect) sheet().protection.unprotect(password)
        else sheet().protection.protect(options, password)
        return await done("Worksheet protection updated")
      }
      return await advanced(action, a, ctx, verify)
    })
  } catch (error) {
    return errorResult(error, readActions.has(action))
  }
}
async function advanced(
  action: string,
  a: Args,
  ctx: Excel.RequestContext,
  verify: () => Promise<void>
): Promise<Result> {
  const book = ctx.workbook
  const source = (key: string) =>
    a[key] === undefined
      ? book.worksheets.getActiveWorksheet()
      : book.worksheets.getItem(text(a, key))
  const done = async (summary: string) => {
    await verify()
    await ctx.sync()
    return ok(summary)
  }
  if (action === "page_setup") {
    const layout = source("sheet").pageLayout
    const orientation =
      a.orientation === undefined
        ? undefined
        : choice(a, "orientation", ["portrait", "landscape"] as const)
    const paper =
      a.paperSize === undefined
        ? undefined
        : choice(a, "paperSize", ["letter", "legal", "a4", "a3", "a5"] as const)
    const area = a.printArea === undefined ? undefined : text(a, "printArea")
    if (area) address(area)
    const wide =
      a.fitToPagesWide === undefined
        ? undefined
        : integer(a, "fitToPagesWide", 1, 0, 1000)
    const tall =
      a.fitToPagesTall === undefined
        ? undefined
        : integer(a, "fitToPagesTall", 1, 0, 1000)
    const margins = a.margins as Args | undefined
    const marginOptions: Excel.PageLayoutMarginOptions = {}
    if (margins !== undefined) {
      if (
        !margins ||
        typeof margins !== "object" ||
        Array.isArray(margins) ||
        Object.keys(margins).some(
          (k) => !["left", "right", "top", "bottom"].includes(k)
        )
      )
        throw new InputError("Invalid margins")
      for (const k of ["left", "right", "top", "bottom"] as const)
        if (margins[k] !== undefined)
          marginOptions[k] = num(margins, k, 0, 0, 50)
    }
    const flags: Record<string, boolean> = {}
    for (const k of [
      "printGridlines",
      "printHeadings",
      "centerHorizontally",
    ] as const)
      if (a[k] !== undefined) flags[k] = bool(a, k)
    if (orientation)
      layout.orientation = orientation === "portrait" ? "Portrait" : "Landscape"
    if (paper)
      layout.paperSize = (
        {
          letter: "Letter",
          legal: "Legal",
          a4: "A4",
          a3: "A3",
          a5: "A5",
        } as const
      )[paper]
    if (area !== undefined) layout.setPrintArea(area)
    if (wide !== undefined || tall !== undefined)
      layout.zoom = {
        horizontalFitToPages: wide ?? 0,
        verticalFitToPages: tall ?? 0,
      }
    if (margins) layout.setPrintMargins("Centimeters", marginOptions)
    if (flags.printGridlines !== undefined)
      layout.printGridlines = flags.printGridlines
    if (flags.printHeadings !== undefined)
      layout.printHeadings = flags.printHeadings
    if (flags.centerHorizontally !== undefined)
      layout.centerHorizontally = flags.centerHorizontally
    return await done("Page layout updated")
  }
  if (action === "create_pivot_table") {
    const s = source("sourceSheet"),
      r = s.getRange(address(text(a, "sourceRange")))
    const destCell = address(text(a, "destCell", "A3"))
    if (destCell.includes(":"))
      throw new InputError("destCell must be one cell")
    const destName =
      a.destSheet === undefined ? undefined : sheetName(text(a, "destSheet"))
    const name = text(a, "name", `DnAPivot${Date.now()}`)
    if (!/^[A-Za-z_][A-Za-z0-9_]{0,254}$/.test(name))
      throw new InputError("Invalid PivotTable name")
    const headers = r.getRow(0)
    headers.load("values")
    await ctx.sync()
    const fields = headers.values[0].map(String)
    if (fields.some((x) => !x) || new Set(fields).size !== fields.length)
      throw new InputError("Pivot source needs unique, nonempty headers")
    const groups: Record<string, string[]> = {}
    for (const key of ["rows", "columns", "filters"]) {
      const v = a[key] ?? []
      if (
        !Array.isArray(v) ||
        v.some((x) => typeof x !== "string" || !fields.includes(x)) ||
        new Set(v).size !== v.length
      )
        throw new InputError(`Invalid pivot ${key}`)
      groups[key] = v
    }
    const aggregates: Record<string, Excel.AggregationFunction> = {
      sum: "Sum" as Excel.AggregationFunction,
      count: "Count" as Excel.AggregationFunction,
      countnums: "CountNumbers" as Excel.AggregationFunction,
      average: "Average" as Excel.AggregationFunction,
      max: "Max" as Excel.AggregationFunction,
      min: "Min" as Excel.AggregationFunction,
      product: "Product" as Excel.AggregationFunction,
      stdev: "StandardDeviation" as Excel.AggregationFunction,
      stdevp: "StandardDeviationP" as Excel.AggregationFunction,
      var: "Variance" as Excel.AggregationFunction,
      varp: "VarianceP" as Excel.AggregationFunction,
    }
    const values = a.values ?? []
    if (
      !Array.isArray(values) ||
      values.some(
        (v) =>
          !v ||
          typeof v !== "object" ||
          !fields.includes(v.field) ||
          !aggregates[v.function ?? "sum"]
      )
    )
      throw new InputError("Invalid pivot values")
    await verify()
    const dest =
      destName === undefined
        ? book.worksheets.add()
        : book.worksheets.getItem(destName)
    const pivot = dest.pivotTables.add(name, r, dest.getRange(destCell))
    for (const field of groups.rows)
      pivot.rowHierarchies.add(pivot.hierarchies.getItem(field))
    for (const field of groups.columns)
      pivot.columnHierarchies.add(pivot.hierarchies.getItem(field))
    for (const field of groups.filters)
      pivot.filterHierarchies.add(pivot.hierarchies.getItem(field))
    for (const value of values)
      pivot.dataHierarchies.add(
        pivot.hierarchies.getItem(value.field)
      ).summarizeBy = aggregates[value.function ?? "sum"]
    return await done("PivotTable created")
  }
  if (action === "create_slicer") {
    const s = source("sourceSheet"),
      kind = choice(a, "sourceType", ["table", "pivot"] as const, "table")
    const field = text(a, "field"),
      name = text(a, "sourceName")
    const data =
      kind === "table" ? s.tables.getItem(name) : s.pivotTables.getItem(name)
    const dest =
      a.destSheet === undefined
        ? s
        : book.worksheets.getItem(text(a, "destSheet"))
    const anchor = dest.getRange(address(text(a, "destCell", "H2")))
    const caption = a.caption === undefined ? undefined : text(a, "caption"),
      slicerName = a.name === undefined ? undefined : text(a, "name")
    const width =
        a.width === undefined ? undefined : num(a, "width", 144, 1, 2000),
      height =
        a.height === undefined ? undefined : num(a, "height", 200, 1, 2000)
    anchor.load("left,top")
    await ctx.sync()
    let slicerField: string | Excel.PivotField = field
    if (kind === "pivot") {
      // Slicer.add accepts a PivotField object/ID, not a hierarchy caption.
      const fields = (data as Excel.PivotTable).hierarchies.getItem(
        field
      ).fields
      fields.load("items/id")
      await ctx.sync()
      if (fields.items.length !== 1)
        throw new InputError("Select one ungrouped pivot field for the slicer")
      slicerField = fields.items[0]
    }
    const slicer = book.slicers.add(data, slicerField, dest)
    slicer.left = anchor.left
    slicer.top = anchor.top
    if (caption !== undefined) slicer.caption = caption
    if (slicerName !== undefined) slicer.name = slicerName
    if (width !== undefined) slicer.width = width
    if (height !== undefined) slicer.height = height
    return await done("Slicer created")
  }
  if (action === "configure_chart_pro") {
    const charts = source("sheet").charts
    charts.load("items/name")
    await ctx.sync()
    const requested = text(a, "chart", "")
    const chart = !requested
      ? charts.items.length === 1
        ? charts.items[0]
        : undefined
      : /^\d+$/.test(requested)
        ? charts.items[Number(requested) - 1]
        : charts.items.find((c) => c.name === requested)
    if (!chart)
      throw new InputError("Specify an existing chart name or 1-based index")
    chart.series.load("items/name")
    await ctx.sync()
    const series = (v: unknown) => {
      const found =
        typeof v === "number" && Number.isInteger(v)
          ? chart.series.items[v - 1]
          : chart.series.items.find((s) => s.name === v)
      if (!found) throw new InputError("Series not found")
      return found
    }
    const types = a.seriesTypes ?? [],
      axes = a.secondaryAxis ?? [],
      trends = a.trendlines ?? []
    if (!Array.isArray(types) || !Array.isArray(axes) || !Array.isArray(trends))
      throw new InputError("Chart options must be arrays")
    const typeEdits = types.map((v) => {
      if (!v || typeof v !== "object")
        throw new InputError("Invalid series type")
      return { series: series(v.series), type: chartType(v.type) }
    })
    if (axes.length && !supports("1.8"))
      throw new InputError("Secondary axes require ExcelApi 1.8")
    const axisEdits = axes.map(series)
    const trendEdits = trends.map((v) => {
      if (!v || typeof v !== "object") throw new InputError("Invalid trendline")
      const type = choice(v, "type", [
        "linear",
        "exponential",
        "logarithmic",
        "polynomial",
        "power",
        "movingAverage",
      ] as const)
      if (
        !supports("1.8") &&
        ["forward", "backward", "displayEquation", "displayRSquared"].some(
          (k) => v[k] !== undefined
        )
      )
        throw new InputError("Trendline forecast/labels require ExcelApi 1.8")
      const settings: Excel.Interfaces.ChartTrendlineUpdateData = {
        type: (
          {
            linear: "Linear",
            exponential: "Exponential",
            logarithmic: "Logarithmic",
            polynomial: "Polynomial",
            power: "Power",
            movingAverage: "MovingAverage",
          } as const
        )[type],
      }
      if (v.order !== undefined)
        settings.polynomialOrder = integer(v, "order", 2, 2, 6)
      if (v.period !== undefined)
        settings.movingAveragePeriod = integer(v, "period", 2, 2, 255)
      if (v.forward !== undefined)
        settings.forwardPeriod = num(v, "forward", 0, 0, 10000)
      if (v.backward !== undefined)
        settings.backwardPeriod = num(v, "backward", 0, 0, 10000)
      if (v.displayEquation !== undefined)
        settings.showEquation = bool(v, "displayEquation")
      if (v.displayRSquared !== undefined)
        settings.showRSquared = bool(v, "displayRSquared")
      if (v.name !== undefined) settings.name = text(v, "name")
      return { series: series(v.series), settings }
    })
    for (const edit of typeEdits) edit.series.chartType = edit.type
    for (const s of axisEdits) s.axisGroup = "Secondary"
    for (const edit of trendEdits)
      edit.series.trendlines.add(edit.settings.type).set(edit.settings)
    return await done("Advanced chart options updated")
  }
  return fail("Unsupported action", "UNSUPPORTED_API")
}
