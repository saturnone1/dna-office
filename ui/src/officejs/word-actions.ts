/// <reference types="office-js" />
import { fail, type Args, type Result } from "./actions"
import {
  ok,
  text,
  bool,
  integer,
  choice,
  matrix,
  pdf,
  boundedJson,
  InputError,
  errorResult,
} from "./shared"
const supports = (v: string) =>
  Office.context.requirements.isSetSupported("WordApi", v)
export function capabilities(): string[] {
  const result = supports("1.1")
    ? ["read_document_snapshot", "read_text", "insert_text", "replace_text"]
    : []
  if (supports("1.3")) result.push("insert_table", "apply_style")
  if (Office.context.requirements.isSetSupported("PdfFile", "1.1"))
    result.push("export_pdf")
  return result
}
function style(a: Args): string {
  const value = text(a, "style", "")
  if (value && !supports("1.3"))
    throw new InputError("Locale-independent styles require WordApi 1.3")
  if (
    value &&
    ![
      "Normal",
      "Title",
      "Subtitle",
      "Quote",
      ...Array.from({ length: 9 }, (_, i) => `Heading${i + 1}`),
    ].includes(value)
  )
    throw new InputError("Use Normal, Title, Subtitle, Quote or Heading1–9")
  return value
}
export async function execute(
  action: string,
  a: Args,
  verify: () => Promise<void>
): Promise<Result> {
  const read = ["read_document_snapshot", "read_text", "export_pdf"].includes(
    action
  )
  try {
    if (!capabilities().includes(action))
      return fail(
        `Unsupported Word Office.js API: ${action}`,
        "UNSUPPORTED_API"
      )
    await verify()
    if (action === "export_pdf") return await pdf(verify)
    return await Word.run(async (ctx) => {
      const body = ctx.document.body
      if (
        action === "read_text" ||
        action === "read_document_snapshot" ||
        action === "apply_style"
      ) {
        const paragraphs = body.paragraphs
        // Fetch text for the requested window and bound the serialized response.
        paragraphs.load("items")
        await ctx.sync()
        if (action === "apply_style") {
          const value = style(a)
          if (!value) throw new InputError("style is required")
          if (a.startParagraph !== undefined || a.endParagraph !== undefined) {
            const first = integer(
              a,
              "startParagraph",
              1,
              1,
              paragraphs.items.length
            )
            const last = integer(
              a,
              "endParagraph",
              first,
              first,
              paragraphs.items.length
            )
            if (last - first > 299)
              throw new InputError("At most 300 paragraphs per style edit")
            await verify()
            for (let i = first - 1; i < last; i++)
              paragraphs.items[i].styleBuiltIn = value as Word.BuiltInStyleName
          } else {
            await verify()
            ctx.document.getSelection().styleBuiltIn =
              value as Word.BuiltInStyleName
          }
          await ctx.sync()
          return ok("Style applied")
        }
        const start =
          action === "read_text"
            ? integer(
                a,
                "startParagraph",
                1,
                1,
                Math.max(1, paragraphs.items.length)
              )
            : 1
        const count =
          action === "read_text"
            ? integer(a, "maxParagraphs", 100, 1, 300)
            : 100
        const selected = paragraphs.items.slice(start - 1, start - 1 + count)
        selected.forEach((p) => p.load("text,style"))
        await ctx.sync()
        await verify()
        return ok("Document text read", {
          text: boundedJson({
            paragraphs: paragraphs.items.length,
            startParagraph: start,
            truncated: start - 1 + count < paragraphs.items.length,
            items: selected.map((p, i) => ({
              paragraph: start + i,
              text: p.text.slice(0, 45000),
              style: p.style,
            })),
          }),
        })
      }
      if (action === "insert_text") {
        const content = text(a, "text")
        const position = choice(
          a,
          "position",
          ["end", "start", "selection"] as const,
          "end"
        )
        const value = style(a)
        await verify()
        const range =
          position === "selection"
            ? ctx.document.getSelection().insertText(content, "Replace")
            : body.insertText(content, position === "start" ? "Start" : "End")
        if (value) range.styleBuiltIn = value as Word.BuiltInStyleName
        await ctx.sync()
        return ok("Text inserted")
      }
      if (action === "replace_text") {
        const find = text(a, "find"),
          replacement = text(a, "replace")
        if (!find || find.length > 255 || /[\r\n^]/.test(find))
          throw new InputError(
            "Search must be 1–255 literal characters without Word special-code syntax (^)"
          )
        const all = bool(a, "all", true)
        const found = body.search(find, {
          matchCase: bool(a, "matchCase"),
          matchWildcards: false,
        })
        found.load("items")
        await ctx.sync()
        if (found.items.length > 2000)
          throw new InputError("More than 2000 matches; narrow the search")
        const targets = all ? found.items : found.items.slice(0, 1)
        await verify()
        // Reverse order preserves earlier range positions when replacements change length.
        targets
          .slice()
          .reverse()
          .forEach((range) => range.insertText(replacement, "Replace"))
        await ctx.sync()
        return ok(`${targets.length} matches replaced`, {
          count: targets.length,
        })
      }
      if (action === "insert_table") {
        const rows = integer(a, "rows", 2, 1, 100),
          cols = integer(a, "cols", 2, 1, 20)
        const position = choice(
          a,
          "position",
          ["end", "selection"] as const,
          "end"
        )
        const data =
          a.data === undefined
            ? undefined
            : matrix(a, "data").map((row) => row.map(String))
        const header = bool(a, "headerRow")
        if (data && (data.length !== rows || data[0].length !== cols))
          throw new InputError("Table data must match rows and cols")
        await verify()
        const table =
          position === "selection"
            ? ctx.document
                .getSelection()
                .insertTable(rows, cols, "Before", data)
            : body.insertTable(rows, cols, "End", data)
        if (header) table.rows.getFirst().font.bold = true
        await ctx.sync()
        return ok("Table inserted")
      }
      return fail("Unsupported action", "UNSUPPORTED_API")
    })
  } catch (error) {
    return errorResult(error, read)
  }
}
