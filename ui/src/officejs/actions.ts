/// <reference types="office-js" />

export type Args = Record<string, unknown>
export interface Result {
  status: "success" | "error"
  summary: string
  data?: Record<string, unknown>
}
export const fail = (summary: string, code: string): Result => ({
  status: "error",
  summary,
  data: { code },
})
const ok = (summary: string, data?: Record<string, unknown>): Result => ({
  status: "success",
  summary,
  data,
})
const supports = (version: string) =>
  Office.context.requirements.isSetSupported("PowerPointApi", version)
const common = (name: string) =>
  Office.context.requirements.isSetSupported(name, "1.1")

export function capabilities(): string[] {
  const names: string[] = []
  if (supports("1.4"))
    names.push(
      "read_presentation_snapshot",
      "read_slide",
      "add_slide",
      "delete_slide",
      "insert_textbox",
      "insert_shape",
      "set_shape_text",
      "set_shape_style"
    )
  if (supports("1.8")) names.push("set_slide_text", "insert_table")
  if (supports("1.10") || (supports("1.5") && common("ImageCoercion")))
    names.push("insert_picture")
  if (supports("1.2") && common("CompressedFile")) names.push("duplicate_slide")
  if (common("PdfFile")) names.push("export_pdf")
  return names
}
function number(
  a: Args,
  key: string,
  fallback: number,
  min = -Infinity
): number {
  const v = a[key] ?? fallback
  if (typeof v !== "number" || !Number.isFinite(v) || v < min)
    throw new Error(`Invalid ${key}`)
  return v
}
function integer(a: Args, key: string, fallback: number, min: number): number {
  const n = number(a, key, fallback, min)
  if (!Number.isInteger(n)) throw new Error(`Invalid ${key}`)
  return n
}
function string(a: Args, key: string, required = false): string {
  if (a[key] === undefined && !required) return ""
  if (typeof a[key] !== "string") throw new Error(`Invalid ${key}`)
  return a[key] as string
}
const box = (a: Args): PowerPoint.ShapeAddOptions => ({
  left: number(a, "left", 72),
  top: number(a, "top", 120),
  width: number(a, "width", 480, 1),
  height: number(a, "height", 140, 1),
})
const textShape = (shape: PowerPoint.Shape) =>
  ["TextBox", "GeometricShape", "Placeholder"].includes(shape.type)

async function loadTextFrames(
  ctx: PowerPoint.RequestContext,
  shapes: PowerPoint.Shape[]
): Promise<Map<PowerPoint.Shape, PowerPoint.TextFrame>> {
  const frames = new Map<PowerPoint.Shape, PowerPoint.TextFrame>()
  async function load(batch: PowerPoint.Shape[]): Promise<void> {
    if (!batch.length) return
    try {
      const ranges = batch.map((shape) => {
        const frame = shape.textFrame
        frame.textRange.load("text")
        return frame
      })
      await ctx.sync()
      batch.forEach((shape, i) => frames.set(shape, ranges[i]))
    } catch (error) {
      // A picture/media placeholder can have ShapeType.Placeholder without a
      // text frame. Isolate it rather than losing every text on the slide.
      // Permission, DRM and other API failures must still propagate unchanged.
      if ((error as { code?: string }).code !== "InvalidArgument") throw error
      if (batch.length === 1) return
      const middle = Math.floor(batch.length / 2)
      await load(batch.slice(0, middle))
      await load(batch.slice(middle))
    }
  }
  await load(shapes.filter(textShape))
  return frames
}

async function slideFor(
  ctx: PowerPoint.RequestContext,
  a: Args
): Promise<PowerPoint.Slide> {
  const slides = ctx.presentation.slides.load("items/id")
  await ctx.sync()
  if (a.slide !== undefined) {
    const index = integer(a, "slide", 1, 1) - 1
    if (index >= slides.items.length)
      throw new Error("Slide number is out of range")
    return slides.items[index]
  }
  if (!supports("1.5"))
    throw new Error("Specify the slide number on this PowerPoint version")
  const selected = ctx.presentation.getSelectedSlides().load("items/id")
  await ctx.sync()
  if (!selected.items.length)
    throw new Error("No selected slide; specify slide number")
  // getItem() creates a fresh proxy whose id has not been loaded. Reuse the
  // loaded collection item (image insertion and duplication both read id).
  const current = slides.items.find((s) => s.id === selected.items[0].id)
  if (!current) throw new Error("The selected slide no longer exists")
  return current
}
async function readShapes(
  ctx: PowerPoint.RequestContext,
  slide: PowerPoint.Slide
) {
  const shapes = slide.shapes.load(
    "items/id,items/name,items/type,items/left,items/top,items/width,items/height"
  )
  await ctx.sync()
  const frames = await loadTextFrames(ctx, shapes.items)
  const tables = new Map<string, PowerPoint.Table>()
  for (const shape of shapes.items)
    if (supports("1.8") && shape.type === "Table") {
      const table = shape.getTable().load("rowCount,columnCount,values")
      tables.set(shape.id, table)
    }
  await ctx.sync()
  return shapes.items.map((s) => {
    const table = tables.get(s.id)
    return {
      id: s.id,
      name: s.name,
      type: s.type,
      left: s.left,
      top: s.top,
      width: s.width,
      height: s.height,
      text: frames.get(s)?.textRange.text,
      textUnavailable: textShape(s) && !frames.has(s) ? true : undefined,
      table: table
        ? {
            rows: table.rowCount,
            cols: table.columnCount,
            values: table.values,
          }
        : undefined,
    }
  })
}
async function placeholderTargets(
  ctx: PowerPoint.RequestContext,
  slide: Pick<PowerPoint.Slide, "shapes">,
  a: Args
) {
  const shapes = slide.shapes.load("items/type")
  await ctx.sync()
  const placeholders = shapes.items.filter((s) => s.type === "Placeholder")
  for (const s of placeholders) s.placeholderFormat.load("type")
  await ctx.sync()
  // Validate both destinations before queuing any write.
  const title = placeholders.find((s) =>
    ["Title", "CenterTitle", "VerticalTitle"].includes(s.placeholderFormat.type)
  )
  const body = placeholders.find((s) =>
    ["Body", "Subtitle", "VerticalBody", "Content", "VerticalContent"].includes(
      s.placeholderFormat.type
    )
  )
  if (a.title !== undefined && !title)
    throw new Error(
      "No title placeholder. Use set_shape_text or insert_textbox."
    )
  if (a.body !== undefined && !body)
    throw new Error(
      "No body placeholder. Use set_shape_text or insert_textbox."
    )
  const titleText = a.title !== undefined ? string(a, "title", true) : null
  const bodyText = a.body !== undefined ? string(a, "body", true) : null
  return { title, body, titleText, bodyText }
}
async function setPlaceholders(
  ctx: PowerPoint.RequestContext,
  slide: PowerPoint.Slide,
  a: Args,
  verifyTarget: () => Promise<void>
) {
  const { title, body, titleText, bodyText } = await placeholderTargets(
    ctx,
    slide,
    a
  )
  await verifyTarget()
  if (title && titleText !== null) title.textFrame.textRange.text = titleText
  if (body && bodyText !== null) body.textFrame.textRange.text = bodyText
}

// Official Common API, in memory only. Permission/DRM errors are propagated unchanged.
export async function documentBytes(type: Office.FileType): Promise<Uint8Array> {
  const file = await new Promise<Office.File>((resolve, reject) =>
    Office.context.document.getFileAsync(type, { sliceSize: 65536 }, (r) =>
      r.status === Office.AsyncResultStatus.Succeeded
        ? resolve(r.value)
        : reject(new Error(r.error.message))
    )
  )
  try {
    if (file.size > 8 * 1024 * 1024)
      throw new Error("Office.js transfer exceeds the 8 MB in-memory limit")
    const chunks: Uint8Array[] = []
    let size = 0
    for (let i = 0; i < file.sliceCount; i++) {
      const slice = await new Promise<Office.Slice>((resolve, reject) =>
        file.getSliceAsync(i, (r) =>
          r.status === Office.AsyncResultStatus.Succeeded
            ? resolve(r.value)
            : reject(new Error(r.error.message))
        )
      )
      const bytes = new Uint8Array(slice.data as number[])
      if (size + bytes.length > 8 * 1024 * 1024)
        throw new Error("Office.js transfer exceeds the 8 MB in-memory limit")
      chunks.push(bytes)
      size += bytes.length
    }
    const result = new Uint8Array(size)
    let offset = 0
    for (const chunk of chunks) {
      result.set(chunk, offset)
      offset += chunk.length
    }
    return result
  } finally {
    await new Promise<void>((resolve, reject) =>
      file.closeAsync((r) =>
        r.status === Office.AsyncResultStatus.Succeeded
          ? resolve()
          : reject(new Error(r.error.message))
      )
    )
  }
}
export function base64(bytes: Uint8Array): string {
  let text = ""
  for (let i = 0; i < bytes.length; i += 8192)
    text += String.fromCharCode(...bytes.subarray(i, i + 8192))
  return btoa(text)
}
export async function execute(
  action: string,
  a: Args,
  verifyTarget: () => Promise<void>
): Promise<Result> {
  try {
    if (!capabilities().includes(action))
      return fail(`Unsupported Office.js API: ${action}`, "UNSUPPORTED_API")
    await verifyTarget()
    if (action === "export_pdf") {
      const bytes = await documentBytes(Office.FileType.Pdf)
      await verifyTarget()
      return ok("PDF exported by Office", { pdfBase64: base64(bytes) })
    }
    // Fetching file data is allowed only through Office; never open the original file on disk.
    const copy =
      action === "duplicate_slide"
        ? base64(await documentBytes(Office.FileType.Compressed))
        : null
    return await PowerPoint.run(async (ctx) => {
      if (action === "read_presentation_snapshot") {
        const slides = ctx.presentation.slides.load("items/id")
        const active = supports("1.5")
          ? ctx.presentation.getSelectedSlides().load("items/id")
          : null
        await ctx.sync()
        const selected = slides.items.slice(0, 100)
        for (const slide of selected)
          slide.shapes.load("items/id,items/name,items/type")
        await ctx.sync()
        const frames = await loadTextFrames(
          ctx,
          selected.flatMap((slide) => slide.shapes.items.slice(0, 100))
        )
        const outline = selected.map((slide, i) => ({
          slide: i + 1,
          id: slide.id,
          shapes: slide.shapes.items.slice(0, 100).map((s) => ({
            id: s.id,
            name: s.name,
            type: s.type,
            text: frames.get(s)?.textRange.text.slice(0, 200),
            textUnavailable: textShape(s) && !frames.has(s) ? true : undefined,
          })),
        }))
        const currentIndex = active?.items[0]
          ? slides.items.findIndex((s) => s.id === active.items[0].id)
          : -1
        return ok("Office.js presentation snapshot", {
          text: boundedJson({
            slideCount: slides.items.length,
            currentSlide: currentIndex >= 0 ? currentIndex + 1 : null,
            slides: outline,
            note: "Speaker notes are not exposed by this Office.js adapter. Shape IDs can be edited using set_shape_text/set_shape_style. Default shape coordinates are points, not slide-relative.",
          }),
        })
      }
      if (action === "add_slide") {
        const position =
          a.position === undefined ? null : integer(a, "position", 1, 1)
        if (position !== null && !supports("1.8"))
          return fail(
            "Slide insertion at a specific position requires PowerPointApi 1.8. Omit position to append.",
            "UNSUPPORTED_API"
          )
        const layoutName = string(a, "layout") || "blank"
        const title = a.title === undefined ? null : string(a, "title", true)
        const body = a.body === undefined ? null : string(a, "body", true)
        const slides = ctx.presentation.slides.load("items/id")
        const masters = ctx.presentation.slideMasters.load("items/id")
        await ctx.sync()
        if (position !== null && position > slides.items.length + 1)
          throw new Error("Position is out of range")
        for (const master of masters.items)
          master.layouts.load("items/id,items/name")
        await ctx.sync()
        const layouts = masters.items.flatMap((m) =>
          m.layouts.items.map((l) => ({ master: m.id, layout: l }))
        )
        const aliases: Record<string, string[]> = {
          blank: ["blank", "빈 화면", "en blanco"],
          title: ["title slide", "제목 슬라이드", "diapositiva de título"],
          titleAndContent: [
            "title and content",
            "제목 및 내용",
            "título y objetos",
          ],
          titleOnly: ["title only", "제목만", "solo el título"],
          sectionHeader: [
            "section header",
            "구역 머리글",
            "encabezado de sección",
          ],
          twoContent: ["two content", "콘텐츠 2개", "dos objetos"],
        }
        const selected = layouts.find((l) =>
          (aliases[layoutName] ?? [layoutName.toLowerCase()]).includes(
            l.layout.name.toLowerCase()
          )
        )
        if (!selected)
          throw new Error(
            `Layout not found. Available layouts: ${layouts.map((l) => l.layout.name).join(", ")}`
          )
        const isBlank = aliases.blank.includes(
          selected.layout.name.toLowerCase()
        )
        // On older Office, only blank + explicit textboxes avoids guessing placeholder identity.
        if ((title !== null || body !== null) && !supports("1.8") && !isBlank)
          return fail(
            "For this layout, add without title/body, read the new slide, then set_shape_text by ID. Blank slides can include title/body textboxes directly.",
            "UNSUPPORTED_API"
          )
        if (!isBlank && (title !== null || body !== null))
          await placeholderTargets(ctx, selected.layout, a)
        const beforeIds = new Set(slides.items.map((s) => s.id))
        await verifyTarget()
        ctx.presentation.slides.add({
          slideMasterId: selected.master,
          layoutId: selected.layout.id,
        })
        await ctx.sync()
        slides.load("items/id")
        await ctx.sync()
        const added = slides.items.filter((s) => !beforeIds.has(s.id))
        if (
          added.length !== 1 ||
          slides.items.length !== beforeIds.size + 1 ||
          [...beforeIds].some((id) => !slides.items.some((s) => s.id === id))
        )
          throw new Error(
            "Slides changed while adding a slide. Check the document; no title/body was applied."
          )
        const created = added[0]
        await verifyTarget()
        if (isBlank) {
          if (title !== null)
            created.shapes.addTextBox(title, {
              left: 48,
              top: 30,
              width: 600,
              height: 60,
            })
          if (body !== null)
            created.shapes.addTextBox(body, {
              left: 48,
              top: 120,
              width: 600,
              height: 250,
            })
        } else if (title !== null || body !== null)
          await setPlaceholders(ctx, created, a, verifyTarget)
        if (position !== null) created.moveTo(position - 1)
        await ctx.sync()
        return ok("Added slide", {
          id: created.id,
          slide: position ?? slides.items.length,
        })
      }
      const slide = await slideFor(ctx, a)
      if (action === "read_slide")
        return ok("Slide details", {
          text: boundedJson({
            slide:
              ctx.presentation.slides.items.findIndex(
                (s) => s.id === slide.id
              ) + 1,
            id: slide.id,
            shapes: await readShapes(ctx, slide),
            notes: "Not exposed by Office.js",
          }),
        })
      await verifyTarget()
      if (action === "delete_slide") slide.delete()
      else if (action === "duplicate_slide")
        ctx.presentation.insertSlidesFromBase64(copy!, {
          sourceSlideIds: [slide.id],
          targetSlideId: slide.id,
          formatting: PowerPoint.InsertSlideFormatting.keepSourceFormatting,
        })
      else if (action === "set_slide_text")
        await setPlaceholders(ctx, slide, a, verifyTarget)
      else if (action === "insert_textbox" || action === "insert_shape") {
        const options = box(a)
        const text = string(a, "text", action === "insert_textbox")
        const fontSize =
          a.fontSize === undefined ? null : number(a, "fontSize", 20, 1)
        if (a.bold !== undefined && typeof a.bold !== "boolean")
          throw new Error("Invalid bold")
        const types: Record<string, PowerPoint.GeometricShapeType> = {
          rectangle: PowerPoint.GeometricShapeType.rectangle,
          roundedRectangle: PowerPoint.GeometricShapeType.roundRectangle,
          oval: PowerPoint.GeometricShapeType.ellipse,
          triangle: PowerPoint.GeometricShapeType.triangle,
          rightArrow: PowerPoint.GeometricShapeType.rightArrow,
          star: PowerPoint.GeometricShapeType.star5,
        }
        const type = types[string(a, "shape") || "rectangle"]
        if (action === "insert_shape" && !type)
          throw new Error("Unknown shape type")
        const shape =
          action === "insert_textbox"
            ? slide.shapes.addTextBox(text, options)
            : slide.shapes.addGeometricShape(type, options)
        if (text) shape.textFrame.textRange.text = text
        if (fontSize !== null) shape.textFrame.textRange.font.size = fontSize
        if (typeof a.bold === "boolean")
          shape.textFrame.textRange.font.bold = a.bold
      } else if (action === "set_shape_text" || action === "set_shape_style") {
        const shape = slide.shapes
          .getItem(string(a, "shapeId", true))
          .load("type")
        await ctx.sync()
        if (action === "set_shape_text") {
          if (!textShape(shape))
            throw new Error("This shape does not expose a text frame")
          const text = string(a, "text", true)
          await verifyTarget()
          shape.textFrame.textRange.text = text
        } else {
          // Validate all inputs before any queued edits.
          const values = Object.fromEntries(
            ["left", "top", "width", "height", "fontSize"]
              .filter((k) => a[k] !== undefined)
              .map((k) => [
                k,
                number(
                  a,
                  k,
                  0,
                  ["width", "height", "fontSize"].includes(k) ? 1 : -Infinity
                ),
              ])
          )
          if (a.bold !== undefined && typeof a.bold !== "boolean")
            throw new Error("Invalid bold")
          const fill = a.fill === undefined ? null : string(a, "fill", true)
          if (fill !== null && !/^#[0-9a-f]{6}$/i.test(fill))
            throw new Error("Fill must be #RRGGBB")
          if (
            (values.fontSize !== undefined || a.bold !== undefined) &&
            !textShape(shape)
          )
            throw new Error("This shape has no editable text")
          await verifyTarget()
          for (const key of ["left", "top", "width", "height"] as const)
            if (values[key] !== undefined) shape[key] = values[key]
          if (values.fontSize !== undefined)
            shape.textFrame.textRange.font.size = values.fontSize
          if (typeof a.bold === "boolean")
            shape.textFrame.textRange.font.bold = a.bold
          if (fill) shape.fill.setSolidColor(fill)
        }
      } else if (action === "insert_table") {
        const rows = integer(a, "rows", 0, 1),
          cols = integer(a, "cols", 0, 1)
        if (rows > 50 || cols > 10)
          throw new Error("Max table size is 50 rows × 10 columns")
        if (
          a.data !== undefined &&
          (!Array.isArray(a.data) || !a.data.every(Array.isArray))
        )
          throw new Error("data must be a 2D array")
        const values = Array.from({ length: rows }, (_, r) =>
          Array.from({ length: cols }, (_, c) =>
            String((a.data as unknown[][] | undefined)?.[r]?.[c] ?? "")
          )
        )
        const specificCellProperties: PowerPoint.TableCellProperties[][] =
          Array.from({ length: rows }, (_, r) =>
            Array.from({ length: cols }, () =>
              r === 0 && a.headerRow === true ? { font: { bold: true } } : {}
            )
          )
        slide.shapes.addTable(rows, cols, {
          ...box(a),
          values,
          specificCellProperties,
        })
      } else if (action === "insert_picture") {
        if (a.asBackground === true && !supports("1.10"))
          return fail(
            "True background fill requires PowerPointApi 1.10. Insert as a normal picture on older runtimes.",
            "UNSUPPORTED_API"
          )
        const image = string(a, "imageData", true).replace(
          /^data:image\/[a-z0-9.+-]+;base64,/i,
          ""
        )
        if (!/^[A-Za-z0-9+/=\r\n]+$/.test(image))
          throw new Error("Invalid image data")
        if (a.asBackground === true) {
          slide.background.fill.setPictureOrTextureFill({
            imageBase64: image,
            transparency: 0,
          })
          await ctx.sync()
          return ok("Office.js: slide picture background applied")
        }
        if (!supports("1.5") || !common("ImageCoercion"))
          return fail(
            "ImageCoercion 1.1 and PowerPointApi 1.5 are required for inline pictures.",
            "UNSUPPORTED_API"
          )
        // Validate every option before changing the selection.
        const imageOptions = {
          coercionType: Office.CoercionType.Image,
          imageLeft: number(a, "left", 72),
          imageTop: number(a, "top", 72),
          ...(a.width === undefined
            ? {}
            : { imageWidth: number(a, "width", 1, 1) }),
          ...(a.height === undefined
            ? {}
            : { imageHeight: number(a, "height", 1, 1) }),
        }
        const ids = ctx.presentation.getSelectedSlides().load("items/id")
        await ctx.sync()
        const previousIds = ids.items.map((s) => s.id)
        await verifyTarget()
        const pictureShapes = slide.shapes.load("items/id")
        ctx.presentation.setSelectedSlides([slide.id])
        await ctx.sync()
        const beforePictures = new Set(pictureShapes.items.map((s) => s.id))
        let inserted = false
        let insertionError: unknown
        try {
          await new Promise<void>((resolve, reject) =>
            Office.context.document.setSelectedDataAsync(
              image,
              imageOptions,
              (r) =>
                r.status === Office.AsyncResultStatus.Succeeded
                  ? resolve()
                  : reject(new Error(r.error.message))
            )
          )
          inserted = true
          await verifyTarget()
          pictureShapes.load("items/id")
          await ctx.sync()
          if (
            pictureShapes.items.filter((s) => !beforePictures.has(s.id))
              .length !== 1
          )
            throw new Error(
              "Office reported picture insertion, but placement on the requested slide could not be verified. Inspect the document; do not repeat the insertion."
            )
        } catch (error) {
          insertionError = error
        }
        let restorationError: unknown
        try {
          await verifyTarget()
          // Preserve a selection the user changed while the Common API ran.
          const current = ctx.presentation.getSelectedSlides().load("items/id")
          await ctx.sync()
          if (current.items.length === 1 && current.items[0].id === slide.id) {
            ctx.presentation.setSelectedSlides(previousIds)
            await ctx.sync()
          }
        } catch (error) {
          restorationError = error
        }
        if (insertionError) throw insertionError
        if (restorationError && inserted)
          throw new Error(
            `Picture was inserted, but selection restoration failed. Do not insert it again. ${(restorationError as Error).message}`,
            { cause: restorationError }
          )
        if (restorationError) throw restorationError
      }
      await ctx.sync()
      return ok(`Office.js: ${action}`)
    })
  } catch (error) {
    const ex = error as Error & { code?: string }
    return fail(
      ex.message || "Office.js failed",
      ex.code === "DOCUMENT_CHANGED"
        ? ex.code
        : ["read_slide", "read_presentation_snapshot", "export_pdf"].includes(
              action
            )
          ? "OFFICEJS_ERROR"
          : "OFFICEJS_EDIT_FAILED"
    )
  }
}

export function boundedJson(value: unknown): string {
  const json = JSON.stringify(value)
  if (json.length <= 50000) return json
  // Keep the wire response bounded and valid JSON, even for very large slides.
  return JSON.stringify({
    truncated: true,
    preview: json.slice(0, 20000),
    note: "Slide contents exceeded the tool result limit.",
  })
}
