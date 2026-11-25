import {
  fail,
  base64,
  documentBytes,
  boundedJson,
  type Args,
  type Result,
} from "./actions"
export { boundedJson }
export const ok = (
  summary: string,
  data?: Record<string, unknown>
): Result => ({ status: "success", summary, data })
export class InputError extends Error {}
export function text(a: Args, key: string, fallback?: string): string {
  const value = a[key] ?? fallback
  if (typeof value !== "string" || value.length > 45000)
    throw new InputError(`Invalid ${key}`)
  return value
}
export function num(
  a: Args,
  key: string,
  fallback: number,
  min = 0,
  max = 10000
): number {
  const value = a[key] ?? fallback
  if (
    typeof value !== "number" ||
    !Number.isFinite(value) ||
    value < min ||
    value > max
  )
    throw new InputError(`Invalid ${key}`)
  return value
}
export function integer(
  a: Args,
  key: string,
  fallback: number,
  min: number,
  max: number
): number {
  const n = num(a, key, fallback, min, max)
  if (!Number.isInteger(n)) throw new InputError(`Invalid ${key}`)
  return n
}
export function bool(a: Args, key: string, fallback = false): boolean {
  const value = a[key] ?? fallback
  if (typeof value !== "boolean") throw new InputError(`Invalid ${key}`)
  return value
}
export function choice<T extends string>(
  a: Args,
  key: string,
  values: readonly T[],
  fallback?: T
): T {
  const value = text(a, key, fallback)
  if (!values.includes(value as T))
    throw new InputError(`Invalid ${key}: ${value}`)
  return value as T
}
export function matrix(
  a: Args,
  key = "values"
): (string | number | boolean)[][] {
  const v = a[key]
  if (
    !Array.isArray(v) ||
    !v.length ||
    !Array.isArray(v[0]) ||
    !v[0].length ||
    v.length * v[0].length > 20000
  )
    throw new InputError(`Invalid ${key} dimensions`)
  const width = v[0].length
  if (
    v.some(
      (row) =>
        !Array.isArray(row) ||
        row.length !== width ||
        row.some(
          (x) =>
            !["string", "number", "boolean"].includes(typeof x) ||
            (typeof x === "number" && !Number.isFinite(x)) ||
            (typeof x === "string" && x.length > 32767)
        )
    )
  )
    throw new InputError(`Invalid ${key} cells`)
  return v as (string | number | boolean)[][]
}
export function errorResult(error: unknown, read: boolean): Result {
  const e = error as Error & { code?: string }
  return fail(
    e.message || "Office.js failed",
    e.code === "DOCUMENT_CHANGED"
      ? e.code
      : error instanceof InputError
        ? "INVALID_PARAMS"
        : read
          ? "OFFICEJS_ERROR"
          : "OFFICEJS_EDIT_FAILED"
  )
}
export async function pdf(verify: () => Promise<void>): Promise<Result> {
  const bytes = await documentBytes(Office.FileType.Pdf)
  await verify()
  return ok("PDF exported by Office", { pdfBase64: base64(bytes) })
}
