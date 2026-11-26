export const SETTINGS_RESULT_EVENT = "dna-settings-save-result"
export function settingsFailureKey(status: number, data: unknown) {
  const envelope =
    data && typeof data === "object" ? (data as Record<string, unknown>) : null
  const error = envelope?.error
  const code =
    error && typeof error === "object"
      ? (error as Record<string, unknown>).code
      : error
  if (code === "settings_access_denied")
    return "settings.failure.access" as const
  if (code === "settings_encryption_failed")
    return "settings.failure.encryption" as const
  if (code === "settings_invalid") return "settings.failure.invalid" as const
  if (code === "settings_file_error") return "settings.failure.file" as const
  if (status === 408 || code === "timeout")
    return "settings.failure.timeout" as const
  if (status === 503 || code === "network_error")
    return "settings.failure.host" as const
  return "settings.failure.generic" as const
}
export function notifySettingsResult(
  endpoint: string,
  method: string,
  status: number,
  data: unknown
) {
  if (
    !endpoint.startsWith("/api/settings/") ||
    method !== "PUT" ||
    typeof window === "undefined"
  )
    return
  window.dispatchEvent(
    new CustomEvent(SETTINGS_RESULT_EVENT, {
      detail:
        status >= 200 && status < 300 ? null : settingsFailureKey(status, data),
    })
  )
}
