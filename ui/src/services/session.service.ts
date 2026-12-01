import { translate } from "@/i18n"

import { apiClient } from "@/lib/api/client"
import { handleApiError } from "@/lib/api/errors"
import { logger } from "@/lib/utils/logger"
import {
  healthResponseSchema,
  sessionListResponseSchema,
  sessionMessagesResponseSchema,
  sessionResponseSchema,
  sessionDeletedResponseSchema,
} from "@/schemas/session.schema"
import type {
  CreateSessionBody,
  HealthResponse,
  SessionListResponse,
} from "@/types/api"
import type { AgentSession, AgentSessionMessage, ProviderModelInfo, ProviderSettings } from "@/types/session"

// ---------------------------------------------------------------------------
// Provider settings (host-owned: settings.json via the in-proc agent)
// ---------------------------------------------------------------------------
export async function getProviderModels(
  signal?: AbortSignal,
): Promise<ProviderModelInfo[] | null> {
  const { data, ok } = await apiClient<{ data?: ProviderModelInfo[] }>(
    "/api/settings/provider/models",
    { signal },
  )
  if (!ok || !Array.isArray(data?.data)) {
    logger.warn("getProviderModels: request failed", { ok })
    return null
  }
  return data.data
}

/**
 * Read the LLM provider settings from the host.
 * Returns `null` when the agent is unreachable.
 */
export async function getProviderSettings(): Promise<ProviderSettings | null> {
  const { data, ok } = await apiClient<{ provider?: ProviderSettings }>(
    "/api/settings/provider",
  )
  if (!ok || !data?.provider) {
    logger.warn("getProviderSettings: request failed", { ok })
    return null
  }
  return data.provider
}

/**
 * Persist a partial provider-settings update on the host.
 * Returns the fresh settings, or `null` on failure.
 */
export async function saveProviderSettings(patch: {
  apiKey?: string
  baseUrl?: string
  model?: string
  contextWindow?: number
  maxTokens?: number
  maxSteps?: number
  imageEnabled?: boolean
  imageModel?: string
  imageBaseUrl?: string
  imageApiKey?: string
  imageProvider?: string
  recoverInvalid?: boolean
}, signal?: AbortSignal): Promise<ProviderSettings | null> {
  const { data, ok } = await apiClient<{ provider?: ProviderSettings }>(
    "/api/settings/provider",
    { method: "PUT", body: patch, signal },
  )
  if (!ok || !data?.provider) {
    logger.warn("saveProviderSettings: request failed", { ok })
    return null
  }
  return data.provider
}

export async function checkProviderConnection() {
  const { data, ok } = await apiClient<{ connected?: boolean; providerStatus?: number; error?: string }>(
    "/api/settings/provider/check",
    { method: "POST", timeout: 25_000 },
  )
  return {
    connected: ok && data?.connected === true,
    providerStatus: data?.providerStatus,
    keyRequired: data?.error === "provider_key_required",
  }
}

// ---------------------------------------------------------------------------
// Health check
// ---------------------------------------------------------------------------

/**
 * Ping the gateway's `/health` endpoint.
 * Returns the health payload on success, `null` if unreachable.
 */
export async function checkHealth(): Promise<HealthResponse | null> {
  const { data, ok } = await apiClient<HealthResponse>("/health")
  if (!ok) {
    logger.warn("Health check failed", { data })
    return null
  }
  const parsed = healthResponseSchema.safeParse(data)
  if (!parsed.success) {
    logger.warn("Health check response shape invalid", {
      errors: parsed.error.format(),
    })
    return null
  }
  return parsed.data
}

// ---------------------------------------------------------------------------
// Session CRUD
// ---------------------------------------------------------------------------

/**
 * List all persisted sessions visible to this API key.
 */
export async function listSessions(options?: {
  limit?: number
  offset?: number
  source?: string
}): Promise<SessionListResponse | null> {
  const params = new URLSearchParams()
  if (options?.limit !== undefined) params.set("limit", String(options.limit))
  if (options?.offset !== undefined) params.set("offset", String(options.offset))
  if (options?.source) params.set("source", options.source)

  const query = params.size > 0 ? `?${params.toString()}` : ""
  const { data, ok } = await apiClient<SessionListResponse>(`/api/sessions${query}`)

  if (!ok) {
    handleApiError(data, {}, "listSessions: request failed")
    return null
  }

  const parsed = sessionListResponseSchema.safeParse(data)
  if (!parsed.success) {
    logger.warn("listSessions: unexpected response shape", { issues: parsed.error.issues })
    return null
  }

  return parsed.data as SessionListResponse
}

/**
 * Create a new empty session on the gateway.
 * Returns the created session or `null` on failure.
 */
export async function createSession(
  body?: CreateSessionBody,
): Promise<AgentSession | null> {
  const { data, ok, response } = await apiClient<{ session: AgentSession }>(
    "/api/sessions",
    { method: "POST", body: body ?? {} },
  )

  if (!ok) {
    handleApiError(data, {}, "createSession: request failed")
    if (response.status === 503) throw new Error(translate("system.sessionStorageUnavailable"))
    return null
  }

  const parsed = sessionResponseSchema.safeParse(data)
  if (!parsed.success) {
    logger.warn("createSession: unexpected response shape", { issues: parsed.error.issues })
    return null
  }

  return parsed.data.session as AgentSession
}

/**
 * Fetch a single session by ID.
 * Returns `null` for both 404 (expected) and unexpected errors.
 */
export async function getSession(sessionId: string): Promise<AgentSession | null> {
  const { data, ok, response } = await apiClient<unknown>(`/api/sessions/${sessionId}`)

  if (!ok) {
    if (response.status === 404) {
      return null // Session no longer exists — not an error
    }
    handleApiError(data, { sessionId }, "getSession: request failed")
    return null
  }

  const parsed = sessionResponseSchema.safeParse(data)
  if (!parsed.success) {
    logger.warn("getSession: unexpected response shape", { issues: parsed.error.issues })
    return null
  }

  return parsed.data.session as AgentSession
}

/**
 * Retrieve the full message history for a session.
 * Returns an empty array on any failure.
 */
export async function getSessionMessages(
  sessionId: string,
): Promise<AgentSessionMessage[]> {
  const history: AgentSessionMessage[] = []
  let offset = 0
  for (;;) {
    const { data, ok } = await apiClient<unknown>(
      "/api/sessions/" + sessionId + "/messages?offset=" + offset + "&limit=50",
    )
    if (!ok) {
      handleApiError(data, { sessionId }, "getSessionMessages: request failed")
      throw new Error("Could not load conversation history")
    }
    const parsed = sessionMessagesResponseSchema.safeParse(data)
    if (!parsed.success) throw new Error("Could not load conversation history")
    history.push(...parsed.data.data as AgentSessionMessage[])
    const next = parsed.data.next_offset
    if (next == null) return history
    if (next <= offset) throw new Error("Invalid history page cursor")
    offset = next
  }
}

/**
 * Delete a session from the gateway.
 * Returns `true` if the session was successfully deleted.
 */
export async function deleteSession(sessionId: string): Promise<boolean> {
  const { data, ok } = await apiClient<unknown>(
    `/api/sessions/${sessionId}`,
    { method: "DELETE" },
  )

  if (!ok) {
    handleApiError(data, { sessionId }, "deleteSession: request failed")
    return false
  }

  const parsed = sessionDeletedResponseSchema.safeParse(data)
  return parsed.success ? parsed.data.deleted : false
}

// ---------------------------------------------------------------------------
// Tool approval
// ---------------------------------------------------------------------------

export type ApprovalDecision = "approve" | "approve_all" | "reject"

/** Answer a pending tool approval; false when the call is no longer waiting. */
export async function sendToolApproval(
  sessionId: string,
  callId: string,
  decision: ApprovalDecision,
): Promise<boolean> {
  const { ok } = await apiClient(`/api/sessions/${sessionId}/approval`, {
    method: "POST",
    body: { call_id: callId, decision },
  })
  if (!ok) logger.warn("sendToolApproval: request failed", { decision })
  return ok
}

/** Whether the agent asks before each change to the document. */
export async function getConfirmChanges(): Promise<boolean> {
  const { data, ok } = await apiClient<{ ui?: { confirmChanges?: boolean } }>("/api/settings/ui")
  return !ok || data?.ui?.confirmChanges !== false
}

export async function saveConfirmChanges(value: boolean): Promise<boolean> {
  const { ok } = await apiClient("/api/settings/ui", {
    method: "PUT",
    body: { confirmChanges: value },
  })
  if (!ok) logger.warn("saveConfirmChanges: request failed")
  return ok
}
