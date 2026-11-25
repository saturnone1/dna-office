/// <reference types="office-js" />
import { capabilities, execute, type Args, type Result } from "./actions"

const connect = document.querySelector<HTMLButtonElement>("#connect")!
const disconnect = document.querySelector<HTMLButtonElement>("#disconnect")!
const status = document.querySelector<HTMLParagraphElement>("#status")!
let token = "",
  client = "",
  documentUrl = "",
  documentId = ""
let busy = false
let docName = "PowerPoint (Office.js)"
class RelayError extends Error {}
async function request<T>(path: string, body: object): Promise<T> {
  const controller = new AbortController()
  const timer = setTimeout(() => controller.abort(), 12000)
  try {
    const response = await fetch(`/api/${path}`, {
      method: "POST",
      credentials: "omit",
      headers: { "Content-Type": "application/json", "X-DnA-Pairing": token },
      body: JSON.stringify(body),
      signal: controller.signal,
    })
    const result = await response.json()
    if (!response.ok)
      throw new RelayError(
        result.error ?? `Connection error ${response.status}`
      )
    return result as T
  } finally {
    clearTimeout(timer)
  }
}
async function identity(): Promise<string> {
  if (!Office.context.requirements.isSetSupported("PowerPointApi", "1.5"))
    return documentUrl
  return PowerPoint.run(async (ctx) => {
    ctx.presentation.load("id")
    await ctx.sync()
    return ctx.presentation.id
  })
}
async function verifyTarget() {
  if (
    Office.context.document.url !== documentUrl ||
    (await identity()) !== documentId
  ) {
    const error = new Error(
      "The document changed. Disconnect and pair the intended document again."
    ) as Error & { code: string }
    error.code = "DOCUMENT_CHANGED"
    throw error
  }
}
async function poll() {
  if (!client) return
  const currentClient = client
  try {
    const { command } = await request<{
      command: { id: string; action: string; args: Args } | null
    }>("poll", { client: currentClient })
    if (client !== currentClient) return
    if (command) {
      busy = true
      disconnect.disabled = true
      status.textContent = `실행 중 / Executing: ${command.action}`
      const result: Result = await execute(
        command.action,
        command.args,
        verifyTarget
      )
      // Retry delivery of the cached result only. Never repeat an Office action.
      for (let attempt = 0; ; attempt++) {
        try {
          await request("complete", { client, id: command.id, result })
          break
        } catch (error) {
          if (attempt >= 4 || error instanceof RelayError) throw error
          await new Promise((resolve) => setTimeout(resolve, 1000))
        }
      }
      busy = false
      disconnect.disabled = false
      status.textContent = result.summary
    }
    if (client === currentClient)
      setTimeout(() => {
        if (client === currentClient) void poll()
      }, 1000)
  } catch (error) {
    if (client !== currentClient) return
    // A lost claim response may already have consumed the command. Reconnect explicitly.
    status.textContent = `연결 중단 / Connection stopped: ${(error as Error).message}\n문서 상태를 확인하세요. / Check the document before retrying.`
    client = ""
    token = ""
    connect.disabled = false
    disconnect.disabled = true
    busy = false
  }
}
async function connectToOffice() {
  if (client || busy) return
  token =
    document.querySelector<HTMLMetaElement>(
      'meta[name="dna-officejs-bootstrap"]'
    )?.content ?? ""
  if (!/^[a-f0-9]{64}$/.test(token)) {
    status.textContent =
      "자동 연결 정보를 불러오지 못했습니다. 연결 창을 다시 여세요. / Reopen this pane to refresh its connection."
    return
  }
  connect.disabled = true
  try {
    documentUrl = Office.context.document.url
    documentId = await identity()
    const result = await request<{ client: string }>("connect", {
      name: docName,
      actions: capabilities(),
    })
    client = result.client
    disconnect.disabled = false
    status.textContent = `연결됨 / Connected: ${docName}`
    void poll()
  } catch (error) {
    status.textContent = (error as Error).message
    token = ""
    connect.disabled = false
  }
}
connect.addEventListener("click", () => void connectToOffice())
disconnect.addEventListener("click", async () => {
  if (!client || busy) return
  disconnect.disabled = true
  try {
    await request("disconnect", { client })
    client = ""
    token = ""
    connect.disabled = false
    status.textContent = "연결 해제됨 / Disconnected"
  } catch (error) {
    status.textContent = (error as Error).message
    disconnect.disabled = false
  }
})
if (typeof Office === "undefined") {
  status.textContent =
    "Office.js를 불러오지 못했습니다. 네트워크를 확인하세요. / Office.js could not load. Check access to appsforoffice.microsoft.com."
} else
  void Office.onReady()
    .then((info) => {
      if (
        info.host !== Office.HostType.PowerPoint ||
        !Office.context.requirements.isSetSupported("PowerPointApi", "1.4")
      ) {
        status.textContent =
          "PowerPointApi 1.4 이상이 필요합니다. / PowerPointApi 1.4 or later is required."
        return
      }
      const url = Office.context.document.url
      try {
        docName = url
          ? decodeURIComponent(url.split(/[\\/]/).pop() ?? url)
          : docName
      } catch {
        docName = "PowerPoint (Office.js)"
      }
      document.querySelector("#document")!.textContent = docName
      status.textContent = "자동 연결 중 / Connecting automatically…"
      connect.disabled = false
      void connectToOffice()
    })
    .catch((error: unknown) => {
      status.textContent = `Office.js: ${(error as Error).message}`
    })
