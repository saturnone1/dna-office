import { useEffect, useState } from "react"
import { apiClient } from "@/lib/api/client"
import { useI18nStore } from "@/i18n"

type Engine = "com" | "officejs"
interface Status {
  listening: boolean
  connected: boolean
  document: string
  error: string
  setupError: string
  localRegistration: boolean
  stopped: boolean
}
const labels = {
  ko: {
    title: "PowerPoint 편집 방식",
    hint: "다음 요청부터 적용됩니다. 작업 중에는 방식이 바뀌지 않습니다.",
    connect:
      "PowerPoint에서 ‘DnA Office · Office.js’ 추가 기능을 열면 자동 연결됩니다.",
    document: "연결 문서",
    offline: "연결 대기 중",
    failed: "설정을 저장하지 못했습니다.",
    stopped:
      "실행 상태를 확인할 수 없습니다. 문서를 확인한 후 PowerPoint를 다시 시작하세요.",
    setup:
      "인증서 준비와 로컬 개발판 등록은 설치 프로그램에서 처리합니다. 연결되지 않으면 OFFICEJS-SETUP.md를 확인하세요.",
  },
  en: {
    title: "PowerPoint editing",
    hint: "Applies to the next request. The route stays fixed during a task.",
    connect:
      "Open the DnA Office · Office.js add-in in PowerPoint to connect automatically.",
    document: "Connected document",
    offline: "Waiting for connection",
    failed: "Could not save the setting.",
    stopped:
      "Execution outcome is unknown. Check the document and restart PowerPoint.",
    setup:
      "The installer prepares HTTPS and local development registration. If disconnected, see OFFICEJS-SETUP.md.",
  },
  es: {
    title: "Edición de PowerPoint",
    hint: "Se aplica a la próxima solicitud. No cambia durante una tarea.",
    connect:
      "Abra el complemento DnA Office · Office.js para conectar automáticamente.",
    document: "Documento conectado",
    offline: "Esperando conexión",
    failed: "No se pudo guardar la configuración.",
    stopped:
      "Resultado desconocido. Revise el documento y reinicie PowerPoint.",
    setup:
      "El instalador configura HTTPS y el registro de desarrollo local. Si no conecta, consulte OFFICEJS-SETUP.md.",
  },
}

export function OfficeEngineSettings() {
  const language = useI18nStore((s) => s.language)
  const text = labels[language as keyof typeof labels] ?? labels.en
  const [engine, setEngine] = useState<Engine | null>(null)
  const [saving, setSaving] = useState(false)
  const [failed, setFailed] = useState(false)
  const [status, setStatus] = useState<Status | null>(null)
  useEffect(() => {
    let active = true
    void apiClient<{ ui: { editEngine: Engine } }>("/api/settings/ui")
      .then(({ ok, data }) => {
        if (active) {
          if (ok && data?.ui)
            setEngine(data.ui.editEngine === "officejs" ? "officejs" : "com")
          else setFailed(true)
        }
      })
      .catch(() => {
        if (active) setFailed(true)
      })
    return () => {
      active = false
    }
  }, [])
  useEffect(() => {
    if (engine !== "officejs") return
    let active = true
    let pending = false
    const refresh = async () => {
      if (pending) return
      pending = true
      try {
        const { ok, data } = await apiClient<Status>("/api/officejs/status")
        if (active) setStatus(ok && data ? data : null)
      } catch {
        if (active) setStatus(null)
      } finally {
        pending = false
      }
    }
    void refresh()
    const timer = setInterval(() => void refresh(), 3000)
    return () => {
      active = false
      clearInterval(timer)
    }
  }, [engine])
  async function change(next: Engine) {
    setSaving(true)
    setFailed(false)
    try {
      const { ok, data } = await apiClient<{ ui: { editEngine: Engine } }>(
        "/api/settings/ui",
        { method: "PUT", body: { editEngine: next } }
      )
      if (ok && data?.ui.editEngine === next) {
        setEngine(next)
        setStatus(null)
      } else setFailed(true)
    } catch {
      setFailed(true)
    } finally {
      setSaving(false)
    }
  }
  return (
    <div className="space-y-2 border-t pt-3 text-xs">
      <label htmlFor="office-edit-engine" className="font-medium">
        {text.title}
      </label>
      <select
        id="office-edit-engine"
        className="h-8 w-full rounded-md border bg-background px-2"
        value={engine ?? "com"}
        disabled={engine === null || saving}
        onChange={(e) => void change(e.target.value as Engine)}
      >
        <option value="com">COM / VSTO</option>
        <option value="officejs">Office.js</option>
      </select>
      <p className="text-muted-foreground">{text.hint}</p>
      {failed && (
        <p role="alert" className="text-destructive">
          {text.failed}
        </p>
      )}
      {engine === "officejs" && (
        <div className="space-y-2 break-words">
          <p>
            {status?.stopped
              ? text.stopped
              : status?.connected
                ? `${text.document}: ${status.document}`
                : text.offline}
          </p>
          {status?.error && (
            <p role="alert" className="text-destructive">
              {status.error}
            </p>
          )}
          {!status?.connected && status?.setupError && (
            <p role="alert" className="text-destructive">
              {status.setupError}
            </p>
          )}
          {status?.listening && !status.stopped && !status.connected && (
            <p>{text.connect}</p>
          )}
          <p className="text-muted-foreground">{text.setup}</p>
        </div>
      )}
    </div>
  )
}
