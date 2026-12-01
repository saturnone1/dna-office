import { useEffect, useState } from "react"
import { useT, type MessageKey } from "@/i18n"
import { SETTINGS_RESULT_EVENT } from "@/lib/api/settings-result"
import { Button } from "@/components/ui/button"
export function SettingsSaveDetails({ fallback, recover, disabled }: {
  fallback: MessageKey | null
  recover: () => void
  disabled: boolean
}) {
  const t = useT()
  const [failure, setFailure] = useState<MessageKey | null>(null)
  useEffect(() => {
    const receive = (event: Event) =>
      setFailure((event as CustomEvent<MessageKey | null>).detail)
    window.addEventListener(SETTINGS_RESULT_EVENT, receive)
    return () => window.removeEventListener(SETTINGS_RESULT_EVENT, receive)
  }, [])
  const message = failure ?? fallback
  return message ? (
    <div className="space-y-2">
      <p role="alert" className="text-xs text-destructive">{t(message)}</p>
      {failure === "settings.failure.invalid" && (
        <Button type="button" size="sm" variant="outline" disabled={disabled} onClick={recover}>
          {t("settings.recoverAndSave")}
        </Button>
      )}
    </div>
  ) : null
}
