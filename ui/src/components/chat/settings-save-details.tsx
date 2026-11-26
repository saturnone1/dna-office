import { useEffect, useState } from "react"
import { useT, type MessageKey } from "@/i18n"
import { SETTINGS_RESULT_EVENT } from "@/lib/api/settings-result"
export function SettingsSaveDetails() {
  const t = useT()
  const [failure, setFailure] = useState<MessageKey | null>(null)
  useEffect(() => {
    const receive = (event: Event) =>
      setFailure((event as CustomEvent<MessageKey | null>).detail)
    window.addEventListener(SETTINGS_RESULT_EVENT, receive)
    return () => window.removeEventListener(SETTINGS_RESULT_EVENT, receive)
  }, [])
  return failure ? (
    <p role="alert" className="text-xs text-destructive">
      {t(failure)}
    </p>
  ) : null
}
