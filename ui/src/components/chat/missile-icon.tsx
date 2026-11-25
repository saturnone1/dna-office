/** Small decorative missile mark shared by the welcome screen and agent avatars. */
export function MissileIcon({ size = 16, className }: { size?: number; className?: string }): React.JSX.Element {
  return (
    <svg width={size} height={size} viewBox="0 0 24 24" fill="none" stroke="currentColor"
      strokeWidth="1.7" strokeLinecap="round" strokeLinejoin="round" className={className}
      aria-hidden="true" focusable="false">
      <path d="M8 13 17 4l4-1-1 4-9 9-3-3Z" />
      <path d="m11 10-5 1-3 3 6-1m5 0-1 6-3 3 1-6M7 17l-3 3m1-5-3 3m7 1-3 3" />
    </svg>
  )
}
