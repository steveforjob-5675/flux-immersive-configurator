interface Props {
  title: string
  subtitle?: string
  tags?: { label: string; value: string | number }[]
  selected: boolean
  disabled?: boolean
  disabledReason?: string
  onClick: () => void
}

export default function SelectionCard({ title, subtitle, tags, selected, disabled, disabledReason, onClick }: Props) {
  return (
    <button
      className={`select-card ${selected ? 'selected' : ''} ${disabled ? 'disabled' : ''}`}
      onClick={disabled ? undefined : onClick}
      disabled={disabled}
      title={disabled ? disabledReason : undefined}
    >
      <div className="select-card-top">
        <span className="select-card-title">{title}</span>
        <span className={`select-check ${selected ? 'on' : ''}`}>{selected ? '✓' : ''}</span>
      </div>
      {subtitle && <p className="select-card-sub">{subtitle}</p>}
      {tags && tags.length > 0 && (
        <div className="select-tags">
          {tags.map((t, i) => (
            <span className="tag" key={i}>{t.label}: {t.value}</span>
          ))}
        </div>
      )}
      {disabled && disabledReason && <p className="select-disabled-reason">{disabledReason}</p>}
    </button>
  )
}
