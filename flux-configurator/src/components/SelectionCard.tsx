export type TierTone = 'gold' | 'silver' | 'copper'

export interface TierBadge {
  label: string
  tone: TierTone
}

interface CardMedia {
  /** 图片地址（场景图为内联 data URL，单文件版无需外部图片） */
  src: string
  alt: string
  /** 图片下方的图注，可省略 */
  caption?: string
}

interface Props {
  title: string
  subtitle?: string
  /** 对象形式渲染为「标签: 值」，字符串形式直接显示（场景卡片用） */
  tags?: ({ label: string; value: string | number } | string)[]
  badge?: TierBadge
  /** 整卡金属色：用于沉浸声核心引擎，引擎卡不带徽章 */
  metal?: 'gold' | 'silver'
  /** 置顶示意图：仅应用场景卡片使用，其他步骤不传则保持原样式 */
  media?: CardMedia
  selected: boolean
  disabled?: boolean
  disabledReason?: string
  onClick: () => void
}

export default function SelectionCard({ title, subtitle, tags, badge, metal, media, selected, disabled, disabledReason, onClick }: Props) {
  const text = (
    <>
      <div className="select-card-top">
        <span className="select-card-title">{title}</span>
        <span className="select-card-flags">
          {badge && <span className={`tier-badge tier-${badge.tone}`}>{badge.label}</span>}
          <span className={`select-check ${selected ? 'on' : ''}`}>{selected ? '✓' : ''}</span>
        </span>
      </div>
      {subtitle && <p className="select-card-sub">{subtitle}</p>}
      {tags && tags.length > 0 && (
        <div className="select-tags">
          {tags.map((t, i) => (
            <span className="tag" key={i}>{typeof t === 'string' ? t : `${t.label}: ${t.value}`}</span>
          ))}
        </div>
      )}
    </>
  )

  return (
    <button
      className={`select-card ${media ? 'scene-card' : ''} ${metal ? `metal-${metal}` : ''} ${selected ? 'selected' : ''} ${disabled ? 'disabled' : ''}`}
      onClick={disabled ? undefined : onClick}
      disabled={disabled}
      title={disabled ? disabledReason : undefined}
    >
      {media && (
        <div className="card-media">
          <img src={media.src} alt={media.alt} loading="lazy" />
          {media.caption && <span className="media-cap">{media.caption}</span>}
        </div>
      )}
      {media ? <div className="card-text">{text}</div> : text}
      {disabled && disabledReason && <p className="select-disabled-reason">{disabledReason}</p>}
    </button>
  )
}
