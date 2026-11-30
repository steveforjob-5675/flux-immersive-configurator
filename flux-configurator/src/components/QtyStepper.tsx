interface Props {
  value: number
  min?: number
  onChange: (v: number) => void
  recommend?: number
  recommendLabel?: string
}

export default function QtyStepper({ value, min = 0, onChange, recommend, recommendLabel }: Props) {
  const dec = () => onChange(Math.max(min, value - 1))
  const inc = () => onChange(value + 1)
  return (
    <div className="qty-stepper">
      <button type="button" onClick={dec} disabled={value <= min} aria-label="减少数量">−</button>
      <input
        type="number"
        min={min}
        value={value}
        onChange={(e) => onChange(Math.max(min, Number(e.target.value)))}
        aria-label="配置数量"
      />
      <button type="button" onClick={inc} aria-label="增加数量">+</button>
      {recommend !== undefined && (
        <button
          type="button"
          className="qty-stepper-recommend"
          onClick={() => onChange(recommend)}
          disabled={value === recommend}
        >
          {recommendLabel || `恢复推荐 ${recommend}`}
        </button>
      )}
    </div>
  )
}
