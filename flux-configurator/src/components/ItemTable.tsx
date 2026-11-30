interface Row {
  key: string
  brand: string
  model: string
  desc: string
  brandConfirmed?: boolean
  qty: number
  qtyFixed?: boolean
  autoValue?: number
  onQty: (v: number) => void
  onReset?: () => void
}

interface Props {
  rows: Row[]
  showAuto?: boolean
}

export default function ItemTable({ rows }: Props) {
  return (
    <div className="item-table">
      <div className="item-row item-head">
        <span>品牌</span>
        <span>型号</span>
        <span>产品说明</span>
        <span>数量</span>
      </div>
      {rows.map((r) => (
        <div className="item-row" key={r.key}>
          <span className="cell-brand">
            {r.brand}
            {r.brandConfirmed === false && <em className="brand-unconfirmed" title="品牌归属为推断，请校对">待确认</em>}
          </span>
          <span className="cell-model">{r.model}</span>
          <span className="cell-desc">{r.desc}</span>
          <span className="cell-qty">
            {r.qtyFixed ? (
              <span className="qty-fixed">× {r.qty} 件<span className="qty-lock" title="套装固定配置，不可修改">固定</span></span>
            ) : (
              <div className="qty-input-wrap">
                <input
                  className="qty-input"
                  type="number"
                  min={0}
                  value={r.qty}
                  onChange={(e) => r.onQty(Math.max(0, Number(e.target.value)))}
                />
                <span className="qty-unit">件</span>
                {r.autoValue !== undefined && (
                  r.qty === r.autoValue
                    ? <span className="qty-badge auto">自动</span>
                    : <button className="qty-reset" onClick={r.onReset} title="恢复自动计算">↺ 自动</button>
                )}
              </div>
            )}
          </span>
        </div>
      ))}
    </div>
  )
}
