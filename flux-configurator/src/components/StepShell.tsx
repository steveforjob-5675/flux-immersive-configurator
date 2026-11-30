import type { ReactNode } from 'react'

interface Props {
  index: number
  title: string
  subtitle: string
  active: boolean
  done: boolean
  onJump: () => void
  children: ReactNode
}

export default function StepShell({ index, title, subtitle, active, done, onJump, children }: Props) {
  return (
    <section className={`step-card ${active ? 'active' : ''} ${done ? 'done' : ''}`}>
      <header className="step-head" onClick={done ? onJump : undefined} style={{ cursor: done ? 'pointer' : 'default' }}>
        <span className={`step-num ${done ? 'checked' : ''}`}>{done ? '✓' : index}</span>
        <div className="step-heading">
          <h3>{title}</h3>
          <p>{subtitle}</p>
        </div>
        {done && <span className="step-edit">点击修改</span>}
      </header>
      {(active || done) && <div className="step-body">{children}</div>}
    </section>
  )
}
