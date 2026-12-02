import { Tag } from 'antd'

interface Flags {
  isCancelled: boolean
  isApproved:  boolean
  hasOutpass:  boolean
  hasIrn:      boolean
}

const STATES: { on: (f: Flags) => boolean; label: string; color: string }[] = [
  { on: (f) => f.isCancelled, label: 'Cancelled', color: 'red' },
  { on: (f) => f.isApproved, label: 'Approved', color: 'green' },
  { on: (f) => f.hasIrn, label: 'E-Invoiced', color: 'blue' },
  { on: (f) => f.hasOutpass, label: 'OutPass', color: 'purple' },
]

// eslint-disable-next-line react-refresh/only-export-components
export const statusText = (f: Flags) => STATES.filter((s) => s.on(f)).map((s) => s.label).join(' ') || 'Open'

export function InvoiceStatusTags({ invoice }: { invoice: Flags }) {
  const on = STATES.filter((s) => s.on(invoice))
  if (on.length === 0) return <Tag>Open</Tag>
  return <>{on.map((s) => <Tag key={s.label} color={s.color}>{s.label}</Tag>)}</>
}
