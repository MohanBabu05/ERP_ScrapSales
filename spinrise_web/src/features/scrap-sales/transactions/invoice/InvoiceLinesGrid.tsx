import { Button, InputNumber, Select, Tooltip } from 'antd'
import { DeleteOutlined, PlusOutlined, WarningFilled } from '@ant-design/icons'
import { erpRowBg, erpTd, erpTh } from '@/shared/styles/erpTable'
import { money, quantity, quantityByUnit, sum } from '@/features/scrap-sales/queries/shared/format'
import type { InvoiceLine, InvoiceLineInput, InvoiceSetup } from '../shared/transactionsApi'
import { isBlank, newLine, type LineRow } from './invoiceLines'

// The scrap lines of an invoice. Scrap Type, Quantity, Rate, Others (and the GST ID when the Scrap
// Rate gives none) are typed; every other figure comes from the calculation procedure, the same
// one that saves the invoice.

const COLUMNS = ['#', 'Scrap Type', 'HSN', 'UOM', 'Quantity', 'Rate', 'Others', 'GST ID', 'GST %', 'Material Value',
  'Packing', 'Taxable Value', 'CGST', 'SGST', 'IGST', 'TCS', 'Total Amount']
const LEFT = new Set(['#', 'Scrap Type', 'HSN', 'UOM', 'GST ID'])

const cell = erpTd({ whiteSpace: 'nowrap', padding: '3px 3px', fontSize: 11.5 })
const figure = erpTd({ whiteSpace: 'nowrap', padding: '3px 3px', fontSize: 11.5, textAlign: 'right' })
const total = erpTd({ whiteSpace: 'nowrap', padding: '4px 3px', fontSize: 11.5, textAlign: 'right', fontWeight: 700, background: '#EEF2F8' })

interface Props {
  editable: boolean
  rows:     LineRow[]
  onChange: (rows: LineRow[]) => void
  /** The calculated (or stored) figures, in the order of the rows. */
  figures:  (InvoiceLine | undefined)[]
  setup:    InvoiceSetup | null
  /** The one GST % the Invoice Type bills here; null = not restricted. */
  typeRate: number | null
}

export function InvoiceLinesGrid({ editable, rows, onChange, figures, setup, typeRate }: Props) {
  const types = setup?.scrapTypes ?? []
  // Only the Invoice Type's rate is offered (nil rated always; a scrap type without a known rate too).
  const billable = (per: number | null) => typeRate === null || per === null || per === 0 || per === typeRate
  const gstIds = (setup?.gstIds ?? []).filter((g) => billable(g.per))
  const patch = (key: number, values: Partial<InvoiceLineInput>) =>
    onChange(rows.map((r) => (r.key === key ? { ...r, ...values } : r)))

  // The Scrap Rate of the month fills the rate and the GST ID.
  const pickType = (key: number, code: string) => {
    const type = types.find((t) => t.code === code)
    patch(key, { scrapCode: code, rate: type?.hasRate ? type.rate : null, gstId: type?.gstId ?? '' })
  }

  const addLine = () => onChange([...rows, newLine()])
  const removeLine = (key: number) => onChange(rows.length === 1 ? [newLine()] : rows.filter((r) => r.key !== key))

  const shown = figures.filter((f): f is InvoiceLine => !!f)
  const columns = editable ? [...COLUMNS, ''] : COLUMNS

  return (
    <div>
      <div style={{ overflow: 'auto', maxHeight: 340 }}>
        <table style={{ width: '100%', borderCollapse: 'collapse' }} aria-label="Scrap lines">
          <thead>
            <tr>{columns.map((c) => (
              <th key={c || 'remove'} style={erpTh({ textAlign: LEFT.has(c) ? 'left' : 'right', padding: '5px 3px', letterSpacing: 0 })}>{c}</th>
            ))}</tr>
          </thead>
          <tbody>
            {rows.map((r, i) => {
              const f = figures[i]
              const type = types.find((t) => t.code === r.scrapCode)
              const problem = editable && !isBlank(r) ? f?.problem : ''
              // The GST ID comes from the Scrap Rate; it is chosen only when the rate gives none.
              const gstFixed = !!type?.hasRate && !!type.gstId
              return (
                <tr key={r.key} style={{ background: problem ? '#FFF2F0' : erpRowBg(i) }}>
                  <td style={cell}>
                    {problem ? <Tooltip title={problem}><WarningFilled aria-label={problem} style={{ color: '#CF1322' }} /></Tooltip> : i + 1}
                  </td>
                  <td style={{ ...cell, minWidth: 190, maxWidth: 230, overflow: 'hidden', textOverflow: 'ellipsis' }}>
                    {editable ? (
                      <Select size="small" showSearch optionFilterProp="label" placeholder="Select Scrap Type…" style={{ width: '100%' }}
                        aria-label={`Scrap Type of line ${i + 1}`} value={r.scrapCode || undefined} popupMatchSelectWidth={false}
                        options={types.filter((t) => billable(t.gstPer) || t.code === r.scrapCode)
                          .map((t) => ({ value: t.code, label: `${t.code} - ${t.name}` }))}
                        onChange={(v: string) => pickType(r.key, v)} />
                    ) : <span>{r.scrapCode} - {f?.scrapName}</span>}
                  </td>
                  <td style={cell}>{type?.hsn ?? f?.hsn}</td>
                  <td style={cell}>{type?.uom ?? f?.uom}</td>
                  <td style={figure}>
                    {editable ? (
                      <InputNumber size="small" controls={false} min={0} max={999999999.999} precision={3} style={{ width: 84 }}
                        aria-label={`Quantity of line ${i + 1}`} value={r.qty} onChange={(v) => patch(r.key, { qty: v })} />
                    ) : quantity(r.qty ?? 0)}
                  </td>
                  <td style={figure}>
                    {editable ? (
                      <Tooltip title={type?.taxInclusive ? 'Tax Inclusive rate: the tax is taken out of it' : undefined}>
                        <InputNumber size="small" controls={false} min={0} max={9999999.999} precision={3} style={{ width: 82 }}
                          aria-label={`Rate of line ${i + 1}`} value={r.rate} onChange={(v) => patch(r.key, { rate: v })}
                          suffix={type?.taxInclusive ? <span style={{ fontSize: 10, color: '#BA7517' }}>incl</span> : undefined} />
                      </Tooltip>
                    ) : <>{quantity(r.rate ?? 0)}{f?.taxInclusive ? ' (incl)' : ''}</>}
                  </td>
                  <td style={figure}>
                    {editable ? (
                      <InputNumber size="small" controls={false} min={0} max={9999999.99} precision={2} style={{ width: 62 }}
                        aria-label={`Others of line ${i + 1}`} value={r.others} onChange={(v) => patch(r.key, { others: v })}
                        onKeyDown={(e) => { if (e.key === 'Enter' && i === rows.length - 1) { e.preventDefault(); addLine() } }} />
                    ) : money(r.others ?? 0)}
                  </td>
                  <td style={cell}>
                    {editable && !gstFixed ? (
                      <Select size="small" showSearch optionFilterProp="label" placeholder="GST ID…" style={{ width: 70 }}
                        aria-label={`GST ID of line ${i + 1}`} value={r.gstId || undefined} popupMatchSelectWidth={false}
                        options={gstIds.map((g) => ({ value: g.code, label: `${g.code} - ${g.name}` }))}
                        optionLabelProp="value" onChange={(v: string) => patch(r.key, { gstId: v })} />
                    ) : (f?.gstId || r.gstId)}
                  </td>
                  <td style={figure}>{f && money(f.gstPer)}</td>
                  <td style={figure}>{f && money(f.materialValue)}</td>
                  <td style={figure}>{f && money(f.packingCharges)}</td>
                  <td style={figure}>{f && money(f.taxableValue)}</td>
                  <td style={figure}>{f && money(f.cgst)}</td>
                  <td style={figure}>{f && money(f.sgst)}</td>
                  <td style={figure}>{f && money(f.igst)}</td>
                  <td style={figure}>{f && money(f.tcs)}</td>
                  <td style={{ ...figure, fontWeight: 600 }}>{f && money(f.totalAmount)}</td>
                  {editable && (
                    <td style={cell}>
                      <Button type="text" size="small" danger icon={<DeleteOutlined />} aria-label={`Remove line ${i + 1}`}
                        title="Remove line" onClick={() => removeLine(r.key)} />
                    </td>
                  )}
                </tr>
              )
            })}
          </tbody>
          {shown.length > 0 && (
            <tfoot style={{ position: 'sticky', bottom: 0 }}>
              <tr>
                <td style={total} colSpan={4}>Total</td>
                {/* Quantities of different units are not added. */}
                <td style={total}>{quantityByUnit(shown.filter((f) => f.qty > 0)).map((t) => <div key={t}>{t}</div>)}</td>
                <td style={total} />
                <td style={total}>{money(sum(shown, (f) => f.others))}</td>
                <td style={total} colSpan={2} />
                <td style={total}>{money(sum(shown, (f) => f.materialValue))}</td>
                <td style={total}>{money(sum(shown, (f) => f.packingCharges))}</td>
                <td style={total}>{money(sum(shown, (f) => f.taxableValue))}</td>
                <td style={total}>{money(sum(shown, (f) => f.cgst))}</td>
                <td style={total}>{money(sum(shown, (f) => f.sgst))}</td>
                <td style={total}>{money(sum(shown, (f) => f.igst))}</td>
                <td style={total}>{money(sum(shown, (f) => f.tcs))}</td>
                <td style={total}>{money(sum(shown, (f) => f.totalAmount))}</td>
                {editable && <td style={total} />}
              </tr>
            </tfoot>
          )}
        </table>
      </div>
      {editable && (
        <div style={{ padding: '6px 4px 2px' }}>
          <Button size="small" icon={<PlusOutlined />} onClick={addLine}>Add Line</Button>
        </div>
      )}
    </div>
  )
}
