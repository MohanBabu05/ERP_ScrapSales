import { Table } from 'antd'
import type { TableColumnsType } from 'antd'
import { BarChartOutlined } from '@ant-design/icons'
import type { SalesSummaryRow } from '../api/reportsApi'

// Sales Summary on screen (Party-wise / Scrap Type-wise / Tax-HSN), with a total line. The same
// figures download as Excel from the toolbar.

const money = (v: number | null | undefined) =>
  (v ?? 0).toLocaleString('en-IN', { minimumFractionDigits: 2, maximumFractionDigits: 2 })
const quantity = (v: number) => v.toLocaleString('en-IN', { minimumFractionDigits: 3, maximumFractionDigits: 3 })

const HEADINGS: Record<string, { code: string; name: string; extra: string }> = {
  PARTY: { code: 'Party ID', name: 'Party Name', extra: 'GST Number' },
  SCRAP: { code: 'Scrap Type ID', name: 'Scrap Name', extra: 'UOM' },
  TAX: { code: 'HSN ID', name: 'HSN Description', extra: 'UOM' },
}

// Quantities of different units are never added: one line per unit.
const byUnit = (list: { uom: string; qty: number }[]) => {
  const units = new Map<string, number>()
  for (const q of list) units.set(q.uom, (units.get(q.uom) ?? 0) + q.qty)
  return [...units].sort(([a], [b]) => a.localeCompare(b))
    .map(([uom, qty]) => <div key={uom}>{`${quantity(qty)} ${uom}`.trim()}</div>)
}

type NumberKey = 'taxable' | 'cgst' | 'sgst' | 'igst' | 'tcs' | 'others' | 'total' | 'invoiceAmount'

export function SalesSummaryTable({ groupBy, rows }: { groupBy: string; rows: SalesSummaryRow[] }) {
  const h = HEADINGS[groupBy] ?? HEADINGS.PARTY
  const amounts: { key: NumberKey; title: string; width: number }[] = [
    { key: 'taxable', title: 'Taxable Value', width: 120 },
    { key: 'cgst', title: 'CGST', width: 100 },
    { key: 'sgst', title: 'SGST', width: 100 },
    { key: 'igst', title: 'IGST', width: 90 },
    { key: 'tcs', title: 'TCS', width: 80 },
    { key: 'others', title: 'Others', width: 80 },
    { key: 'total', title: 'Total', width: 120 },
    ...(groupBy === 'PARTY' ? [{ key: 'invoiceAmount' as const, title: 'Invoice Amount', width: 130 }] : []),
  ]

  const columns: TableColumnsType<SalesSummaryRow> = [
    { title: h.code, dataIndex: 'code', width: 110, fixed: 'left' },
    { title: h.name, dataIndex: 'name', width: 220, fixed: 'left' },
    { title: h.extra, dataIndex: 'extra', width: groupBy === 'PARTY' ? 150 : 70 },
    ...(groupBy === 'TAX'
      ? [{ title: 'GST %', dataIndex: 'gstPer', width: 70, align: 'right' as const, render: (v: number) => money(v) }]
      : []),
    { title: 'Invoices', dataIndex: 'invoices', width: 80, align: 'right' },
    { title: 'Quantity', key: 'quantity', width: 130, align: 'right', render: (_, r) => byUnit(r.quantities ?? []) },
    ...amounts.map((a) => ({
      title: a.title, dataIndex: a.key, width: a.width, align: 'right' as const,
      render: (v: number | null | undefined) => money(v),
    })),
  ]
  const leading = groupBy === 'TAX' ? 4 : 3
  const sum = (key: NumberKey) => rows.reduce((t, r) => t + (r[key] ?? 0), 0)
  const width = columns.reduce((t, c) => t + Number(c.width ?? 100), 0)

  return (
    <div style={{
      flex: 1, minHeight: 0, background: '#fff', border: '1px solid #E2E8F0', borderRadius: 10, overflow: 'auto',
      display: 'flex', flexDirection: 'column',
    }}>
      <div style={{ padding: '9px 16px', borderBottom: '1px solid #E2E8F0', display: 'flex', gap: 8, alignItems: 'center', background: '#FAFBFD' }}>
        <BarChartOutlined style={{ color: '#185FA5', fontSize: 13 }} />
        <span style={{ fontSize: 12, fontWeight: 600, color: '#2D3748' }}>Summary</span>
        <span style={{ marginLeft: 'auto', fontSize: 11, color: '#718096' }}>{rows.length} row{rows.length === 1 ? '' : 's'}</span>
      </div>
      <Table<SalesSummaryRow>
        size="small"
        bordered
        rowKey={(r) => `${r.code}|${r.extra}|${r.gstPer ?? ''}`}
        columns={columns}
        dataSource={rows}
        pagination={false}
        scroll={{ x: width }}
        locale={{ emptyText: 'No invoices found for this selection.' }}
        summary={() => (rows.length === 0 ? null : (
          <Table.Summary.Row style={{ fontWeight: 700, background: '#F4F6F9' }}>
            <Table.Summary.Cell index={0} colSpan={leading}>Total</Table.Summary.Cell>
            {/* Invoices are only added party-wise: elsewhere one invoice appears in several rows. */}
            <Table.Summary.Cell index={leading} align="right">
              {groupBy === 'PARTY' ? rows.reduce((t, r) => t + r.invoices, 0) : ''}
            </Table.Summary.Cell>
            <Table.Summary.Cell index={leading + 1} align="right">{byUnit(rows.flatMap((r) => r.quantities ?? []))}</Table.Summary.Cell>
            {amounts.map((a, i) => (
              <Table.Summary.Cell key={a.key} index={leading + 2 + i} align="right">{money(sum(a.key))}</Table.Summary.Cell>
            ))}
          </Table.Summary.Row>
        ))}
      />
    </div>
  )
}
