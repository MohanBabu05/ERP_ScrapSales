import { useEffect, useState } from 'react'
import { Modal, Radio, Spin } from 'antd'
import { ReportPreviewModal } from '@/shared/components/ReportPreviewModal'
import { notifyError } from '@/shared/lib/notificationHelper'
import { crystalErrorMessage, renderCrystalReport } from '@/shared/api/crystalReportApi'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { reportsApi } from '@/features/scrap-sales/reports/api/reportsApi'
import { invoiceApi } from '../shared/transactionsApi'
import { REPORT_CONFIGS } from '@/features/scrap-sales/reports/configs/reportConfigs'

// Print of the invoice on screen: the same GST Crystal invoice as Reports > Scrap Invoice, for the
// chosen print copy (Original for Buyer, ...).

interface Props {
  open:    boolean
  divCode: string
  invType: string
  invNo:   string
  onClose: () => void
  /** The invoice is now recorded as printed. */
  onPrinted: () => void
}

const crystalText = (s: string) => `"${s.replace(/"/g, '""')}"`

export function InvoicePrint({ open, divCode, invType, invNo, onClose, onPrinted }: Props) {
  const [copies, setCopies] = useState<string[] | null>(null)
  const [copy, setCopy] = useState('')
  const [preview, setPreview] = useState<{ loading: boolean; blobUrl: string | null } | null>(null)

  useEffect(() => {
    if (!open || copies) return
    reportsApi.printTypes()
      .then((list) => {
        setCopies(list)
        setCopy(list.find((p) => p.toUpperCase().includes('ORIGINAL')) ?? list[0] ?? '')
      })
      .catch((e) => { notifyError(errorMessage(e, 'The print copies could not be loaded.')); onClose() })
  }, [open, copies, onClose])

  const print = async () => {
    const config = REPORT_CONFIGS.find((c) => c.id === 'scrap-invoice')!
    onClose()
    setPreview({ loading: true, blobUrl: null })
    try {
      const { blobUrl } = await renderCrystalReport({
        reportPath: config.reportPath,
        parameters: { '@DIVCODE': divCode, '@INV_NO': invNo, '@INV_TYPE': invType },
        formulas: { invHead: crystalText(copy) },
      }, { timeoutMs: 125000 })
      // Recorded before the print is shown: a printed invoice can only be cancelled.
      try {
        await invoiceApi.markPrinted(invType, invNo)
      } catch (e) {
        URL.revokeObjectURL(blobUrl)
        setPreview(null)
        notifyError(errorMessage(e, 'The print could not be recorded. Please try again.'))
        return
      }
      setPreview({ loading: false, blobUrl })
      onPrinted()
    } catch (e) {
      setPreview(null)
      notifyError(await crystalErrorMessage(e, 'The invoice could not be printed.'))
    }
  }

  const closePreview = () => {
    if (preview?.blobUrl) URL.revokeObjectURL(preview.blobUrl)
    setPreview(null)
  }

  return (
    <>
      <Modal open={open} title={`Print Invoice ${invNo}`} okText="Print" onOk={() => void print()} onCancel={onClose}
        okButtonProps={{ disabled: !copy }} width={420} destroyOnHidden>
        {!copies ? <Spin /> : copies.length === 0 ? 'No print copy is defined for this division.' : (
          <Radio.Group value={copy} onChange={(e) => setCopy(e.target.value as string)}
            style={{ display: 'flex', flexDirection: 'column', gap: 8 }}
            options={copies.map((c) => ({ value: c, label: c }))} />
        )}
      </Modal>
      <ReportPreviewModal open={!!preview} loading={!!preview?.loading} blobUrl={preview?.blobUrl ?? null}
        filename={`ScrapInvoice_${invType}_${invNo}.pdf`} onClose={closePreview} />
    </>
  )
}
