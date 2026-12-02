import { useEffect, useRef, useState } from 'react'
import { ReportPreviewModal } from '@/shared/components/ReportPreviewModal'
import { notifyError } from '@/shared/lib/notificationHelper'
import { crystalErrorMessage, renderCrystalReport } from '@/shared/api/crystalReportApi'

// Print of the OutPass on screen: the ERP 7.4 gate OutPass (VB6 Cry_Waste_Gate_outpass,
// procedure ksp_Scrap_Outpass).

interface Props {
  divCode: string
  docNo:   string
  docDate: string
  onClose: () => void
}

export function OutpassPrint({ divCode, docNo, docDate, onClose }: Props) {
  const [blobUrl, setBlobUrl] = useState<string | null>(null)
  const close = useRef(onClose)
  useEffect(() => { close.current = onClose })

  useEffect(() => {
    let cancelled = false
    let url = ''
    renderCrystalReport({
      reportPath: 'ScrapSales/Transactions/ScrapOutPassReport.rpt',
      parameters: { '@Divcode': divCode, '@Docno': docNo, '@Docdt': docDate },
    }, { timeoutMs: 125000 })
      .then((r) => {
        if (cancelled) { URL.revokeObjectURL(r.blobUrl); return }
        url = r.blobUrl
        setBlobUrl(url)
      })
      .catch(async (e) => {
        const message = await crystalErrorMessage(e, 'The OutPass could not be printed.')
        if (cancelled) return
        notifyError(message)
        close.current()
      })
    return () => {
      cancelled = true
      if (url) URL.revokeObjectURL(url)
    }
  }, [divCode, docNo, docDate])

  return (
    <ReportPreviewModal open loading={!blobUrl} blobUrl={blobUrl}
      filename={`ScrapOutPass_${docNo}.pdf`} onClose={onClose} />
  )
}
