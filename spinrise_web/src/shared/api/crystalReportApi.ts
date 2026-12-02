import api from '@/shared/api/client'

/**
 * Generic Crystal Reports client — a copy of Spinrise's shared/api/crystalReportApi.ts (same name,
 * same call), so Scrap Sales print code needs no change at merge. Renders ANY existing .rpt via the
 * backend gateway (POST /api/v1/reports/render → CrystalReportService → Crystal runtime).
 *
 * No report-specific code: pass the report's path (relative to the Crystal service's Reports
 * folder, e.g. 'ScrapSales/Setup/Scrapinvoice.rpt' — Reports\ScrapSales\<menu folder>\<file>.rpt)
 * and its parameters. The backend sets the target database itself, so it is not sent from here.
 *
 * Usage (from a Print button):
 *   const { blobUrl, filename } = await renderCrystalReport({
 *     reportPath: 'ScrapSales/Setup/Scrapinvoice.rpt',
 *     parameters: { '@divcode': '01', '@invno': 125 },
 *   })
 *   window.open(blobUrl)            // preview
 *   // or: const a = document.createElement('a'); a.href = blobUrl; a.download = filename; a.click()
 */
export interface CrystalReportRequest {
  /** Path to the .rpt relative to the Crystal service's ReportsRoot. */
  reportPath: string
  /** Crystal parameter name → value (scalar or array for multi-value). Optional params may be omitted. */
  parameters: Record<string, unknown>
  /** Export format: 'Pdf' (default), 'Excel', 'Word', 'Csv'. */
  exportFormat?: 'Pdf' | 'Excel' | 'Word' | 'Csv'
  /**
   * Optional raw Crystal record-selection-formula override — only for a report with no declared
   * parameters whose selection is a literal baked into the .rpt. Crystal formula syntax against the
   * report's own field/table names, e.g. `{in_scraphead.invno} >= 19 and {in_scraphead.invno} <= 20`.
   */
  recordSelectionFormula?: string
  /**
   * Optional named report formulas (the VB's CrystalReport1.Formulas(n)): formula name -> formula
   * text, Crystal syntax, so a string literal needs its own quotes, e.g. `{ Title: "'Scrap Invoice'" }`.
   */
  formulas?: Record<string, string>
}

export interface CrystalRenderOptions {
  /**
   * Browser-side wait for this one render, in milliseconds. The shared client gives up after 60 s;
   * the gateway itself allows CrystalReportService:TimeoutSeconds (120 s). Omit for normal reports.
   */
  timeoutMs?: number
}

export const renderCrystalReport = async (
  request: CrystalReportRequest,
  options?: CrystalRenderOptions,
): Promise<{ blobUrl: string; filename: string }> => {
  const response = await api.post('reports/render', request, {
    responseType: 'blob',
    ...(options?.timeoutMs ? { timeout: options.timeoutMs } : {}),
  })

  const contentType =
    (response.headers?.['content-type'] as string | undefined) ?? 'application/pdf'
  const blobUrl = URL.createObjectURL(new Blob([response.data as BlobPart], { type: contentType }))

  // Prefer the server-provided filename from Content-Disposition; fall back to the report name.
  const disposition = (response.headers?.['content-disposition'] as string | undefined) ?? ''
  const match = /filename\*?=(?:UTF-8''|")?([^";]+)/i.exec(disposition)
  const filename =
    (match?.[1] && decodeURIComponent(match[1].trim())) ||
    `${request.reportPath.split(/[\\/]/).pop()?.replace(/\.rpt$/i, '') ?? 'report'}.pdf`

  return { blobUrl, filename }
}

/**
 * Error text for a failed render. The response is a Blob (responseType 'blob'), so the API's JSON
 * { message } has to be read out of it first.
 */
export async function crystalErrorMessage(error: unknown, fallback = 'The report could not be printed.'): Promise<string> {
  const data = (error as { response?: { data?: unknown } })?.response?.data
  if (data instanceof Blob) {
    try {
      const parsed = JSON.parse(await data.text()) as { message?: string }
      if (parsed.message) return parsed.message
    } catch { /* not JSON */ }
  }
  if ((error as { response?: unknown })?.response === undefined) return 'Cannot reach the Scrap Sales API. Check that it is running.'
  return fallback
}
