import { useEffect, useRef, useState } from 'react'
import { DatePicker } from 'antd'
import { CheckOutlined } from '@ant-design/icons'
import dayjs, { type Dayjs } from 'dayjs'
import { useNavigate } from 'react-router-dom'
import { PRDocBand, TbBtn } from '@/shared/components/toolbar/Toolbar'
import { notifyError } from '@/shared/lib/notificationHelper'
import { useAuthStore } from '@/store/authStore'
import { errorMessage } from '@/features/scrap-sales/setup/shared/setupApi'
import { housekeepingApi } from '../shared/housekeepingApi'

// Scrap Sales > House Keeping > Processing Date (VB6 pdate.frm, ModuleMenu mnupdt), as Spinrise's
// features/housekeeping/change-processing-date: one date and one "Change & Exit" button. Nothing
// is saved in the database: the processing date (and its financial year) belongs to the session
// and the next login starts again with the date chosen there.

const ISO = 'YYYY-MM-DD'

export default function ProcessingDatePage() {
  const navigate = useNavigate()
  const processingDate = useAuthStore((s) => s.session?.loginDate ?? '')
  const changeProcessingDate = useAuthStore((s) => s.changeProcessingDate)
  const [selected, setSelected] = useState(() => processingDate || dayjs().format(ISO))
  const [saving, setSaving] = useState(false)
  const busy = useRef(false)   // one check at a time, also on a double click

  useEffect(() => { document.title = 'Processing Date | Spinrise ERP' }, [])

  const changeAndExit = async () => {
    if (busy.current) return
    busy.current = true
    setSaving(true)
    try {
      const info = await housekeepingApi.checkProcessingDate(selected)
      changeProcessingDate(selected, dayjs(info.yearTo).format(ISO))
      void navigate('/main')
    } catch (e) {
      notifyError(errorMessage(e, 'The Processing Date could not be changed.'))
    } finally {
      busy.current = false
      setSaving(false)
    }
  }

  return (
    <div style={{ display: 'flex', flexDirection: 'column', flex: '1 1 0', height: 0, minHeight: 0, overflow: 'hidden' }}>
      <PRDocBand
        breadcrumb={['House Keeping', 'Processing Date']}
        trailing={
          <span style={{ fontSize: 11, fontWeight: 600, color: 'rgba(255,255,255,0.78)', whiteSpace: 'nowrap' }}>
            Current: <span style={{ color: '#fff' }}>{processingDate ? dayjs(processingDate).format('DD-MMM-YYYY') : '—'}</span>
          </span>
        }
      />
      <div style={{ background: '#fff', borderBottom: '1px solid #E2E2E2', display: 'flex', alignItems: 'center', padding: '0 12px', height: 44, flexShrink: 0 }}>
        <TbBtn icon={<CheckOutlined />} label="Change & Exit" title="Change & Exit" disabled={saving || !selected}
          onClick={() => void changeAndExit()} />
      </div>
      <div style={{ flex: 1, minHeight: 0, overflow: 'auto', background: '#F5F5F3', padding: 24 }}>
        <div style={{ background: '#fff', border: '1px solid #E2E8F0', borderRadius: 8, padding: '32px 36px', width: 320 }}>
          <label htmlFor="processing-date" style={{ display: 'block', fontSize: 12, fontWeight: 600, color: '#4A5568', marginBottom: 3 }}>
            Change Processing Date
          </label>
          <DatePicker
            id="processing-date"
            style={{ width: '100%' }}
            format="DD-MMM-YYYY"
            value={dayjs(selected)}
            onChange={(d: Dayjs | null) => { if (d) setSelected(d.format(ISO)) }}
            disabled={saving}
            disabledDate={(d: Dayjs) => d.isAfter(dayjs(), 'day')}
            allowClear={false}
            autoFocus
          />
        </div>
      </div>
    </div>
  )
}
