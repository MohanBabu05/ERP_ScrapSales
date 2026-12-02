import { useMemo } from 'react'
import dayjs from 'dayjs'
import { useAuthStore } from '@/store/authStore'

export const ISO = 'YYYY-MM-DD'

/** The login financial year and processing date of the session. */
export function useFinancialYear() {
  const yearEnd = useAuthStore((s) => s.session?.financialYearEnd ?? '')
  const loginDate = useAuthStore((s) => s.session?.loginDate ?? '')
  return useMemo(() => {
    const end = dayjs(yearEnd || undefined)
    return {
      fromDate: end.subtract(1, 'year').add(1, 'day').format(ISO),
      toDate: end.format(ISO),
      processingDate: dayjs(loginDate || undefined).format(ISO),
    }
  }, [yearEnd, loginDate])
}
