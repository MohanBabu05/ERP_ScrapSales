import { useEffect } from 'react'
import { App, notification as staticNotification } from 'antd'
import type { NotificationInstance } from 'antd/es/notification/interface'

// Same toasts as Spinrise (spinrise-web/src/shared/lib/notificationHelper.ts): top-right
// notification, "Success" / "Error" title, the message as description, progress bar.

type NotifyType = 'success' | 'error' | 'warning' | 'info'

let boundApi: NotificationInstance | null = null

const DURATION: Record<NotifyType, number> = {
  success: 3,
  info:    3,
  warning: 4.5,
  error:   5,
}

/** Mount ONCE inside AntD's <App> (App.tsx) so notifications use the app theme. */
export function NotificationBridge() {
  const { notification } = App.useApp()
  useEffect(() => {
    boundApi = notification
    return () => { boundApi = null }
  }, [notification])
  return null
}

function notify(type: NotifyType, message: string, description?: string) {
  const api = boundApi ?? staticNotification
  api[type]({
    title:        message,
    description,
    placement:    'topRight',
    duration:     DURATION[type],
    showProgress: true,
    style:        { width: 380 },
  })
}

export const notifySuccess = (description: string, message = 'Success') => notify('success', message, description)
export const notifyError   = (description: string, message = 'Error') => notify('error', message, description)
export const notifyWarning = (description: string, message = 'Warning') => notify('warning', message, description)
export const notifyInfo    = (description: string, message = 'Information') => notify('info', message, description)
