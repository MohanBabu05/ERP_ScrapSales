import { Button, Modal } from 'antd'
import { ExclamationCircleFilled } from '@ant-design/icons'

// Same confirm-delete dialog as Spinrise (shared/components/ConfirmDeleteDialog.tsx), shared by
// every Setup master. The API decides whether the delete is allowed.

interface ConfirmDeleteDialogProps {
  open:      boolean
  itemLabel: string
  deleting:  boolean
  onConfirm: () => void
  onCancel:  () => void
}

export function ConfirmDeleteDialog({ open, itemLabel, deleting, onConfirm, onCancel }: ConfirmDeleteDialogProps) {
  return (
    <Modal open={open} onCancel={onCancel} footer={null} width="min(95vw, 420px)" destroyOnHidden>
      <div style={{ fontSize: 22, color: '#BA7517', marginBottom: 8 }}>
        <ExclamationCircleFilled />
      </div>
      <div style={{ fontSize: 15, fontWeight: 700, color: '#1E293B', marginBottom: 6 }}>
        Confirm Delete
      </div>
      <div style={{ fontSize: 12, color: '#64748B', lineHeight: 1.6, marginBottom: 16 }}>
        Are you sure you want to delete <strong>{itemLabel}</strong>? This cannot be undone.
      </div>
      <div style={{ display: 'flex', justifyContent: 'flex-end', gap: 8 }}>
        <Button onClick={onCancel} disabled={deleting}>Cancel</Button>
        <Button danger type="primary" loading={deleting} onClick={onConfirm}>
          Yes, Delete
        </Button>
      </div>
    </Modal>
  )
}
