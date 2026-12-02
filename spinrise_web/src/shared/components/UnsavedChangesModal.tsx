import { Modal, Typography } from 'antd'

// Same Cancel-confirm as Spinrise (shared/components/UnsavedChangesModal.tsx, shell:cancelUnsaved.*).

interface Props {
  open:    boolean
  onStay:  () => void
  onLeave: () => void
}

export function UnsavedChangesModal({ open, onStay, onLeave }: Props) {
  return (
    <Modal
      title="Unsaved Changes"
      open={open}
      onOk={onLeave}
      onCancel={onStay}
      okText="Leave without saving"
      cancelText="Stay"
      width="min(95vw, 400px)"
      destroyOnHidden
    >
      <Typography.Text>You have unsaved changes. Leave without saving?</Typography.Text>
    </Modal>
  )
}
