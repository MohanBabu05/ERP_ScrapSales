import { useState } from 'react'
import { Button, Modal } from 'antd'
import './WelcomeModal.css'

const QUOTES = [
  'One source of truth creates one clear direction for the business.',
  'Accuracy in data is the foundation of accuracy in business.',
  'Small disciplines, repeated daily, build reliable systems.',
  'Good data today prevents hard decisions tomorrow.',
  'Every well-recorded transaction is a decision made easier later.',
]

interface WelcomeModalProps {
  open: boolean
  userName: string
  onContinue: () => void
}

// Spinrise's post-login welcome (dark gradient card, quote, Continue).
export default function WelcomeModal({ open, userName, onContinue }: WelcomeModalProps) {
  const [quote] = useState(() => QUOTES[Math.floor(Math.random() * QUOTES.length)])

  return (
    <Modal
      open={open}
      onCancel={onContinue}
      footer={null}
      centered
      width={440}
      className="spr-welcome"
      destroyOnHidden
    >
      <div className="spr-welcome-icon">👋</div>
      <h2 className="spr-welcome-title">
        Welcome back, <span className="spr-welcome-name">{userName}</span>!
      </h2>
      <blockquote className="spr-welcome-quote">{quote}</blockquote>
      <p className="spr-welcome-tagline">Have a productive day.</p>
      <Button type="primary" block size="large" className="spr-welcome-btn" onClick={onContinue}>
        Continue
      </Button>
    </Modal>
  )
}
