import { Card, Col, Row, Typography } from 'antd'
import {
  ApartmentOutlined,
  BankOutlined,
  CalendarOutlined,
  ReconciliationOutlined,
  UserOutlined,
} from '@ant-design/icons'
import { useAuthStore } from '@/store/authStore'
import { useScrapMenuStore } from '@/features/scrap-sales/store/useScrapMenuStore'
import { isMenuBuilt } from '@/features/moduleSelection/config/menuRouteMap'
import { getMenuGroupIcon } from '@/shared/lib/menuGroupIcon'
import type { MenuTreeNode } from '@/features/moduleSelection/types'
import './ScrapDashboardPage.css'

function greeting(): string {
  const hour = new Date().getHours()
  if (hour < 12) return 'Good morning'
  if (hour < 17) return 'Good afternoon'
  return 'Good evening'
}

function leaves(node: MenuTreeNode): MenuTreeNode[] {
  return node.children.length === 0 ? [node] : node.children.flatMap(leaves)
}

// Landing page of the Scrap Sales module: session context plus one card per
// ModuleMenu group, showing how many of its screens are built so far.
export default function ScrapDashboardPage() {
  const session = useAuthStore((s) => s.session)
  const tree = useScrapMenuStore((s) => s.tree)
  if (!session) return null

  const groups = tree.filter((g) => g.children.length > 0)

  const facts = [
    { label: 'Company', value: session.company.databaseName, icon: <BankOutlined /> },
    { label: 'Division', value: session.division.divName, icon: <ApartmentOutlined /> },
    { label: 'Logged In User', value: `${session.user.userName} (${session.user.userId})`, icon: <UserOutlined /> },
    { label: 'Financial Year End', value: session.financialYearEnd, icon: <CalendarOutlined /> },
  ]

  return (
    <div className="scrap-dash">
      <div className="scrap-dash-head">
        <span className="scrap-dash-head-icon"><ReconciliationOutlined /></span>
        <div>
          <Typography.Title level={4} className="scrap-dash-title">Scrap Sales Dashboard</Typography.Title>
          <Typography.Text type="secondary">
            {greeting()}, {session.user.userName} — here's Scrap Sales · {session.division.divName}
          </Typography.Text>
        </div>
      </div>

      <Row gutter={[16, 16]}>
        {facts.map((f) => (
          <Col xs={24} sm={12} xl={6} key={f.label}>
            <Card className="scrap-dash-fact" variant="borderless">
              <span className="scrap-dash-fact-icon">{f.icon}</span>
              <div className="scrap-dash-fact-text">
                <span className="scrap-dash-fact-label">{f.label}</span>
                <span className="scrap-dash-fact-value" title={f.value}>{f.value}</span>
              </div>
            </Card>
          </Col>
        ))}
      </Row>

      <Typography.Title level={5} className="scrap-dash-section">Menus</Typography.Title>
      <Row gutter={[16, 16]}>
        {groups.map((g) => {
          const items = leaves(g)
          const built = items.filter((l) => isMenuBuilt(l.menuName)).length
          return (
            <Col xs={12} md={8} xl={4} key={g.sno}>
              <Card className="scrap-dash-group" variant="borderless">
                <span className="scrap-dash-group-icon">{getMenuGroupIcon(g.label)}</span>
                <span className="scrap-dash-group-label">{g.label}</span>
                <span className="scrap-dash-group-count">{built} of {items.length} screens built</span>
              </Card>
            </Col>
          )
        })}
      </Row>
    </div>
  )
}
