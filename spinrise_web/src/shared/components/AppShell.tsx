import { useEffect, useMemo, useState } from 'react'
import { Navigate, Outlet, useLocation, useNavigate } from 'react-router-dom'
import { AutoComplete, Avatar, Button, Dropdown, Input, Layout, Menu, Spin } from 'antd'
import type { MenuProps } from 'antd'
import {
  BellOutlined,
  CalendarOutlined,
  ClockCircleOutlined,
  DownOutlined,
  GlobalOutlined,
  LayoutOutlined,
  LogoutOutlined,
  MenuFoldOutlined,
  MenuUnfoldOutlined,
  SearchOutlined,
  SoundOutlined,
} from '@ant-design/icons'
import dayjs from 'dayjs'
import { useAuthStore } from '@/store/authStore'
import { useScrapMenuStore } from '@/features/scrap-sales/store/useScrapMenuStore'
import { collectSearchEntries, parentGroupKeys, renderMenuTree } from '@/features/moduleSelection/utils/renderMenuTree'
import { getDashboardIcon } from '@/shared/lib/menuGroupIcon'
import WelcomeModal from './WelcomeModal'
import './AppShell.css'

const { Header, Sider, Content } = Layout

type MenuItem = Required<MenuProps>['items'][number]

const DASHBOARD_ROUTE = '/main'

// Indian financial year label (Apr-Mar) of the login date, e.g. 2026-27.
function financialYearLabel(financialYearEnd: string): string {
  const endYear = dayjs(financialYearEnd).year()
  return `${endYear - 1}-${String(endYear).slice(-2)}`
}

function initialOf(name: string): string {
  return name.trim().charAt(0).toUpperCase() || '?'
}

// Standalone stand-in for Spinrise's AppShell (shared/components/AppShell.tsx): same
// dark sidebar (brand, menu search, ModuleMenu-driven menu, user card), same 48px header
// (company chip, financial year / processing date, voice, language, alerts, user) and the
// same footer. Spinrise's own AppShell replaces this file when Scrap Sales is merged.
export default function AppShell() {
  const [collapsed, setCollapsed] = useState(false)
  const [search, setSearch] = useState('')
  const [openKeys, setOpenKeys] = useState<string[]>([])
  const session = useAuthStore((s) => s.session)
  const isAuthenticated = useAuthStore((s) => s.isAuthenticated)
  const welcomeShown = useAuthStore((s) => s.welcomeShown)
  const dismissWelcome = useAuthStore((s) => s.dismissWelcome)
  const logout = useAuthStore((s) => s.logout)
  const menuTree = useScrapMenuStore((s) => s.tree)
  const menuStatus = useScrapMenuStore((s) => s.status)
  const loadMenu = useScrapMenuStore((s) => s.load)
  const navigate = useNavigate()
  const location = useLocation()

  useEffect(() => {
    if (isAuthenticated) void loadMenu()
  }, [isAuthenticated, loadMenu])

  // Opening a screen (sidebar, search, direct URL) also opens the groups above it. Adjusted
  // during render when the route or menu changes (React's "adjust state on change" pattern).
  const openTrigger = `${location.pathname}|${menuTree.length}`
  const [lastOpenTrigger, setLastOpenTrigger] = useState('')
  if (openTrigger !== lastOpenTrigger) {
    setLastOpenTrigger(openTrigger)
    const parents = parentGroupKeys(menuTree, location.pathname)
    if (parents.length > 0) setOpenKeys((keys) => Array.from(new Set([...keys, ...parents])))
  }

  // Ctrl+K focuses the menu search, as in Spinrise.
  useEffect(() => {
    const onKey = (e: KeyboardEvent) => {
      if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
        e.preventDefault()
        setCollapsed(false)
        // A ref on AutoComplete's custom input is read through element.ref, which React 19 removed.
        setTimeout(() => document.querySelector<HTMLInputElement>('.spr-search input')?.focus(), 0)
      }
    }
    window.addEventListener('keydown', onKey)
    return () => window.removeEventListener('keydown', onKey)
  }, [])

  const menuItems = useMemo<MenuItem[]>(() => [
    { key: DASHBOARD_ROUTE, icon: getDashboardIcon(<LayoutOutlined />), label: 'Dashboard' },
    ...renderMenuTree(menuTree),
  ], [menuTree])

  const searchEntries = useMemo(() => collectSearchEntries(menuTree), [menuTree])
  const searchOptions = useMemo(() => {
    const q = search.trim().toLowerCase()
    const matches = q ? searchEntries.filter((e) => e.label.toLowerCase().includes(q)) : searchEntries
    return matches.map((e) => ({ value: e.route, label: e.label }))
  }, [search, searchEntries])

  if (!isAuthenticated || !session) {
    return <Navigate to="/" replace />
  }

  const handleLogout = () => {
    logout()
    navigate('/')
  }

  const userMenu: MenuProps['items'] = [
    { key: 'logout', icon: <LogoutOutlined />, label: 'Logout', danger: true, onClick: handleLogout },
  ]

  const userName = session.user.userName
  const divName = session.division.divName
  const companyName = session.company.databaseName

  return (
    <Layout className="spr-shell">
      <Sider
        className="spr-sider"
        width={270}
        collapsedWidth={64}
        collapsed={collapsed}
        trigger={null}
        collapsible
      >
        <div className="spr-brand">
          <img
            src="/images/logo.png"
            alt=""
            className="spr-brand-logo"
            onError={(e) => { e.currentTarget.style.display = 'none' }}
          />
          {!collapsed && (
            <div className="spr-brand-text">
              <span className="spr-brand-title">Spinrise ERP</span>
              <span className="spr-brand-subtitle">Kalsofte Solutions</span>
            </div>
          )}
        </div>

        {!collapsed && (
          <div className="spr-search">
            <AutoComplete
              className="spr-search-box"
              style={{ width: '100%' }}
              options={searchOptions}
              value={search}
              onChange={setSearch}
              onSelect={(route: string) => { setSearch(''); navigate(route) }}
              notFoundContent={<span className="spr-search-empty">No Scrap Sales screens are built yet</span>}
            >
              <Input
                size="small"
                prefix={<SearchOutlined />}
                suffix={<span className="spr-search-kbd">Ctrl+K</span>}
                placeholder="Search menus (Ctrl+K)"
              />
            </AutoComplete>
          </div>
        )}

        <div className="spr-nav-scroll">
          <Menu
            className="spinrise-nav"
            mode="inline"
            theme="dark"
            inlineIndent={14}
            items={menuItems}
            selectedKeys={[location.pathname]}
            openKeys={collapsed ? undefined : openKeys}
            onOpenChange={(keys) => setOpenKeys(keys as string[])}
            onClick={(info) => { if (info.key === DASHBOARD_ROUTE) navigate(DASHBOARD_ROUTE) }}
          />
          {menuStatus === 'loading' && (
            <div className="spr-nav-status"><Spin size="small" /> <span>Loading menu…</span></div>
          )}
          {menuStatus === 'error' && (
            <div className="spr-nav-status spr-nav-status-error">
              Menu could not be loaded.{' '}
              <button type="button" onClick={() => { useScrapMenuStore.setState({ status: 'idle' }); void loadMenu() }}>Retry</button>
            </div>
          )}
        </div>

        <div className="spr-user">
          <Dropdown menu={{ items: userMenu }} trigger={['click']} placement="topLeft">
            <button type="button" className="spr-user-card">
              <span className="spr-user-avatar">{initialOf(userName)}</span>
              {!collapsed && (
                <>
                  <span className="spr-user-text">
                    <span className="spr-user-name">{userName}</span>
                    <span className="spr-user-div">{divName}</span>
                  </span>
                  <DownOutlined className="spr-user-chevron" />
                </>
              )}
            </button>
          </Dropdown>
        </div>
      </Sider>

      <Layout className="spr-main">
        <Header className="spr-header">
          <div className="spr-header-left">
            <Button
              type="text"
              aria-label={collapsed ? 'Expand menu' : 'Collapse menu'}
              title={collapsed ? 'Expand menu' : 'Collapse menu'}
              icon={collapsed ? <MenuUnfoldOutlined /> : <MenuFoldOutlined />}
              onClick={() => setCollapsed((c) => !c)}
            />
            <span className="spr-company-chip">
              <span className="spr-company-initial">{initialOf(companyName)}</span>
              <span className="spr-company-name">{companyName}</span>
            </span>
          </div>

          <div className="spr-header-right">
            <div className="spr-header-dates">
              <span><CalendarOutlined /> FINANCIAL YEAR <strong>{financialYearLabel(session.financialYearEnd)}</strong></span>
              <span><ClockCircleOutlined /> PROCESSING DATE <strong>{dayjs(session.loginDate).format('DD-MMM-YYYY')}</strong></span>
            </div>
            <Button type="text" aria-label="Voice greeting" icon={<SoundOutlined />} />
            <Button type="text" aria-label="Select language" className="spr-header-lang">
              <GlobalOutlined /> EN <DownOutlined className="spr-header-caret" />
            </Button>
            <Button type="text" aria-label="Alerts and Notifications" icon={<BellOutlined />} />
            <Dropdown menu={{ items: userMenu }} trigger={['click']} placement="bottomRight">
              <button type="button" className="spr-header-user">
                <Avatar size={30} className="spr-header-avatar">{initialOf(userName)}</Avatar>
                <span className="spr-header-user-text">
                  <span className="spr-header-user-name">{userName}</span>
                  <span className="spr-header-user-div">{divName}</span>
                </span>
                <DownOutlined className="spr-header-caret" />
              </button>
            </Dropdown>
          </div>
        </Header>

        <Content className="spr-content">
          <div className="spr-page">
            <Outlet />
          </div>
          <footer className="spr-footer">
            &copy; {new Date().getFullYear()} Kalpatharu Software Ltd. All rights reserved.
          </footer>
        </Content>
      </Layout>

      <WelcomeModal open={!welcomeShown} userName={userName} onContinue={dismissWelcome} />
    </Layout>
  )
}
