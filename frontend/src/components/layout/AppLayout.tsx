import React, { useState } from 'react'
import { Layout, Menu, Button, Badge, Avatar, Dropdown, Tooltip } from 'antd'
import { Outlet, useNavigate, useLocation } from 'react-router-dom'
import axios from 'axios'
import {
  DashboardOutlined,
  FileTextOutlined,
  SafetyOutlined,
  BarChartOutlined,
  BellOutlined,
  UserOutlined,
  SettingOutlined,
  MenuFoldOutlined,
  MenuUnfoldOutlined,
  RadarChartOutlined,
  FolderOutlined,
  SearchOutlined,
  SunOutlined,
  MoonOutlined,
  LogoutOutlined,
  TeamOutlined,
  ExperimentOutlined,
  AuditOutlined,
} from '@ant-design/icons'
import { useAuthStore, useThemeStore, useUIStore, useUsersStore, isUserAdmin, getUserAllowedBureaus } from '../../store'
import { BUREAUS } from '../../constants'
import { canManageCrimeTypesUser } from '../common/CrimeTypesManager'
import { cleanupBloatedLocalStorage, fetchCollectionData } from '../../utils/dataCache'

const { Sider, Header, Content } = Layout

interface NavItem {
  key: string
  path?: string
  icon?: React.ReactNode
  label: string
  children?: NavItem[]
}

const navItems: NavItem[] = [
  {
    key: 'dashboard',
    path: '/dashboard',
    icon: <DashboardOutlined />,
    label: 'Ana Sayfa',
  },
  {
    key: 'cases',
    icon: <FolderOutlined />,
    label: 'SUÇLAR',
    children: [
      { key: 'cases-list', path: '/cases', label: 'Suç Listesi' },
      { key: 'cases-new', path: '/cases/new', label: 'Yeni Suç' },
    ],
  },
  {
    key: 'documents',
    icon: <FileTextOutlined />,
    label: 'Evraklar',
    children: [
      { key: 'docs-list', path: '/documents', label: 'Evrak Listesi' },
    ],
  },
  {
    key: 'evidences',
    icon: <SafetyOutlined />,
    label: 'Dijital Deliller',
    children: [
      { key: 'ev-list', path: '/evidences', label: 'Delil Listesi' },
    ],
  },
  {
    key: 'statistics',
    icon: <BarChartOutlined />,
    label: 'İstatistikler',
    children: [
      { key: 'stats-general', path: '/statistics', label: 'Genel' },
    ],
  },
  {
    key: 'onl',
    icon: <RadarChartOutlined style={{ color: '#8c6e4b' }} />,
    label: '🟤 ONL — Önleme Büro',
    children: [
      { key: 'onl-dashboard', path: '/onl', label: 'ONL Ana Sayfa' },
      { key: 'onl-resen', path: '/onl/resen', label: 'Resen Çalışmalar' },
      { key: 'onl-istihbarat', path: '/onl/istihbarat', label: 'Gelen İstihbarat Notu' },
      { key: 'onl-evrak', path: '/onl/evrak', label: 'Adli/Diğer Evrak' },
      { key: 'onl-engelleme', path: '/onl/engelleme', label: 'Erişim Engelleme' },
      { key: 'onl-engeli-takibi', path: '/onl/engeli-takibi', label: 'Erişim Engeli Takibi' },
      { key: 'onl-kontrol', path: '/onl/kontrol', label: 'Kontrol Edilen Hesap' },
      { key: 'onl-istatistik', path: '/onl/istatistik', label: 'ONL İstatistik' },
      { key: 'onl-suc-konulari', path: '/onl/suc-konulari', label: 'Suç Konuları' },
    ],
  },
  {
    key: 's3',
    icon: <SafetyOutlined style={{ color: '#fa8c16' }} />,
    label: '🟠 S3 Büro Amirliği',
    children: [
      { key: 's3-home', path: '/s3', label: 'S3 Ana Sayfa' },
      { key: 's3-op-matbuu', path: '/s3/op_matbuu_form', label: 'Op. Matbuu Form' },
      { key: 's3-karar-talebi', path: '/s3/karar_talebi_savci', label: 'Karar Talebi' },
      { key: 's3-savci-ilk-gozalti', path: '/s3/savci_ilk_gozalti', label: 'Savcı İlk Gözaltı İşlemleri' },
      { key: 's3-operasyon-takip', path: '/s3/bankacilik_nakit', label: 'Operasyon ve Materyal Takip' },
      { key: 's3-mahkeme', path: '/s3/mahkeme_durumu_takip', label: 'Mahkeme Durumu Takip' },
      { key: 's3-o-s-formlari', path: '/s3/daire_o_ve_s_formlari', label: 'Daire O ve S Formları' },
      { key: 's3-genel-istatistik', path: '/s3/baglanti_analizi', label: 'Genel İstatistik' },
      { key: 's3-ncmec', path: '/s3/ncmec_rapor', label: 'NCMEC Rapor Analizi' },
      { key: 's3-ncmec-toplu', path: '/s3/ncmec_toplu_pdf', label: 'Toplu PDF Okuma (NCMEC)' },
      { key: 's3-ncmec-duzenleme', path: '/s3/ncmec_duzenleme', label: 'NCMEC Düzenleme' },
      { key: 's3-kisi-karti', path: '/s3/pdf_kisi_karti', label: 'PDF\'den Kişi Kartı' },
      { key: 's3-word-excel', path: '/s3/word_excel_aktarim', label: 'Word\'den Excel\'e' },
      { key: 's3-inceleme-analiz', path: '/s3/inceleme_analiz_raporlama', label: 'İnceleme ve Analiz Raporlama' },
      { key: 's3-otel', path: '/s3/destek', label: 'Otel Birlikteliği Analizi' },
    ],
  },
  {
    key: 'ab',
    icon: <ExperimentOutlined style={{ color: '#13c2c2' }} />,
    label: '🔬 AB — Adli Bilişim Büro',
    children: [
      { key: 'ab-dashboard', path: '/ab', label: 'AB Ana Sayfa' },
      { key: 'ab-kayitlar', path: '/ab/kayitlar', label: 'Dosya & Materyal Defteri' },
      { key: 'ab-haftalik', path: '/ab/haftalik', label: 'Haftalık İstatistik' },
      { key: 'ab-istatistik', path: '/ab/istatistik', label: 'Aylık & Yıllık İstatistik' },
    ],
  },
  {
    key: 'ai',
    icon: <AuditOutlined style={{ color: '#52c41a' }} />,
    label: '⚖️ AI — Adli İşlemler Büro',
    children: [
      { key: 'ai-aranan-sahislar', path: '/ai/aranan-sahislar', label: 'Aranan Şahıslar' },
      { key: 'ai-alinan-ifadeler', path: '/ai/alinan-ifadeler', label: 'Alınan İfadeler' },
      { key: 'ai-siberay', path: '/ai/siberay', label: 'SİBERAY' },
    ],
  },
  {
    key: 'bureaus',
    icon: <TeamOutlined />,
    label: 'Diğer Bürolar',
    children: [
      { key: 'bureau-s1', path: '/bureau/s1', label: '🔵 S1 — Dolandırıcılık' },
      { key: 'bureau-s2', path: '/bureau/s2', label: '🟢 S2 — Bahis/Kumar' },
      { key: 'bureau-s4', path: '/bureau/s4', label: '🟣 S4 — Suç Gelirleri' },
      { key: 'bureau-s5', path: '/bureau/s5', label: '🔴 S5 — Bilişim Suç.' },
      { key: 'bureau-tod', path: '/bureau/tod', label: '⚙️ TOD — Teknik Des.' },
    ],
  },
  {
    key: 'notifications',
    path: '/notifications',
    icon: <BellOutlined />,
    label: 'Bildirimler',
  },
  {
    key: 'admin',
    path: '/admin',
    icon: <SettingOutlined />,
    label: 'Yönetim',
  },
]

function flattenItems(items: NavItem[]): NavItem[] {
  return items.flatMap((item) => [item, ...(item.children ? flattenItems(item.children) : [])])
}

function getSelectedKey(pathname: string): string {
  const flat = flattenItems(navItems)
  // find exact match first, then prefix
  const exact = flat.find((i) => i.path === pathname)
  if (exact) return exact.key
  const prefix = flat
    .filter((i) => i.path && pathname.startsWith(i.path) && i.path !== '/')
    .sort((a, b) => (b.path?.length ?? 0) - (a.path?.length ?? 0))[0]
  return prefix?.key ?? 'dashboard'
}

function getOpenKeys(pathname: string): string[] {
  const selected = getSelectedKey(pathname)
  for (const item of navItems) {
    if (item.children?.some((c) => c.key === selected)) {
      return [item.key]
    }
  }
  return []
}

function buildMenuItems(items: NavItem[], navigate: (path: string) => void): any[] {
  return items.map((item) => ({
    key: item.key,
    icon: item.icon,
    label: item.label,
    children: item.children
      ? buildMenuItems(item.children, navigate)
      : undefined,
    onClick: item.path && !item.children
      ? () => navigate(item.path!)
      : undefined,
  }))
}

export default function AppLayout() {
  const navigate = useNavigate()
  const location = useLocation()
  const { user, logout, setUser } = useAuthStore()
  const { users, fetchUsers } = useUsersStore()
  const { theme, toggleTheme } = useThemeStore()
  const { sidebarCollapsed, toggleSidebar } = useUIStore()
  const [isSidebarHovered, setIsSidebarHovered] = useState<boolean>(false)
  const hoverTimeoutRef = React.useRef<ReturnType<typeof setTimeout> | null>(null)
  const [openKeys, setOpenKeys] = useState<string[]>(() => getOpenKeys(location.pathname))
  const [appVersion, setAppVersion] = useState<string>('')
  const [currentTime, setCurrentTime] = useState<Date>(new Date())

  // Kullanıcının en güncel büro ve rol yetkilerini veritabanındaki kullanıcı listesinden eşleştir
  const effectiveUser = React.useMemo(() => {
    if (!user) return null
    const dbUser = users.find(
      (u: any) =>
        (u.id !== undefined && u.id === user.id) ||
        (u.username && u.username === user.username) ||
        (u.sicil_no && u.sicil_no === user.sicil_no)
    )
    if (!dbUser) return user
    const bKey = dbUser.bureau || (user as any).bureau_id || ''
    const bureauData = BUREAUS[bKey as keyof typeof BUREAUS]
    return {
      ...user,
      role: dbUser.role || (user as any).role,
      roles: [{ id: 1, name: dbUser.role || user.roles?.[0]?.name || 'officer', display_name: dbUser.role || 'officer', level: 5 }],
      bureau_id: bKey,
      bureau: {
        id: bKey,
        name: bureauData?.name || bKey,
        short_name: bureauData?.short || bKey,
        color: bureauData?.color || '#8c6e4b',
        is_active: true,
      },
      allowed_bureaus: Array.isArray(dbUser.allowed_bureaus)
        ? dbUser.allowed_bureaus
        : Array.isArray((user as any).allowed_bureaus)
          ? (user as any).allowed_bureaus
          : [],
    }
  }, [user, users])

  React.useEffect(() => {
    const nextOpen = getOpenKeys(location.pathname)
    if (nextOpen.length > 0) {
      setOpenKeys(prev => Array.from(new Set([...prev, ...nextOpen])))
    }
  }, [location.pathname])

  // Menü manuel olarak kapatılmışsa (sidebarCollapsed = true), mouse üzerine gelince açılır, gidince kapanır.
  // Manuel olarak açılmışsa (sidebarCollapsed = false), her zaman açık kalır.
  const effectiveCollapsed = sidebarCollapsed && !isSidebarHovered

  const handleSiderMouseEnter = () => {
    if (hoverTimeoutRef.current) {
      clearTimeout(hoverTimeoutRef.current)
      hoverTimeoutRef.current = null
    }
    if (sidebarCollapsed) {
      setIsSidebarHovered(true)
    }
  }

  const handleSiderMouseLeave = () => {
    if (hoverTimeoutRef.current) {
      clearTimeout(hoverTimeoutRef.current)
    }
    if (sidebarCollapsed) {
      hoverTimeoutRef.current = setTimeout(() => {
        setIsSidebarHovered(false)
      }, 100)
    } else {
      setIsSidebarHovered(false)
    }
  }

  const handleManualToggleSidebar = () => {
    if (hoverTimeoutRef.current) {
      clearTimeout(hoverTimeoutRef.current)
      hoverTimeoutRef.current = null
    }
    // Açık menüyü manuel kapatırken hemen kapanması için hover durumunu sıfırla
    setIsSidebarHovered(false)
    toggleSidebar()
  }

  const [unreadCount, setUnreadCount] = useState<number>(0)

  const fetchUnread = async () => {
    try {
      const res = await fetchCollectionData<any[]>('notifications')
      if (Array.isArray(res.data)) {
        const userRole = (effectiveUser as any)?.role || (effectiveUser as any)?.roles?.[0]?.name
        const isAdmin = userRole === 'admin'
        const isChief = userRole === 'chief' || userRole === 'buro_amiri'
        
        const myUnread = res.data.filter((n: any) => 
          (n.recipient === effectiveUser?.full_name || 
           n.recipient === 'Herkese' || 
           (n.recipient === 'Admin' && isAdmin) ||
           (n.recipient === 'Büro Amiri' && isChief)) && 
           !(n.readBy || []).includes(effectiveUser?.full_name) &&
           n.sender !== effectiveUser?.full_name
        )
        setUnreadCount(prev => (prev === myUnread.length ? prev : myUnread.length))
      }
    } catch (e) {
      // sessizce geç
    }
  }

  React.useEffect(() => {
    cleanupBloatedLocalStorage()
    fetchUnread()
    fetchUsers()
    const interval = setInterval(() => {
      if (document.hidden) return
      fetchUnread()
      fetchUsers()
    }, 8000)
    window.addEventListener('notifications_updated', fetchUnread)
    return () => {
      clearInterval(interval)
      window.removeEventListener('notifications_updated', fetchUnread)
    }
  }, [user, fetchUsers])

  React.useEffect(() => {
    // Fetch version
    axios.get('/api/system/version').then(res => {
      setAppVersion(res.data.version || '')
    }).catch(() => {})
    
    // Saat göstergesi yalnızca dakika gösterdiği için 30 saniyede bir güncelle (her saniye tüm arayüzü yeniden çizdirmeyi önler)
    const timer = setInterval(() => setCurrentTime(new Date()), 30000)
    return () => {
      clearInterval(timer)
      if (hoverTimeoutRef.current) clearTimeout(hoverTimeoutRef.current)
    }
  }, [])

  const selectedKey = getSelectedKey(location.pathname)

  const filterMenuItems = (items: NavItem[]): NavItem[] => {
    if (!effectiveUser) return []
    const isAdmin = isUserAdmin(effectiveUser)
    const allowedBureaus = getUserAllowedBureaus(effectiveUser)
    
    return items
      .filter((item) => {
        if (isAdmin) return true
        if (item.key === 'admin') return false // Non-admins can't see Admin

        // "personel", "büro amiri", "görüntüleyici" rolleri (yani admin olmayanlar) için genel şube menülerini gizle
        if (['dashboard', 'cases', 'documents', 'evidences', 'statistics'].includes(item.key)) return false

        // ONL menüsü: sadece ONL bürosunda olanlar veya ek ONL yetkisi verilenler görebilir
        if (item.key === 'onl') return allowedBureaus.includes('ONL')

        // S3 menüsü: sadece S3 bürosunda olanlar veya ek S3 yetkisi verilenler görebilir
        if (item.key === 's3') return allowedBureaus.includes('S3')

        // AB menüsü: sadece AB bürosunda olanlar veya ek AB yetkisi verilenler görebilir
        if (item.key === 'ab') return allowedBureaus.includes('AB')

        // AI menüsü: sadece AI bürosunda olanlar veya ek AI yetkisi verilenler görebilir
        if (item.key === 'ai') return allowedBureaus.includes('AI')

        // Diğer Bürolar (S1, S2, S4, S5, TOD): kullanıcının bu bürolardan en az birine yetkisi varsa göster
        if (item.key === 'bureaus') {
          const otherCodes = ['S1', 'S2', 'S4', 'S5', 'TOD']
          return otherCodes.some(code => allowedBureaus.includes(code))
        }

        return true
      })
      .map((item) => {
        if (isAdmin) return item

        // ONL > Suç Konuları: sadece admin / büro amiri görür
        if (item.key === 'onl' && item.children) {
          return {
            ...item,
            children: item.children.filter((c) => c.key !== 'onl-suc-konulari' || canManageCrimeTypesUser(effectiveUser)),
          }
        }

        // Filter children of "Diğer Bürolar" so they only see their authorized bureaus
        if (item.key === 'bureaus' && item.children) {
          const filteredChildren = item.children.filter((c) => {
            const code = c.key.replace('bureau-', '').toUpperCase()
            return allowedBureaus.includes(code)
          })
          
          if (filteredChildren.length === 0) return null as any
          return { ...item, children: filteredChildren }
        }
        return item
      })
      .filter(Boolean)
  }

  const filteredNavItems = filterMenuItems(navItems)
  const menuItems = buildMenuItems(filteredNavItems, navigate)

  const userMenuItems = [
    {
      key: 'profile',
      icon: <UserOutlined />,
      label: 'Profil',
      onClick: () => navigate('/profile'),
    },
    { type: 'divider' },
    {
      key: 'logout',
      icon: <LogoutOutlined />,
      label: 'Çıkış',
      danger: true,
      onClick: () => {
        logout()
        navigate('/login')
      },
    },
  ]

  return (
    <Layout style={{ height: '100vh' }}>
      <Sider
        width={240}
        collapsedWidth={60}
        collapsed={effectiveCollapsed}
        onMouseEnter={handleSiderMouseEnter}
        onMouseLeave={handleSiderMouseLeave}
        style={{
          background: 'var(--sidebar-bg)',
          borderRight: '1px solid var(--border-color)',
          height: '100vh',
          position: 'sticky',
          top: 0,
          left: 0,
          overflow: 'hidden',
          zIndex: 100,
        }}
      >
        {/* Logo Area */}
        <div
          style={{
            height: 56,
            display: 'flex',
            alignItems: 'center',
            padding: effectiveCollapsed ? '0 16px' : '0 20px',
            borderBottom: '1px solid var(--border-color)',
            gap: 10,
            flexShrink: 0,
          }}
        >
          <div
            style={{
              width: 32,
              height: 32,
              background: 'linear-gradient(135deg, #1668dc, #0052cc)',
              borderRadius: 8,
              display: 'flex',
              alignItems: 'center',
              justifyContent: 'center',
              fontSize: 14,
              fontWeight: 700,
              color: '#fff',
              flexShrink: 0,
            }}
          >
            ŞY
          </div>
          {!effectiveCollapsed && (
            <div>
              <div style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 700, lineHeight: 1.2 }}>
                Şube Yönetim
              </div>
              <div style={{ color: 'var(--text-secondary)', fontSize: 10, lineHeight: 1.2 }}>
                Siber Suçlarla Mücadele
              </div>
              <div style={{ color: '#1668dc', fontSize: 9, lineHeight: 1.2, marginTop: 4, opacity: 0.8 }}>
                {appVersion ? `${appVersion} • ` : ''}{currentTime.toLocaleDateString('tr-TR')} {currentTime.toLocaleTimeString('tr-TR', { hour: '2-digit', minute: '2-digit' })}
              </div>
            </div>
          )}
        </div>

        {/* Menu */}
        <div style={{ flex: 1, minHeight: 0, overflowY: 'auto', overflowX: 'hidden', paddingTop: 8 }}>
          <Menu
            mode="inline"
            theme={theme === 'dark' ? 'dark' : 'light'}
            selectedKeys={[selectedKey]}
            openKeys={effectiveCollapsed ? [] : openKeys}
            onOpenChange={(keys) => {
              if (!effectiveCollapsed) {
                setOpenKeys(keys as string[])
              }
            }}
            items={menuItems}
            style={{ background: 'transparent', border: 'none', fontSize: 13 }}
            inlineIndent={16}
          />
        </div>

        {/* Sidebar toggle */}
        <div
          style={{
            borderTop: '1px solid var(--border-color)',
            padding: '8px',
            display: 'flex',
            justifyContent: effectiveCollapsed ? 'center' : 'flex-end',
          }}
        >
          <Tooltip
            title={sidebarCollapsed ? 'Menüyü Sabitle (Açık Kalır)' : 'Menüyü Daralt (Üzerine Gelince Açılır)'}
            placement="right"
          >
            <Button
              type="text"
              icon={sidebarCollapsed ? <MenuUnfoldOutlined /> : <MenuFoldOutlined />}
              onClick={handleManualToggleSidebar}
              style={{ color: 'var(--text-secondary)', fontSize: 14 }}
            />
          </Tooltip>
        </div>
      </Sider>

      <Layout>
        {/* Top Header */}
        <Header
          style={{
            background: 'color-mix(in srgb, var(--bg-surface) 85%, transparent)',
            backdropFilter: 'blur(8px)',
            WebkitBackdropFilter: 'blur(8px)',
            borderBottom: '1px solid var(--border-color)',
            height: 56,
            lineHeight: '56px',
            padding: '0 20px',
            display: 'flex',
            alignItems: 'center',
            justifyContent: 'flex-end',
            flexShrink: 0,
            position: 'sticky',
            top: 0,
            zIndex: 10,
          }}
        >
          {/* Right side actions */}
          <div style={{ display: 'flex', alignItems: 'center', gap: 8 }}>
            <Tooltip title={theme === 'dark' ? 'Aydınlık Tema' : 'Karanlık Tema'}>
              <Button
                type="text"
                icon={theme === 'dark' ? <SunOutlined /> : <MoonOutlined />}
                onClick={toggleTheme}
                style={{ color: 'var(--text-secondary)' }}
              />
            </Tooltip>

            <Badge count={unreadCount} size="small">
              <Button
                type="text"
                icon={<BellOutlined />}
                onClick={() => navigate('/notifications')}
                style={{ color: 'var(--text-secondary)' }}
              />
            </Badge>

            <Dropdown menu={{ items: userMenuItems as any }} placement="bottomRight" trigger={['click']}>
              <div style={{ display: 'flex', alignItems: 'center', gap: 8, cursor: 'pointer', padding: '4px 8px', borderRadius: 6 }}>
                <Avatar
                  size={28}
                  style={{ background: 'var(--color-primary)', fontSize: 12, fontWeight: 600 }}
                >
                  {user?.full_name?.charAt(0) ?? 'U'}
                </Avatar>
                {!sidebarCollapsed && (
                  <div style={{ lineHeight: 1.3 }}>
                    <div style={{ color: 'var(--text-primary)', fontSize: 12, fontWeight: 500 }}>
                      {user?.full_name ?? 'Kullanıcı'}
                    </div>
                    <div style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                      {(user?.bureau as any)?.short_name ?? (typeof user?.bureau === 'string' ? user.bureau : 'Genel')}
                      {(() => {
                        const r = (user as any)?.role || (user?.roles && user.roles[0]?.name);
                        return r === 'admin' ? ' — Admin' : r === 'chief' ? ' — Büro Amiri' : r === 'officer' ? ' — Büro Personeli' : '';
                      })()}
                    </div>
                  </div>
                )}
              </div>
            </Dropdown>
          </div>
        </Header>

        {/* Page Content */}
        <Content
          style={{
            overflow: 'auto',
            background: 'var(--bg-base)',
          }}
        >
          <div style={{ padding: 24, minHeight: '100%' }}>
            <Outlet />
          </div>
        </Content>
      </Layout>
    </Layout>
  )
}
