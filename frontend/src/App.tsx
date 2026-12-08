import React, { useEffect } from 'react'
import { Routes, Route, Navigate } from 'react-router-dom'
import { ConfigProvider, theme as antTheme, App as AntApp } from 'antd'
import trTR from 'antd/locale/tr_TR'
import dayjs from 'dayjs'
import 'dayjs/locale/tr'
import updateLocale from 'dayjs/plugin/updateLocale'
import { useAuthStore, useThemeStore, useUsersStore, isUserAdmin, getUserAllowedBureaus, getUserDefaultPath } from './store'

dayjs.extend(updateLocale)
dayjs.updateLocale('tr', { weekStart: 1 })
dayjs.updateLocale('en', { weekStart: 1 })
dayjs.locale('tr')
import AppLayout from './components/layout/AppLayout'
import LoginPage from './pages/auth/LoginPage'

// Lazy imports for pages
const Dashboard = React.lazy(() => import('./pages/Dashboard'))
const CasesPage = React.lazy(() => import('./pages/cases/CasesPage'))
const CaseDetailPage = React.lazy(() => import('./pages/cases/CaseDetailPage'))
const CaseNewPage = React.lazy(() => import('./pages/cases/CaseNewPage'))
const DocumentsPage = React.lazy(() => import('./pages/documents/DocumentsPage'))
const EvidencesPage = React.lazy(() => import('./pages/evidences/EvidencesPage'))
const StatisticsPage = React.lazy(() => import('./pages/statistics/StatisticsPage'))

// ONL Pages
const ONLDashboard = React.lazy(() => import('./pages/onl/ONLDashboard'))
const ONLResenList = React.lazy(() => import('./pages/onl/ONLResenList'))
const ONLResenForm = React.lazy(() => import('./pages/onl/ONLResenForm'))
const ONLIstihbaratList = React.lazy(() => import('./pages/onl/ONLIstihbaratList'))
const ONLIstihbaratForm = React.lazy(() => import('./pages/onl/ONLIstihbaratForm'))
const ONLEvrakList = React.lazy(() => import('./pages/onl/ONLEvrakList'))
const ONLErisimEngelleme = React.lazy(() => import('./pages/onl/ONLErisimEngelleme'))
const ONLErisimEngeliTakibi = React.lazy(() => import('./pages/onl/ONLErisimEngeliTakibi'))
const ONLStatistik = React.lazy(() => import('./pages/onl/ONLStatistik'))
const ONLSucKonulari = React.lazy(() => import('./pages/onl/ONLSucKonulari'))
const ONLKontrolEdilen = React.lazy(() => import('./pages/onl/ONLKontrolEdilen'))

// Admin Pages
const AdminPage = React.lazy(() => import('./pages/admin/AdminPage'))
const NotificationsPage = React.lazy(() => import('./pages/NotificationsPage'))
const ProfilePage = React.lazy(() => import('./pages/ProfilePage'))

// Placeholder for unimplemented bureau pages
const BureauPlaceholder = React.lazy(() => import('./pages/BureauPlaceholder'))

// S3 Büro Amirliği (Tokat S3 Büro Analiz ve Raporlama modülü)
const S3Page = React.lazy(() => import('./pages/s3/S3Page'))

// AB — Adli Bilişim Büro Amirliği Sayfaları
const ABDashboard = React.lazy(() => import('./pages/ab/ABDashboard'))
const ABDosyaDefteri = React.lazy(() => import('./pages/ab/ABDosyaDefteri'))
const ABHaftalikIstatistik = React.lazy(() => import('./pages/ab/ABHaftalikIstatistik'))
const ABIstatistikRapor = React.lazy(() => import('./pages/ab/ABIstatistikRapor'))

// AI — Adli İşlemler Büro Amirliği Sayfaları
const AIArananSahislar = React.lazy(() => import('./pages/ai/AIArananSahislar'))
const AIAlinanIfadeler = React.lazy(() => import('./pages/ai/AIAlinanIfadeler'))
const AISiberay = React.lazy(() => import('./pages/ai/AISiberay'))

function useEffectiveCurrentUser() {
  const user = useAuthStore((s) => s.user)
  const users = useUsersStore((s) => s.users)
  if (!user) return null
  const dbUser = users.find(
    (u: any) =>
      (u.id !== undefined && u.id === user.id) ||
      (u.username && u.username === user.username) ||
      (u.sicil_no && u.sicil_no === user.sicil_no)
  )
  if (!dbUser) return user
  return {
    ...user,
    role: dbUser.role || (user as any).role,
    roles: [{ id: 1, name: dbUser.role || user.roles?.[0]?.name || 'officer', display_name: dbUser.role || 'officer', level: 5 }],
    bureau_id: dbUser.bureau || (user as any).bureau_id,
    bureau: {
      ...(user.bureau || {}),
      id: dbUser.bureau || user.bureau?.id,
      short_name: dbUser.bureau || user.bureau?.short_name,
    },
    allowed_bureaus: Array.isArray(dbUser.allowed_bureaus)
      ? dbUser.allowed_bureaus
      : Array.isArray((user as any).allowed_bureaus)
        ? (user as any).allowed_bureaus
        : [],
  }
}

function ProtectedRoute({ children }: { children: React.ReactNode }) {
  const isAuthenticated = useAuthStore((s) => s.isAuthenticated)
  if (!isAuthenticated) return <Navigate to="/login" replace />
  return <>{children}</>
}

function DefaultRedirect() {
  const effectiveUser = useEffectiveCurrentUser()
  return <Navigate to={getUserDefaultPath(effectiveUser)} replace />
}

function AdminRoute({ children }: { children: React.ReactNode }) {
  const effectiveUser = useEffectiveCurrentUser()
  if (!effectiveUser) return <Navigate to="/login" replace />
  if (!isUserAdmin(effectiveUser)) {
    return <Navigate to={getUserDefaultPath(effectiveUser)} replace />
  }
  return <>{children}</>
}

function BureauRoute({ bureau, children }: { bureau: string; children: React.ReactNode }) {
  const effectiveUser = useEffectiveCurrentUser()
  if (!effectiveUser) return <Navigate to="/login" replace />
  if (isUserAdmin(effectiveUser)) return <>{children}</>
  const allowed = getUserAllowedBureaus(effectiveUser)
  if (!allowed.includes(bureau.toUpperCase())) {
    return <Navigate to={getUserDefaultPath(effectiveUser)} replace />
  }
  return <>{children}</>
}

function App() {
  const { theme } = useThemeStore()
  const fetchUsers = useUsersStore(s => s.fetchUsers)

  useEffect(() => {
    document.documentElement.setAttribute('data-theme', theme)
    fetchUsers()
  }, [theme, fetchUsers])

  const antdTheme = {
    algorithm: theme === 'dark' ? antTheme.darkAlgorithm : antTheme.defaultAlgorithm,
    token: {
      colorPrimary: '#1668dc',
      colorBgBase: theme === 'dark' ? '#0d1117' : '#f5f7fa',
      colorBgContainer: theme === 'dark' ? '#161b22' : '#ffffff',
      colorBgElevated: theme === 'dark' ? '#1c2128' : '#ffffff',
      colorBorder: theme === 'dark' ? '#30363d' : '#d9e0e9',
      colorText: theme === 'dark' ? '#e6edf3' : '#1a2332',
      colorTextSecondary: theme === 'dark' ? '#8b949e' : '#4b5563',
      borderRadius: 6,
      fontFamily: "'Inter', -apple-system, BlinkMacSystemFont, 'Segoe UI', sans-serif",
      fontSize: 14,
    },
    components: {
      Layout: {
        siderBg: theme === 'dark' ? '#0d1117' : '#141b2d',
        triggerBg: theme === 'dark' ? '#0d1117' : '#141b2d',
      },
      Menu: {
        darkItemBg: 'transparent',
        darkSubMenuItemBg: 'transparent',
        darkItemSelectedBg: 'rgba(22, 104, 220, 0.2)',
        darkItemHoverBg: 'rgba(22, 104, 220, 0.12)',
      },
    },
  }

  return (
    <ConfigProvider locale={trTR} theme={antdTheme}>
      <AntApp>
        <React.Suspense fallback={<div className="app-loading">Yükleniyor...</div>}>
          <Routes>
            <Route path="/login" element={<LoginPage />} />
            <Route
              path="/"
              element={
                <ProtectedRoute>
                  <AppLayout />
                </ProtectedRoute>
              }
            >
              <Route index element={<DefaultRedirect />} />
              <Route path="dashboard" element={<AdminRoute><Dashboard /></AdminRoute>} />

              {/* SUÇLAR */}
              <Route path="cases" element={<AdminRoute><CasesPage /></AdminRoute>} />
              <Route path="cases/new" element={<AdminRoute><CaseNewPage /></AdminRoute>} />
              <Route path="cases/:id" element={<AdminRoute><CaseDetailPage /></AdminRoute>} />

              {/* EVRAKLAR */}
              <Route path="documents" element={<AdminRoute><DocumentsPage /></AdminRoute>} />

              {/* DELİLLER */}
              <Route path="evidences" element={<AdminRoute><EvidencesPage /></AdminRoute>} />

              {/* İSTATİSTİKLER */}
              <Route path="statistics" element={<AdminRoute><StatisticsPage /></AdminRoute>} />

              {/* ONL — Önleme Büro Amirliği */}
              <Route path="onl" element={<BureauRoute bureau="ONL"><ONLDashboard /></BureauRoute>} />
              <Route path="onl/resen" element={<BureauRoute bureau="ONL"><ONLResenList /></BureauRoute>} />
              <Route path="onl/resen/new" element={<BureauRoute bureau="ONL"><ONLResenForm /></BureauRoute>} />
              <Route path="onl/resen/:id/edit" element={<BureauRoute bureau="ONL"><ONLResenForm /></BureauRoute>} />
              <Route path="onl/istihbarat" element={<BureauRoute bureau="ONL"><ONLIstihbaratList /></BureauRoute>} />
              <Route path="onl/istihbarat/new" element={<BureauRoute bureau="ONL"><ONLIstihbaratForm /></BureauRoute>} />
              <Route path="onl/istihbarat/:id/edit" element={<BureauRoute bureau="ONL"><ONLIstihbaratForm /></BureauRoute>} />
              <Route path="onl/evrak" element={<BureauRoute bureau="ONL"><ONLEvrakList /></BureauRoute>} />
              <Route path="onl/engelleme" element={<BureauRoute bureau="ONL"><ONLErisimEngelleme /></BureauRoute>} />
              <Route path="onl/engeli-takibi" element={<BureauRoute bureau="ONL"><ONLErisimEngeliTakibi /></BureauRoute>} />
              <Route path="onl/kontrol" element={<BureauRoute bureau="ONL"><ONLKontrolEdilen /></BureauRoute>} />
              <Route path="onl/istatistik" element={<BureauRoute bureau="ONL"><ONLStatistik /></BureauRoute>} />
          <Route path="onl/suc-konulari" element={<BureauRoute bureau="ONL"><ONLSucKonulari /></BureauRoute>} />

              {/* S3 ve Diğer Bürolar */}
              <Route path="bureau/s1" element={<BureauRoute bureau="S1"><BureauPlaceholder bureauId="S1" /></BureauRoute>} />
              <Route path="bureau/s2" element={<BureauRoute bureau="S2"><BureauPlaceholder bureauId="S2" /></BureauRoute>} />
              <Route path="bureau/s3" element={<Navigate to="/s3" replace />} />
              <Route path="s3" element={<BureauRoute bureau="S3"><S3Page /></BureauRoute>} />
              <Route path="s3/:modul" element={<BureauRoute bureau="S3"><S3Page /></BureauRoute>} />
              <Route path="bureau/s4" element={<BureauRoute bureau="S4"><BureauPlaceholder bureauId="S4" /></BureauRoute>} />
              <Route path="bureau/s5" element={<BureauRoute bureau="S5"><BureauPlaceholder bureauId="S5" /></BureauRoute>} />
              <Route path="bureau/tod" element={<BureauRoute bureau="TOD"><BureauPlaceholder bureauId="TOD" /></BureauRoute>} />
              <Route path="bureau/ai" element={<Navigate to="/ai/aranan-sahislar" replace />} />
              <Route path="bureau/ab" element={<Navigate to="/ab" replace />} />

              {/* AB — Adli Bilişim Büro Amirliği */}
              <Route path="ab" element={<BureauRoute bureau="AB"><ABDashboard /></BureauRoute>} />
              <Route path="ab/kayitlar" element={<BureauRoute bureau="AB"><ABDosyaDefteri /></BureauRoute>} />
              <Route path="ab/haftalik" element={<BureauRoute bureau="AB"><ABHaftalikIstatistik /></BureauRoute>} />
              <Route path="ab/istatistik" element={<BureauRoute bureau="AB"><ABIstatistikRapor /></BureauRoute>} />

              {/* AI — Adli İşlemler Büro Amirliği */}
              <Route path="ai" element={<Navigate to="/ai/aranan-sahislar" replace />} />
              <Route path="ai/aranan-sahislar" element={<BureauRoute bureau="AI"><AIArananSahislar /></BureauRoute>} />
              <Route path="ai/alinan-ifadeler" element={<BureauRoute bureau="AI"><AIAlinanIfadeler /></BureauRoute>} />
              <Route path="ai/siberay" element={<BureauRoute bureau="AI"><AISiberay /></BureauRoute>} />

              {/* Diğer */}
              <Route path="notifications" element={<NotificationsPage />} />
              <Route path="profile" element={<ProfilePage />} />
              <Route path="admin/*" element={<AdminRoute><AdminPage /></AdminRoute>} />
            </Route>
          </Routes>
        </React.Suspense>
      </AntApp>
    </ConfigProvider>
  )
}

export default App

