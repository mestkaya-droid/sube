import { create } from 'zustand'
import { persist } from 'zustand/middleware'
import axios from 'axios'
import type { User } from '../types'

export function isUserAdmin(user: any): boolean {
  if (!user) return false
  return user.role === 'admin' || user.roles?.[0]?.name === 'admin'
}

export function getUserPrimaryBureau(user: any): string {
  if (!user) return ''
  const raw =
    user.bureau?.short_name ||
    user.bureau?.id ||
    user.bureau_id ||
    (typeof user.bureau === 'string' ? user.bureau : '') ||
    ''
  return String(raw).toUpperCase().trim()
}

export function getUserAllowedBureaus(user: any): string[] {
  if (!user) return []
  if (isUserAdmin(user)) {
    return ['ONL', 'S1', 'S2', 'S3', 'S4', 'S5', 'TOD', 'AI', 'AB']
  }
  const primary = getUserPrimaryBureau(user)
  const extraRaw = Array.isArray(user.allowed_bureaus) ? user.allowed_bureaus : []
  const extra = extraRaw
    .map((b: any) => String(b || '').toUpperCase().trim())
    .filter(Boolean)
  return Array.from(new Set([primary, ...extra].filter(Boolean)))
}

export function getUserDefaultPath(user: any): string {
  if (!user) return '/login'
  if (isUserAdmin(user)) return '/dashboard'
  const allowed = getUserAllowedBureaus(user)
  const primary = getUserPrimaryBureau(user) || allowed[0] || ''
  if (primary === 'ONL') return '/onl'
  if (primary === 'S3') return '/s3'
  if (primary === 'AB') return '/ab'
  if (primary === 'AI') return '/ai/aranan-sahislar'
  if (['S1', 'S2', 'S4', 'S5', 'TOD'].includes(primary)) {
    return `/bureau/${primary.toLowerCase()}`
  }
  return '/notifications'
}

interface UsersStore {
  users: any[]
  fetchUsers: () => Promise<void>
  setUsers: (users: any[]) => Promise<void>
}

let lastUsersJson = ''

export const useUsersStore = create<UsersStore>()((set) => ({
  users: [],
  fetchUsers: async () => {
    try {
      const res = await axios.get('/api/users');
      if (Array.isArray(res.data)) {
        const nextJson = JSON.stringify(res.data);
        if (nextJson !== lastUsersJson) {
          lastUsersJson = nextJson;
          set({ users: res.data });
        }
      }
    } catch (error) {
      console.error("Veritabanı okuma hatası:", error);
    }
  },
  setUsers: async (newUsers) => {
    try {
      // API'ye yeni listeyi gönder (Kalıcı kaydet)
      await axios.post('/api/users/sync', newUsers);
      lastUsersJson = JSON.stringify(newUsers);
      set({ users: newUsers });
    } catch (error) {
      console.error("Veritabanı yazma hatası:", error);
    }
  },
}))


interface AuthStore {
  user: User | null
  token: string | null
  isAuthenticated: boolean
  login: (user: User, token: string) => void
  logout: () => void
  setUser: (user: User) => void
}

export const useAuthStore = create<AuthStore>()(
  persist(
    (set) => ({
      user: null,
      token: null,
      isAuthenticated: false,

      login: (user, token) => set({ user, token, isAuthenticated: true }),

      logout: () => set({ user: null, token: null, isAuthenticated: false }),

      setUser: (user) => set({ user }),
    }),
    {
      name: 'auth-storage',
      partialize: (state) => ({ token: state.token, user: state.user, isAuthenticated: state.isAuthenticated }),
    }
  )
)

// Theme store
interface ThemeStore {
  theme: 'dark' | 'light'
  toggleTheme: () => void
  setTheme: (theme: 'dark' | 'light') => void
}

export const useThemeStore = create<ThemeStore>()(
  persist(
    (set) => ({
      theme: 'dark',
      toggleTheme: () => set((s) => ({ theme: s.theme === 'dark' ? 'light' : 'dark' })),
      setTheme: (theme) => set({ theme }),
    }),
    { name: 'theme-storage' }
  )
)

// UI store
interface UIStore {
  sidebarCollapsed: boolean
  toggleSidebar: () => void
  setSidebarCollapsed: (collapsed: boolean) => void
}

export const useUIStore = create<UIStore>()(
  persist(
    (set) => ({
      sidebarCollapsed: false,
      toggleSidebar: () => set((s) => ({ sidebarCollapsed: !s.sidebarCollapsed })),
      setSidebarCollapsed: (collapsed) => set({ sidebarCollapsed: collapsed }),
    }),
    { name: 'ui-storage' }
  )
)

