import { useThemeStore } from '../store'

/**
 * Canvas tabanlı bileşenler (ECharts vb.) CSS değişkenlerini (var(--...)) çözemez.
 * Bu tablo, global.css içindeki gece (:root) ve gündüz ([data-theme="light"]) değişkenleriyle
 * birebir aynı değerleri JS tarafında sunar.
 */
export interface ThemeColors {
  bgBase: string
  bgSurface: string
  bgElevated: string
  bgOverlay: string
  border: string
  borderSubtle: string
  text: string
  textSecondary: string
  textTertiary: string
  textMuted: string
}

export const DARK_COLORS: ThemeColors = {
  bgBase: '#0d1117',
  bgSurface: '#161b22',
  bgElevated: '#1c2128',
  bgOverlay: '#21262d',
  border: '#30363d',
  borderSubtle: '#21262d',
  text: '#e6edf3',
  textSecondary: '#8b949e',
  textTertiary: '#6e7681',
  textMuted: '#484f58',
}

export const LIGHT_COLORS: ThemeColors = {
  bgBase: '#f0f2f5',
  bgSurface: '#ffffff',
  bgElevated: '#f5f7fa',
  bgOverlay: '#eaecef',
  border: '#d1d9e0',
  borderSubtle: '#e4e8ed',
  text: '#0d1117',
  textSecondary: '#374151',
  textTertiary: '#6b7280',
  textMuted: '#6b7280',
}

/** Aktif temaya göre grafik / canvas renk paletini döndürür; tema değişince bileşeni yeniden render eder. */
export function useThemeColors(): ThemeColors {
  const theme = useThemeStore((s) => s.theme)
  return theme === 'dark' ? DARK_COLORS : LIGHT_COLORS
}
