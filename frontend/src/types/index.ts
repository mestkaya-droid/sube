// ============================================================
// Types — Şube Yönetim Sistemi
// ============================================================

export interface User {
  id: number
  username: string
  full_name: string
  sicil_no: string
  email: string
  bureau_id: number
  bureau?: Bureau
  roles: Role[]
  is_active: boolean
}

export interface Bureau {
  id: number
  name: string
  short_name: string
  color: string
  description?: string
  is_active: boolean
}

export interface Role {
  id: number
  name: string
  display_name: string
  level: number
}

// ============================================================
// Case / SUÇ Types
// ============================================================
export type CaseStatus =
  | 'new' | 'assigned' | 'investigation'
  | 'waiting' | 'judicial' | 'done' | 'archive' | 'cancel'

export type Priority = 'urgent' | 'high' | 'normal' | 'low'

export interface Case {
  id: number
  case_number: string
  year: number
  sequence_no: number
  title: string
  description: string
  investigation_no?: string
  event_date?: string
  event_time?: string
  report_date?: string
  report_method?: string
  commit_status?: string
  suspect_status?: string
  has_evidence: boolean
  financial_loss?: number
  category_id?: number
  bureau_id: number
  bureau?: Bureau
  assigned_to?: number
  assigned_user?: User
  created_by: number
  status: CaseStatus
  priority: Priority
  due_date?: string
  closed_date?: string
  cyber_info?: CyberInfo
  custom_fields?: Record<string, unknown>
  created_at: string
  updated_at: string
}

export interface CyberInfo {
  ip_addresses?: string[]
  domains?: string[]
  email_accounts?: string[]
  social_accounts?: string[]
  wallet_addresses?: string[]
}

export interface CasePerson {
  id: number
  case_id: number
  person_type: 'supheli' | 'magdur' | 'tanik' | 'diger'
  full_name: string
  tc_no?: string
  phone?: string
  email?: string
  address?: string
  notes?: string
  created_at: string
}

export interface CaseNote {
  id: number
  case_id: number
  user_id: number
  user?: User
  content: string
  created_at: string
}

export interface CaseRequest {
  id: number
  case_id: number
  institution_name: string
  request_type: string
  target_data?: string
  status: 'hazirlaniyor' | 'gonderildi' | 'kismi_cevap' | 'cevap_geldi' | 'sonucsuz'
  sent_date?: string
  expected_reply_date?: string
  reply_date?: string
  created_at: string
}

// ============================================================
// ONL — Önleme Büro Specific Types
// ============================================================
export type ONLActivityType = 'resen' | 'adli_evrak' | 'diger_birim'

export interface ONLCase extends Case {
  custom_fields: {
    faaliyet_turu?: ONLActivityType
    incelenen_platform?: string
    incelenen_kullanici?: string
    suc_konusu?: string
    adli_akibet?: string
    engelleme_talep_url_sayisi?: number
    engelleme_kabul_sayisi?: number
    engelleme_red_sayisi?: number
    mahkeme_karar_no?: string
    kontrol_hesap_sayisi?: number
    // Resen Çalışma fields (PDF OCR)
    rapor_no?: string
    rapor_tarihi?: string
    hedef_url?: string
    supheli_adi?: string
    supheli_tc?: string
    supheli_adres?: string
    supheli_dogum?: string
  }
}

// ============================================================
// Document Types
// ============================================================
export type DocType = 'gelen' | 'giden' | 'dahili' | 'muzekkere'
export type DocStatus = 'beklemede' | 'isleniyor' | 'tamamlandi' | 'arsivlendi'

export interface Document {
  id: number
  doc_number: string
  title: string
  subject: string
  doc_type: DocType
  bureau_id: number
  case_id?: number
  status: DocStatus
  sender?: string
  receiver?: string
  doc_date?: string
  received_date?: string
  sent_date?: string
  expected_reply_date?: string
  reply_received: boolean
  created_at: string
}

// ============================================================
// Evidence Types
// ============================================================
export interface Evidence {
  id: number
  evidence_number: string
  name: string
  description?: string
  evidence_type: string
  case_id?: number
  bureau_id: number
  status: 'teslim_alindi' | 'inceleniyor' | 'rapor_yazildi' | 'depolaniyor' | 'teslim_edildi'
  hash_md5?: string
  hash_sha256?: string
  storage_location?: string
  created_at: string
}

// ============================================================
// Statistics Types
// ============================================================
export interface DashboardStats {
  total_cases: number
  open_cases: number
  today_documents: number
  overdue_cases: number
  by_bureau: Record<string, number>
  by_status: Record<string, number>
  monthly_trend: Array<{ month: string; count: number }>
}

export interface ONLStats {
  total_resen: number
  total_adli_evrak: number
  total_diger_birim: number
  total_accounts_checked: number
  total_url_blocked: number
  by_crime_type: Record<string, number>
  by_platform: Record<string, number>
  by_outcome: Record<string, number>
}

// ============================================================
// API Response Wrapper
// ============================================================
export interface ApiResponse<T> {
  data: T
  message?: string
  total?: number
  page?: number
  limit?: number
}

export interface PaginatedResponse<T> {
  data: T[]
  total: number
  page: number
  limit: number
}

// ============================================================
// Auth Types
// ============================================================
export interface LoginCredentials {
  username: string
  password: string
}

export interface AuthState {
  user: User | null
  token: string | null
  isAuthenticated: boolean
  isLoading: boolean
}
