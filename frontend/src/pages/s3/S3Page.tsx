import React, { useMemo, useCallback, useEffect } from 'react'
import { useNavigate, useParams } from 'react-router-dom'
import { useAuthStore } from '../../store'
import S3App from './S3App.jsx'
import { s3DepoHazirla } from './s3Storage.js'
import './s3.scoped.css'
import './s3.app.scoped.css'
import './s3.embed.css'

/**
 * S3 Büro Amirliği modülü (Tokat S3 Büro Analiz ve Raporlama).
 * Sunucu tabanlı S3 veritabanı (S3/data/s3-veritabani/) ve yerel yedekli çift katman ile çalışır.
 */
export default function S3Page() {
  const { modul } = useParams<{ modul?: string }>()
  const navigate = useNavigate()
  const user = useAuthStore((s) => s.user) as any

  // Arka planda sunucudaki S3 veritabanı ile eşitle
  useEffect(() => {
    s3DepoHazirla().catch(() => {})
  }, [])

  // S3'ün oturum yetkilerini Şube Yönetim oturumuyla eşle
  useMemo(() => {
    const ad = String(user?.full_name || user?.username || 'Kullanıcı').trim()
    const rol = user?.role || user?.roles?.[0]?.name
    const yonetici = rol === 'admin' || rol === 'chief' || rol === 'buro_amiri'
    try {
      localStorage.setItem('tokat_sync_kullanici_adi', ad)
      localStorage.setItem('tokat_admin_mi', yonetici ? 'true' : 'false')
      const ham = localStorage.getItem('tokat_ozel_kullanicilar')
      const liste: any[] = ham ? JSON.parse(ham) : []
      const varMi = liste.some(
        (u) => String(u?.username || '').toLocaleLowerCase('tr-TR') === ad.toLocaleLowerCase('tr-TR')
      )
      if (!varMi) {
        const rastgelePin = Math.random().toString(36).slice(2, 10)
        liste.push({
          username: ad,
          pin: rastgelePin,
          rol: yonetici ? 'admin' : 'kullanici',
          sicil: '',
          adSoyad: ad,
          yetkiler: {
            excelYukle: true,
            kutuphaneKaydet: true,
            kutuphaneSil: true,
            kutuphaneIceAktar: true,
            sFormuKaydet: true,
            genelIstatistikDuzenle: yonetici,
            surumGuncelle: false,
            kullaniciEkle: false,
          },
        })
        localStorage.setItem('tokat_ozel_kullanicilar', JSON.stringify(liste))
      }
    } catch {
      /* localStorage kullanılamıyorsa varsayılan */
    }
  }, [user])

  const menuDegistir = useCallback(
    (id: string) => navigate(id === 'ana_sayfa' ? '/s3' : `/s3/${id}`),
    [navigate]
  )

  return (
    <div className="s3-root s3-embed fade-in">
      <S3App embeddedMenu={modul || 'ana_sayfa'} onMenuChange={menuDegistir} />
    </div>
  )
}
