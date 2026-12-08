import React from 'react'
import { Card, Result } from 'antd'
import { BankOutlined } from '@ant-design/icons'
import { CrimeTypesPanel, useCanManageCrimeTypes } from '../../components/common/CrimeTypesManager'

export default function ONLSucKonulari() {
  const canManage = useCanManageCrimeTypes()

  if (!canManage) {
    return <Result status="403" title="Yetkisiz" subTitle="Bu sayfaya yalnızca yönetici ve büro amiri erişebilir." />
  }

  return (
    <div className="fade-in">
      <div className="page-header">
        <div>
          <h1 className="page-header__title">
            <BankOutlined style={{ color: '#8c6e4b' }} />
            Suç Konuları
          </h1>
          <p className="page-header__subtitle">
            Resen Çalışma, İstihbarat Notu, Adli/Diğer Evrak ve Erişim Engelleme sayfalarında kullanılan liste
          </p>
        </div>
      </div>
      <Card styles={{ body: { padding: 20 } }}>
        <CrimeTypesPanel />
        <div style={{ marginTop: 12, color: 'var(--text-secondary)', fontSize: 12 }}>
          Adı değiştirilen konular eski kayıtlarda da güncellenir; listeden çıkarılanlar eski kayıtlarda aynen kalır.
        </div>
      </Card>
    </div>
  )
}
