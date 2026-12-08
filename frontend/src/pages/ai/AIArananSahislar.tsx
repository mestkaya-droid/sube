import React from 'react'
import { UserSwitchOutlined } from '@ant-design/icons'
import AISectionPlaceholder from './AISectionPlaceholder'

export default function AIArananSahislar() {
  return (
    <AISectionPlaceholder
      title="Aranan Şahıslar"
      subtitle="Bu modül henüz geliştirme aşamasındadır."
      icon={<UserSwitchOutlined style={{ color: '#52c41a', fontSize: 18 }} />}
    />
  )
}
