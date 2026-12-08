import React from 'react'
import { FileTextOutlined } from '@ant-design/icons'
import AISectionPlaceholder from './AISectionPlaceholder'

export default function AIAlinanIfadeler() {
  return (
    <AISectionPlaceholder
      title="Alınan İfadeler"
      subtitle="Bu modül henüz geliştirme aşamasındadır."
      icon={<FileTextOutlined style={{ color: '#52c41a', fontSize: 18 }} />}
    />
  )
}
