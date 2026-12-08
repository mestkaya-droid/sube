import React, { useEffect, useState, useRef } from 'react'
import { Drawer, Tabs, Button, Dropdown, Typography, Space, Tooltip, message } from 'antd'
import { FilePdfOutlined, FileTextOutlined, SelectOutlined, EditOutlined } from '@ant-design/icons'

interface FieldDef {
  name: string
  label: string
}

interface PdfAssistDrawerProps {
  open: boolean
  onClose: () => void
  pdfFile: File | null
  rawText?: string
  fields: FieldDef[]
  missingFieldNames: string[]
  onAssign: (fieldName: string, text: string) => void
}

export default function PdfAssistDrawer({
  open, onClose, pdfFile, rawText, fields, missingFieldNames, onAssign
}: PdfAssistDrawerProps) {
  const [pdfUrl, setPdfUrl] = useState<string>('')
  const [selectedText, setSelectedText] = useState('')
  const textContainerRef = useRef<HTMLDivElement>(null)

  // PDF Dosyasından gösterim için Blob URL oluştur
  useEffect(() => {
    if (pdfFile) {
      const url = URL.createObjectURL(pdfFile)
      setPdfUrl(url)
      return () => URL.revokeObjectURL(url)
    }
  }, [pdfFile])

  // Metin seçimi dinleyicisi (sadece metin kutusu içinde)
  const handleTextMouseUp = () => {
    const sel = window.getSelection()
    if (sel && sel.toString().trim()) {
      setSelectedText(sel.toString().trim())
    } else {
      setSelectedText('')
    }
  }

  const handleAssign = (fieldName: string) => {
    if (!selectedText) {
      message.warning('Lütfen önce metinden bir kısmı fareyle seçin.')
      return
    }
    onAssign(fieldName, selectedText)
    message.success('Seçilen metin alana aktarıldı.')
    // Seçimi temizle
    window.getSelection()?.removeAllRanges()
    setSelectedText('')
  }

  // Menü öğelerini oluştur (Önce eksik alanlar, sonra diğerleri)
  const menuItems = [
    {
      key: 'missing-group',
      type: 'group' as const,
      label: 'Eksik / Şüpheli Alanlar',
      children: fields
        .filter(f => missingFieldNames.includes(f.name))
        .map(f => ({
          key: f.name,
          label: f.label,
          icon: <EditOutlined style={{ color: '#f59e0b' }} />,
          onClick: () => handleAssign(f.name)
        }))
    },
    {
      type: 'divider' as const
    },
    {
      key: 'other-group',
      type: 'group' as const,
      label: 'Diğer Alanlar',
      children: fields
        .filter(f => !missingFieldNames.includes(f.name))
        .map(f => ({
          key: f.name,
          label: f.label,
          onClick: () => handleAssign(f.name)
        }))
    }
  ].filter(group => {
    if (group.type === 'group') return group.children && group.children.length > 0
    return true
  })

  // Sadece grupları tutalım, boş gruplar ve gereksiz dividerlar temizlensin
  const finalMenuItems = menuItems.filter((item, index, arr) => {
    if (item.type === 'divider') {
      const prev = arr[index - 1]
      const next = arr[index + 1]
      return prev && next && prev.type === 'group' && next.type === 'group'
    }
    return true
  })

  return (
    <Drawer
      title={
        <div style={{ display: 'flex', alignItems: 'center', gap: 10 }}>
          <div style={{
            width: 32, height: 32, borderRadius: 8, background: '#3b82f622',
            color: '#3b82f6', display: 'flex', alignItems: 'center', justifyContent: 'center'
          }}>
            <FilePdfOutlined />
          </div>
          <div>
            <div style={{ fontSize: 15, fontWeight: 700, color: 'var(--text-primary)' }}>PDF Yardımcısı</div>
            <div style={{ fontSize: 12, color: 'var(--text-secondary)', fontWeight: 400 }}>Belge önizleme & eksik veri aktarımı</div>
          </div>
        </div>
      }
      placement="right"
      width={550}
      onClose={onClose}
      open={open}
      styles={{
        header: { background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-color)' },
        body: { background: 'var(--bg-base)', padding: 0, display: 'flex', flexDirection: 'column' }
      }}
    >
      <Tabs
        defaultActiveKey="raw"
        style={{ height: '100%', display: 'flex', flexDirection: 'column' }}
        items={[
          {
            label: <span><FileTextOutlined /> Ham Metin (Seç & Aktar)</span>,
            key: 'raw',
            children: (
              <div style={{ height: 'calc(100vh - 120px)', display: 'flex', flexDirection: 'column' }}>
                <div style={{
                  padding: '12px 16px', background: 'var(--bg-surface)', borderBottom: '1px solid var(--border-color)',
                  display: 'flex', alignItems: 'center', justifyContent: 'space-between'
                }}>
                  <div style={{ fontSize: 13, color: 'var(--text-secondary)' }}>
                    Aşağıdaki metinden fare ile seçim yapın ve alana aktarın.
                  </div>
                  <Dropdown menu={{ items: finalMenuItems }} disabled={!selectedText} trigger={['click']}>
                    <Button type="primary" icon={<SelectOutlined />} size="small" style={{
                      background: selectedText ? '#22c55e' : 'var(--border-color)',
                      borderColor: selectedText ? '#22c55e' : 'var(--border-color)',
                      color: selectedText ? '#fff' : 'var(--text-secondary)'
                    }}>
                      Seçimi Ata
                    </Button>
                  </Dropdown>
                </div>
                <div ref={textContainerRef} onMouseUp={handleTextMouseUp} style={{
                  flex: 1, overflowY: 'auto', padding: 20, color: 'var(--text-primary)',
                  fontFamily: 'monospace', fontSize: 13, whiteSpace: 'pre-wrap',
                  lineHeight: 1.6, userSelect: 'text'
                }}>
                  {rawText || 'Metin bulunamadı.'}
                </div>
              </div>
            )
          },
          {
            label: <span><FilePdfOutlined /> Orijinal Belge</span>,
            key: 'pdf',
            children: (
              <div style={{ height: 'calc(100vh - 75px)', background: 'var(--bg-surface)' }}>
                {pdfUrl ? (
                  <iframe src={pdfUrl} style={{ width: '100%', height: '100%', border: 'none' }} title="PDF Preview" />
                ) : (
                  <div style={{ padding: 20, color: 'var(--text-secondary)', textAlign: 'center' }}>PDF yüklenemedi.</div>
                )}
              </div>
            )
          }
        ]}
      />
    </Drawer>
  )
}
