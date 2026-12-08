import React, { useState } from 'react'
import { Popover, InputNumber, Button } from 'antd'
import { FilterOutlined, DownOutlined, CheckOutlined, UnorderedListOutlined } from '@ant-design/icons'

interface TablePageSizeControlProps {
  totalCount: number
  pageSize: number | 'all'
  onChange: (newSize: number | 'all') => void
  accentColor?: string
}

const PRESET_SIZES: Array<number | 'all'> = [10, 15, 20, 25, 50, 100, 250, 500, 'all']

export default function TablePageSizeControl({
  totalCount,
  pageSize,
  onChange,
  accentColor = '#3b82f6',
}: TablePageSizeControlProps) {
  const [open, setOpen] = useState(false)
  const [customVal, setCustomVal] = useState<number | null>(
    typeof pageSize === 'number' ? pageSize : 25
  )

  const displayLabel =
    pageSize === 'all'
      ? `Tümü (${totalCount})`
      : `${pageSize} Kayıt`

  const handleSelect = (val: number | 'all') => {
    if (typeof val === 'number') setCustomVal(val)
    onChange(val)
    setOpen(false)
  }

  const applyCustom = () => {
    if (customVal && customVal > 0) {
      onChange(Math.floor(customVal))
      setOpen(false)
    }
  }

  const content = (
    <div style={{ width: 210, padding: '2px 0' }}>
      <div
        style={{
          fontSize: 11,
          fontWeight: 600,
          color: 'var(--text-secondary)',
          padding: '4px 8px 6px',
          borderBottom: '1px solid var(--border-color)',
          marginBottom: 6,
          display: 'flex',
          alignItems: 'center',
          justifyContent: 'space-between',
        }}
      >
        <span>SAYFA BAŞINA GÖSTERİM</span>
        <span style={{ color: accentColor }}>{totalCount} kayıt</span>
      </div>

      <div
        style={{
          display: 'grid',
          gridTemplateColumns: 'repeat(3, 1fr)',
          gap: 5,
          padding: '0 4px 8px',
        }}
      >
        {PRESET_SIZES.map((preset) => {
          const isSelected = pageSize === preset
          const label = preset === 'all' ? 'Tümü' : `${preset}`
          return (
            <button
              key={String(preset)}
              type="button"
              onClick={() => handleSelect(preset)}
              style={{
                height: 28,
                borderRadius: 6,
                border: isSelected
                  ? `1px solid ${accentColor}`
                  : '1px solid var(--border-color)',
                background: isSelected
                  ? `${accentColor}22`
                  : 'var(--bg-base)',
                color: isSelected ? accentColor : 'var(--text-primary)',
                fontSize: 12,
                fontWeight: isSelected ? 700 : 500,
                cursor: 'pointer',
                display: 'inline-flex',
                alignItems: 'center',
                justifyContent: 'center',
                gap: 4,
                transition: 'all 0.15s ease',
              }}
            >
              {isSelected && <CheckOutlined style={{ fontSize: 10 }} />}
              {label}
            </button>
          )
        })}
      </div>

      <div
        style={{
          borderTop: '1px solid var(--border-color)',
          padding: '8px 4px 2px',
          display: 'flex',
          alignItems: 'center',
          gap: 6,
        }}
      >
        <span style={{ fontSize: 11.5, color: 'var(--text-secondary)', whiteSpace: 'nowrap' }}>
          Özel Adet:
        </span>
        <InputNumber
          size="small"
          min={1}
          max={Math.max(1, totalCount || 10000)}
          value={customVal}
          onChange={(v) => setCustomVal(v)}
          onPressEnter={applyCustom}
          placeholder="Örn: 35"
          style={{ flex: 1 }}
        />
        <Button
          size="small"
          type="primary"
          onClick={applyCustom}
          style={{
            height: 24,
            padding: '0 10px',
            fontSize: 11.5,
            borderRadius: 5,
            background: accentColor,
            borderColor: accentColor,
          }}
        >
          Uygula
        </Button>
      </div>
    </div>
  )

  return (
    <Popover
      content={content}
      trigger="click"
      open={open}
      onOpenChange={setOpen}
      placement="bottomRight"
      arrow={false}
    >
      <div
        role="button"
        tabIndex={0}
        style={{
          display: 'inline-flex',
          alignItems: 'center',
          height: 26,
          borderRadius: 6,
          background: 'var(--bg-elevated)',
          border: open ? `1px solid ${accentColor}` : '1px solid var(--border-color)',
          overflow: 'hidden',
          cursor: 'pointer',
          userSelect: 'none',
          transition: 'border-color 0.15s ease, box-shadow 0.15s ease',
          boxShadow: open ? `0 0 0 2px ${accentColor}22` : 'none',
        }}
      >
        {/* Sol Bölüm: Toplam Sonuç Sayısı */}
        <div
          style={{
            display: 'inline-flex',
            alignItems: 'center',
            gap: 5,
            padding: '0 9px',
            height: '100%',
            fontSize: 12,
            color: 'var(--text-secondary)',
            borderRight: '1px solid var(--border-color)',
            whiteSpace: 'nowrap',
          }}
        >
          <FilterOutlined style={{ fontSize: 11, color: accentColor }} />
          <strong style={{ color: 'var(--text-primary)', fontWeight: 600 }}>
            {totalCount}
          </strong>
          <span>sonuç</span>
        </div>

        {/* Sağ Bölüm: Gösterim Seçici */}
        <div
          style={{
            display: 'inline-flex',
            alignItems: 'center',
            gap: 5,
            padding: '0 9px',
            height: '100%',
            fontSize: 12,
            background: `${accentColor}12`,
            color: 'var(--text-primary)',
            fontWeight: 600,
            whiteSpace: 'nowrap',
          }}
        >
          <UnorderedListOutlined style={{ fontSize: 11, color: accentColor }} />
          <span style={{ color: 'var(--text-secondary)', fontWeight: 500 }}>Gösterim:</span>
          <span style={{ color: accentColor, fontWeight: 700 }}>{displayLabel}</span>
          <DownOutlined
            style={{
              fontSize: 9,
              color: 'var(--text-secondary)',
              transform: open ? 'rotate(180deg)' : 'none',
              transition: 'transform 0.2s ease',
            }}
          />
        </div>
      </div>
    </Popover>
  )
}
