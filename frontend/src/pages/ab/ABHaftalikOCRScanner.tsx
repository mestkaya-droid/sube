/**
 * ABHaftalikOCRScanner.tsx
 *
 * Adli Bilişim Büro Amirliği — Haftalık İstatistik Excel Tablosu OCR Tarayıcı
 * Önleme Büro OCRScanner.tsx ile aynı kullanım deneyimi:
 *   - Dosya Yükle (PNG, JPG, BMP, TIF, PDF)
 *   - Ekran Alıntısı (getDisplayMedia)
 *   - Ctrl+V ile doğrudan panodan yapıştırma
 *   - Bölge Seçerek Tara veya Tam Görüntüyü Otomatik Tara
 *   - Düzenlenebilir önizleme tablosu + Otomatik Toplam Sağlaması + Tek Tıkla Forma Uygula
 */

import React, { useCallback, useEffect, useRef, useState } from 'react'
import { Button, InputNumber, Modal, Progress, Spin, Tag, Upload, message } from 'antd'
import {
  CheckCircleFilled,
  CloseOutlined,
  ReloadOutlined,
  ScanOutlined,
  ScissorOutlined,
  SelectOutlined,
  ThunderboltOutlined,
  UploadOutlined,
  WarningFilled,
} from '@ant-design/icons'
import * as pdfjsLib from 'pdfjs-dist'
import UTIF from 'utif'
import {
  ABHaftalikOcrResult,
  ABHaftalikOcrRowValues,
  recalcOcrResultTotals,
  runAbHaftalikOcr,
} from './abHaftalikOcrParser'

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url
).toString()

interface ABHaftalikOCRScannerProps {
  visible: boolean
  onScanComplete: (data: ABHaftalikOcrResult) => void
}

interface CropRect {
  x: number
  y: number
  w: number
  h: number
}

const PREVIEW_COLUMNS: Array<{
  key: keyof ABHaftalikOcrRowValues
  label: string
  short: string
}> = [
  { key: 'sahis', label: 'Şahıs', short: 'Şahıs' },
  { key: 'cep_telefonu', label: 'Cep Tel.', short: 'Cep' },
  { key: 'sim_kart', label: 'Sim Kart', short: 'SİM' },
  { key: 'mobil_hafiza', label: 'H. Kartı (M)', short: 'H.K(M)' },
  { key: 'tablet', label: 'Tablet', short: 'Tablet' },
  { key: 'pc_hdd', label: 'PC / HDD', short: 'PC/HDD' },
  { key: 'flash_disk', label: 'Flash Disk', short: 'Flash' },
  { key: 'veri_hafiza', label: 'Hafıza K. (V)', short: 'H.K(V)' },
  { key: 'diger_veri', label: 'Diğer Veri', short: 'Diğer' },
]

/* ═══════════════════════════════════════════════════════════
   BÖLGE SEÇİM MODALI (Kırp veya Tam Görüntüyü Otomatik Tara)
═══════════════════════════════════════════════════════════ */
interface CropModalProps {
  imageSrc: string
  onCrop: (cropped: string) => void
  onUseFull: () => void
  onCancel: () => void
}

function ABTableCropModal({ imageSrc, onCrop, onUseFull, onCancel }: CropModalProps) {
  const overlayRef = useRef<HTMLDivElement>(null)
  const imgRef = useRef<HTMLImageElement | null>(null)
  const selBoxRef = useRef<HTMLDivElement>(null)
  const [isDragging, setIsDragging] = useState(false)
  const [start, setStart] = useState<{ x: number; y: number } | null>(null)
  const [rect, setRect] = useState<CropRect | null>(null)
  const rectRef = useRef<CropRect | null>(null)

  const getPos = (e: React.MouseEvent<HTMLDivElement>) => {
    const b = overlayRef.current!.getBoundingClientRect()
    return { x: e.clientX - b.left, y: e.clientY - b.top }
  }

  const onMouseDown = (e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault()
    setStart(getPos(e))
    setRect(null)
    rectRef.current = null
    setIsDragging(true)
    if (selBoxRef.current) selBoxRef.current.style.display = 'none'
  }

  const onMouseMove = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!isDragging || !start) return
    const p = getPos(e)
    const r: CropRect = {
      x: Math.min(start.x, p.x),
      y: Math.min(start.y, p.y),
      w: Math.abs(p.x - start.x),
      h: Math.abs(p.y - start.y),
    }
    setRect(r)
    rectRef.current = r
    if (selBoxRef.current) {
      Object.assign(selBoxRef.current.style, {
        display: 'block',
        left: r.x + 'px',
        top: r.y + 'px',
        width: r.w + 'px',
        height: r.h + 'px',
      })
    }
  }

  const onMouseUp = () => setIsDragging(false)

  const handleCrop = useCallback(() => {
    const r = rectRef.current
    if (!r || r.w < 10 || r.h < 10) {
      message.warning('Lütfen bir bölge seçin veya "Tam Görüntüyü Tara" butonuna basın.')
      return
    }
    const overlay = overlayRef.current!
    const bounds = overlay.getBoundingClientRect()
    const img = imgRef.current!
    const sx = r.x * (img.naturalWidth / bounds.width)
    const sy = r.y * (img.naturalHeight / bounds.height)
    const sw = r.w * (img.naturalWidth / bounds.width)
    const sh = r.h * (img.naturalHeight / bounds.height)
    const c = document.createElement('canvas')
    c.width = sw
    c.height = sh
    c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh)
    onCrop(c.toDataURL('image/png'))
  }, [onCrop])

  return (
    <Modal
      open
      title={
        <span style={{ color: 'var(--text-primary)', display: 'flex', alignItems: 'center', gap: 8 }}>
          <SelectOutlined style={{ color: '#13c2c2' }} /> Taranacak Tablo Bölgesini Seçin
        </span>
      }
      width="90vw"
      style={{ top: 20, maxWidth: 1360 }}
      styles={{ body: { padding: 0, background: 'var(--bg-base)' } }}
      footer={
        <div style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: 8, padding: '6px 0' }}>
          <Button onClick={onCancel} icon={<CloseOutlined />}>
            İptal
          </Button>
          <div style={{ display: 'flex', gap: 10, alignItems: 'center', flexWrap: 'wrap' }}>
            <span style={{ color: 'var(--text-tertiary)', fontSize: 12 }}>
              {rect && rect.w > 10
                ? `${Math.round(rect.w)} × ${Math.round(rect.h)} px seçildi`
                : 'Sadece tablo kırpılmışsa doğrudan "Tam Görüntüyü Tara" diyebilirsiniz'}
            </span>
            <Button
              icon={<ThunderboltOutlined />}
              onClick={onUseFull}
              style={{ borderColor: '#13c2c2', color: '#13c2c2' }}
            >
              Tam Görüntüyü Tara
            </Button>
            <Button
              type="primary"
              icon={<ScanOutlined />}
              onClick={handleCrop}
              disabled={!rect || rect.w < 10}
              style={{
                background:
                  rect && rect.w > 10 ? 'linear-gradient(135deg,#13c2c2,#1668dc)' : undefined,
                border: 'none',
              }}
            >
              Seçili Bölgeyi Tara
            </Button>
          </div>
        </div>
      }
      onCancel={onCancel}
    >
      <div
        style={{
          background: 'rgba(19, 194, 194, 0.1)',
          borderBottom: '1px solid rgba(19, 194, 194, 0.25)',
          padding: '8px 16px',
          fontSize: 12,
          color: 'var(--text-secondary)',
          display: 'flex',
          alignItems: 'center',
          gap: 8,
        }}
      >
        <ScissorOutlined style={{ color: '#13c2c2' }} />
        Yalnızca tablo görüntüsü yapıştırdıysanız{' '}
        <strong style={{ color: 'var(--text-primary)' }}>Tam Görüntüyü Tara</strong>, tüm ekranı
        yakaladıysanız tablonun etrafını mouse ile çizip{' '}
        <strong style={{ color: 'var(--text-primary)' }}>Seçili Bölgeyi Tara</strong> butonuna basın.
      </div>
      <div
        style={{
          display: 'flex',
          justifyContent: 'center',
          alignItems: 'center',
          maxHeight: '72vh',
          overflow: 'auto',
          background: '#010409',
          padding: 12,
        }}
      >
        <div
          ref={overlayRef}
          onMouseDown={onMouseDown}
          onMouseMove={onMouseMove}
          onMouseUp={onMouseUp}
          style={{
            position: 'relative',
            cursor: 'crosshair',
            userSelect: 'none',
            lineHeight: 0,
            display: 'inline-block',
          }}
        >
          <img
            ref={imgRef}
            src={imageSrc}
            alt="Haftalık İstatistik Tablosu"
            style={{ display: 'block', maxWidth: '100%', maxHeight: '68vh' }}
            draggable={false}
          />
          <div
            ref={selBoxRef}
            style={{
              position: 'absolute',
              display: 'none',
              border: '2px solid #13c2c2',
              background: 'rgba(19,194,194,0.14)',
              boxShadow: '0 0 0 1px rgba(19,194,194,0.4)',
              pointerEvents: 'none',
              borderRadius: 2,
            }}
          />
        </div>
      </div>
    </Modal>
  )
}

/* ═══════════════════════════════════════════════════════════
   ANA AB HAFTALIK OCR TARAYICI BİLEŞENİ
═══════════════════════════════════════════════════════════ */
export default function ABHaftalikOCRScanner({
  visible,
  onScanComplete,
}: ABHaftalikOCRScannerProps) {
  const [scanning, setScanning] = useState(false)
  const [progress, setProgress] = useState(0)
  const [progressMsg, setProgressMsg] = useState('')
  const [previewSrc, setPreviewSrc] = useState<string | null>(null)
  const [scanResult, setScanResult] = useState<ABHaftalikOcrResult | null>(null)
  const [error, setError] = useState<string | null>(null)
  const [fullSrc, setFullSrc] = useState<string | null>(null)
  const [cropOpen, setCropOpen] = useState(false)

  useEffect(() => {
    if (!visible) {
      setPreviewSrc(null)
      setScanResult(null)
      setError(null)
      setScanning(false)
      setProgress(0)
      setProgressMsg('')
      setFullSrc(null)
      setCropOpen(false)
    }
  }, [visible])

  // Ctrl+V ile doğrudan panodan görsel yapıştırma
  useEffect(() => {
    const handler = (e: ClipboardEvent) => {
      if (!visible || cropOpen || scanning) return
      const items = e.clipboardData?.items
      if (!items) return
      for (let i = 0; i < items.length; i++) {
        if (items[i].type.startsWith('image/')) {
          const blob = items[i].getAsFile()
          if (blob) {
            const reader = new FileReader()
            reader.onload = (ev) => {
              const dataUrl = ev.target?.result as string
              setFullSrc(dataUrl)
              setCropOpen(true)
            }
            reader.readAsDataURL(blob)
            e.preventDefault()
            break
          }
        }
      }
    }
    window.addEventListener('paste', handler)
    return () => window.removeEventListener('paste', handler)
  }, [visible, cropOpen, scanning])

  const executeScan = useCallback(async (imgDataUrl: string) => {
    setScanning(true)
    setProgress(5)
    setProgressMsg('Tarama başlatılıyor...')
    setError(null)
    setScanResult(null)
    try {
      const result = await runAbHaftalikOcr(imgDataUrl, (p, m) => {
        setProgress(p)
        setProgressMsg(m)
      })
      setScanResult(result)
    } catch (err: any) {
      console.error('[AB Haftalık OCR Hatası]', err)
      setError(err?.message || 'OCR taraması sırasında hata oluştu.')
      message.error('OCR tarama başarısız.')
    } finally {
      setScanning(false)
    }
  }, [])

  const handleFile = useCallback((file: File) => {
    const isPdf = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')
    const isTif = /\.(tif|tiff)$/i.test(file.name) || file.type === 'image/tiff'
    const isImg = file.type.startsWith('image/') || /\.(bmp|jpg|jpeg|png)$/i.test(file.name)

    if (!isPdf && !isTif && !isImg) {
      message.error('Desteklenen formatlar: PNG, JPG, BMP, TIF, PDF')
      return false
    }

    if (isPdf) {
      const reader = new FileReader()
      reader.onload = async (e) => {
        try {
          setScanning(true)
          setProgressMsg('PDF sayfası görsele dönüştürülüyor...')
          const buf = e.target?.result as ArrayBuffer
          const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise
          const page = await pdf.getPage(1)
          const vp = page.getViewport({ scale: 2.5 })
          const c = document.createElement('canvas')
          c.width = vp.width
          c.height = vp.height
          const ctx = c.getContext('2d')!
          await page.render({ canvasContext: ctx as any, viewport: vp, canvas: c } as any).promise
          setFullSrc(c.toDataURL('image/png'))
          setCropOpen(true)
        } catch {
          message.error('PDF okunamadı.')
        } finally {
          setScanning(false)
        }
      }
      reader.readAsArrayBuffer(file)
    } else if (isTif) {
      const reader = new FileReader()
      reader.onload = (e) => {
        try {
          setScanning(true)
          setProgressMsg('TIF görseli işleniyor...')
          const buf = e.target?.result as ArrayBuffer
          const ifds = UTIF.decode(buf)
          UTIF.decodeImage(buf, ifds[0])
          const rgba = UTIF.toRGBA8(ifds[0])
          const c = document.createElement('canvas')
          c.width = ifds[0].width
          c.height = ifds[0].height
          const id = c.getContext('2d')!.createImageData(c.width, c.height)
          id.data.set(rgba)
          c.getContext('2d')!.putImageData(id, 0, 0)
          setFullSrc(c.toDataURL('image/png'))
          setCropOpen(true)
        } catch {
          message.error('TIF okunamadı.')
        } finally {
          setScanning(false)
        }
      }
      reader.readAsArrayBuffer(file)
    } else {
      const reader = new FileReader()
      reader.onload = (e) => {
        setFullSrc(e.target?.result as string)
        setCropOpen(true)
      }
      reader.readAsDataURL(file)
    }
    return false
  }, [])

  const handleCapture = useCallback(async () => {
    try {
      const stream = await (navigator.mediaDevices as any).getDisplayMedia({
        video: { displaySurface: 'monitor' },
        preferCurrentTab: false,
      })
      const video = document.createElement('video')
      video.srcObject = stream
      video.autoplay = true
      await new Promise<void>((res) => {
        video.onloadedmetadata = () => {
          video.play()
          setTimeout(res, 500)
        }
      })
      const c = document.createElement('canvas')
      c.width = video.videoWidth
      c.height = video.videoHeight
      c.getContext('2d')!.drawImage(video, 0, 0)
      stream.getTracks().forEach((t: MediaStreamTrack) => t.stop())
      video.srcObject = null
      setFullSrc(c.toDataURL('image/png'))
      setCropOpen(true)
    } catch (err: any) {
      if (err.name === 'NotAllowedError') {
        message.warning('Ekran alıntısı izni verilmedi.')
      } else {
        message.error('Alternatif: Win+Shift+S ile ekran görüntüsü alıp Ctrl+V ile yapıştırın.', 6)
      }
    }
  }, [])

  const handleCropDone = useCallback(
    (cropped: string) => {
      setCropOpen(false)
      setFullSrc(null)
      setPreviewSrc(cropped)
      executeScan(cropped)
    },
    [executeScan]
  )

  const handleUseFull = useCallback(() => {
    if (!fullSrc) return
    const img = fullSrc
    setCropOpen(false)
    setFullSrc(null)
    setPreviewSrc(img)
    executeScan(img)
  }, [fullSrc, executeScan])

  const handleReset = useCallback(() => {
    setPreviewSrc(null)
    setScanResult(null)
    setProgress(0)
    setProgressMsg('')
    setError(null)
  }, [])

  const updateCellValue = (
    rowType: 'yeni' | 'biten',
    key: keyof ABHaftalikOcrRowValues,
    val: number | null
  ) => {
    setScanResult((prev) => {
      if (!prev) return prev
      const next: ABHaftalikOcrResult = {
        ...prev,
        [rowType]: {
          ...prev[rowType],
          [key]: Math.max(0, Number(val) || 0),
        },
      }
      return recalcOcrResultTotals(next)
    })
  }

  const handleApply = useCallback(() => {
    if (!scanResult) return
    onScanComplete(scanResult)
  }, [scanResult, onScanComplete])

  if (!visible) return null

  return (
    <>
      <div className="ocr-scanner-panel" style={{ marginBottom: 14 }}>
        {/* Başlık */}
        <div className="ocr-scanner-header">
          <div className="ocr-scanner-title">
            <ScanOutlined className="ocr-scanner-icon" />
            <span>OCR TABLO TARAMA (BİTEN / YENİ GELEN)</span>
          </div>
          <span className="ocr-scanner-subtitle">
            Excel tablo görüntüsünü yükleyin, ekran alıntısı alın veya <b>Ctrl+V</b> ile yapıştırın
          </span>
        </div>

        {/* Yükleme Butonları */}
        {!previewSrc && !scanning && (
          <div className="ocr-upload-actions">
            <Upload
              accept="image/*,.pdf,.tif,.tiff,.bmp"
              showUploadList={false}
              beforeUpload={handleFile}
              maxCount={1}
            >
              <Button className="ocr-upload-btn" icon={<UploadOutlined />} size="middle">
                Dosya Yükle
              </Button>
            </Upload>
            <Button
              className="ocr-capture-btn"
              icon={<ScissorOutlined />}
              size="middle"
              onClick={handleCapture}
            >
              Ekran Alıntısı
            </Button>
          </div>
        )}

        {/* Görsel Önizleme */}
        {previewSrc && (
          <div className="ocr-preview-container">
            <div className="ocr-preview-header">
              <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                <SelectOutlined style={{ marginRight: 4, color: '#13c2c2' }} />
                Taranan Tablo Görüntüsü
              </span>
              <Button
                type="text"
                size="small"
                icon={<CloseOutlined />}
                onClick={handleReset}
                style={{ color: 'var(--text-secondary)' }}
              />
            </div>
            <div
              style={{
                maxHeight: 150,
                display: 'flex',
                justifyContent: 'center',
                background: '#010409',
                padding: 6,
                borderRadius: 6,
                border: '1px solid var(--border-color)',
                overflow: 'hidden',
              }}
            >
              <img
                src={previewSrc}
                alt="Taranan Tablo"
                style={{ maxWidth: '100%', maxHeight: 136, objectFit: 'contain' }}
              />
            </div>
          </div>
        )}

        {/* İlerleme Çubuğu */}
        {scanning && (
          <div className="ocr-progress-section">
            <div className="ocr-progress-label">
              <Spin size="small" />
              <span>{progressMsg}</span>
            </div>
            <Progress
              percent={progress}
              strokeColor={{ '0%': '#13c2c2', '50%': '#1668dc', '100%': '#52c41a' }}
              trailColor="var(--bg-overlay)"
              size="small"
              showInfo={false}
            />
          </div>
        )}

        {/* Hata */}
        {error && (
          <div className="ocr-error-section">
            <WarningFilled style={{ color: '#f5222d', marginRight: 8 }} />
            <span>{error}</span>
            <Button type="link" size="small" onClick={handleReset} style={{ marginLeft: 8 }}>
              Tekrar Dene
            </Button>
          </div>
        )}

        {/* Düzenlenebilir Sonuç Önizlemesi & Toplam Sağlaması */}
        {scanResult && !scanning && (
          <div className="ocr-results-section">
            <div
              className="ocr-results-header"
              style={{ display: 'flex', flexWrap: 'wrap', alignItems: 'center', justifyContent: 'space-between', gap: 6 }}
            >
              <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                <CheckCircleFilled style={{ color: '#52c41a' }} />
                <span style={{ color: '#52c41a', fontWeight: 600, fontSize: 12 }}>
                  Tablo Okundu ({scanResult.mode === 'grid' ? 'Izgara Hücre OCR' : 'Genel Metin OCR'})
                </span>
                {(scanResult.baslangic_tarihi || scanResult.bitis_tarihi) && (
                  <Tag color="cyan" style={{ margin: 0 }}>
                    📅 {scanResult.baslangic_tarihi || '?'} - {scanResult.bitis_tarihi || '?'}
                  </Tag>
                )}
              </div>

              <div style={{ display: 'flex', alignItems: 'center', gap: 6, flexWrap: 'wrap' }}>
                {scanResult.yeniDogrulandi !== null && (
                  <Tag
                    color={scanResult.yeniDogrulandi ? 'success' : 'warning'}
                    style={{ margin: 0 }}
                  >
                    Yeni Gelen Toplam: {scanResult.yeniToplamHesaplanan}
                    {scanResult.yeniDogrulandi
                      ? ` = ${scanResult.yeniToplamOkunan} ✓`
                      : ` ≠ Okunan ${scanResult.yeniToplamOkunan} !`}
                  </Tag>
                )}
                {scanResult.bitenDogrulandi !== null && (
                  <Tag
                    color={scanResult.bitenDogrulandi ? 'success' : 'warning'}
                    style={{ margin: 0 }}
                  >
                    Biten Toplam: {scanResult.bitenToplamHesaplanan}
                    {scanResult.bitenDogrulandi
                      ? ` = ${scanResult.bitenToplamOkunan} ✓`
                      : ` ≠ Okunan ${scanResult.bitenToplamOkunan} !`}
                  </Tag>
                )}
              </div>
            </div>

            {/* Düzenlenebilir Kompakt Tablo */}
            <div style={{ overflowX: 'auto', marginTop: 8 }}>
              <table
                style={{
                  width: '100%',
                  borderCollapse: 'collapse',
                  fontSize: 11,
                  background: 'var(--bg-surface)',
                }}
              >
                <thead>
                  <tr>
                    <th
                      style={{
                        border: '1px solid var(--border-color)',
                        padding: '4px 6px',
                        textAlign: 'left',
                        minWidth: 74,
                      }}
                    >
                      Satır
                    </th>
                    {PREVIEW_COLUMNS.map((col) => (
                      <th
                        key={col.key}
                        title={col.label}
                        style={{
                          border: '1px solid var(--border-color)',
                          padding: '4px 3px',
                          textAlign: 'center',
                          whiteSpace: 'nowrap',
                        }}
                      >
                        {col.short}
                      </th>
                    ))}
                    <th
                      style={{
                        border: '1px solid var(--border-color)',
                        padding: '4px 6px',
                        textAlign: 'center',
                        whiteSpace: 'nowrap',
                        background: 'rgba(19, 194, 194, 0.12)',
                      }}
                    >
                      Toplam
                    </th>
                  </tr>
                </thead>
                <tbody>
                  {(['yeni', 'biten'] as const).map((rowKey) => {
                    const isYeni = rowKey === 'yeni'
                    const rowObj = scanResult[rowKey]
                    const calcTot = isYeni
                      ? scanResult.yeniToplamHesaplanan
                      : scanResult.bitenToplamHesaplanan
                    const ok = isYeni ? scanResult.yeniDogrulandi : scanResult.bitenDogrulandi
                    return (
                      <tr key={rowKey}>
                        <td
                          style={{
                            border: '1px solid var(--border-color)',
                            padding: '4px 6px',
                            fontWeight: 700,
                            color: isYeni ? '#1668dc' : '#52c41a',
                            whiteSpace: 'nowrap',
                          }}
                        >
                          {isYeni ? 'Yeni Gelen' : 'Biten'}
                        </td>
                        {PREVIEW_COLUMNS.map((col) => (
                          <td
                            key={col.key}
                            style={{
                              border: '1px solid var(--border-color)',
                              padding: 2,
                              textAlign: 'center',
                            }}
                          >
                            <InputNumber
                              size="small"
                              min={0}
                              controls={false}
                              value={rowObj[col.key]}
                              onChange={(v) => updateCellValue(rowKey, col.key, v)}
                              style={{ width: 46, textAlign: 'center' }}
                            />
                          </td>
                        ))}
                        <td
                          style={{
                            border: '1px solid var(--border-color)',
                            padding: '4px 6px',
                            textAlign: 'center',
                            fontWeight: 700,
                            color: ok === false ? '#fa8c16' : isYeni ? '#1668dc' : '#52c41a',
                            background: 'rgba(19, 194, 194, 0.08)',
                          }}
                        >
                          {calcTot}
                        </td>
                      </tr>
                    )
                  })}
                </tbody>
              </table>
            </div>

            <details style={{ marginTop: 8, fontSize: 11, color: 'var(--text-tertiary)' }}>
              <summary
                style={{
                  cursor: 'pointer',
                  userSelect: 'none',
                  padding: '4px 8px',
                  background: 'var(--bg-surface)',
                  borderRadius: 4,
                  listStyle: 'none',
                  display: 'flex',
                  alignItems: 'center',
                  gap: 6,
                }}
              >
                <span style={{ color: 'var(--text-secondary)' }}>🔍 Ham OCR Çıktısı (Debug)</span>
              </summary>
              <pre
                style={{
                  background: '#010409',
                  border: '1px solid var(--border-color)',
                  borderRadius: 4,
                  padding: 8,
                  margin: '6px 0 0',
                  fontSize: 10,
                  color: 'var(--text-secondary)',
                  whiteSpace: 'pre-wrap',
                  wordBreak: 'break-all',
                  maxHeight: 160,
                  overflowY: 'auto',
                }}
              >
                {scanResult.rawText}
              </pre>
            </details>

            <div className="ocr-results-actions" style={{ marginTop: 10 }}>
              <Button
                type="primary"
                icon={<CheckCircleFilled />}
                onClick={handleApply}
                className="ocr-apply-btn"
              >
                Alanları Forma Uygula
              </Button>
              <Button icon={<ReloadOutlined />} onClick={handleReset} className="ocr-retry-btn">
                Yeniden Tara
              </Button>
            </div>
          </div>
        )}
      </div>

      {cropOpen && fullSrc && (
        <ABTableCropModal
          imageSrc={fullSrc}
          onCrop={handleCropDone}
          onUseFull={handleUseFull}
          onCancel={() => {
            setCropOpen(false)
            setFullSrc(null)
          }}
        />
      )}
    </>
  )
}
