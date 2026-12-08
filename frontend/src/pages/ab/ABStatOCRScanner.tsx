/**
 * ABStatOCRScanner — Adli İstatistik Ekranı için OCR Tarama Bileşeni
 *
 * Önleme Büro Adli Evrak OCR tarayıcısı ile aynı akışa sahiptir:
 *   - Dosya Yükle (JPG, PNG, BMP, TIF, PDF)
 *   - Ekran Alıntısı (getDisplayMedia)
 *   - Ctrl+V ile doğrudan pano yapıştırma (Win+Shift+S sonrası)
 *   - "Üst Tabloyu Atla & Otomatik Tara" veya fare ile bölge seçip tarama
 *   - Taranan 28 kutunun (Adet + BOYUT - GB, İmajı Alınan, Yeni Gelen Kontrol)
 *     anlık önizlemesi ve tek tıkla forma uygulanması
 */

import React, { useState, useRef, useCallback, useEffect } from 'react'
import { Button, Progress, Upload, message, Spin, Modal, Tag, InputNumber, Tooltip } from 'antd'
import {
  ScanOutlined,
  UploadOutlined,
  CheckCircleFilled,
  WarningFilled,
  ReloadOutlined,
  ScissorOutlined,
  CloseOutlined,
  SelectOutlined,
  ThunderboltOutlined,
} from '@ant-design/icons'
import * as pdfjsLib from 'pdfjs-dist'
import UTIF from 'utif'
import { scanAdliIstatistikImage, ParsedABStatOCR } from './abStatOcrParser'

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url
).toString()

interface ABStatOCRScannerProps {
  visible: boolean
  onScanComplete: (data: ParsedABStatOCR) => void
}

interface CropRect {
  x: number
  y: number
  w: number
  h: number
}

interface CropModalProps {
  imageSrc: string
  onScanFull: (fullImage: string) => void
  onCrop: (cropped: string) => void
  onCancel: () => void
}

function ABCropModal({ imageSrc, onScanFull, onCrop, onCancel }: CropModalProps) {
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
      message.warning('Lütfen bir bölge seçin veya Otomatik Tara butonuna basın.')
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
          <SelectOutlined style={{ color: '#13c2c2' }} /> Adli İstatistik Görselini Tara veya Bölge Seç
        </span>
      }
      width="92vw"
      style={{ top: 20, maxWidth: 1420 }}
      styles={{ body: { padding: 0, background: 'var(--bg-base)' } }}
      footer={
        <div style={{ display: 'flex', flexWrap: 'wrap', justifyContent: 'space-between', gap: 8, padding: '8px 0' }}>
          <Button
            onClick={onCancel}
            icon={<CloseOutlined />}
            style={{
              background: 'var(--border-subtle)',
              border: '1px solid var(--border-color)',
              color: 'var(--text-primary)',
            }}
          >
            İptal
          </Button>
          <div style={{ display: 'flex', gap: 10, alignItems: 'center', flexWrap: 'wrap' }}>
            <span style={{ color: 'var(--text-tertiary)', fontSize: 12 }}>
              {rect && rect.w > 10
                ? `${Math.round(rect.w)} × ${Math.round(rect.h)} px seçildi`
                : 'İsterseniz fareyle sadece alt tabloyu seçebilir veya doğrudan Otomatik Tara diyebilirsiniz'}
            </span>
            <Button
              type="primary"
              icon={<ThunderboltOutlined />}
              onClick={() => onScanFull(imageSrc)}
              style={{
                background: 'linear-gradient(135deg, #13c2c2, #1668dc)',
                border: 'none',
              }}
            >
              Üst Tabloyu Atla ve Tamamını Otomatik Tara
            </Button>
            <Button
              type="primary"
              icon={<ScanOutlined />}
              onClick={handleCrop}
              disabled={!rect || rect.w < 10}
              style={{
                background: rect && rect.w > 10 ? 'linear-gradient(135deg,#1668dc,#722ed1)' : undefined,
                border: 'none',
              }}
            >
              Seçili Bölgeyi Tara
            </Button>
          </div>
        </div>
      }
      onCancel={onCancel}
      maskStyle={{ background: 'rgba(0,0,0,0.85)' }}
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
        <span>
          <strong>Üst Tabloyu Atla ve Tamamını Otomatik Tara</strong> butonu en üstteki adres/personel/bekleyen tablosunu otomatik atlar; dilerseniz fareyle <strong>Haftalık İncelenen Materyal Sayısı</strong> başlığından aşağısını da seçip tarayabilirsiniz.
        </span>
      </div>
      <div
        style={{
          display: 'flex',
          justifyContent: 'center',
          alignItems: 'center',
          maxHeight: '75vh',
          overflow: 'hidden',
          background: '#010409',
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
            alt="Adli İstatistik Ekranı"
            style={{ display: 'block', maxWidth: '100%', maxHeight: '75vh' }}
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

export default function ABStatOCRScanner({ visible, onScanComplete }: ABStatOCRScannerProps) {
  const [scanning, setScanning] = useState(false)
  const [progress, setProgress] = useState(0)
  const [progressMsg, setProgressMsg] = useState('')
  const [previewSrc, setPreviewSrc] = useState<string | null>(null)
  const [scanResult, setScanResult] = useState<ParsedABStatOCR | null>(null)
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

  // Ctrl+V ile ekran görüntüsü yapıştırma desteği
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
              setFullSrc(ev.target?.result as string)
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

  const runOCR = useCallback(async (imgDataUrl: string) => {
    setScanning(true)
    setProgress(0)
    setProgressMsg('Görsel hazırlanıyor...')
    setError(null)
    setScanResult(null)

    try {
      const parsed = await scanAdliIstatistikImage(imgDataUrl, (pct, msg) => {
        setProgress(pct)
        setProgressMsg(msg)
      })
      if (parsed.detectedRowCount < 2) {
        setError('Görselde Adli İstatistik veri kutuları algılanamadı. Lütfen mavi başlıklar ve altındaki beyaz kutuları kapsayan daha net bir ekran görüntüsü yükleyin.')
      }
      setScanResult(parsed)
      setPreviewSrc(parsed.annotatedPreviewUrl || imgDataUrl)
    } catch (err: any) {
      console.error('[AB Stat OCR Hatası]', err)
      setError(err?.message || 'OCR tarama sırasında hata oluştu.')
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
          setProgressMsg('PDF sayfası işleniyor...')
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
          setProgressMsg('TIF görseli dönüştürülüyor...')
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
      if (err?.name === 'NotAllowedError') {
        message.warning('Ekran alıntısı izni verilmedi.')
      } else {
        message.error('HTTPS gereklidir. Alternatif: Win+Shift+S → Ctrl+V ile yapıştırın.', 6)
      }
    }
  }, [])

  const handleCropDone = useCallback(
    (cropped: string) => {
      setCropOpen(false)
      setFullSrc(null)
      setPreviewSrc(cropped)
      runOCR(cropped)
    },
    [runOCR]
  )

  const handleScanFullDone = useCallback(
    (fullImg: string) => {
      setCropOpen(false)
      setFullSrc(null)
      setPreviewSrc(fullImg)
      runOCR(fullImg)
    },
    [runOCR]
  )

  // Kullanıcının önizleme içinden okunamayan veya düzeltmek istediği bir hücreyi güncellemesine izin ver
  const handleCellEdit = (cellKey: string, val: number | null) => {
    if (!scanResult) return
    const nextCells = scanResult.cells.map((c) => (c.key === cellKey ? { ...c, value: val } : c))
    const getV = (k: string) => nextCells.find((c) => c.key === k)?.value ?? 0

    const hardDisk = getV('r1_hard_disk')
    const laptop = getV('r2_laptop')
    const foto = getV('r1_foto')
    const kamera = getV('r2_kamera')
    const cdDvd = getV('r2_cddvd')
    const kartKopya = getV('r2_kart_kopya')
    const diger = getV('r2_diger')
    const imajMobil = getV('r3_imaj_mobil')
    const imajHdd = getV('r3_imaj_hdd')

    setScanResult({
      ...scanResult,
      cells: nextCells,
      biten_pc_hdd: hardDisk + laptop,
      biten_cep_telefonu: getV('r1_cep_tel'),
      biten_mobil_hafiza: getV('r1_hafiza'),
      biten_sim_kart: getV('r1_sim'),
      biten_flash_disk: getV('r2_flash'),
      detay_fotograf: foto + kamera,
      detay_cd_dvd: cdDvd,
      detay_mp3_diger: kartKopya + diger,
      imaji_alinan: imajMobil + imajHdd,
      yeni_gelen_kontrol_adet: getV('r4_yeni_adet'),
      gb_hard_disk: getV('r1_hard_disk_gb'),
      gb_cep_telefonu_tablet_pc: getV('r1_cep_tel_gb'),
      gb_hafiza_karti: getV('r1_hafiza_gb'),
      gb_sim_kart: getV('r1_sim_gb'),
      gb_fotograf_makinasi: getV('r1_foto_gb'),
      gb_kamera: getV('r2_kamera_gb'),
      gb_cd_dvd: getV('r2_cddvd_gb'),
      gb_flash_bellek: getV('r2_flash_gb'),
      gb_kart_kopyalama_aparati: getV('r2_kart_kopya_gb'),
      gb_laptop: getV('r2_laptop_gb'),
      gb_diger: getV('r2_diger_gb'),
      imaj_mobil_adet: imajMobil,
      imaj_mobil_gb: getV('r3_imaj_mobil_gb'),
      imaj_hdd_diger_adet: imajHdd,
      imaj_hdd_diger_gb: getV('r3_imaj_hdd_gb'),
      yeni_gelen_gb: getV('r4_yeni_gb'),
      readSuccessCount: nextCells.filter((c) => c.value !== null).length,
    })
  }

  const handleReset = useCallback(() => {
    setPreviewSrc(null)
    setScanResult(null)
    setProgress(0)
    setProgressMsg('')
    setError(null)
  }, [])

  const handleApply = useCallback(() => {
    if (!scanResult) return
    onScanComplete(scanResult)
    message.success('OCR verileri haftalık istatistik formuna aktarıldı!')
  }, [scanResult, onScanComplete])

  if (!visible) return null

  return (
    <>
      <div
        className="ocr-scanner-panel"
        style={{
          marginBottom: 14,
          borderColor: 'rgba(19, 194, 194, 0.35)',
        }}
      >
        <div className="ocr-scanner-header">
          <div className="ocr-scanner-title">
            <ScanOutlined className="ocr-scanner-icon" style={{ color: '#13c2c2' }} />
            <span>ADLİ İSTATİSTİK OCR TARAMA</span>
          </div>
          <span className="ocr-scanner-subtitle">
            Ekran görüntüsünü yükleyin veya <b>Win+Shift+S → Ctrl+V</b> ile yapıştırın (Üst tablo otomatik atlanır)
          </span>
        </div>

        {!previewSrc && !scanning && (
          <div className="ocr-upload-actions">
            <Upload accept="image/*,.pdf,.tif,.tiff,.bmp" showUploadList={false} beforeUpload={handleFile} maxCount={1}>
              <Button className="ocr-upload-btn" icon={<UploadOutlined />} size="middle">
                Dosya Yükle (Resim / PDF)
              </Button>
            </Upload>
            <Button className="ocr-capture-btn" icon={<ScissorOutlined />} size="middle" onClick={handleCapture}>
              Ekran Alıntısı Al
            </Button>
          </div>
        )}

        {previewSrc && (
          <div className="ocr-preview-container">
            <div className="ocr-preview-header">
              <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                <SelectOutlined style={{ marginRight: 4, color: '#13c2c2' }} />
                Algılanan Kutular (Yeşil: Okundu • Sarı: Kontrol Edilebilir)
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
                maxHeight: 220,
                display: 'flex',
                justifyContent: 'center',
                background: '#010409',
                padding: 6,
                borderRadius: 6,
                border: '1px solid var(--border-color)',
              }}
            >
              <img
                src={previewSrc}
                alt="OCR Önizleme"
                style={{ maxWidth: '100%', maxHeight: 205, objectFit: 'contain' }}
              />
            </div>
          </div>
        )}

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

        {error && (
          <div className="ocr-error-section">
            <WarningFilled style={{ color: '#f5222d', marginRight: 8 }} />
            <span>{error}</span>
            <Button type="link" size="small" onClick={handleReset} style={{ marginLeft: 8 }}>
              Tekrar Dene
            </Button>
          </div>
        )}

        {scanResult && !scanning && (
          <div className="ocr-results-section">
            <div className="ocr-results-header" style={{ display: 'flex', justifyContent: 'space-between', flexWrap: 'wrap', gap: 6 }}>
              <div>
                <CheckCircleFilled style={{ color: '#52c41a', marginRight: 6 }} />
                <span style={{ color: '#52c41a', fontWeight: 600, fontSize: 12 }}>
                  Taranan Kutular ({scanResult.readSuccessCount}/{scanResult.totalExpectedCount})
                </span>
              </div>
              <div style={{ display: 'flex', gap: 6, flexWrap: 'wrap' }}>
                {scanResult.skippedUpperTable && (
                  <Tag color="cyan" style={{ margin: 0, fontSize: 11 }}>
                    Üst Tablo Atlandı
                  </Tag>
                )}
                <Tag color="geekblue" style={{ margin: 0, fontSize: 11 }}>
                  İncelenen Toplam:{' '}
                  {scanResult.biten_pc_hdd +
                    scanResult.biten_cep_telefonu +
                    scanResult.biten_mobil_hafiza +
                    scanResult.biten_sim_kart +
                    scanResult.biten_flash_disk +
                    scanResult.detay_fotograf +
                    scanResult.detay_cd_dvd +
                    scanResult.detay_mp3_diger}{' '}
                  Adet
                </Tag>
                <Tag color="purple" style={{ margin: 0, fontSize: 11 }}>
                  İmajı Alınan: {scanResult.imaji_alinan} Adet
                </Tag>
                <Tag color="gold" style={{ margin: 0, fontSize: 11 }}>
                  Yeni Gelen (Kontrol): {scanResult.yeni_gelen_kontrol_adet} Adet ({scanResult.yeni_gelen_gb} GB)
                </Tag>
              </div>
            </div>

            {/* Düzenlenebilir 28 Kutu Önizleme Izgarası */}
            <div
              style={{
                display: 'grid',
                gridTemplateColumns: 'repeat(auto-fill, minmax(150px, 1fr))',
                gap: 6,
                marginTop: 8,
              }}
            >
              {scanResult.cells.map((cell) => {
                const ok = cell.value !== null
                return (
                  <div
                    key={cell.key}
                    style={{
                      padding: '4px 7px',
                      borderRadius: 6,
                      border: `1px solid ${ok ? 'rgba(82, 196, 26, 0.35)' : 'rgba(250, 173, 20, 0.65)'}`,
                      background: ok ? 'rgba(82, 196, 26, 0.05)' : 'rgba(250, 173, 20, 0.1)',
                      display: 'flex',
                      flexDirection: 'column',
                      gap: 3,
                    }}
                  >
                    <Tooltip title={cell.label}>
                      <span
                        style={{
                          fontSize: 10.5,
                          color: 'var(--text-secondary)',
                          whiteSpace: 'nowrap',
                          overflow: 'hidden',
                          textOverflow: 'ellipsis',
                        }}
                      >
                        {ok ? (
                          <CheckCircleFilled style={{ color: '#52c41a', marginRight: 4, fontSize: 10 }} />
                        ) : (
                          <WarningFilled style={{ color: '#faad14', marginRight: 4, fontSize: 10 }} />
                        )}
                        {cell.label}
                      </span>
                    </Tooltip>
                    <InputNumber
                      size="small"
                      min={0}
                      step={cell.isGb ? 0.1 : 1}
                      value={cell.value}
                      placeholder="?"
                      onChange={(v) => handleCellEdit(cell.key, v === null ? null : Number(v))}
                      style={{ width: '100%' }}
                    />
                  </div>
                )
              })}
            </div>

            <div className="ocr-results-actions" style={{ marginTop: 10 }}>
              <Button
                type="primary"
                icon={<CheckCircleFilled />}
                onClick={handleApply}
                className="ocr-apply-btn"
                style={{ background: '#13c2c2', borderColor: '#13c2c2' }}
              >
                Okunanları Forma Uygula
              </Button>
              <Button icon={<ReloadOutlined />} onClick={handleReset} className="ocr-retry-btn">
                Yeniden Tara
              </Button>
            </div>
          </div>
        )}
      </div>

      {cropOpen && fullSrc && (
        <ABCropModal
          imageSrc={fullSrc}
          onScanFull={handleScanFullDone}
          onCrop={handleCropDone}
          onCancel={() => {
            setCropOpen(false)
            setFullSrc(null)
          }}
        />
      )}
    </>
  )
}
