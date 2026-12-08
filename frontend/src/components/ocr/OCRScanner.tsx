/**
 * OCRScanner — Sıfırdan Yazılmış OCR Tarama Bileşeni (v3)
 *
 * Strateji:
 *   1) Mavi kanal filtresi  → EBYS No + Belge Tarihi  (mavi yazılar)
 *   2) Siyah kanal filtresi → Savcılık + Soruşturma No + Sevk Tarihi
 *   3) Her biri ayrı Tesseract geçişi, sonuçlar birleştirilir
 *
 * Filigran sorunu çözümü:
 *   Mavi filtre: score = 2B - R - G > 8  (gri filigran → score≈0 → elenir)
 *   Siyah filtre: luminance < 160         (açık gri filigran → elenir)
 */

import React, { useState, useRef, useCallback, useEffect } from 'react'
import { Button, Progress, Upload, message, Spin, Modal } from 'antd'
import {
  ScanOutlined, UploadOutlined,
  CheckCircleFilled, WarningFilled, ReloadOutlined,
  ScissorOutlined, CloseOutlined, SelectOutlined
} from '@ant-design/icons'
import Tesseract from 'tesseract.js'
import * as pdfjsLib from 'pdfjs-dist'
import UTIF from 'utif'
import { parseAdliEvrak, parseDigerBirimEvrak, ParsedEvrakData } from './ocrParser'

pdfjsLib.GlobalWorkerOptions.workerSrc = new URL(
  'pdfjs-dist/build/pdf.worker.min.mjs',
  import.meta.url
).toString()

export type OCRMode = 'adli' | 'diger'

interface OCRScannerProps {
  onScanComplete: (data: ParsedEvrakData) => void
  visible: boolean
  /** 'adli' = Gelen Adli Evrak (varsayılan), 'diger' = Gelen Diğer Birim */
  mode?: OCRMode
}

interface CropRect { x: number; y: number; w: number; h: number }

/* ═══════════════════════════════════════════════════════════
   GÖRÜNTÜ İŞLEME — PRO OCR TEKNİĞİ (Bozulma Önleyici)
═══════════════════════════════════════════════════════════ */

/**
 * Görüntüyü Tesseract için en uygun hale getirir.
 * Bloklaşmayı (bozulmayı) önlemek için sert siyah/beyaz yerine
 * yumuşak kontrast artırımı (grayscale stretching) kullanır.
 */
function preprocessProOCR(src: HTMLImageElement): string {
  const scale = 2
  const c = document.createElement('canvas')
  c.width = src.naturalWidth * scale
  c.height = src.naturalHeight * scale
  const ctx = c.getContext('2d')!
  
  // 1. Ölçeklendirirken yumuşatmayı AÇIK tut (Anti-aliasing) - Bozulmayı önler
  ctx.imageSmoothingEnabled = true
  ctx.imageSmoothingQuality = 'high'
  ctx.drawImage(src, 0, 0, c.width, c.height)

  // 2. Akıllı Renk Filtresi
  const id = ctx.getImageData(0, 0, c.width, c.height)
  const d = id.data
  for (let i = 0; i < d.length; i += 4) {
    const r = d[i], g = d[i + 1]
    
    // Pro Taktik: Mavi metinlerde (EBYS) Mavi kanal yüksektir ama Kırmızı ve Yeşil düşüktür.
    // Filigranda (arkaplan yazısı) ise tüm kanallar (R,G,B) yüksektir (açık gri/yeşil).
    // Min(R, G) alarak, mavi yazıları otomatik olarak koyulaştırırız.
    let val = Math.min(r, g)

    if (val > 210) {
      // 210'dan parlak olan her şey (filigran ve kağıt rengi) bembeyaz yapılır
      val = 255
    } else {
      // Yazı olan kısımları (siyah ve mavi) daha da koyulaştır (val - 80).
      // Sert 0 yapmadan kontrastı artırıyoruz ki OCR mavi harfleri çok net okusun.
      val = Math.max(0, val - 80)
    }

    d[i] = d[i + 1] = d[i + 2] = val
  }
  ctx.putImageData(id, 0, 0)
  return c.toDataURL('image/png')
}

/** Görüntünün üst N oranını kırpar */
function cropTop(dataUrl: string, ratio: number): Promise<string> {
  return new Promise((res, rej) => {
    const img = new Image()
    img.onload = () => {
      const c = document.createElement('canvas')
      c.width = img.width; c.height = Math.round(img.height * ratio)
      const ctx = c.getContext('2d')!
      ctx.drawImage(img, 0, 0)
      res(c.toDataURL('image/png'))
    }
    img.onerror = rej
    img.src = dataUrl
  })
}

/** Görüntü data URL'ini HTMLImageElement'e yükler */
function loadImage(src: string): Promise<HTMLImageElement> {
  return new Promise((res, rej) => {
    const img = new Image()
    img.onload = () => res(img)
    img.onerror = rej
    img.src = src
  })
}

/** Tesseract worker oluşturup OCR çalıştırır, sonra kapatır */
async function runTesseract(
  imageDataUrl: string,
  params: Record<string, string>,
  onProgress: (p: number) => void
): Promise<string> {
  const worker = await Tesseract.createWorker('tur', 1, {
    workerPath: '/tesseract/worker.min.js',
    corePath: '/tesseract/tesseract-core.wasm.js',
    langPath: '/tesseract',
    logger: (m: any) => {
      if (m.status === 'recognizing text') onProgress(m.progress || 0)
    },
  })
  await worker.setParameters(params as any)
  const { data } = await worker.recognize(imageDataUrl)
  await worker.terminate()
  return data.text
}

/* ═══════════════════════════════════════════════════════════
   BÖLGE SEÇİM MODALI
═══════════════════════════════════════════════════════════ */
interface CropModalProps {
  imageSrc: string
  onCrop: (cropped: string) => void
  onCancel: () => void
}

function CropModal({ imageSrc, onCrop, onCancel }: CropModalProps) {
  const overlayRef = useRef<HTMLDivElement>(null)
  const imgRef     = useRef<HTMLImageElement | null>(null)
  const selBoxRef  = useRef<HTMLDivElement>(null)
  const [isDragging, setIsDragging] = useState(false)
  const [start, setStart]   = useState<{ x: number; y: number } | null>(null)
  const [rect,  setRect]    = useState<CropRect | null>(null)
  const rectRef = useRef<CropRect | null>(null)

  const getPos = (e: React.MouseEvent<HTMLDivElement>) => {
    const b = overlayRef.current!.getBoundingClientRect()
    return { x: e.clientX - b.left, y: e.clientY - b.top }
  }

  const onMouseDown = (e: React.MouseEvent<HTMLDivElement>) => {
    e.preventDefault(); setStart(getPos(e)); setRect(null); setIsDragging(true)
    if (selBoxRef.current) selBoxRef.current.style.display = 'none'
  }

  const onMouseMove = (e: React.MouseEvent<HTMLDivElement>) => {
    if (!isDragging || !start) return
    const p = getPos(e)
    const r: CropRect = {
      x: Math.min(start.x, p.x), y: Math.min(start.y, p.y),
      w: Math.abs(p.x - start.x), h: Math.abs(p.y - start.y),
    }
    setRect(r); rectRef.current = r
    if (selBoxRef.current) {
      Object.assign(selBoxRef.current.style, {
        display: 'block', left: r.x + 'px', top: r.y + 'px',
        width: r.w + 'px', height: r.h + 'px',
      })
    }
  }

  const onMouseUp = () => setIsDragging(false)

  const handleCrop = useCallback(() => {
    const r = rectRef.current
    if (!r || r.w < 10 || r.h < 10) { message.warning('Lütfen bir bölge seçin.'); return }
    const overlay = overlayRef.current!
    const bounds  = overlay.getBoundingClientRect()
    const img     = imgRef.current!
    const sx = r.x * (img.naturalWidth  / bounds.width)
    const sy = r.y * (img.naturalHeight / bounds.height)
    const sw = r.w * (img.naturalWidth  / bounds.width)
    const sh = r.h * (img.naturalHeight / bounds.height)
    const c = document.createElement('canvas')
    c.width = sw; c.height = sh
    c.getContext('2d')!.drawImage(img, sx, sy, sw, sh, 0, 0, sw, sh)
    onCrop(c.toDataURL('image/png'))
  }, [onCrop])

  return (
    <Modal
      open
      title={<span style={{ color: 'var(--text-primary)', display: 'flex', alignItems: 'center', gap: 8 }}>
        <SelectOutlined style={{ color: '#722ed1' }} /> Taranacak Bölgeyi Seçin
      </span>}
      width="90vw"
      style={{ top: 20, maxWidth: 1400 }}
      styles={{ body: { padding: 0, background: 'var(--bg-base)' } }}
      footer={
        <div style={{ display: 'flex', justifyContent: 'space-between', padding: '8px 0' }}>
          <Button onClick={onCancel} icon={<CloseOutlined />}
            style={{ background: 'var(--border-subtle)', border: '1px solid var(--border-color)', color: 'var(--text-primary)' }}>
            İptal
          </Button>
          <div style={{ display: 'flex', gap: 10, alignItems: 'center' }}>
            <span style={{ color: 'var(--text-tertiary)', fontSize: 12 }}>
              {rect && rect.w > 10
                ? `${Math.round(rect.w)} × ${Math.round(rect.h)} px seçildi`
                : 'Mouse ile bölge çizin'}
            </span>
            <Button
              type="primary" icon={<ScanOutlined />} onClick={handleCrop}
              disabled={!rect || rect.w < 10}
              style={{ background: rect && rect.w > 10 ? 'linear-gradient(135deg,#1668dc,#722ed1)' : undefined, border: 'none' }}>
              Seçili Bölgeyi Tara
            </Button>
          </div>
        </div>
      }
      onCancel={onCancel}
      maskStyle={{ background: 'rgba(0,0,0,0.85)' }}
    >
      <div style={{ background: 'rgba(22,104,220,0.1)', borderBottom: '1px solid rgba(22,104,220,0.2)', padding: '8px 16px', fontSize: 12, color: 'var(--text-secondary)', display: 'flex', alignItems: 'center', gap: 8 }}>
        <ScissorOutlined style={{ color: '#4096ff' }} />
        Evrak üzerinde taramak istediğiniz bölgeyi mouse ile çizin, ardından <strong style={{ color: 'var(--text-primary)', marginLeft: 4 }}>Seçili Bölgeyi Tara</strong> butonuna basın.
      </div>
      <div style={{ display: 'flex', justifyContent: 'center', alignItems: 'center', maxHeight: '75vh', overflow: 'hidden', background: '#010409' }}>
        <div
          ref={overlayRef}
          onMouseDown={onMouseDown} onMouseMove={onMouseMove} onMouseUp={onMouseUp}
          style={{ position: 'relative', cursor: 'crosshair', userSelect: 'none', lineHeight: 0, display: 'inline-block' }}
        >
          <img
            ref={imgRef} src={imageSrc} alt="Belge"
            style={{ display: 'block', maxWidth: '100%', maxHeight: '75vh' }}
            draggable={false}
          />
          <div ref={selBoxRef} style={{
            position: 'absolute', display: 'none',
            border: '2px solid #4096ff', background: 'rgba(64,150,255,0.12)',
            boxShadow: '0 0 0 1px rgba(64,150,255,0.4)',
            pointerEvents: 'none', borderRadius: 2,
          }} />
          {rect && rect.w > 10 && (
            <div style={{
              position: 'absolute', top: rect.y + rect.h + 6, left: rect.x,
              background: '#1668dc', color: '#fff', fontSize: 10,
              padding: '2px 6px', borderRadius: 4, pointerEvents: 'none',
              fontFamily: 'monospace', whiteSpace: 'nowrap',
            }}>
              {Math.round(rect.w)} × {Math.round(rect.h)}
            </div>
          )}
        </div>
      </div>
    </Modal>
  )
}

/* ═══════════════════════════════════════════════════════════
   ANA OCR SCANNER BİLEŞENİ
═══════════════════════════════════════════════════════════ */
export default function OCRScanner({ onScanComplete, visible, mode = 'adli' }: OCRScannerProps) {
  const isDiger = mode === 'diger'
  const parseFn = isDiger ? parseDigerBirimEvrak : parseAdliEvrak
  const [scanning,    setScanning]    = useState(false)
  const [progress,    setProgress]    = useState(0)
  const [progressMsg, setProgressMsg] = useState('')
  const [previewSrc,  setPreviewSrc]  = useState<string | null>(null)
  const [processedPreview, setProcessedPreview] = useState<string | null>(null)
  const [scanResult,  setScanResult]  = useState<ParsedEvrakData | null>(null)
  const [error,       setError]       = useState<string | null>(null)
  const [pdfDirect,   setPdfDirect]   = useState<ParsedEvrakData | null>(null)
  const [fullSrc,     setFullSrc]     = useState<string | null>(null)
  const [cropOpen,    setCropOpen]    = useState(false)

  // Modal kapatılınca sıfırla
  useEffect(() => {
    if (!visible) {
      setPreviewSrc(null); setScanResult(null); setError(null)
      setScanning(false); setProgress(0); setProgressMsg('')
      setFullSrc(null); setCropOpen(false); setPdfDirect(null)
      setProcessedPreview(null)
    }
  }, [visible])

  // Ctrl+V yapıştırma desteği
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
            reader.onload = ev => {
              setFullSrc(ev.target?.result as string)
              setCropOpen(true)
            }
            reader.readAsDataURL(blob)
            e.preventDefault(); break
          }
        }
      }
    }
    window.addEventListener('paste', handler)
    return () => window.removeEventListener('paste', handler)
  }, [visible, cropOpen, scanning])

  /* ─── Ana OCR İşlemi ─────────────────────────────────── */
  const runOCR = useCallback(async (rawDataUrl: string) => {
    setScanning(true); setProgress(0); setProgressMsg('Görüntü yükleniyor...')
    setError(null); setScanResult(null)

    try {
      // 1. Görüntüyü yükle
      setProgress(5); setProgressMsg('Pro OCR filtresi uygulanıyor...')
      const img = await loadImage(rawDataUrl)

      // 2. Yeni nesil pürüzsüz filtre uygula
      const processedDataUrl = preprocessProOCR(img)
      setProcessedPreview(processedDataUrl) // Önizleme için doğrudan bu görüntüyü kullanıyoruz

      // 3. Üst kısmı kırp (EBYS/Tarih satırları için)
      setProgress(15); setProgressMsg('Bölgeler hazırlanıyor...')
      const topDataUrl = await cropTop(processedDataUrl, 0.30)

      // 4. PASS-1: Üst bölge → EBYS No + Belge Tarihi
      setProgress(20); setProgressMsg('PASS-1: EBYS / Tarih taranıyor...')
      const textTop = await runTesseract(
        topDataUrl,
        {
          tessedit_pageseg_mode: '6',
          tessedit_ocr_engine_mode: '1',
          tessedit_char_whitelist:
            'EBYSebys0123456789.:/-ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz ğüşıöçĞÜŞİÖÇ',
        },
        p => setProgress(Math.round(20 + p * 30))
      )

      // 5. PASS-2: Tam belge → Savcılık, Soruşturma No, Sevk Tarihi
      setProgress(55); setProgressMsg('PASS-2: Tam belge taranıyor...')
      const textFull = await runTesseract(
        processedDataUrl,
        {
          tessedit_pageseg_mode: '3',
          tessedit_ocr_engine_mode: '1',
        },
        p => setProgress(Math.round(55 + p * 35))
      )

      // 6. Sonuçları ayrıştır
      setProgress(95); setProgressMsg('Alanlar çıkarılıyor...')
      const pTop  = parseFn(textTop)
      const pFull = parseFn(textFull)

      let parsed: ParsedEvrakData = isDiger
        ? {
            // Diğer birim: Sayı satırı (EBYS + sağdaki tarih) üst bölgede satır yapısı korunduğu için önce oradan
            ebysNo:       pTop.ebysNo       || pFull.ebysNo,
            belgeTarihi:  null,
            savcilik:     pFull.savcilik    || pTop.savcilik,
            sorusturmaNo: pFull.sorusturmaNo || pTop.sorusturmaNo,
            sevkTarihi:   pTop.sevkTarihi   || pFull.sevkTarihi,
            rawText:
              '═══ ÜST BÖLGE ═══\n' + textTop +
              '\n═══ TAM BELGE ═══\n' + textFull,
          }
        : {
            ebysNo:       pTop.ebysNo      || pFull.ebysNo,
            belgeTarihi:  pTop.belgeTarihi || pFull.belgeTarihi,
            savcilik:     pFull.savcilik,
            sorusturmaNo: pFull.sorusturmaNo,
            sevkTarihi:   pFull.sevkTarihi || pTop.sevkTarihi,
            rawText:
              '═══ ÜST BÖLGE ═══\n' + textTop +
              '\n═══ TAM BELGE ═══\n' + textFull,
          }

      // PDF metin katmanı varsa üstüne yaz
      if (pdfDirect) {
        parsed = {
          ...parsed,
          ebysNo:       pdfDirect.ebysNo       || parsed.ebysNo,
          belgeTarihi:  pdfDirect.belgeTarihi  || parsed.belgeTarihi,
          savcilik:     pdfDirect.savcilik     || parsed.savcilik,
          sevkTarihi:   pdfDirect.sevkTarihi   || parsed.sevkTarihi,
          sorusturmaNo: isDiger
            ? (pdfDirect.sorusturmaNo || parsed.sorusturmaNo)
            : (parsed.sorusturmaNo || pdfDirect.sorusturmaNo),
        }
      }

      setProgress(100); setProgressMsg('Tarama tamamlandı!')
      setScanResult(parsed)

    } catch (err: any) {
      console.error('[OCR Hatası]', err)
      setError(err?.message || 'Bilinmeyen bir hata oluştu.')
      message.error('OCR tarama başarısız.')
    } finally {
      setScanning(false)
    }
  }, [pdfDirect, isDiger, parseFn])

  /* ─── Dosya Yükleme ──────────────────────────────────── */
  const handleFile = useCallback((file: File) => {
    const isPdf  = file.type === 'application/pdf' || file.name.toLowerCase().endsWith('.pdf')
    const isTif  = /\.(tif|tiff)$/i.test(file.name) || file.type === 'image/tiff'
    const isImg  = file.type.startsWith('image/') || /\.(bmp|jpg|jpeg|png)$/i.test(file.name)

    if (!isPdf && !isTif && !isImg) {
      message.error('Desteklenen formatlar: PNG, JPG, BMP, TIF, PDF')
      return false
    }

    if (isPdf) {
      const reader = new FileReader()
      reader.onload = async e => {
        try {
          setScanning(true); setProgressMsg('PDF okunuyor...')
          const buf = e.target?.result as ArrayBuffer
          const pdf = await pdfjsLib.getDocument({ data: new Uint8Array(buf) }).promise
          const page = await pdf.getPage(1)

          // PDF metin katmanından direkt çek
          try {
            const content = await page.getTextContent()
            const raw = content.items.map((it: any) => it.str ?? '').join(' ')
            if (raw.trim().length > 20) {
              const d = parseFn(raw)
              if (d.ebysNo || d.belgeTarihi || d.sevkTarihi) setPdfDirect(d)
            }
          } catch { /* sessiz */ }

          const vp = page.getViewport({ scale: 2.5 })
          const c  = document.createElement('canvas')
          c.width = vp.width; c.height = vp.height
          const ctx = c.getContext('2d')!
          await page.render({ canvasContext: ctx as any, viewport: vp, canvas: c } as any).promise
          setFullSrc(c.toDataURL('image/png'))
          setCropOpen(true)
        } catch (err) {
          message.error('PDF okunamadı.')
          console.error(err)
        } finally { setScanning(false) }
      }
      reader.readAsArrayBuffer(file)

    } else if (isTif) {
      const reader = new FileReader()
      reader.onload = e => {
        try {
          setScanning(true); setProgressMsg('TIF işleniyor...')
          const buf  = e.target?.result as ArrayBuffer
          const ifds = UTIF.decode(buf)
          UTIF.decodeImage(buf, ifds[0])
          const rgba = UTIF.toRGBA8(ifds[0])
          const c = document.createElement('canvas')
          c.width = ifds[0].width; c.height = ifds[0].height
          const id = c.getContext('2d')!.createImageData(c.width, c.height)
          id.data.set(rgba)
          c.getContext('2d')!.putImageData(id, 0, 0)
          setFullSrc(c.toDataURL('image/png'))
          setCropOpen(true)
        } catch (err) {
          message.error('TIF okunamadı.')
        } finally { setScanning(false) }
      }
      reader.readAsArrayBuffer(file)

    } else {
      const reader = new FileReader()
      reader.onload = e => {
        setFullSrc(e.target?.result as string)
        setCropOpen(true)
      }
      reader.readAsDataURL(file)
    }
    return false
  }, [parseFn])

  /* ─── Ekran Yakalama ─────────────────────────────────── */
  const handleCapture = useCallback(async () => {
    try {
      const stream = await (navigator.mediaDevices as any).getDisplayMedia({
        video: { displaySurface: 'monitor' }, preferCurrentTab: false,
      })
      const video = document.createElement('video')
      video.srcObject = stream; video.autoplay = true
      await new Promise<void>(res => { video.onloadedmetadata = () => { video.play(); setTimeout(res, 500) } })
      const c = document.createElement('canvas')
      c.width = video.videoWidth; c.height = video.videoHeight
      c.getContext('2d')!.drawImage(video, 0, 0)
      stream.getTracks().forEach((t: MediaStreamTrack) => t.stop())
      video.srcObject = null
      setFullSrc(c.toDataURL('image/png'))
      setCropOpen(true)
    } catch (err: any) {
      if (err.name === 'NotAllowedError') {
        message.warning('Ekran alıntısı izni verilmedi.')
      } else {
        message.error('HTTPS gereklidir. Alternatif: Win+Shift+S → Ctrl+V ile yapıştırın.', 6)
      }
    }
  }, [])

  const handleCropDone   = useCallback((cropped: string) => {
    setCropOpen(false); setFullSrc(null); setPreviewSrc(cropped); runOCR(cropped)
  }, [runOCR])

  const handleCropCancel = useCallback(() => { setCropOpen(false); setFullSrc(null) }, [])

  const handleApply = useCallback(() => {
    if (scanResult) { onScanComplete(scanResult); message.success('Bilgiler forma uygulandı!') }
  }, [scanResult, onScanComplete])

  const handleReset = useCallback(() => {
    setPreviewSrc(null); setScanResult(null); setProgress(0)
    setProgressMsg(''); setError(null); setPdfDirect(null); setProcessedPreview(null)
  }, [])

  if (!visible) return null

  const foundCount = scanResult
    ? (isDiger
        ? [scanResult.ebysNo, scanResult.sorusturmaNo, scanResult.sevkTarihi, scanResult.savcilik]
        : [scanResult.ebysNo, scanResult.belgeTarihi, scanResult.savcilik,
           scanResult.sorusturmaNo, scanResult.sevkTarihi]
      ).filter(Boolean).length
    : 0
  const totalCount = isDiger ? 4 : 5

  return (
    <>
      <div className="ocr-scanner-panel">
        {/* Başlık */}
        <div className="ocr-scanner-header">
          <div className="ocr-scanner-title">
            <ScanOutlined className="ocr-scanner-icon" />
            <span>OCR TARAMA</span>
          </div>
          <span className="ocr-scanner-subtitle">
            {isDiger ? 'Diğer birim evrakını tarayarak bilgileri otomatik doldurun' : 'Adli evrakı tarayarak bilgileri otomatik doldurun'}
          </span>
        </div>

        {/* Yükleme Butonları */}
        {!previewSrc && !scanning && (
          <div className="ocr-upload-actions">
            <Upload accept="image/*,.pdf,.tif,.tiff,.bmp" showUploadList={false}
              beforeUpload={handleFile} maxCount={1}>
              <Button className="ocr-upload-btn" icon={<UploadOutlined />} size="large">
                Dosya Yükle
              </Button>
            </Upload>
            <Button className="ocr-capture-btn" icon={<ScissorOutlined />}
              size="large" onClick={handleCapture}>
              Ekran Alıntısı
            </Button>
          </div>
        )}

        {/* Önizleme */}
        {previewSrc && (
          <div className="ocr-preview-container">
            <div className="ocr-preview-header">
              <span style={{ color: 'var(--text-secondary)', fontSize: 11 }}>
                <SelectOutlined style={{ marginRight: 4, color: '#722ed1' }} />
                Seçilen Bölge
              </span>
              <Button type="text" size="small" icon={<CloseOutlined />}
                onClick={handleReset} style={{ color: 'var(--text-secondary)' }} />
            </div>
            <div style={{ width: '100%' }}>
              <div className="ocr-preview-image-wrapper" style={{ maxHeight: 250, display: 'flex', justifyContent: 'center', background: '#010409', padding: 8, borderRadius: 6, border: '1px solid var(--border-color)' }}>
                <img src={previewSrc} alt="Seçili Bölge" className="ocr-preview-image" style={{ maxWidth: '100%', maxHeight: '100%', objectFit: 'contain' }} />
              </div>
            </div>
          </div>
        )}

        {/* İlerleme */}
        {scanning && (
          <div className="ocr-progress-section">
            <div className="ocr-progress-label">
              <Spin size="small" />
              <span>{progressMsg}</span>
            </div>
            <Progress
              percent={progress}
              strokeColor={{ '0%': '#1668dc', '50%': '#722ed1', '100%': '#52c41a' }}
              trailColor="var(--bg-overlay)" size="small" showInfo={false}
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

        {/* Sonuçlar */}
        {scanResult && !scanning && (
          <div className="ocr-results-section">
            <div className="ocr-results-header">
              <CheckCircleFilled style={{ color: '#52c41a', marginRight: 6 }} />
              <span style={{ color: '#52c41a', fontWeight: 600, fontSize: 12 }}>
                Taranan Alanlar ({foundCount}/{totalCount})
              </span>
            </div>
            {isDiger ? (
              <div className="ocr-results-grid">
                <OcrField label="EBYS No"          value={scanResult.ebysNo} />
                <OcrField label="Evrak No (Konu)"  value={scanResult.sorusturmaNo} highlight />
                <OcrField label="Tarih"            value={scanResult.sevkTarihi} />
                <OcrField label="Talep Eden Birim" value={scanResult.savcilik} />
              </div>
            ) : (
              <div className="ocr-results-grid">
                <OcrField label="EBYS No"        value={scanResult.ebysNo} />
                <OcrField label="Belge Tarihi"   value={scanResult.belgeTarihi} />
                <OcrField label="Savcılık"       value={scanResult.savcilik} />
                <OcrField label="Soruşturma No"  value={scanResult.sorusturmaNo} highlight />
                <OcrField label="Sevk Tarihi"    value={scanResult.sevkTarihi} />
              </div>
            )}
            <details style={{ marginTop: 8, fontSize: 11, color: 'var(--text-tertiary)' }}>
              <summary style={{
                cursor: 'pointer', userSelect: 'none', padding: '4px 8px',
                background: 'var(--bg-surface)', borderRadius: 4, listStyle: 'none',
                display: 'flex', alignItems: 'center', gap: 6,
              }}>
                <span style={{ color: 'var(--text-secondary)' }}>🔍 Ham OCR Metni (Debug)</span>
              </summary>
              <pre style={{
                background: '#010409', border: '1px solid var(--border-color)', borderRadius: 4,
                padding: 8, margin: '6px 0 0', fontSize: 10, color: 'var(--text-secondary)',
                whiteSpace: 'pre-wrap', wordBreak: 'break-all', maxHeight: 200, overflowY: 'auto',
              }}>
                {scanResult.rawText}
              </pre>
            </details>
            <div className="ocr-results-actions">
              <Button type="primary" icon={<CheckCircleFilled />}
                onClick={handleApply} className="ocr-apply-btn">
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
        <CropModal imageSrc={fullSrc} onCrop={handleCropDone} onCancel={handleCropCancel} />
      )}
    </>
  )
}

/* ─── Sonuç Satırı ──────────────────────────────────────── */
function OcrField({ label, value, highlight }: { label: string; value: string | null; highlight?: boolean }) {
  const found = !!value
  return (
    <div className={`ocr-result-item ${found ? 'found' : 'notfound'} ${highlight ? 'highlight' : ''}`}>
      <div className="ocr-result-label">
        {found
          ? <CheckCircleFilled style={{ color: '#52c41a', fontSize: 10, marginRight: 4 }} />
          : <WarningFilled     style={{ color: '#faad14', fontSize: 10, marginRight: 4 }} />}
        {label}
      </div>
      <div className="ocr-result-value">
        {value || <span style={{ color: 'var(--text-muted)', fontStyle: 'italic' }}>Bulunamadı</span>}
      </div>
    </div>
  )
}
