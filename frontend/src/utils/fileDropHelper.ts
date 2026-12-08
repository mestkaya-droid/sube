export interface DroppedRootStatus {
  rootName: string
  isDirectory: boolean
  pdfFiles: File[]
  docxFiles: File[]
  seenFileNames: string[]
  failedPdfNames: string[]
}

export interface DetailedDropResult {
  allFiles: File[]
  rootStatuses: DroppedRootStatus[]
  /** Windows Explorer'dan sürüklenen ağ yolu ipuçları (UNC yolları) */
  networkHints: string[]
}

export async function getFilesFromDropEvent(e: React.DragEvent<HTMLElement>): Promise<File[]> {
  const files: File[] = []

  // dataTransfer, await sonrası boşalır; her şeyi senkron olarak yakala
  const dt = e.dataTransfer
  const plainFiles = Array.from(dt.files || [])
  const items = dt.items ? Array.from(dt.items) : []

  const entries: Array<{ entry: any; fallbackFile: File | null }> = []
  for (let i = 0; i < items.length; i++) {
    const item = items[i]
    if (item.kind !== 'file') continue
    let entry: any = null
    try {
      entry = item.webkitGetAsEntry ? item.webkitGetAsEntry() : null
    } catch {
      entry = null
    }
    const fallbackFile = item.getAsFile ? item.getAsFile() : (plainFiles[i] || null)
    entries.push({ entry, fallbackFile })
  }

  for (const { entry, fallbackFile } of entries) {
    if (entry) {
      await traverseFileTreeSafe(entry, files, '')
    } else if (fallbackFile) {
      files.push(fallbackFile)
    }
  }

  // Hiçbir şey okunamadıysa düz dosya listesine dön
  if (files.length === 0 && plainFiles.length > 0) {
    files.push(...plainFiles)
  }

  return files
}

/**
 * Sürükle-bırak işleminde bırakılan her bir ana klasörü/dosyayı ayrı ayrı takip eder.
 * Klasör içindeki ilgisiz dosyaların (.png, .html, ~$ kilit dosyaları vb.) hataya düşüp
 * klasör taramasını yarıda kesmesini engeller ve PDF okunamayan klasörleri raporlar.
 */
export async function getDetailedDropResult(e: React.DragEvent<HTMLElement>): Promise<DetailedDropResult> {
  const dt = e.dataTransfer
  const plainFiles = Array.from(dt.files || [])
  const items = dt.items ? Array.from(dt.items) : []

  // ── Ağ yolu ipuçlarını topla ──────────────────────────────────────────────
  // Windows Explorer'da ağ paylaşımından sürüklerken dataTransfer,
  // "text/plain" veya "FileDrop" formatlarında UNC yolunu içerebilir.
  const networkHints: string[] = []
  try {
    // Tüm formatlara bak
    const formats = dt.types ? Array.from(dt.types) : []
    for (const fmt of formats) {
      try {
        const raw = dt.getData(fmt)
        if (!raw) continue
        const lines = raw.split(/[\r\n]+/).map(l => l.trim()).filter(Boolean)
        for (const line of lines) {
          // UNC yolu: \\sunucu\paylasim veya //sunucu/paylasim
          if (/^\\\\[^\\]/.test(line) || /^\/\/[^/]/.test(line)) {
            const normalized = line.replace(/\//g, '\\')
            if (!networkHints.includes(normalized)) networkHints.push(normalized)
          }
        }
      } catch { /* bu formattan veri alınamadı */ }
    }
  } catch { /* sessizce geç */ }

  const rootItems: Array<{ entry: any; fallbackFile: File | null; name: string; isDirectory: boolean }> = []

  for (let i = 0; i < items.length; i++) {
    const item = items[i]
    if (item.kind !== 'file') continue
    let entry: any = null
    try {
      entry = item.webkitGetAsEntry ? item.webkitGetAsEntry() : null
    } catch {
      entry = null
    }
    const fallbackFile = item.getAsFile ? item.getAsFile() : (plainFiles[i] || null)
    const name = entry?.name || fallbackFile?.name || `Klasör_${i + 1}`
    const isDirectory = entry ? !!entry.isDirectory : false
    rootItems.push({ entry, fallbackFile, name, isDirectory })
  }

  // Eğer dt.items boş geldiyse fakat dt.files doluysa
  if (rootItems.length === 0 && plainFiles.length > 0) {
    for (const pf of plainFiles) {
      rootItems.push({ entry: null, fallbackFile: pf, name: pf.name, isDirectory: false })
    }
  }

  const allFiles: File[] = []
  const rootStatuses: DroppedRootStatus[] = []

  // Sırayı korumak ve tarayıcı dosya tanıtıcı (file handle) limitini aşmamak için sırayla tara
  for (const root of rootItems) {
    const status: DroppedRootStatus = {
      rootName: root.name,
      isDirectory: root.isDirectory,
      pdfFiles: [],
      docxFiles: [],
      seenFileNames: [],
      failedPdfNames: [],
    }

    if (root.entry) {
      await traverseReportFolderSafe(root.entry, status, root.name, '')
    } else if (root.fallbackFile) {
      const fName = root.fallbackFile.name || ''
      status.seenFileNames.push(fName)
      const lower = fName.toLowerCase().trim()
      if (lower.endsWith('.pdf') || root.fallbackFile.type === 'application/pdf') {
        ;(root.fallbackFile as any).rootFolderName = root.name
        status.pdfFiles.push(root.fallbackFile)
        allFiles.push(root.fallbackFile)
      } else if ((lower.endsWith('.docx') || lower.endsWith('.udf')) && !fName.startsWith('~$')) {
        ;(root.fallbackFile as any).rootFolderName = root.name
        status.docxFiles.push(root.fallbackFile)
      }
    }

    for (const pf of status.pdfFiles) {
      if (!allFiles.includes(pf)) allFiles.push(pf)
    }

    rootStatuses.push(status)
  }

  return { allFiles, rootStatuses, networkHints }
}

function readFileEntryWithRetry(item: any, retries = 2): Promise<File | null> {
  return new Promise((resolve) => {
    const attempt = (remaining: number) => {
      try {
        item.file(
          (file: File) => resolve(file),
          () => {
            if (remaining > 0) {
              setTimeout(() => attempt(remaining - 1), 60)
            } else {
              resolve(null)
            }
          }
        )
      } catch {
        if (remaining > 0) {
          setTimeout(() => attempt(remaining - 1), 60)
        } else {
          resolve(null)
        }
      }
    }
    attempt(retries)
  })
}

function readAllDirectoryEntries(dirEntry: any): Promise<any[]> {
  return new Promise((resolve) => {
    const allEntries: any[] = []
    let dirReader: any
    try {
      dirReader = dirEntry.createReader()
    } catch {
      resolve(allEntries)
      return
    }

    const readBatch = () => {
      try {
        dirReader.readEntries(
          (entries: any[]) => {
            if (!entries || entries.length === 0) {
              resolve(allEntries)
            } else {
              allEntries.push(...entries)
              readBatch()
            }
          },
          () => {
            // Hata olsa bile o ana kadar okunanları döndür, asla reject etme
            resolve(allEntries)
          }
        )
      } catch {
        resolve(allEntries)
      }
    }

    readBatch()
  })
}

async function traverseReportFolderSafe(
  item: any,
  status: DroppedRootStatus,
  rootFolderName: string,
  relativePath: string
): Promise<void> {
  if (!item) return

  if (item.isFile) {
    const name: string = item.name || ''
    if (!name || name.startsWith('~$') || name === 'Thumbs.db' || name === 'desktop.ini') {
      return
    }
    status.seenFileNames.push(relativePath ? `${relativePath}${name}` : name)
    const lower = name.toLowerCase().trim()
    const isPdf = lower.endsWith('.pdf')
    const isDocxOrUdf = lower.endsWith('.docx') || lower.endsWith('.udf')

    // Sadece rapor olabilecek (.pdf, .docx, .udf) dosyalar için item.file() çağır.
    // Böylece klasördeki uzun isimli ekran görüntüleri veya HTML dosyaları taramayı bozamaz.
    if (!isPdf && !isDocxOrUdf) {
      return
    }

    const file = await readFileEntryWithRetry(item, 2)
    if (file) {
      ;(file as any).rootFolderName = rootFolderName
      ;(file as any).relativePath = relativePath ? `${relativePath}${name}` : name
      if (isPdf) {
        status.pdfFiles.push(file)
      } else if (isDocxOrUdf) {
        status.docxFiles.push(file)
      }
    } else if (isPdf) {
      status.failedPdfNames.push(relativePath ? `${relativePath}${name}` : name)
    }
  } else if (item.isDirectory) {
    const dirName: string = item.name || ''
    // Kaydedilmiş web sayfası klasörlerini (*_files / *_dosyalar) atla
    if (dirName.endsWith('_files') || dirName.endsWith('_dosyalar')) {
      return
    }
    const entries = await readAllDirectoryEntries(item)
    const nextPath = relativePath ? `${relativePath}${dirName}/` : (dirName === rootFolderName ? '' : `${dirName}/`)
    for (const child of entries) {
      await traverseReportFolderSafe(child, status, rootFolderName, nextPath)
    }
  }
}

async function traverseFileTreeSafe(item: any, files: File[], path = ''): Promise<void> {
  if (!item) return
  if (item.isFile) {
    const name: string = item.name || ''
    if (name.startsWith('~$') || name === 'Thumbs.db' || name === 'desktop.ini') return
    const file = await readFileEntryWithRetry(item, 1)
    if (file) {
      ;(file as any).relativePath = path + file.name
      files.push(file)
    }
  } else if (item.isDirectory) {
    const entries = await readAllDirectoryEntries(item)
    for (const child of entries) {
      await traverseFileTreeSafe(child, files, path + item.name + '/')
    }
  }
}
