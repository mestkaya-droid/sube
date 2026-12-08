# PNG -> gecerli cok boyutlu ICO (Windows kisayolu icin)
param(
    [string]$PngPath = "",
    [string]$IcoPath = ""
)

$ErrorActionPreference = "Stop"
Add-Type -AssemblyName System.Drawing

if (-not $PngPath) {
    $kok = (Resolve-Path (Join-Path $PSScriptRoot "..")).Path
    $PngPath = Join-Path $kok "assets\kisayol-simgesi.png"
    $IcoPath = Join-Path $kok "assets\kisayol-simgesi.ico"
}

if (-not (Test-Path $PngPath)) {
    Write-Error "PNG bulunamadi: $PngPath"
}

$bitmap = [System.Drawing.Bitmap]::FromFile((Resolve-Path $PngPath).Path)
$sizes = @(256, 48, 32, 16)
$pngChunks = New-Object System.Collections.Generic.List[byte[]]

foreach ($size in $sizes) {
    $resized = New-Object System.Drawing.Bitmap($bitmap, $size, $size)
    $ms = New-Object System.IO.MemoryStream
    $resized.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    $pngChunks.Add($ms.ToArray())
    $ms.Dispose()
    $resized.Dispose()
}

$bitmap.Dispose()

$msOut = New-Object System.IO.MemoryStream
$writer = New-Object System.IO.BinaryWriter($msOut)
$writer.Write([UInt16]0)
$writer.Write([UInt16]1)
$writer.Write([UInt16]$sizes.Count)

$offset = 6 + (16 * $sizes.Count)
for ($i = 0; $i -lt $sizes.Count; $i++) {
    $size = $sizes[$i]
    $data = $pngChunks[$i]
    $dim = [byte][Math]::Min($size, 255)
    $writer.Write($dim)
    $writer.Write($dim)
    $writer.Write([byte]0)
    $writer.Write([byte]0)
    $writer.Write([UInt16]1)
    $writer.Write([UInt16]32)
    $writer.Write([UInt32]$data.Length)
    $writer.Write([UInt32]$offset)
    $offset += $data.Length
}

foreach ($data in $pngChunks) {
    $writer.Write($data)
}

$writer.Flush()
[System.IO.File]::WriteAllBytes((Resolve-Path -LiteralPath (Split-Path $IcoPath -Parent)).Path + "\" + (Split-Path $IcoPath -Leaf), $msOut.ToArray())
$writer.Close()
$msOut.Close()

$boyut = (Get-Item $IcoPath).Length
Write-Host "ICO olusturuldu: $IcoPath ($boyut bayt)"
