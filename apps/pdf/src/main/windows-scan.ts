import { execFile } from 'node:child_process'
import { join } from 'node:path'
import type { ScanPageResult } from '../shared/ipc'

// Windows supplies the device picker and scan settings. The child receives no
// document paths, shell arguments from the renderer or user-defined scripts.
// Convert the image in memory and return a bounded PNG, never a temp scan file.
export const acquireWiaPage = String.raw`
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
$manager = New-Object -ComObject WIA.DeviceManager
$found = $false
foreach ($device in $manager.DeviceInfos) {
  if ($device.Type -eq 1) { $found = $true; break }
}
if (-not $found) { [Console]::Write('no_device'); exit 0 }
$picker = New-Object -ComObject WIA.CommonDialog
$page = $picker.ShowAcquireImage(1,0,0,'{B96B3CAF-0728-11D3-9D7B-0000F81EF32E}',$true,$true,$false)
if ($null -eq $page) { [Console]::Write('cancelled'); exit 0 }
if ($page.Width -le 0 -or $page.Height -le 0 -or ([long]$page.Width * $page.Height) -gt 50000000) {
  [Console]::Write('too_large'); exit 0
}
Add-Type -AssemblyName System.Drawing
$data = [IO.MemoryStream]::new([byte[]]$page.FileData.BinaryData)
$src = [Drawing.Image]::FromStream($data)
$scale = [Math]::Min(1.0,2400.0 / [Math]::Max($src.Width,$src.Height))
$width = [Math]::Max(1,[int][Math]::Round($src.Width*$scale))
$height = [Math]::Max(1,[int][Math]::Round($src.Height*$scale))
$bitmap = [Drawing.Bitmap]::new($src,$width,$height)
$png = [IO.MemoryStream]::new()
$bitmap.Save($png,[Drawing.Imaging.ImageFormat]::Png)
[Console]::Write([Convert]::ToBase64String($png.ToArray()))
$png.Dispose()
$bitmap.Dispose()
$src.Dispose()
$data.Dispose()
`

export function parseScanOutput(value: string): ScanPageResult {
  const image = value.trim()
  if (image === 'no_device' || image === 'cancelled' || image === 'too_large')
    return { ok: false, reason: image }
  if (image.length > 32 * 1024 * 1024 || !image.startsWith('iVBORw0KGgo'))
    return { ok: false, reason: 'failed' }
  const bytes = Buffer.from(image, 'base64')
  if (
    bytes.length < 45 ||
    bytes.toString('ascii', 12, 16) !== 'IHDR' ||
    bytes.toString('ascii', bytes.length - 8, bytes.length - 4) !== 'IEND'
  )
    return { ok: false, reason: 'failed' }
  const width = bytes.readUInt32BE(16)
  const height = bytes.readUInt32BE(20)
  if (!width || !height || Math.max(width, height) > 2400) return { ok: false, reason: 'too_large' }
  return { ok: true, image, width, height }
}

let scanning = false
export async function scanWindowsPage(signal: AbortSignal): Promise<ScanPageResult> {
  if (process.platform !== 'win32' || !process.env.SystemRoot)
    return { ok: false, reason: 'failed' }
  if (scanning) return { ok: false, reason: 'busy' }
  if (signal.aborted) return { ok: false, reason: 'cancelled' }
  const executable = join(
    process.env.SystemRoot,
    'System32',
    'WindowsPowerShell',
    'v1.0',
    'powershell.exe',
  )
  scanning = true
  try {
    return await new Promise<ScanPageResult>((resolve) => {
      execFile(
        executable,
        ['-NoProfile', '-NonInteractive', '-STA', '-Command', acquireWiaPage],
        {
          windowsHide: true,
          timeout: 300000,
          maxBuffer: 32 * 1024 * 1024,
          signal,
          encoding: 'utf8',
        },
        (error, stdout) => {
          if (signal.aborted) return resolve({ ok: false, reason: 'cancelled' })
          resolve(error ? { ok: false, reason: 'failed' } : parseScanOutput(stdout))
        },
      )
    })
  } finally {
    scanning = false
  }
}
