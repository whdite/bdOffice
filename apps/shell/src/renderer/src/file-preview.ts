import { fileCapabilityLabel } from '@genoffice/file-parse/file-types'
import type { FilePreviewApi, FilePreviewPayload } from '../../shared/file-preview-api'
import './file-preview.css'
declare global {
  interface Window {
    filePreview: FilePreviewApi
  }
}
const api = window.filePreview
const decoder = new URLSearchParams(location.search).get('decode') === '1'
function imageFrom(mime: string, base64: string) {
  return new Promise<HTMLImageElement>((resolve, reject) => {
    const img = new Image()
    img.onload = () => resolve(img)
    img.onerror = () => reject(new Error('The image could not be decoded.'))
    img.src = `data:${mime};base64,${base64}`
  })
}
async function decode() {
  try {
    const input = await api.decodeInput()
    if (!input) throw new Error('No image conversion job.')
    const img = await imageFrom(input.mime, input.base64)
    if (
      !img.naturalWidth ||
      !img.naturalHeight ||
      img.naturalWidth * img.naturalHeight > 100_000_000
    )
      throw new Error('Image is too large to decode.')
    let scale = Math.min(1, input.maxDimension / Math.max(img.naturalWidth, img.naturalHeight))
    const canvas = document.createElement('canvas')
    let base64 = ''
    for (let attempt = 0; attempt < 12; attempt++) {
      canvas.width = Math.max(1, Math.round(img.naturalWidth * scale))
      canvas.height = Math.max(1, Math.round(img.naturalHeight * scale))
      const ctx = canvas.getContext('2d')
      if (!ctx) throw new Error('Rasterizer unavailable.')
      ctx.drawImage(img, 0, 0, canvas.width, canvas.height)
      base64 = canvas.toDataURL('image/png').split(',')[1]!
      if (base64.length <= Math.floor((input.maxBytes * 4) / 3)) break
      scale *= 0.75
    }
    if (!base64 || base64.length > Math.floor((input.maxBytes * 4) / 3))
      throw new Error('Image cannot fit the visual observation budget.')
    await api.decodeResult({ base64, width: canvas.width, height: canvas.height })
  } catch (e) {
    await api.decodeResult({ error: e instanceof Error ? e.message : String(e) })
  }
}
function el<K extends keyof HTMLElementTagNameMap>(
  tag: K,
  className = '',
  text?: string,
): HTMLElementTagNameMap[K] {
  const node = document.createElement(tag)
  if (className) node.className = className
  if (text !== undefined) node.textContent = text
  return node
}
const sizeText = (n: number) =>
  n >= 1024 * 1024
    ? `${(n / 1024 / 1024).toFixed(2)} MB`
    : n >= 1024
      ? `${(n / 1024).toFixed(1)} KB`
      : `${n} B`
async function start() {
  const state = await api.init()
  const zh = state.zh
  document.documentElement.lang = zh ? 'zh-CN' : 'en'
  const t = (cn: string, en: string) => (zh ? cn : en)
  const root = document.getElementById('preview')!
  let index = state.index,
    zoom = 1,
    rotation = 0,
    generation = 0,
    payload: FilePreviewPayload | undefined,
    naturalW = 0,
    naturalH = 0,
    photo: HTMLImageElement | undefined,
    canvas: HTMLDivElement | undefined
  const header = el('header', 'preview-head'),
    heading = el('div', 'heading'),
    title = el('h1'),
    subtitle = el('div', 'subline')
  heading.append(title, subtitle)
  const capabilities = el('div', 'capability-label')
  header.append(heading, capabilities)
  const toolbar = el('div', 'toolbar'),
    stage = el('section', 'stage'),
    footer = el('footer', 'preview-foot'),
    counter = el('span', 'counter'),
    status = el('span', 'status')
  function button(label: string, action: () => void) {
    const b = el('button', 'control', label)
    b.type = 'button'
    b.addEventListener('click', action)
    toolbar.append(b)
    return b
  }
  const prev = button(t('← 上一张', '← Previous'), () => void move(-1))
  const next = button(t('下一张 →', 'Next →'), () => void move(1))
  toolbar.append(el('span', 'divider'))
  const minus = button('−', () => changeZoom(zoom / 1.25))
  const zoomLabel = el('span', 'zoom-label', '100%')
  toolbar.append(zoomLabel)
  const plus = button('+', () => changeZoom(zoom * 1.25))
  const fit = button(t('适应窗口', 'Fit'), () => changeZoom(1))
  const rotate = button(t('↻ 旋转', '↻ Rotate'), () => {
    rotation = (rotation + 90) % 360
    layout()
  })
  toolbar.append(el('span', 'spacer'))
  button(t('所在文件夹', 'Show in folder'), () => void api.reveal(index))
  footer.append(counter, status)
  root.append(header, toolbar, stage, footer)
  const imageControls = [minus, plus, fit, rotate]
  function controls() {
    const image = payload?.kind === 'image'
    for (const b of imageControls) b.disabled = !image
    prev.disabled = index <= 0
    next.disabled = index >= state.entries.length - 1
    zoomLabel.textContent = Math.round(zoom * 100) + '%'
    counter.textContent =
      state.entries.length > 1
        ? `${index + 1} / ${state.entries.length}${state.omitted ? '+' : ''}`
        : t('仅预览，不修改原文件', 'Read-only preview')
  }
  function layout() {
    controls()
    if (!canvas || !photo || !naturalW || !naturalH) return
    const swapped = rotation % 180 !== 0
    const w = swapped ? naturalH : naturalW,
      h = swapped ? naturalW : naturalH
    const scale = Math.min((stage.clientWidth - 28) / w, (stage.clientHeight - 28) / h, 1) * zoom
    const actual = Math.max(0.01, scale)
    canvas.style.width = `${w * actual}px`
    canvas.style.height = `${h * actual}px`
    photo.style.width = `${naturalW * actual}px`
    photo.style.height = `${naturalH * actual}px`
    photo.style.transform = `translate(-50%, -50%) rotate(${rotation}deg)`
  }
  function changeZoom(value: number) {
    zoom = Math.max(0.25, Math.min(8, value))
    layout()
  }
  function info(p: FilePreviewPayload) {
    const box = el('div', 'info-card')
    box.append(
      el('div', 'file-type', p.entry.name.split('.').pop()?.toUpperCase() || 'FILE'),
      el('h2', '', t('文件信息', 'File information')),
      el('p', '', p.entry.name),
    )
    const list = el('dl', 'info-list')
    for (const [key, value] of [
      [t('位置', 'Location'), p.entry.path],
      [t('大小', 'Size'), sizeText(p.entry.sizeBytes)],
      [t('修改时间', 'Modified'), new Date(p.entry.mtimeMs).toLocaleString()],
      [t('能力', 'Capabilities'), fileCapabilityLabel(p.entry.capabilities, zh)],
    ]) {
      list.append(el('dt', '', key), el('dd', '', value))
    }
    box.append(list)
    if (p.kind === 'metadata' && p.reason)
      box.append(
        el(
          'p',
          'info-note',
          p.entry.capabilities.preview === 'metadata'
            ? t(
                '该格式暂不支持内容解析，可查看文件信息和所在位置。',
                'Content preview is unavailable; file information and location are available.',
              )
            : p.reason,
        ),
      )
    stage.replaceChildren(box)
  }
  async function show(at: number) {
    if (at < 0 || at >= state.entries.length) return
    index = at
    const seq = ++generation
    payload = undefined
    photo = undefined
    canvas = undefined
    naturalW = naturalH = 0
    zoom = 1
    rotation = 0
    const entry = state.entries[index]!
    title.textContent = entry.name
    subtitle.textContent = entry.path
    capabilities.textContent = fileCapabilityLabel(entry.capabilities, zh)
    stage.replaceChildren(el('div', 'loading', t('正在读取…', 'Loading…')))
    status.textContent = sizeText(entry.sizeBytes)
    controls()
    try {
      const loaded = await api.load(index)
      if (seq !== generation) return
      payload = loaded
      if (loaded.kind === 'image') {
        photo = await imageFrom(loaded.mime, loaded.base64)
        if (seq !== generation) return
        naturalW = photo.naturalWidth
        naturalH = photo.naturalHeight
        canvas = el('div', 'image-canvas')
        photo.alt = loaded.entry.name
        photo.draggable = false
        canvas.append(photo)
        stage.replaceChildren(canvas)
        status.textContent = `${naturalW} × ${naturalH} · ${sizeText(loaded.entry.sizeBytes)}`
        layout()
      } else if (loaded.kind === 'text') {
        const pre = el('pre', 'text-preview', loaded.text)
        stage.replaceChildren(pre)
        status.textContent = loaded.truncated
          ? t('仅显示文本前 64,000 字符', 'First 64,000 characters')
          : sizeText(loaded.entry.sizeBytes)
      } else info(loaded)
      controls()
    } catch (e) {
      if (seq !== generation) return
      payload = undefined
      info({ entry, kind: 'metadata', reason: e instanceof Error ? e.message : String(e) })
      controls()
    }
  }
  async function move(by: number) {
    await show(index + by)
  }
  window.addEventListener('keydown', (e) => {
    if (e.key === 'ArrowLeft') {
      e.preventDefault()
      void move(-1)
    } else if (e.key === 'ArrowRight') {
      e.preventDefault()
      void move(1)
    } else if (e.key === '+' || e.key === '=') changeZoom(zoom * 1.25)
    else if (e.key === '-') changeZoom(zoom / 1.25)
    else if (e.key === '0') changeZoom(1)
    else if (e.key.toLowerCase() === 'r' && payload?.kind === 'image') {
      rotation = (rotation + 90) % 360
      layout()
    }
  })
  stage.addEventListener(
    'wheel',
    (e) => {
      if (payload?.kind === 'image' && (e.ctrlKey || e.metaKey)) {
        e.preventDefault()
        changeZoom(zoom * (e.deltaY < 0 ? 1.12 : 1 / 1.12))
      }
    },
    { passive: false },
  )
  new ResizeObserver(layout).observe(stage)
  await show(index)
}
if (decoder) void decode()
else
  void start().catch((e) => {
    document.getElementById('preview')!.textContent = e instanceof Error ? e.message : String(e)
  })
