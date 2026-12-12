import { lazy, Suspense, useEffect, useMemo, useRef, useState } from 'react'
import type { UserSlideTemplate } from '@genoffice/pipelines/slides/user-template-contract'
import type { RenderSlide } from '@genoffice/pptx-render'
import { templateRatio } from '../creation-copy'
import { useI18n } from '../i18n/locale'
import { createImageLoader } from '../image-loader'
import { collectSlideImageUrls } from '../slide-image-urls'

const SlideThumb = lazy(() =>
  import('../SlideThumb').then((module) => ({ default: module.SlideThumb })),
)
export function userTemplateCopy(lang: string) {
  if (lang === 'zh-TW')
    return {
      tab: '我的範本',
      import: '匯入範本',
      importing: '正在匯入…',
      search: '搜尋我的範本…',
      empty: '匯入 .pptx 或 .potx 以重用原有母片和版式。',
      noMatches: '沒有符合的範本。',
      loading: '正在載入預覽…',
      unavailable: '無法預覽',
      use: '使用此範本',
      selected: '已選用',
      rename: '重新命名',
      name: '範本名稱',
      save: '儲存名稱',
      remove: '從我的範本移除',
      cancel: '取消',
      layout: '版式',
      fixed: '固定元素',
      slots: '內容區域',
      title: '標題',
      subtitle: '副標題',
      body: '正文',
      text: '文字',
      image: '圖片',
      chart: '圖表',
      table: '表格',
    }
  if (lang.startsWith('zh'))
    return {
      tab: '我的模板',
      import: '导入模板',
      importing: '正在导入…',
      search: '搜索我的模板…',
      empty: '导入 .pptx 或 .potx 以复用原有母版和版式。',
      noMatches: '没有匹配的模板。',
      loading: '正在加载预览…',
      unavailable: '无法预览',
      use: '使用此模板',
      selected: '已选用',
      rename: '重命名',
      name: '模板名称',
      save: '保存名称',
      remove: '从我的模板移除',
      cancel: '取消',
      layout: '版式',
      fixed: '固定元素',
      slots: '内容区',
      title: '标题',
      subtitle: '副标题',
      body: '正文',
      text: '文字',
      image: '图片',
      chart: '图表',
      table: '表格',
    }
  return {
    tab: 'My templates',
    import: 'Import template',
    importing: 'Importing…',
    search: 'Search my templates…',
    empty: 'Import a .pptx or .potx to reuse its slide master and layouts.',
    noMatches: 'No matching templates.',
    loading: 'Loading preview…',
    unavailable: 'Preview unavailable',
    use: 'Use template',
    selected: 'Selected',
    rename: 'Rename',
    name: 'Template name',
    save: 'Save name',
    remove: 'Remove from My templates',
    cancel: 'Cancel',
    layout: 'Layouts',
    fixed: 'Fixed elements',
    slots: 'Content slots',
    title: 'Title',
    subtitle: 'Subtitle',
    body: 'Body',
    text: 'Text',
    image: 'Image',
    chart: 'Chart',
    table: 'Table',
  }
}

function TemplatePreview({
  id,
  layoutId,
  width,
  maxHeight,
}: {
  id: string
  layoutId: string
  width: number
  maxHeight: number
}) {
  const { lang } = useI18n()
  const copy = userTemplateCopy(lang)
  const container = useRef<HTMLDivElement>(null)
  const [visible, setVisible] = useState(false)
  const [slide, setSlide] = useState<RenderSlide | null>()
  const [images, setImages] = useState(new Map<string, HTMLImageElement>())
  useEffect(() => {
    if (typeof IntersectionObserver === 'undefined' || !container.current) {
      setVisible(true)
      return
    }
    const observer = new IntersectionObserver(
      ([entry]) => {
        if (entry?.isIntersecting) {
          setVisible(true)
          observer.disconnect()
        }
      },
      { rootMargin: '100px' },
    )
    observer.observe(container.current)
    return () => observer.disconnect()
  }, [])
  useEffect(() => {
    if (!visible) return
    let live = true
    setSlide(undefined)
    setImages(new Map())
    const loader = createImageLoader((entries) => {
      if (live) setImages((prev) => new Map([...prev, ...entries]))
    })
    void window.slidesApi.userTemplatePreview(id, layoutId).then(
      (page) => {
        if (!live) return
        setSlide(page)
        if (page) loader.load(collectSlideImageUrls([page]))
      },
      () => {
        if (live) setSlide(null)
      },
    )
    return () => {
      live = false
      loader.dispose()
    }
  }, [id, layoutId, visible])
  return (
    <div
      className="ppt-template-preview ppt-user-template-preview"
      ref={container}
      style={{ height: maxHeight }}
    >
      <Suspense fallback={<span>{copy.loading}</span>}>
        {slide ? (
          <SlideThumb
            slide={slide}
            images={images}
            width={Math.min(width, (maxHeight * slide.widthPx) / slide.heightPx)}
          />
        ) : (
          <span>{slide === null ? copy.unavailable : copy.loading}</span>
        )}
      </Suspense>
    </div>
  )
}

export function UserTemplateLibrary({
  templates,
  activeId,
  selectedIds,
  loadError,
  onActivate,
  onChoose,
  onChange,
}: {
  templates: UserSlideTemplate[]
  activeId: string | null
  selectedIds: readonly string[]
  loadError: string
  onActivate: (id: string) => void
  onChoose: (id: string) => void
  onChange: (template: UserSlideTemplate | null, id: string) => void
}) {
  const { lang } = useI18n()
  const copy = userTemplateCopy(lang)
  const [query, setQuery] = useState('')
  const [layoutId, setLayoutId] = useState('')
  const [rename, setRename] = useState('')
  const [renaming, setRenaming] = useState(false)
  const [busy, setBusy] = useState<'import' | 'rename' | 'remove' | null>(null)
  const [error, setError] = useState('')
  const matches = useMemo(() => {
    const term = query.normalize('NFKC').toLocaleLowerCase().trim()
    return templates.filter((t) => t.name.normalize('NFKC').toLocaleLowerCase().includes(term))
  }, [templates, query])
  const active = matches.find((t) => t.id === activeId) ?? matches[0]
  const layout =
    active?.layouts.find((l) => l.id === layoutId) ??
    active?.layouts.find((l) => l.role === 'cover') ??
    active?.layouts[0]
  const run = async (action: NonNullable<typeof busy>, operation: () => Promise<void>) => {
    if (busy) return
    setBusy(action)
    setError('')
    try {
      await operation()
    } catch (problem) {
      setError(problem instanceof Error ? problem.message : String(problem))
    } finally {
      setBusy(null)
    }
  }
  return (
    <>
      <div className="ppt-template-grid-area">
        <div className="ppt-template-search ppt-user-template-actions">
          <input
            aria-label={copy.search}
            placeholder={copy.search}
            value={query}
            onChange={(event) => setQuery(event.target.value)}
          />
          <button
            type="button"
            disabled={!!busy}
            onClick={() =>
              void run('import', async () => {
                const result = await window.slidesApi.importUserTemplate()
                if (result.error) throw new Error(result.error)
                if (!result.template) return
                onChange(result.template, result.template.id)
                onActivate(result.template.id)
                onChoose(result.template.id)
                setQuery('')
                setLayoutId('')
                setRenaming(false)
              })
            }
          >
            {busy === 'import' ? copy.importing : copy.import}
          </button>
        </div>
        {(error || loadError) && (
          <p className="ppt-creation-note" role="alert">
            {error || loadError}
          </p>
        )}
        {matches.length === 0 && (
          <p className="ppt-creation-note">{query ? copy.noMatches : copy.empty}</p>
        )}
        <div className="ppt-template-grid">
          {matches.map((template) => {
            const cover = template.layouts.find((l) => l.role === 'cover') ?? template.layouts[0]
            const selected = selectedIds.includes(template.id)
            return (
              <button
                type="button"
                key={template.id}
                className={'ppt-template-card' + (active?.id === template.id ? ' selected' : '')}
                aria-pressed={active?.id === template.id}
                data-template-id={template.id}
                onClick={() => {
                  onActivate(template.id)
                  setLayoutId('')
                  setRenaming(false)
                }}
              >
                {cover && (
                  <TemplatePreview
                    id={template.id}
                    layoutId={cover.id}
                    width={175}
                    maxHeight={92}
                  />
                )}
                <div className="ppt-template-card-caption">
                  <strong>{template.name}</strong>
                  <small>
                    {template.format.toUpperCase()} · {templateRatio(template.canvas)} ·{' '}
                    {template.layouts.length} {copy.layout}
                  </small>
                </div>
                {selected && (
                  <span className="ppt-template-check" aria-hidden>
                    ✓
                  </span>
                )}
              </button>
            )
          })}
        </div>
      </div>
      <div className="ppt-template-detail">
        {active && layout && (
          <>
            <div className="ppt-template-detail-heading">
              <strong>{active.name}</strong>
              <span className="ppt-creation-pill">{templateRatio(active.canvas)}</span>
            </div>
            <TemplatePreview id={active.id} layoutId={layout.id} width={366} maxHeight={218} />
            <label className="ppt-user-template-layout">
              <span>{copy.layout}</span>
              <select value={layout.id} onChange={(event) => setLayoutId(event.target.value)}>
                {active.layouts.map((l) => (
                  <option key={l.id} value={l.id}>
                    {l.name}
                  </option>
                ))}
              </select>
            </label>
            <p className="ppt-creation-note">
              {layout.fixedElements} {copy.fixed} · {layout.slots.length} {copy.slots}
            </p>
            <div className="ppt-user-template-slots">
              {layout.slots.map((s) => (
                <span key={s.id} className="ppt-creation-pill">
                  {copy[s.role ?? s.kind]}
                </span>
              ))}
            </div>
            <div className="ppt-template-detail-selection ppt-user-template-actions">
              <button
                type="button"
                disabled={!!busy || selectedIds[0] === active.id}
                onClick={() => onChoose(active.id)}
              >
                {selectedIds[0] === active.id ? copy.selected : copy.use}
              </button>
              <button
                type="button"
                disabled={!!busy}
                onClick={() => {
                  setRename(active.name)
                  setRenaming(true)
                }}
              >
                {copy.rename}
              </button>
              <button
                type="button"
                disabled={!!busy}
                onClick={() =>
                  void run('remove', async () => {
                    const result = await window.slidesApi.removeUserTemplate(active.id)
                    if (!result.ok) throw new Error(result.error ?? copy.unavailable)
                    onChange(null, active.id)
                    setRenaming(false)
                  })
                }
              >
                {copy.remove}
              </button>
            </div>
            {renaming && (
              <form
                className="ppt-user-template-actions"
                onSubmit={(event) => {
                  event.preventDefault()
                  void run('rename', async () => {
                    const result = await window.slidesApi.renameUserTemplate(active.id, rename)
                    if (!result.template) throw new Error(result.error ?? copy.unavailable)
                    onChange(result.template, active.id)
                    setRenaming(false)
                  })
                }}
              >
                <input
                  aria-label={copy.name}
                  maxLength={100}
                  value={rename}
                  onChange={(event) => setRename(event.target.value)}
                  required
                />
                <button type="submit" disabled={!!busy || !rename.trim()}>
                  {copy.save}
                </button>
                <button type="button" onClick={() => setRenaming(false)}>
                  {copy.cancel}
                </button>
              </form>
            )}
          </>
        )}
      </div>
    </>
  )
}
