import { useCallback, useEffect, useMemo, useRef, useState } from 'react'
import {
  listVisualTemplateLayers,
  toVisualTemplateReference,
  userTemplateReference,
  MAX_VISUAL_TEMPLATE_REFS,
  type LayeredVisualTemplate,
  type VisualTemplateReference,
  type VisualTemplateLayer,
} from '@genoffice/pipelines/slides/draft-layout'
import type { UserSlideTemplate } from '@genoffice/pipelines/slides/user-template-contract'
import { loadLayeredTemplatePreview } from '@genoffice/pipelines/slides/visual-preview-library'
import { useI18n } from '../i18n/locale'
import {
  creationCopy,
  templateLayerCopy,
  templateAttachmentCopy,
  templateRatio,
  visualTemplateName,
} from '../creation-copy'
import type { VisualTemplatePick } from '../ai/deck-creation'
import { useModalDialog } from './modal-dialog'
import { UserTemplateLibrary, userTemplateCopy } from './UserTemplateLibrary'

const LAYERS: VisualTemplateLayer[] = ['base', 'style', 'design']
type LibraryTab = VisualTemplateLayer | 'user'

interface PickerRequest {
  mode: 'composer' | 'agent'
  initialReferences: VisualTemplateReference[]
}
/** Host-owned UI request. An AI preview tool may await the exact same picker
 * as a manual composer attachment action; neither can write a slide. */
export function useVisualTemplatePicker() {
  const [request, setRequest] = useState<PickerRequest | null>(null)
  const pending = useRef<((result: VisualTemplatePick, clear?: boolean) => void) | null>(null)
  const open = useCallback((references: VisualTemplateReference[]) => {
    if (!pending.current)
      setRequest({ mode: 'composer', initialReferences: structuredClone(references) })
  }, [])
  const requestFromAgent = useCallback(
    (references: VisualTemplateReference[], signal?: AbortSignal): Promise<VisualTemplatePick> => {
      if (signal?.aborted) return Promise.resolve({ confirmed: false })
      pending.current?.({ confirmed: false })
      return new Promise((resolve) => {
        const abort = () => finish({ confirmed: false })
        const finish = (result: VisualTemplatePick, clear = true) => {
          if (pending.current !== finish) return
          pending.current = null
          signal?.removeEventListener('abort', abort)
          if (clear) setRequest(null)
          resolve(result)
        }
        pending.current = finish
        setRequest({ mode: 'agent', initialReferences: structuredClone(references) })
        signal?.addEventListener('abort', abort, { once: true })
        if (signal?.aborted) abort()
      })
    },
    [],
  )
  const confirm = useCallback((references: VisualTemplateReference[]) => {
    if (pending.current) {
      pending.current({ confirmed: true, references: structuredClone(references) })
      return true
    }
    setRequest(null)
    return false
  }, [])
  const cancel = useCallback(() => {
    if (pending.current) pending.current({ confirmed: false })
    else setRequest(null)
  }, [])
  useEffect(() => () => pending.current?.({ confirmed: false }, false), [])
  return { request, open, requestFromAgent, confirm, cancel }
}

function SourcePreview({
  id,
  alt,
  className = '',
}: {
  id?: string
  alt: string
  className?: string
}) {
  const { lang } = useI18n()
  const c = creationCopy(lang)
  const [preview, setPreview] = useState<{ id?: string; url?: string; done: boolean }>({
    done: false,
  })
  useEffect(() => {
    let current = true
    if (!id) {
      setPreview({ id, done: true })
      return
    }
    void loadLayeredTemplatePreview(id).then(
      (url) => {
        if (current) setPreview({ id, url, done: true })
      },
      () => {
        if (current) setPreview({ id, done: true })
      },
    )
    return () => {
      current = false
    }
  }, [id])
  const ready = preview.id === id && preview.done
  return (
    <div className={`ppt-template-preview ${className}`}>
      {ready && preview.url ? (
        <img src={preview.url} alt={alt} loading="lazy" draggable={false} />
      ) : (
        <span>{ready ? c.unavailable : c.loading}</span>
      )}
    </div>
  )
}

export function VisualTemplateLibrary({
  initialReferences,
  mode = 'composer',
  onConfirm,
  onClose,
}: {
  initialReferences: VisualTemplateReference[]
  mode?: 'composer' | 'agent'
  onConfirm: (references: VisualTemplateReference[]) => void
  onClose: () => void
}) {
  const { lang } = useI18n()
  const c = creationCopy(lang),
    copy = templateLayerCopy(lang),
    pick = templateAttachmentCopy(lang)
  const localCopy = userTemplateCopy(lang)
  const supportsUserTemplates = typeof window.slidesApi?.listUserTemplates === 'function'
  const tabs: LibraryTab[] = supportsUserTemplates ? [...LAYERS, 'user'] : LAYERS
  const { titleId, dialogProps } = useModalDialog(onClose)
  const [library, setLibrary] = useState<Record<
    VisualTemplateLayer,
    LayeredVisualTemplate[]
  > | null>(null)
  const [loadError, setLoadError] = useState(false)
  const [userTemplates, setUserTemplates] = useState<UserSlideTemplate[]>([])
  const [userLoadError, setUserLoadError] = useState('')
  const [selectedIds, setSelectedIds] = useState(() => [
    ...new Set(initialReferences.map((r) => r.id)),
  ])
  const [tab, setTab] = useState<LibraryTab>(() =>
    supportsUserTemplates && initialReferences.some((r) => r.kind === 'user') ? 'user' : 'base',
  )
  const layer = tab === 'user' ? 'base' : tab
  const [activeId, setActiveId] = useState<string | null>(
    initialReferences.find((r) => r.kind === 'user')?.id ??
      initialReferences.find((r) => r.layer === 'base')?.id ??
      null,
  )
  const [activePage, setActivePage] = useState<string | null>(null)
  const [search, setSearch] = useState('')
  const [category, setCategory] = useState('all')
  const gridScroll = useRef<HTMLDivElement>(null)
  const detailScroll = useRef<HTMLDivElement>(null)
  useEffect(() => {
    let current = true
    const local = supportsUserTemplates
      ? window.slidesApi.listUserTemplates().catch((error: unknown) => {
          if (current) setUserLoadError(error instanceof Error ? error.message : String(error))
          return []
        })
      : Promise.resolve([])
    void Promise.all([listVisualTemplateLayers(), local]).then(
      ([x, users]) => {
        if (current) {
          setLibrary(x)
          setUserTemplates(users)
          const all = new Set([...x.base, ...x.style, ...x.design, ...users].map((t) => t.id))
          setSelectedIds((ids) =>
            ids.filter((id) => all.has(id)).slice(0, MAX_VISUAL_TEMPLATE_REFS),
          )
        }
      },
      () => {
        if (current) setLoadError(true)
      },
    )
    return () => {
      current = false
    }
  }, [supportsUserTemplates])
  const all = useMemo(
    () => [
      ...(library ? [...library.base, ...library.style, ...library.design] : []),
      ...userTemplates.map(userTemplateReference),
    ],
    [library, userTemplates],
  )
  const selected = selectedIds.flatMap((id) => {
    const item = all.find((t) => t.id === id)
    return item ? [item] : []
  })
  const selectedIn = (k: VisualTemplateLayer) => selected.filter((t) => t.layer === k)
  const nameOf = (t: LayeredVisualTemplate) =>
    visualTemplateName(t.id, lang, lang.startsWith('zh') ? (t.nameZh ?? t.name) : t.name)
  const chosen =
    library?.[layer].find((t) => t.id === activeId) ??
    selectedIn(layer).find((item) => item.kind !== 'user')
  const items = useMemo(() => {
    const query = search.normalize('NFKC').trim().toLowerCase()
    return (library?.[layer] ?? []).filter(
      (t) =>
        (layer !== 'design' || category === 'all' || t.category === category) &&
        (!query ||
          [
            t.name,
            t.nameZh,
            t.exampleTitle,
            t.id,
            t.description,
            visualTemplateName(t.id, lang, t.name),
          ]
            .join(' ')
            .toLowerCase()
            .includes(query)),
    )
  }, [library, layer, search, category, lang])
  const page =
    chosen?.pages.find((p) => p.id === activePage) ??
    chosen?.pages.find((p) => p.id === chosen.coverPageId) ??
    chosen?.pages[0]
  const resetScroll = () => {
    if (gridScroll.current) gridScroll.current.scrollTop = 0
    if (detailScroll.current) detailScroll.current.scrollTop = 0
  }
  const switchLayer = (next: LibraryTab) => {
    setTab(next)
    setActiveId(
      next === 'user'
        ? (selected.find((item) => item.kind === 'user')?.id ?? null)
        : (selectedIn(next).find((item) => item.kind !== 'user')?.id ?? null),
    )
    setActivePage(null)
    setSearch('')
    setCategory('all')
    resetScroll()
  }
  const remove = (id: string) => setSelectedIds((ids) => ids.filter((x) => x !== id))
  const chooseUserTemplate = (id: string) =>
    setSelectedIds((ids) =>
      [id, ...ids.filter((item) => !item.startsWith('user:'))].slice(0, MAX_VISUAL_TEMPLATE_REFS),
    )
  const changeUserTemplate = (template: UserSlideTemplate | null, id: string) => {
    setUserTemplates((items) =>
      template
        ? [...items.filter((t) => t.id !== id), template].sort((a, b) =>
            a.name.localeCompare(b.name),
          )
        : items.filter((t) => t.id !== id),
    )
    if (!template) remove(id)
  }
  const toggle = (item: LayeredVisualTemplate) => {
    setActiveId(item.id)
    setActivePage(null)
    if (detailScroll.current) detailScroll.current.scrollTop = 0
    setSelectedIds((ids) =>
      ids.includes(item.id)
        ? ids.filter((x) => x !== item.id)
        : ids.length < MAX_VISUAL_TEMPLATE_REFS
          ? [...ids, item.id]
          : ids,
    )
  }
  const clearLayer = () => {
    setSelectedIds((ids) => ids.filter((id) => !library?.[layer].some((t) => t.id === id)))
    setActiveId(null)
    setActivePage(null)
  }
  const makePrimary = (item: LayeredVisualTemplate) =>
    setSelectedIds((ids) => {
      if (!ids.includes(item.id)) return ids
      const next = ids.filter((id) => id !== item.id)
      const index = next.findIndex((id) => all.some((t) => t.id === id && t.layer === item.layer))
      next.splice(index < 0 ? next.length : index, 0, item.id)
      return next
    })
  const primary = (item: LayeredVisualTemplate) => selectedIn(item.layer)[0]?.id === item.id
  const categoryName = (key?: string) =>
    key && key in copy.category ? copy.category[key as keyof typeof copy.category] : (key ?? '')
  const clearName =
    layer === 'base' ? c.auto : layer === 'style' ? copy.clearStyle : copy.clearDesign
  const clearHint =
    layer === 'base' ? c.autoDesc : layer === 'style' ? copy.clearStyleHint : copy.clearDesignHint
  const layerHint =
    layer === 'base' ? copy.baseHint : layer === 'style' ? copy.styleHint : copy.designHint
  const chosenSelected = !!chosen && selectedIds.includes(chosen.id)
  const ready = selectedIds.length === selected.length && (!!library || selectedIds.length === 0)
  return (
    <div className="modal-backdrop ppt-creation-backdrop">
      <div
        className="modal ppt-template-library ppt-layered-library ppt-reference-picker"
        {...dialogProps}
      >
        <header className="ppt-creation-header">
          <div>
            <div className="ppt-creation-kicker">{c.library}</div>
            <h2 id={titleId}>{c.libraryHeading}</h2>
            <p>{mode === 'agent' ? pick.pickerHint : pick.manualHint}</p>
          </div>
          <button className="ppt-creation-close" aria-label={c.close} onClick={onClose}>
            ×
          </button>
        </header>
        <nav
          className="ppt-template-layer-tabs"
          role="tablist"
          aria-label={c.library}
          style={{ gridTemplateColumns: 'repeat(' + tabs.length + ', minmax(0, 1fr))' }}
        >
          {tabs.map((k) => (
            <button
              key={k}
              role="tab"
              id={`${titleId}-${k}`}
              aria-controls={`${titleId}-panel`}
              aria-selected={tab === k}
              tabIndex={tab === k ? 0 : -1}
              className={tab === k ? 'active' : ''}
              onClick={() => switchLayer(k)}
              onKeyDown={(event) => {
                const i = tabs.indexOf(k),
                  n =
                    event.key === 'Home'
                      ? 0
                      : event.key === 'End'
                        ? tabs.length - 1
                        : event.key === 'ArrowRight'
                          ? (i + 1) % tabs.length
                          : event.key === 'ArrowLeft'
                            ? (i + tabs.length - 1) % tabs.length
                            : -1
                if (n >= 0) {
                  event.preventDefault()
                  switchLayer(tabs[n]!)
                  document.getElementById(`${titleId}-${tabs[n]}`)?.focus()
                }
              }}
            >
              <span>{k === 'user' ? localCopy.tab : copy[k]}</span>
              <small>{k === 'user' ? userTemplates.length : (library?.[k].length ?? '…')}</small>
              {k === 'user'
                ? selected.some((item) => item.kind === 'user') && <i>✓</i>
                : selectedIn(k).filter((item) => item.kind !== 'user').length > 0 && (
                    <i>{selectedIn(k).filter((item) => item.kind !== 'user').length} ✓</i>
                  )}
            </button>
          ))}
        </nav>
        {tab !== 'user' && (
          <div className="ppt-template-layer-note">
            <strong>{layerHint}</strong>
            <span>{pick.hint}</span>
          </div>
        )}
        <div
          className="ppt-template-library-body"
          role="tabpanel"
          id={`${titleId}-panel`}
          aria-labelledby={`${titleId}-${tab}`}
        >
          {tab === 'user' ? (
            <UserTemplateLibrary
              templates={userTemplates}
              activeId={activeId}
              selectedIds={selectedIds}
              loadError={userLoadError}
              onActivate={setActiveId}
              onChoose={chooseUserTemplate}
              onChange={changeUserTemplate}
            />
          ) : (
            <>
              <div className="ppt-template-grid-area" ref={gridScroll}>
                <div className="ppt-template-search">
                  <input
                    aria-label={copy.search}
                    value={search}
                    onChange={(e) => {
                      setSearch(e.target.value)
                      if (gridScroll.current) gridScroll.current.scrollTop = 0
                    }}
                    placeholder={copy.search}
                  />
                  {layer === 'design' && (
                    <div className="ppt-template-category-list">
                      {['all', ...Object.keys(copy.category)].map((k) => (
                        <button
                          key={k}
                          className={category === k ? 'active' : ''}
                          aria-pressed={category === k}
                          onClick={() => {
                            setCategory(k)
                            if (gridScroll.current) gridScroll.current.scrollTop = 0
                          }}
                        >
                          {k === 'all' ? copy.all : categoryName(k)}
                        </button>
                      ))}
                    </div>
                  )}
                </div>
                <div className="ppt-template-grid">
                  <button
                    className={`ppt-template-card ppt-template-auto${selectedIn(layer).length === 0 ? ' selected' : ''}`}
                    aria-pressed={selectedIn(layer).length === 0}
                    onClick={clearLayer}
                  >
                    <div className="ppt-template-auto-symbol">
                      <span />
                      <span />
                      <span />
                      <span />
                    </div>
                    <div className="ppt-template-card-caption">
                      <strong>{clearName}</strong>
                      <small>{clearHint}</small>
                    </div>
                    {selectedIn(layer).length === 0 && (
                      <span className="ppt-template-check" aria-hidden>
                        ✓
                      </span>
                    )}
                  </button>
                  {items.map((item) => {
                    const chosen = selectedIds.includes(item.id)
                    const name = nameOf(item)
                    return (
                      <button
                        key={item.id}
                        className={`ppt-template-card${chosen ? ' selected' : ''}`}
                        aria-pressed={chosen}
                        data-template-id={item.id}
                        onClick={() => toggle(item)}
                      >
                        <SourcePreview id={item.coverPageId} alt={name} />
                        <div className="ppt-template-card-caption">
                          <strong>{name}</strong>
                          <small>
                            {item.kind === 'builtin'
                              ? copy.builtin
                              : layer === 'design'
                                ? categoryName(item.category)
                                : layer === 'style'
                                  ? copy.style
                                  : item.kind === 'deck'
                                    ? c.brand
                                    : copy.official}{' '}
                            · {item.pageCount} {c.pages} · {templateRatio(item.canvas)}
                          </small>
                        </div>
                        {chosen && (
                          <>
                            <span className="ppt-template-check" aria-hidden>
                              ✓
                            </span>
                            {primary(item) && (
                              <span className="ppt-template-primary-tag">{pick.primary}</span>
                            )}
                          </>
                        )}
                      </button>
                    )
                  })}
                </div>
                {!library && (
                  <p className="ppt-creation-note">{loadError ? c.unavailable : c.loading}</p>
                )}
              </div>
              <div className="ppt-template-detail" ref={detailScroll}>
                <div className="ppt-template-detail-heading">
                  <strong>{chosen ? nameOf(chosen) : clearName}</strong>
                  <span className="ppt-creation-pill">
                    {chosen ? templateRatio(chosen.canvas) : c.chosen}
                  </span>
                </div>
                {chosen ? (
                  <>
                    <SourcePreview
                      id={page?.id}
                      alt={page?.name ?? chosen.name}
                      className="ppt-template-detail-preview"
                    />
                    {(layer === 'style' || layer === 'design') && chosen.exampleTitle && (
                      <p className="ppt-creation-note">
                        {copy.example} · PPT Master Examples · {chosen.exampleTitle}
                      </p>
                    )}
                    <div className="ppt-template-detail-selection">
                      {chosenSelected ? (
                        <>
                          <span className="ppt-creation-pill">
                            {primary(chosen) ? pick.primary : pick.supplement}
                          </span>
                          {!primary(chosen) && (
                            <button onClick={() => makePrimary(chosen)}>{pick.makePrimary}</button>
                          )}
                          <button onClick={() => remove(chosen.id)}>{pick.remove}</button>
                        </>
                      ) : (
                        <button onClick={() => toggle(chosen)}>{pick.add}</button>
                      )}
                    </div>
                    <div className="ppt-template-preview-label">
                      {c.allPages} · {chosen.pageCount}
                    </div>
                    <div className="ppt-template-page-strip">
                      {chosen.pages.map((p) => (
                        <button
                          key={p.id}
                          aria-label={p.name}
                          aria-pressed={page?.id === p.id}
                          className={`ppt-template-page${page?.id === p.id ? ' selected' : ''}`}
                          onClick={() => setActivePage(p.id)}
                        >
                          <SourcePreview id={p.id} alt={p.name} />
                        </button>
                      ))}
                    </div>
                    {chosen.theme && (
                      <div className="ppt-template-palette">
                        <div>
                          <span>{copy.palette}</span>
                          <div className="ppt-template-swatches">
                            {[
                              chosen.theme.background,
                              chosen.theme.foreground,
                              ...chosen.theme.palette,
                            ]
                              .slice(0, 9)
                              .map((color, i) => (
                                <i key={i} title={color} style={{ background: color }} />
                              ))}
                          </div>
                        </div>
                        <small>
                          {copy.font} · {chosen.theme.titleFont} / {chosen.theme.bodyFont}
                        </small>
                      </div>
                    )}
                    {chosen.kind === 'deck' && <p className="ppt-creation-note">{c.brandNote}</p>}
                    {(layer === 'style' || layer === 'design') && (
                      <p className="ppt-creation-note">{copy.exampleNote}</p>
                    )}
                    {chosen.fit === 'contain-on-16:9' && layer !== 'style' && (
                      <p className="ppt-creation-note">{c.fitted}</p>
                    )}
                  </>
                ) : (
                  <p className="ppt-template-auto-description">{clearHint}</p>
                )}
                <p className="ppt-creation-note">{copy.compose}</p>
              </div>
            </>
          )}
        </div>
        <footer className="ppt-creation-footer ppt-reference-picker-footer">
          <div className="ppt-picker-selected">
            <strong>
              {pick.selected} {selectedIds.length}
            </strong>
            <div className="ppt-template-selection-summary">
              {selected.map((item) => (
                <span key={item.id} className="ppt-picker-selection-chip">
                  <button
                    title={nameOf(item)}
                    onClick={() => {
                      switchLayer(item.kind === 'user' ? 'user' : item.layer)
                      setActiveId(item.id)
                    }}
                  >
                    {item.kind === 'user' ? localCopy.tab : copy[item.layer]} · {nameOf(item)}
                  </button>
                  <button
                    aria-label={pick.remove + ' ' + nameOf(item)}
                    onClick={() => remove(item.id)}
                  >
                    ×
                  </button>
                </span>
              ))}
            </div>
            {selectedIds.length >= MAX_VISUAL_TEMPLATE_REFS && <small>{pick.limit}</small>}
          </div>
          <div className="modal-actions">
            <button onClick={onClose}>{mode === 'agent' ? c.cancel : c.close}</button>
            {mode === 'agent' && selectedIds.length > 0 && (
              <button onClick={() => onConfirm([])}>{pick.skip}</button>
            )}
            <button
              className="primary"
              disabled={!ready}
              onClick={() => onConfirm(selected.map(toVisualTemplateReference))}
            >
              {mode === 'agent'
                ? selectedIds.length
                  ? pick.confirm
                  : pick.skip
                : selectedIds.length
                  ? pick.add
                  : pick.done}
              {selectedIds.length > 0 ? ' · ' + selectedIds.length : ''}
            </button>
          </div>
        </footer>
      </div>
    </div>
  )
}
