import { useState, useEffect, useLayoutEffect, useRef } from 'react'
import { createPortal } from 'react-dom'
import { allowsOperation, editorImports } from '@genoffice/agent-core/office-workflows'
import {
  type EditorKind,
  type OfficeMode,
  type OfficeReply,
  type OfficeRequest,
  type EditorFilesApi,
  type Plan,
  type Source,
} from './editor-actions-api'
import './editor-actions.css'

declare global {
  interface Window {
    editorFiles?: EditorFilesApi
  }
}

const labels: Record<OfficeMode, readonly [string, string, string, string]> = {
  import: ['批量导入', '选择需要转为工作副本的旧文件。', '', 'Import copies'],
  word: [
    '范文与专业排版',
    '套用范文格式，或按公文、论文、合同排版。',
    'DOCX · DOC · WPS · ODT',
    'Format document',
  ],
  merge: [
    '按表头汇总',
    '将多份明细按列名对齐，在新工作簿中保留来源。',
    'XLSX · XLS · ET · CSV',
    'Merge rows',
  ],
  split: ['按列拆分', '按指定列的取值分别生成工作簿。', 'XLSX · XLS · ET · CSV', 'Split by column'],
  slides: [
    '整套美化',
    '统一字体与配色，复杂页面保留原布局。',
    'PPTX · PPT · DPS · ODP',
    'Restyle deck',
  ],
  pdf: [
    '批量转换',
    'PDF 可转为文档、表格或演示，其他文件转为 PDF。',
    'PDF · Office · Markdown · HTML',
    'Batch convert',
  ],
  print: [
    '合并打印',
    '按清单顺序生成合订 PDF，核对后再打印。',
    'PDF · Office · Markdown · HTML',
    'Combine and print',
  ],
  templates: ['我的模板', '导入本地模板，或从模板创建新文件。', '', 'My templates'],
}
const kinds = {
  docs: '文字',
  sheets: '表格',
  slides: '演示',
  pdf: 'PDF',
  markdown: 'Markdown',
  html: 'HTML',
}
const paths = {
  word: 'M4 3h16v18H4z M8 8h8M8 12h8M8 16h5',
  merge: 'M3 3h7v6H3z M14 3h7v6h-7z M6 9v4l6 3 6-3V9 M5 16h14v5H5z',
  split: 'M5 3h14v5H5z M12 8v3l-6 3v2m6-5 6 3v2 M3 16h7v5H3z M14 16h7v5h-7z',
  slides: 'M3 4h13M3 4v14h18v-6M8 21l3-3m5 3-3-3 M6 14l4-4 4 3 2-2M19 2v7m-3.5-3.5h7',
  pdf: 'M4 3h12l4 4v3M4 3v18h7M8 8h5m-5 5h6m-6 4h3 M15 17h7m-3-3 3 3-3 3',
  print: 'M6 9V3h12v6M6 17H2V9h20v8h-4M6 14h12v7H6z M17 11h2',
  import: 'M3 6h7l2 2h9v12H3zM12 3v13m-4-4 4 4 4-4',
  templates: 'M3 4h18v16H3z M3 9h18 M10 9v11',
  close: 'M6 6l12 12M18 6 6 18',
  up: 'M5 15l7-7 7 7',
  down: 'M5 9l7 7 7-7',
  next: 'M9 5l7 7-7 7',
  ok: 'M21 12a9 9 0 1 1-9-9 9 9 0 0 1 9 9M8 12l3 3 5-6',
  error: 'M12 3 2 21h20zM12 9v5m0 3v.5',
}
export function FileActionIcon({ mode, size = 20 }: { mode: keyof typeof paths; size?: number }) {
  return (
    <svg
      aria-hidden="true"
      width={size}
      height={size}
      viewBox="0 0 24 24"
      fill="none"
      stroke="currentColor"
      strokeWidth="1.7"
      strokeLinecap="round"
      strokeLinejoin="round"
    >
      <path d={paths[mode]} />
    </svg>
  )
}
const localEvent = 'bigdog:editor-file-action'
export function openEditorAction(mode: OfficeMode) {
  window.dispatchEvent(new CustomEvent(localEvent, { detail: mode }))
}
export function EditorFileMenu({
  kind,
  zh,
  close,
}: {
  kind: 'docs' | 'sheets' | 'slides'
  zh: boolean
  close: () => void
}) {
  const importTitle = zh
    ? '批量导入 ' + editorImports[kind]?.toUpperCase()
    : 'Import ' + editorImports[kind]?.toUpperCase()
  return (
    <>
      <div className="file-menu-sep" role="separator" />
      {(['import', 'templates', 'pdf', 'print'] as const).map((mode) => (
        <button
          type="button"
          key={mode}
          data-file-command={mode}
          role="menuitem"
          onClick={() => {
            close()
            openEditorAction(mode)
          }}
        >
          {mode === 'import' ? importTitle : labels[mode][zh ? 0 : 3]}
        </button>
      ))}
    </>
  )
}
export function FileActionButton({
  mode,
  zh = true,
  label,
  disabled = false,
}: {
  mode: OfficeMode
  zh?: boolean
  label?: string
  disabled?: boolean
}) {
  const title = label ?? labels[mode][zh ? 0 : 3]
  return (
    <button
      type="button"
      className="rb-big"
      data-editor-action={mode}
      aria-label={title}
      disabled={disabled}
      data-tip={title}
      onClick={() => openEditorAction(mode)}
    >
      <span className="rb-big-icon">
        <FileActionIcon mode={mode} size={26} />
      </span>
      <span>{title}</span>
    </button>
  )
}

const profiles = [
  ['sample', '使用范文', '提取段落层级、字体、间距和页面设置'],
  ['official', '公文', '标题与正文分级，固定行距，检查日期'],
  ['academic', '论文', '三级标题、首行缩进、目录域检查'],
  ['contract', '合同', '条款层级、装订边距、签署区提示'],
] as const
const colors = [
  ['ink', '深蓝', '#263854', '#f6f8fc'],
  ['ocean', '青松', '#006b65', '#eff8f5'],
  ['amber', '暖陶', '#9a3e16', '#fffaf2'],
  ['sample', '取自模板', '#755992', '#f9f4ff'],
] as const
const family = (f: Source) =>
  ['dotx', 'docx'].includes(f.ext) ? 'word' : ['pptx', 'potx'].includes(f.ext) ? 'slides' : 'sheet'
const size = (n: number) =>
  n >= 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.ceil(n / 1024) + ' KB'
const initial = {
  header: 1,
  formula: 'preserve',
  profile: 'sample',
  theme: 'ink',
  pdfTarget: 'docx',
} as const
type Config = Omit<Plan, 'mode' | 'ids'>

export function EditorFileActions({
  kind,
  documentKey,
  onSave,
  dirty = false,
  sheetContext,
}: {
  kind: EditorKind
  documentKey?: string | null
  sheetContext?: (row: number) => { sheet?: string; group?: string }
  onSave?: () => Promise<boolean>
  dirty?: boolean
}) {
  const api = window.editorFiles
  const [open, setOpen] = useState(false)
  const [mode, setMode] = useState<OfficeMode>('merge')
  const [files, setFiles] = useState<Source[]>([])
  const [library, setLibrary] = useState<Source[]>([])
  const [reference, setReference] = useState<Source>()
  const [search, setSearch] = useState('')
  const [config, setConfig] = useState<Config>(initial)
  const [progress, setProgress] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')
  const [folder, setFolder] = useState('')
  const [job, setJob] = useState<OfficeReply>()
  const [history, setHistory] = useState<OfficeReply[]>([])
  const [historyOpen, setHistoryOpen] = useState(false)
  const [remove, setRemove] = useState('')
  const list = useRef<HTMLDivElement>(null)
  const lock = useRef(false)
  const current = labels[mode]
  const title =
    mode === 'templates'
      ? kinds[kind] + '模板'
      : mode === 'import'
        ? '批量导入 ' + editorImports[kind]?.toUpperCase()
        : current[0]
  const formats =
    mode === 'templates'
      ? kind === 'docs'
        ? 'DOCX · DOTX'
        : kind === 'sheets'
          ? 'XLSX · XLTX'
          : 'PPTX · POTX'
      : mode === 'import'
        ? editorImports[kind]?.toUpperCase()
        : current[2]
  const rows = job?.rows ?? []
  const failures = rows.filter((r) => r.error)
  const adding = mode === 'templates' && !files[0]?.template
  const isSheet = mode === 'merge' || mode === 'split'
  const needsSample =
    (mode === 'word' && config.profile === 'sample') ||
    (mode === 'slides' && config.theme === 'sample')
  function reset() {
    setError('')
    setHistoryOpen(false)
    setRemove('')
    if (job?.job) void api?.request({ action: 'discard', id: job.job })
    setJob(undefined)
  }
  const [original, setOriginal] = useState<Source>()
  const [notice, setNotice] = useState('')
  const [needsSave, setNeedsSave] = useState(false)
  const pane = useRef<HTMLElement>(null)
  const origin = useRef<HTMLElement | null>(null)
  const latest = useRef(0)
  const requestRef = useRef<(m: OfficeMode) => void>(() => {})
  const previousKey = useRef(documentKey)
  const isCurrent = files.some((f) => f.id === original?.id)
  function sheetDefaults(row = 1) {
    try {
      return sheetContext?.(row) ?? {}
    } catch {
      return {}
    }
  }
  const load = async (m: OfficeMode, keep = false) => {
    if (!api || lock.current || !allowsOperation(kind, m)) return
    const seq = ++latest.current
    setError('')
    setNotice('')
    setHistoryOpen(false)
    setJob(undefined)
    setRemove('')
    setOriginal(undefined)
    setNeedsSave(false)
    if (!keep) {
      setReference(undefined)
      setSearch('')
      setConfig(initial)
      setFiles([])
    }
    setMode(m)
    setOpen(true)
    lock.current = true
    setBusy(true)
    try {
      const reply = await api.request({ action: 'start', mode: m })
      if (seq !== latest.current) return
      if (reply.error) {
        setError(reply.error)
        return
      }
      const file = reply.current
      setFolder(reply.folder || '')
      setOriginal(file)
      if (!keep && file && m === 'split') setConfig({ ...initial, ...sheetDefaults() })
      setFiles((prev) => {
        const other = keep ? prev.filter((f) => f.id !== original?.id && f.id !== file?.id) : []
        return file && m !== 'templates' ? [file, ...other] : other
      })
      setNeedsSave(!!reply.saveRequired)
      setNotice(reply.message || '')
      if (['templates', 'slides', 'word'].includes(m)) {
        const lib = await api.request({ action: 'templates' })
        if (seq === latest.current) {
          setLibrary(lib.files || [])
          if (lib.error) setError(lib.error)
        }
      }
      list.current?.scrollTo?.(0, 0)
    } catch {
      setError('暂时无法读取当前文件。请在大狗 Office 的文档窗口中重试。')
    } finally {
      if (seq === latest.current) {
        lock.current = false
        setBusy(false)
        setProgress('')
      }
    }
  }
  const saving = useRef(false)
  async function saveCurrent() {
    if (!onSave || !api || lock.current) return
    saving.current = true
    lock.current = true
    setBusy(true)
    setError('')
    try {
      const ok = await onSave()
      if (!ok) {
        setError('当前文件尚未保存，未继续处理。')
        return
      }
      await new Promise((resolve) => requestAnimationFrame(() => requestAnimationFrame(resolve)))
      lock.current = false
      setBusy(false)
      await load(mode, true)
    } catch {
      setError('当前文件保存失败，未继续处理。')
    } finally {
      saving.current = false
      lock.current = false
      setBusy(false)
    }
  }
  requestRef.current = (m) => {
    if (!allowsOperation(kind, m)) return
    if (!open) origin.current = document.activeElement as HTMLElement | null
    if (lock.current) {
      setOpen(true)
      return
    }
    void load(m)
  }
  useEffect(() => {
    if (!api) return
    const launch = (e: Event) => requestRef.current((e as CustomEvent<OfficeMode>).detail)
    window.addEventListener(localEvent, launch)
    const off = api.onOpen((m) => requestRef.current(m))
    const unsubscribe = api.onProgress(setProgress)
    return () => {
      window.removeEventListener(localEvent, launch)
      off()
      unsubscribe()
    }
  }, [api])
  useEffect(() => {
    if (previousKey.current === documentKey) return
    previousKey.current = documentKey
    setHistory([])
    if (saving.current) return
    latest.current++
    lock.current = false
    setBusy(false)
    setOpen(false)
    setFiles([])
    setJob(undefined)
    setReference(undefined)
    setOriginal(undefined)
  }, [documentKey])
  useLayoutEffect(() => {
    if (!open) return
    const html = document.documentElement
    html.dataset.filePane = kind
    const target = document.querySelector(kind === 'sheets' ? '.sheet-body' : '.app-main')
    const sync = () => {
      if (!target) return
      const top = target.getBoundingClientRect().top
      html.style.setProperty('--file-pane-top', Math.max(0, Math.round(top)) + 'px')
    }
    const observer = typeof ResizeObserver !== 'undefined' ? new ResizeObserver(sync) : null
    if (target) {
      observer?.observe(target)
      if (target.previousElementSibling) observer?.observe(target.previousElementSibling)
    }
    window.addEventListener('resize', sync)
    sync()
    pane.current?.focus({ preventScroll: true })
    return () => {
      delete html.dataset.filePane
      html.style.removeProperty('--file-pane-top')
      window.removeEventListener('resize', sync)
      observer?.disconnect()
    }
  }, [open, kind])
  function close() {
    setOpen(false)
    origin.current?.focus({ preventScroll: true })
  }
  if (!api || !open) return null
  async function run(req: OfficeRequest, callback: (reply: OfficeReply) => void) {
    if (lock.current || !api) return
    const seq = latest.current
    lock.current = true
    setBusy(true)
    setError('')
    setProgress('')
    try {
      const result = await api.request(req)
      if (seq !== latest.current) return
      if (result.error) setError(result.error)
      else callback(result)
    } catch {
      setError('操作未完成，请检查文件后重试。')
    } finally {
      if (seq === latest.current) {
        lock.current = false
        setBusy(false)
        setProgress('')
      }
    }
  }
  function libraryRefresh() {
    void api?.request({ action: 'templates' }).then((v) => {
      if (v.files) setLibrary(v.files)
    })
  }
  function bind(patch: Config) {
    reset()
    setConfig((old) => ({ ...old, ...patch }))
  }
  function pick(sample = false) {
    void run({ action: 'pick', mode, sample }, ({ files: f }) => {
      if (!f?.length) return
      reset()
      if (sample) setReference(f[0])
      else {
        if (mode === 'split') setConfig((old) => ({ ...old, sheet: '', group: '' }))
        setFiles((current) =>
          mode === 'split' || current.some((v) => v.template)
            ? f
            : [...new Map([...current, ...f].map((v) => [v.id, v])).values()],
        )
      }
    })
  }
  function reorder(i: number, j: number) {
    reset()
    const copy = [...files]
    copy.splice(j, 0, ...copy.splice(i, 1))
    setFiles(copy)
  }
  function prepare() {
    void run(
      {
        action: 'prepare',
        plan: {
          mode,
          ids: files.map((f) => f.id),
          ...config,
          ...(needsSample && reference && { template: reference.id }),
        },
      },
      (reply) => {
        setJob(reply)
        requestAnimationFrame(() =>
          list.current?.querySelector('.oft-receipts')?.scrollIntoView({ block: 'start' }),
        )
      },
    )
  }
  function commit() {
    if (!job?.job) return
    void run({ action: 'commit', id: job.job }, (reply) => {
      setJob(reply)
      setHistory((old) => [reply, ...old].slice(0, 15))
      if (adding) libraryRefresh()
    })
  }
  function openResult(action: 'print' | 'open' | 'reveal', id: string) {
    void run({ action, id }, () => {
      if (action !== 'reveal') close()
    })
  }
  function seePage(slot: number, page: number) {
    if (!job?.job || busy) return
    void run({ action: 'page', id: job.job, slot, page }, ({ image }) => {
      if (image)
        setJob(
          (state) =>
            state && {
              ...state,
              rows: (state.rows ?? []).map((row) =>
                row.slot === slot ? { ...row, page, image } : row,
              ),
            },
        )
    })
  }
  function receipt(reply: OfficeReply) {
    return (
      <div className="oft-receipts">
        <h3>
          {reply.job ? '预演结果' : '处理结果'} · {reply.rows?.length ?? 0}
        </h3>
        {reply.folder && <small title={reply.folder}>位置　{reply.folder}</small>}
        {reply.rows?.map((r, i) => (
          <div key={i} className={'oft-result' + (r.error ? ' failed' : '')}>
            <div className="oft-flex">
              {r.error ? (
                <FileActionIcon mode="error" size={16} />
              ) : (
                <FileActionIcon mode="ok" size={16} />
              )}
              <b>{r.name || r.source}</b>
              {r.output && (
                <>
                  {r.name.toLowerCase().endsWith('.pdf') && (
                    <button onClick={() => openResult('print', r.output!)}>打印</button>
                  )}
                  <button onClick={() => openResult('reveal', r.output!)}>定位</button>
                  {!r.library && (
                    <button onClick={() => openResult('open', r.output!)}>打开</button>
                  )}
                </>
              )}
            </div>
            <p>{r.note}</p>
            {r.image && r.slot !== undefined && (
              <div className="oft-proof">
                <img alt={'输出预览 第 ' + ((r.page ?? 0) + 1) + ' 页'} src={r.image} />
                <div>
                  <button
                    disabled={busy || !r.page}
                    onClick={() => seePage(r.slot!, (r.page ?? 0) - 1)}
                  >
                    上一页
                  </button>
                  <span>
                    {(r.page ?? 0) + 1} / {r.pages} 页
                  </span>
                  <button
                    disabled={busy || (r.page ?? 0) + 1 >= (r.pages ?? 0)}
                    onClick={() => seePage(r.slot!, (r.page ?? 0) + 1)}
                  >
                    下一页
                  </button>
                </div>
              </div>
            )}
            {r.preview && (
              <details open={!historyOpen && i === 0 && !!reply.job}>
                <summary>核对明细</summary>
                <div className="oft-scroll">
                  <table>
                    <tbody>
                      {r.preview.map((a, k) => (
                        <tr key={k}>
                          {a.map((v, n) => (
                            <td key={n}>{v}</td>
                          ))}
                        </tr>
                      ))}
                    </tbody>
                  </table>
                </div>
              </details>
            )}
          </div>
        ))}
      </div>
    )
  }
  const saveFirst = (needsSave && !files.length) || (dirty && isCurrent)
  return createPortal(
    <aside
      role="complementary"
      aria-label={title}
      className="oft"
      ref={pane}
      tabIndex={-1}
      data-file-action={mode}
      onKeyDown={(event) => {
        event.stopPropagation()
        if (event.key === 'Escape' && !event.nativeEvent.isComposing) {
          event.preventDefault()
          close()
        }
      }}
    >
      <section>
        <header className="oft-flex">
          <div>
            <h2>{historyOpen ? '本页处理记录' : title}</h2>
            <p>{historyOpen ? '仅显示当前标签页最近 15 批处理结果。' : current[1]}</p>
          </div>
          {!!history.length && (
            <button
              className="oft-history"
              disabled={busy}
              aria-pressed={historyOpen}
              onClick={() => setHistoryOpen(!historyOpen)}
            >
              {historyOpen ? '返回' : '记录 ' + history.length}
            </button>
          )}
          <button aria-label="关闭操作面板" onClick={close}>
            <FileActionIcon mode="close" size={18} />
          </button>
        </header>
        <div className="oft-content" ref={list}>
          {historyOpen ? (
            <>
              {!history.length && <p>还没有已保存的任务。</p>}
              {history.map((task, n) => (
                <div key={n}>{receipt(task)}</div>
              ))}
            </>
          ) : (
            <fieldset disabled={busy}>
              {notice && <p className="oft-notice">{notice}</p>}
              {saveFirst && (
                <div className="oft-save-first">
                  <span>当前文件尚未保存。请先保存，再用最新内容预演。</span>
                  {onSave && <button onClick={() => void saveCurrent()}>保存并使用当前文件</button>}
                </div>
              )}
              {original && !isCurrent && (
                <button
                  className="oft-attach"
                  onClick={() => {
                    reset()
                    setFiles((old) =>
                      mode === 'split' || mode === 'templates' ? [original] : [original, ...old],
                    )
                  }}
                >
                  {mode === 'templates' ? '将当前文件存为模板' : '加入当前文件'} · {original.name}
                </button>
              )}

              {mode === 'templates' && (
                <>
                  <div className="oft-flex">
                    <h3>我的模板　{library.length}</h3>
                    <input
                      value={search}
                      placeholder="搜索模板"
                      onChange={(e) => setSearch(e.target.value)}
                    />
                  </div>
                  <div className="oft-shelf">
                    {library
                      .filter((f) => f.name.toLowerCase().includes(search.toLowerCase()))
                      .map((f) => (
                        <div key={f.id} data-family={family(f)}>
                          <b title={f.name}>{f.name}</b>
                          <p>
                            {f.origin || f.ext.toUpperCase()} · {size(f.bytes)}
                          </p>
                          <div className="oft-flex">
                            <button
                              onClick={() => {
                                reset()
                                setFiles([f])
                              }}
                            >
                              创建副本
                            </button>
                            {family(f) !== 'sheet' && (
                              <button
                                onClick={() => {
                                  reset()
                                  setMode(family(f) === 'word' ? 'word' : 'slides')
                                  setFiles(original ? [original] : [])
                                  setReference(f)
                                  setConfig({ ...initial, profile: 'sample', theme: 'sample' })
                                }}
                              >
                                用作样稿
                              </button>
                            )}
                            {!f.origin && (
                              <button
                                onClick={() => {
                                  if (remove !== f.id) {
                                    setRemove(f.id)
                                    return
                                  }
                                  void run({ action: 'remove', id: f.id }, () => {
                                    reset()
                                    setFiles([])
                                    libraryRefresh()
                                  })
                                }}
                              >
                                {remove === f.id ? '确认移除' : '移除'}
                              </button>
                            )}
                          </div>
                        </div>
                      ))}
                  </div>
                  {!library.length && <p>首次使用请导入已有文件。只保存模板副本，不会移动原件。</p>}
                </>
              )}
              <div className="oft-flex oft-select">
                <div>
                  <h3>
                    {files.length
                      ? '已选 ' + files.length + ' 份文件'
                      : adding
                        ? '导入到我的模板'
                        : '选择本地文件'}
                  </h3>
                  <p>{formats}</p>
                </div>
                <button type="button" onClick={() => pick()}>
                  <FileActionIcon mode="import" size={16} />
                  {mode === 'templates'
                    ? '导入模板'
                    : files.length && mode !== 'split'
                      ? '继续添加'
                      : '选择文件'}
                </button>
              </div>
              {!!files.length && (
                <div className="oft-file-list">
                  {files.map((f, i) => (
                    <div className="oft-flex" key={f.id}>
                      <span className="oft-label">{f.ext.toUpperCase()}</span>
                      <b title={f.name}>{f.name}</b>
                      {original?.id === f.id && <small className="oft-source">当前文件</small>}
                      <small>{size(f.bytes)}</small>
                      {files.length > 1 && (
                        <>
                          <button title="上移" disabled={!i} onClick={() => reorder(i, i - 1)}>
                            <FileActionIcon mode="up" size={16} />
                          </button>
                          <button
                            title="下移"
                            disabled={i === files.length - 1}
                            onClick={() => reorder(i, i + 1)}
                          >
                            <FileActionIcon mode="down" size={16} />
                          </button>
                        </>
                      )}
                      <button
                        title="移出清单"
                        onClick={() => {
                          reset()
                          setFiles((old) => old.filter((v) => v.id !== f.id))
                        }}
                      >
                        <FileActionIcon mode="close" size={16} />
                      </button>
                    </div>
                  ))}
                </div>
              )}
              {isSheet && (
                <>
                  {mode === 'split' && isCurrent && sheetContext && (
                    <button
                      className="oft-scope"
                      onClick={() => bind(sheetDefaults(config.header ?? 1))}
                    >
                      使用当前工作表和选中列
                    </button>
                  )}
                  <h3>明细范围</h3>
                  <div className="oft-options">
                    <label>
                      表头行号
                      <input
                        type="number"
                        min="1"
                        value={config.header}
                        onChange={(e) => {
                          const header = Number(e.target.value)
                          const selected =
                            mode === 'split' && isCurrent && Number.isInteger(header) && header > 0
                              ? sheetDefaults(header)
                              : {}
                          bind({
                            header,
                            ...(selected.sheet === config.sheet && selected.group
                              ? { group: selected.group }
                              : {}),
                          })
                        }}
                      />
                    </label>
                    <label>
                      工作表
                      <input
                        placeholder="留空选第一张，* 选全部可见表"
                        value={config.sheet || ''}
                        onChange={(e) => bind({ sheet: e.target.value })}
                      />
                    </label>
                    {mode === 'split' && (
                      <label>
                        拆分列名
                        <input
                          placeholder="例如 部门"
                          value={config.group || ''}
                          onChange={(e) => bind({ group: e.target.value })}
                        />
                      </label>
                    )}
                    <label>
                      公式处理
                      <select
                        value={config.formula}
                        onChange={(e) =>
                          bind({ formula: e.target.value as NonNullable<Plan['formula']> })
                        }
                      >
                        <option value="preserve">安全迁移同行公式</option>
                        <option value="values">仅取缓存值</option>
                      </select>
                    </label>
                    {mode === 'merge' && (
                      <label>
                        列名映射
                        <input
                          placeholder="科室=部门，员工=姓名"
                          value={config.aliases || ''}
                          onChange={(e) => bind({ aliases: e.target.value })}
                        />
                      </label>
                    )}
                  </div>
                  <p>
                    用于规则明细表，输出保留数据和数字格式。包含隐藏行，不复制图表、宏和原表布局。预演时核对表头及公式。
                  </p>
                </>
              )}
              {mode === 'word' && (
                <>
                  <h3>选择排版方式</h3>
                  <div className="oft-profiles">
                    {profiles.map(([id, label, detail]) => (
                      <button
                        key={id}
                        aria-pressed={config.profile === id}
                        onClick={() => bind({ profile: id })}
                      >
                        <b>{label}</b>
                        <small>{detail}</small>
                      </button>
                    ))}
                  </div>
                  <p>
                    专业模式是排版起点。封面、章节起始页、单位规范与打印版式仍需复核。不会改写合同条款或正文。
                  </p>
                </>
              )}
              {mode === 'slides' && (
                <>
                  <h3>整套演示风格</h3>
                  <div className="oft-colors">
                    {colors.map(([id, label, color, bg]) => (
                      <button
                        key={id}
                        aria-pressed={config.theme === id}
                        onClick={() => bind({ theme: id })}
                      >
                        <span style={{ background: bg, color }}>
                          <strong>Aa</strong>
                          <i />
                          <i />
                        </span>
                        {label}
                      </button>
                    ))}
                  </div>
                  <label>
                    排除页码
                    <input
                      placeholder="例如 1,3-5"
                      value={config.exclude || ''}
                      onChange={(e) => bind({ exclude: e.target.value })}
                    />
                  </label>
                </>
              )}
              {needsSample && (
                <div className="oft-reference">
                  <h3>{mode === 'word' ? '选择 Word 范文' : '提取演示主题'}</h3>
                  <div className="oft-flex">
                    <select
                      aria-label="从我的模板选择"
                      value={reference?.id || ''}
                      onChange={(e) => {
                        reset()
                        setReference(library.find((f) => f.id === e.target.value))
                      }}
                    >
                      <option value="">从我的模板选择</option>
                      {reference && !reference.template && (
                        <option value={reference.id}>{reference.name}</option>
                      )}
                      {library
                        .filter((f) => family(f) === mode)
                        .map((f) => (
                          <option key={f.id} value={f.id}>
                            {f.name}
                          </option>
                        ))}
                    </select>
                    <button onClick={() => pick(true)}>从电脑选择</button>
                  </div>
                </div>
              )}
              {mode === 'pdf' && (
                <>
                  <h3>转换方向</h3>
                  <div className="oft-flex">
                    <label>
                      PDF 转为
                      <select
                        value={config.pdfTarget}
                        onChange={(e) =>
                          bind({ pdfTarget: e.target.value as NonNullable<Plan['pdfTarget']> })
                        }
                      >
                        <option value="docx">Word 文档</option>
                        <option value="xlsx">Excel 表格</option>
                        <option value="pptx">PPT 演示</option>
                      </select>
                    </label>
                    <p>其他文件统一转为 PDF。扫描页可能需要 OCR 校对。</p>
                  </div>
                </>
              )}
              {mode === 'print' && (
                <p>
                  用列表右侧的上下箭头调整装订顺序。保存后点「打印」，在系统窗口中确认纸张和份数。
                </p>
              )}
              {mode === 'import' && (
                <p>
                  按文件内部结构识别文字、表格和演示。旧二进制格式请复核复杂对象、媒体及公式。受保护或不支持的文件可用
                  WPS 另存为通用格式再打开。
                </p>
              )}
              {!adding && (
                <div className="oft-flex oft-folder">
                  <span>保存到</span>
                  <b title={folder}>{folder || '默认保存文件夹'}</b>
                  <button
                    onClick={() =>
                      void run({ action: 'folder' }, (v) => {
                        if (v.folder) {
                          reset()
                          setFolder(v.folder)
                        }
                      })
                    }
                  >
                    更改位置
                  </button>
                </div>
              )}
              {!!rows.length && job && receipt(job)}
            </fieldset>
          )}
        </div>
        {error && (
          <div role="alert" className="oft-error">
            {error}
          </div>
        )}
        <footer className="oft-flex">
          <p role="status">
            {busy
              ? progress || '正在处理…'
              : historyOpen
                ? '选择已保存的文件可打开或定位。'
                : job?.job
                  ? '尚未保存，预演保留 15 分钟。'
                  : rows.length
                    ? '已保存 ' +
                      rows.filter((v) => v.output).length +
                      ' 份，失败 ' +
                      failures.length +
                      ' 份。'
                    : '只生成副本，同名自动编号。'}
          </p>
          {busy ? (
            <button onClick={() => void api.request({ action: 'cancel' })}>取消任务</button>
          ) : historyOpen ? (
            <button onClick={() => setHistoryOpen(false)}>返回当前操作</button>
          ) : (
            <>
              {rows.length > 0 && !job?.job && failures.some((r) => r.sourceId) && (
                <button
                  onClick={() => {
                    setFiles(files.filter((f) => failures.some((r) => r.sourceId === f.id)))
                    reset()
                  }}
                >
                  仅保留失败项
                </button>
              )}
              {job?.job && <button onClick={reset}>重新设置</button>}
              {job?.job ? (
                <button disabled={saveFirst} className="oft-primary" onClick={commit}>
                  {adding ? '保存模板副本' : '保存 ' + (rows.length - failures.length) + ' 份副本'}
                </button>
              ) : (
                <button
                  className="oft-primary"
                  disabled={
                    saveFirst ||
                    !files.length ||
                    !!(needsSample && !reference) ||
                    !!(mode === 'split' && !config.group?.trim())
                  }
                  onClick={prepare}
                >
                  预演并核对
                  <FileActionIcon mode="next" size={16} />
                </button>
              )}
            </>
          )}
        </footer>
      </section>
    </aside>,
    document.body,
  )
}
