import {
  useEffect,
  useLayoutEffect,
  useRef,
  useState,
  type DragEvent,
  type KeyboardEvent,
  type MouseEvent,
} from 'react'
import { createPortal } from 'react-dom'
import {
  Chat16Regular,
  ClipboardPaste16Regular,
  Copy16Regular,
  Cut16Regular,
  Delete16Regular,
  Document16Regular,
  DocumentAdd16Regular,
  DocumentCopy16Regular,
  Dismiss16Regular,
  Folder16Regular,
  FolderAdd16Regular,
  FolderOpen16Regular,
  Link16Regular,
  Open16Regular,
  Rename16Regular,
  SubtractCircle16Regular,
} from '@fluentui/react-icons'
import type {
  BrowserFileAction,
  BrowserFileResult,
  WorkspaceDescriptor,
} from '../../shared/workspace-agent-api'
import {
  absoluteBrowserPath,
  beginPathDrag,
  browserName,
  browserParent,
  canMoveDrag,
  internalPaths,
} from './workspace-drag'
import { referencePathKey, relativeWorkspacePath } from './workspace-chat-files'
import { navigationKey, setNavigationOpen } from './navigation-disclosure'
import { placeFolderMenu, type FolderMenuAnchor } from './folder-menu-position'
import './workspace-file-actions.css'

interface Item {
  path: string
  directory: boolean
  root?: boolean
  linked?: boolean
  reference?: boolean
  recent?: boolean
}
interface Options {
  workspace: WorkspaceDescriptor
  zh: boolean
  busy: boolean
  hidden: boolean
  attach(path: string): void
  remove(path: string): void
  open(path: string): void
  start(paths: string[]): void
  refresh(result: BrowserFileResult): Promise<void>
}
type Prompt = {
  kind: 'rename' | 'create' | 'mkdir' | 'trash' | 'move'
  item: Item
  destination?: string
}
const transient = (e: DragEvent) => e.currentTarget.contains(e.relatedTarget as Node | null)
export function useWorkspaceFileActions({
  workspace,
  zh,
  busy,
  hidden,
  attach,
  remove,
  open,
  start,
  refresh,
}: Options) {
  const t = (cn: string, en: string) => (zh ? cn : en)
  const [menu, setMenu] = useState<{ item: Item; anchor: FolderMenuAnchor; owner: HTMLElement }>()
  const [prompt, setPrompt] = useState<Prompt>()
  const [value, setValue] = useState('')
  const [clip, setClip] = useState<{ item: Item; cut: boolean }>()
  const [message, setMessage] = useState<{ text: string; error: boolean }>()
  const [pending, setPending] = useState(false)
  const lock = useRef(false)
  const seq = useRef(0)
  const panel = useRef<HTMLDivElement>(null)
  const form = useRef<HTMLFormElement>(null)
  const expand = useRef<number | undefined>(undefined)
  const disabled = busy || pending
  const physical = workspace.source !== 'project'
  const root: Item = { path: workspace.root, directory: true, root: true }
  const abs = (path: string) => absoluteBrowserPath(path, workspace.root)
  const key = (p: string) => referencePathKey(p, workspace.root)
  const notify = (text: string, error = false) => setMessage({ text, error })
  useEffect(() => {
    seq.current++
    setClip(undefined)
    setMenu(undefined)
    setPrompt(undefined)
    setMessage(undefined)
    return () => {
      window.clearTimeout(expand.current)
    }
  }, [workspace.id])
  useEffect(() => {
    if (hidden) {
      setMenu(undefined)
      setPrompt(undefined)
    }
  }, [hidden])
  useEffect(() => {
    if (!message) return
    const timer = setTimeout(() => setMessage(undefined), message.error ? 6000 : 2400)
    return () => clearTimeout(timer)
  }, [message])
  useLayoutEffect(() => {
    const el = panel.current
    if (!menu || !el) return
    const { left, top } = placeFolderMenu(menu.anchor, el.getBoundingClientRect(), {
      width: innerWidth,
      height: innerHeight,
    })
    Object.assign(el.style, { left: left + 'px', top: top + 'px' })
    el.querySelector<HTMLButtonElement>('button:not(:disabled)')?.focus({ preventScroll: true })
    const close = () => setMenu(undefined)
    const outside = (ev: Event) => {
      if (!el.contains(ev.target as Node)) close()
    }
    window.addEventListener('pointerdown', outside, true)
    window.addEventListener('scroll', outside, true)
    window.addEventListener('resize', close)
    window.addEventListener('blur', close)
    return () => {
      window.removeEventListener('pointerdown', outside, true)
      window.removeEventListener('scroll', outside, true)
      window.removeEventListener('resize', close)
      window.removeEventListener('blur', close)
    }
  }, [menu])
  useLayoutEffect(() => {
    if (!prompt) return
    const input = form.current?.querySelector('input')
    if (!input) {
      form.current?.querySelector('button')?.focus()
      return
    }
    input.focus()
    const dot = input.value.lastIndexOf('.')
    const keepExtension = prompt.kind === 'create' || !prompt.item.directory
    input.setSelectionRange(0, keepExtension && dot > 0 ? dot : input.value.length)
  }, [prompt])
  const ask = (kind: Prompt['kind'], item: Item, destination?: string, initialName?: string) => {
    setMenu(undefined)
    setValue(
      kind === 'rename'
        ? browserName(item.path)
        : kind === 'create'
          ? (initialName ?? t('新文件.txt', 'New file.txt'))
          : kind === 'mkdir'
            ? t('新建文件夹', 'New folder')
            : '',
    )
    setPrompt({ kind, item, destination })
  }
  const run = async (fn: () => Promise<void>) => {
    if (lock.current) return
    lock.current = true
    setPending(true)
    const generation = seq.current
    try {
      await fn()
    } catch (error) {
      if (seq.current !== generation) return
      const raw = error instanceof Error ? error.message : String(error)
      const reasons: Record<string, string> = {
        workspace_browser_root: t(
          '这是关联的工作区，请先移除关联。',
          'A workspace root cannot be moved or deleted.',
        ),
        workspace_browser_open: t(
          '请先关闭要删除的文件。',
          'Close the open file before moving it to trash.',
        ),
        workspace_browser_nested: t(
          '不能将文件夹放进自身或子目录。',
          'Cannot put a folder inside itself.',
        ),
        workspace_browser_extension: t('请保留文件扩展名。', 'Keep the original file extension.'),
        workspace_browser_scope: t(
          '当前工作区不支持此操作，请刷新。',
          'Refresh and choose a local workspace item.',
        ),
        workspace_new_text_type: t(
          '请选择 Office 格式，或输入文本和代码文件名。',
          'Choose an Office format or a text or source file name.',
        ),
        ENOENT: t('路径已变化，请刷新。', 'The path changed. Refresh the list.'),
        EPERM: t('文件被占用或没有操作权限。', 'File in use or permission denied.'),
      }
      const reason = Object.keys(reasons).find((k) => raw.includes(k))
      notify(reason ? reasons[reason]! : raw.split('Error: ').pop()!.slice(0, 160), true)
    } finally {
      lock.current = false
      setPending(false)
    }
  }
  const execute = async (action: BrowserFileAction) => {
    const result = await (window.workspaceAgent ?? window.aiOfficeWorkspaceAgent!).fileAction(
      action,
    )
    if (action.kind === 'copy' || action.kind === 'reveal') return
    if (
      action.kind === 'move' ||
      action.kind === 'paste' ||
      action.kind === 'mkdir' ||
      action.kind === 'create'
    ) {
      const dir = 'destination' in action ? action.destination : action.path
      const local = relativeWorkspacePath(dir, workspace.root)
      setNavigationOpen(
        [
          navigationKey('files-group', 'workspace'),
          navigationKey('files-group', 'external'),
          navigationKey('workspace-dir', workspace.id, referencePathKey(local ?? dir)),
        ],
        true,
      )
    }
    if (result.changed) setClip(undefined)
    setPrompt(undefined)
    await refresh(result)
    if (result.path) notify(t('已更新 · ', 'Updated · ') + browserName(result.path))
    else notify(t('已移到回收站', 'Moved to trash'))
  }
  const move = async (item: Item, destination: string, keepBoth = false) => {
    if (key(browserParent(abs(item.path))) === key(destination)) return
    try {
      await execute({
        kind: 'move',
        workspaceId: workspace.id,
        path: abs(item.path),
        destination: abs(destination),
        keepBoth,
      })
    } catch (error) {
      if (!keepBoth && String(error).includes('workspace_browser_conflict')) {
        ask('move', item, abs(destination))
        return
      }
      throw error
    }
  }
  const submit = (p: Prompt) => {
    if (disabled) return
    void run(async () => {
      if (p.kind === 'move') return move(p.item, p.destination!, true)
      const base = { path: abs(p.item.path), workspaceId: workspace.id }
      await execute(
        p.kind === 'trash' ? { ...base, kind: 'trash' } : { ...base, kind: p.kind, name: value },
      )
    })
  }
  const copy = (item: Item, cut: boolean) => {
    if (cut) {
      setClip({ item, cut })
      notify(t('已剪切，请在目标文件夹粘贴', 'Cut. Paste into a folder.'))
      return
    }
    void run(async () => {
      await execute({ workspaceId: workspace.id, path: abs(item.path), kind: 'copy' })
      setClip({ item, cut: false })
      notify(t('已复制 · ', 'Copied · ') + browserName(item.path))
    })
  }
  const pathCopy = (item: Item, relative: boolean) =>
    void run(async () => {
      const path = relative ? relativeWorkspacePath(abs(item.path), workspace.root) : abs(item.path)
      if (path === undefined) return
      await navigator.clipboard.writeText(path || '.')
      setClip(undefined)
      notify(t('路径已复制', 'Path copied'))
    })
  const paste = (dir: string) => {
    if (!clip || disabled) return
    void run(() =>
      clip.cut
        ? move(clip.item, dir)
        : execute({
            kind: 'paste',
            workspaceId: workspace.id,
            path: abs(clip.item.path),
            destination: abs(dir),
          }),
    )
  }
  const canEdit = (item: Item) =>
    !item.root && !(item.linked && item.directory) && (physical || abs(item.path) === item.path)
  const context = (e: MouseEvent<HTMLElement>, item: Item) => {
    e.preventDefault()
    e.stopPropagation()
    const rect = e.currentTarget.getBoundingClientRect()
    const x = e.clientX || rect.left + 16,
      y = e.clientY || rect.bottom
    setMenu({ item, anchor: { x, y, above: y }, owner: e.currentTarget })
  }
  const keys = (e: KeyboardEvent<HTMLElement>, item: Item) => {
    if (disabled || e.nativeEvent.isComposing) return
    const mod = e.ctrlKey || e.metaKey
    const k = e.key.toLowerCase()
    if (k === 'f2' && canEdit(item)) ask('rename', item)
    else if (k === 'delete' && canEdit(item)) ask('trash', item)
    else if (e.altKey && e.shiftKey && k === 'c') pathCopy(item, mod)
    else if (mod && !e.altKey && k === 'c') copy(item, false)
    else if (mod && k === 'x' && canEdit(item)) copy(item, true)
    else if (mod && k === 'v' && clip)
      paste(item.directory ? item.path : browserParent(abs(item.path)))
    else return
    setMenu(undefined)
    e.stopPropagation()
    e.preventDefault()
  }
  const drop = (dir: string, branch?: string) => ({
    onDragOver: (e: DragEvent<HTMLElement>) => {
      if (!canMoveDrag(e.dataTransfer)) return
      e.preventDefault()
      e.stopPropagation()
      e.dataTransfer.dropEffect = disabled ? 'none' : 'move'
      if (disabled || e.currentTarget.dataset.moveOver) return
      e.currentTarget.dataset.moveOver = 'true'
      window.clearTimeout(expand.current)
      if (branch) expand.current = window.setTimeout(() => setNavigationOpen([branch], true), 540)
    },
    onDragLeave: (e: DragEvent<HTMLElement>) => {
      if (transient(e)) return
      delete e.currentTarget.dataset.moveOver
      window.clearTimeout(expand.current)
    },
    onDrop: (e: DragEvent<HTMLElement>) => {
      if (!canMoveDrag(e.dataTransfer)) return
      e.preventDefault()
      e.stopPropagation()
      delete e.currentTarget.dataset.moveOver
      window.clearTimeout(expand.current)
      if (disabled) return
      const paths = internalPaths(e.dataTransfer)
      void run(async () => {
        for (const path of paths) {
          await move({ path, directory: false }, dir)
        }
      })
    },
  })
  const row = (item: Item, branch?: string) => ({
    draggable: !disabled,
    'data-browser-path': item.path,
    'data-cut': clip?.cut && key(clip.item.path) === key(item.path) ? 'true' : undefined,
    onContextMenu: (e: MouseEvent<HTMLElement>) => context(e, item),
    onKeyDownCapture: (e: KeyboardEvent<HTMLElement>) => keys(e, item),
    onDragStart: (e: DragEvent<HTMLElement>) => {
      e.stopPropagation()
      setMenu(undefined)
      beginPathDrag(e, [abs(item.path)], !!item.root || !!item.linked)
    },
    ...(item.directory ? drop(item.path, branch) : {}),
  })
  const menuContent = () => {
    if (!menu || hidden) return null
    const { item } = menu
    const path = abs(item.path)
    const dir = item.directory ? path : browserParent(path)
    const allowed = canEdit(item)
    const runItem = (fn: () => void) => () => {
      setMenu(undefined)
      fn()
    }
    const button = (
      icon: React.ReactNode,
      label: string,
      fn: () => void,
      hotkey = '',
      danger = false,
      blocked = false,
    ) => (
      <button
        type="button"
        role="menuitem"
        className={danger ? 'danger' : ''}
        disabled={blocked}
        onClick={runItem(fn)}
      >
        {icon}
        <span>{label}</span>
        {hotkey && <kbd aria-hidden="true">{hotkey}</kbd>}
      </button>
    )
    return (
      <div
        ref={panel}
        className="ai-session-menu ai-file-menu"
        role="menu"
        aria-label={t('文件操作', 'File actions')}
        onContextMenu={(e) => e.preventDefault()}
        onKeyDown={(e) => {
          if (e.key === 'Escape' || e.key === 'Tab') {
            setMenu(undefined)
            menu.owner.querySelector('button')?.focus()
            return
          }
          if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
            e.preventDefault()
            const choices = Array.from(
              e.currentTarget.querySelectorAll<HTMLButtonElement>('button:enabled'),
            )
            const i = choices.indexOf(document.activeElement as HTMLButtonElement)
            choices[
              (i + (e.key === 'ArrowDown' ? 1 : -1) + choices.length) % choices.length
            ]?.focus()
          } else keys(e, item)
        }}
      >
        {item.directory ? (
          <>
            {button(
              <Chat16Regular />,
              t('以此文件夹新建会话', 'New chat in folder'),
              () => start([path]),
              '',
              false,
              disabled,
            )}
            {button(<FolderOpen16Regular />, t('展开文件夹', 'Expand folder'), () =>
              setNavigationOpen(
                [
                  item.root
                    ? navigationKey('files-group', 'workspace')
                    : navigationKey('workspace-dir', workspace.id, referencePathKey(item.path)),
                ],
                true,
              ),
            )}
          </>
        ) : (
          <>
            {button(<Open16Regular />, t('打开文件', 'Open file'), () => open(item.path))}
            {button(
              <Chat16Regular />,
              t('引用到当前会话', 'Reference in current chat'),
              () => attach(item.path),
              '',
              false,
              disabled,
            )}
          </>
        )}
        {physical && (
          <>
            <hr />
            <div
              className="ai-file-office-create"
              role="group"
              aria-label={t('新建办公文件', 'Create Office file')}
            >
              <span aria-hidden="true">{t('新建', 'New')}</span>
              {[
                ['Word', t('新建文档.docx', 'New document.docx')],
                ['Excel', t('新建工作簿.xlsx', 'New workbook.xlsx')],
                ['PPT', t('新建演示文稿.pptx', 'New presentation.pptx')],
              ].map(([label, filename]) => (
                <button
                  type="button"
                  key={label}
                  role="menuitem"
                  disabled={disabled}
                  aria-label={t('新建 ' + label, 'New ' + label)}
                  onClick={runItem(() =>
                    ask('create', { path: dir, directory: true }, undefined, filename),
                  )}
                >
                  {label}
                </button>
              ))}
            </div>
            {button(
              <DocumentAdd16Regular />,
              t('新建其他文件', 'New file'),
              () => ask('create', { path: dir, directory: true }),
              '',
              false,
              disabled,
            )}
            {button(
              <FolderAdd16Regular />,
              t('新建文件夹', 'New folder'),
              () => ask('mkdir', { path: dir, directory: true }),
              '',
              false,
              disabled,
            )}
          </>
        )}
        <hr />
        {button(
          <Copy16Regular />,
          t('复制', 'Copy'),
          () => copy(item, false),
          'Ctrl+C',
          false,
          disabled,
        )}
        {allowed &&
          button(
            <Cut16Regular />,
            t('剪切', 'Cut'),
            () => copy(item, true),
            'Ctrl+X',
            false,
            disabled,
          )}
        {clip &&
          button(
            <ClipboardPaste16Regular />,
            t('粘贴', 'Paste'),
            () => paste(dir),
            'Ctrl+V',
            false,
            disabled,
          )}
        {button(
          <Link16Regular />,
          t('复制路径', 'Copy path'),
          () => pathCopy(item, false),
          'Alt+⇧+C',
        )}
        {relativeWorkspacePath(path, workspace.root) !== undefined &&
          button(
            <Document16Regular />,
            t('复制相对路径', 'Copy relative path'),
            () => pathCopy(item, true),
            'Ctrl+Alt+⇧+C',
          )}
        {allowed &&
          button(
            <DocumentCopy16Regular />,
            t('创建副本', 'Duplicate'),
            () => void run(() => execute({ kind: 'duplicate', path, workspaceId: workspace.id })),
            '',
            false,
            disabled,
          )}
        <hr />
        {button(
          <Folder16Regular />,
          t('在文件资源管理器中显示', 'Show in file manager'),
          () => void run(() => execute({ kind: 'reveal', path, workspaceId: workspace.id })),
        )}
        {item.reference &&
          button(
            <SubtractCircle16Regular />,
            t('从会话移除引用', 'Remove from conversation'),
            () => remove(item.path),
            '',
            false,
            disabled,
          )}
        {item.recent &&
          button(
            <Dismiss16Regular />,
            t('移出最近记录', 'Remove from recent'),
            () =>
              void run(async () => {
                await window.aiOffice.removeRecent([path])
                await refresh({})
              }),
          )}
        {item.linked &&
          button(
            <SubtractCircle16Regular />,
            t('从列表移除关联', 'Unlink from list'),
            () =>
              void run(async () => {
                if (item.directory) await window.aiOffice.removeFolderRoot(path)
                else await window.aiOffice.removeWorkspaceReference(path)
                await refresh({})
              }),
            '',
            false,
            disabled,
          )}
        {allowed && (
          <>
            <hr />
            {button(
              <Rename16Regular />,
              t('重命名', 'Rename'),
              () => ask('rename', item),
              'F2',
              false,
              disabled,
            )}
            {button(
              <Delete16Regular />,
              t('删除', 'Delete'),
              () => ask('trash', item),
              'Delete',
              true,
              disabled,
            )}
          </>
        )}
      </div>
    )
  }
  const title =
    prompt &&
    {
      create: t('新建文件', 'New file'),
      mkdir: t('新建文件夹', 'New folder'),
      rename: t('重命名', 'Rename'),
      trash: t('移到回收站？', 'Move to trash?'),
      move: t('目标目录已有同名项目', 'Name already exists'),
    }[prompt.kind]
  const overlays = createPortal(
    <>
      {menuContent()}
      {prompt && !hidden && (
        <div
          className="ai-file-shade"
          onPointerDown={(e) => {
            if (!pending && e.target === e.currentTarget) setPrompt(undefined)
          }}
        >
          <form
            className="ai-file-dialog"
            role="dialog"
            aria-modal="true"
            aria-label={title}
            ref={form}
            onSubmit={(e) => {
              e.preventDefault()
              submit(prompt)
            }}
            onKeyDown={(e) => {
              if (e.key === 'Escape' && !e.nativeEvent.isComposing && !pending) {
                e.preventDefault()
                e.stopPropagation()
                setPrompt(undefined)
              }
              if (e.key === 'Tab') {
                const fields = Array.from(
                  e.currentTarget.querySelectorAll<HTMLElement>('input,button:enabled'),
                )
                const i = fields.indexOf(document.activeElement as HTMLElement)
                e.preventDefault()
                fields[(i + fields.length + (e.shiftKey ? -1 : 1)) % fields.length]?.focus()
              }
            }}
          >
            <h3>{title}</h3>
            <p>{abs(prompt.item.path)}</p>
            {prompt.kind === 'create' && (
              <div className="ai-file-kinds" role="group" aria-label={t('新建格式', 'File type')}>
                {['docx', 'xlsx', 'pptx', 'md', 'txt'].map((ext, index) => (
                  <button
                    type="button"
                    key={ext}
                    aria-pressed={value.toLowerCase().endsWith('.' + ext)}
                    onClick={() => {
                      const stem = value.replace(/\.[^.]+$/, '') || t('新文件', 'New file')
                      setValue(stem + '.' + ext)
                      requestAnimationFrame(() => {
                        const input = form.current?.querySelector('input')
                        input?.focus()
                        input?.setSelectionRange(0, stem.length)
                      })
                    }}
                  >
                    {['Word', 'Excel', 'PPT', 'MD', 'TXT'][index]}
                  </button>
                ))}
              </div>
            )}
            {prompt.kind === 'move' ? (
              <p>
                {t(
                  '保留两份会为移入的项目自动编号。',
                  'Keep both to give the incoming item a unique name.',
                )}
              </p>
            ) : prompt.kind === 'trash' ? (
              <p>
                {prompt.item.directory
                  ? t(
                      '该文件夹及其中所有内容将移到系统回收站。',
                      'The entire folder will move to the system trash.',
                    )
                  : t(
                      '本地文件将移到系统回收站。',
                      'The local file will move to the system trash.',
                    )}
              </p>
            ) : (
              <input
                aria-label={title}
                maxLength={255}
                required
                value={value}
                onChange={(e) => setValue(e.currentTarget.value)}
                onKeyDown={(e) => {
                  if (e.key === 'Enter' && e.nativeEvent.isComposing) e.preventDefault()
                }}
              />
            )}
            <footer>
              <button type="button" disabled={pending} onClick={() => setPrompt(undefined)}>
                {t('取消', 'Cancel')}
              </button>
              <button
                type="submit"
                disabled={disabled}
                className={prompt.kind === 'trash' ? 'danger' : 'primary'}
              >
                {prompt.kind === 'move'
                  ? t('保留两份', 'Keep both')
                  : prompt.kind === 'trash'
                    ? t('移到回收站', 'Move to trash')
                    : t('确定', 'OK')}
              </button>
            </footer>
          </form>
        </div>
      )}
      {message && !hidden && (
        <div className="ai-file-feedback" role={message.error ? 'alert' : 'status'}>
          {message.text}
        </div>
      )}
    </>,
    document.body,
  )
  return { row, drop, root, context, overlays }
}
