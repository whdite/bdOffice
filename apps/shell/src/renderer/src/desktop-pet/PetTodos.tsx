import { useCallback, useEffect, useRef, useState } from 'react'
import {
  Add16Regular,
  Checkmark16Regular,
  ChevronLeft16Regular,
  Open16Regular,
} from '@fluentui/react-icons'
import type { PetBoard, PetBoardCommand } from '../../../shared/desktop-pet-api'

interface Props {
  scope: string
  zh: boolean
  onBack: () => void
  onOpen: () => void
  noticeId?: string
}

export function PetTodos({ scope, zh, onBack, onOpen, noticeId }: Props) {
  const [board, setBoard] = useState<PetBoard>()
  const [draft, setDraft] = useState('')
  const [clock, setClock] = useState('none')
  const [error, setError] = useState(false)
  const [busy, setBusy] = useState(false)
  const inFlight = useRef(false)
  const latest = useRef(0)
  const update = useCallback(
    async (command: PetBoardCommand) => {
      if (inFlight.current) return
      const version = ++latest.current
      if (command.kind !== 'list') {
        inFlight.current = true
        setBusy(true)
      }
      try {
        const next = await window.desktopPet!.board(scope, command)
        if (latest.current !== version) return
        setBoard(next)
        setError(false)
        if (command.kind === 'add') {
          setDraft('')
          setClock('none')
        }
      } catch {
        if (latest.current === version) setError(true)
      } finally {
        if (command.kind !== 'list') {
          inFlight.current = false
          setBusy(false)
        }
      }
    },
    [scope],
  )
  useEffect(() => {
    void update({ kind: 'list' })
  }, [update, noticeId])
  const add = () => {
    const title = draft.trim()
    if (!title) return
    const when = new Date()
    if (clock === 'tomorrow') {
      when.setDate(when.getDate() + 1)
      when.setHours(9, 0, 0, 0)
    } else if (clock !== 'none') when.setMinutes(when.getMinutes() + Number(clock))
    void update({
      kind: 'add',
      requestId: crypto.randomUUID(),
      title,
      ...(clock === 'none' ? {} : { remindAt: when.getTime() }),
    })
  }
  return (
    <div className="pet-board">
      <div className="pet-board-head">
        <button type="button" onClick={onBack}>
          <ChevronLeft16Regular />
          {zh ? '指令' : 'Commands'}
        </button>
        <strong>
          {zh ? '待办' : 'To-dos'}
          {board ? ' · ' + board.total : ''}
        </strong>
        <button type="button" onClick={onOpen}>
          {zh ? '打开 Bot' : 'Open Bot'}
          <Open16Regular />
        </button>
      </div>
      <div className="pet-todo-list">
        {error && (
          <button
            className="pet-review"
            type="button"
            onClick={() => void update({ kind: 'list' })}
          >
            {zh ? '更新失败，点此刷新' : 'Could not update. Refresh'}
          </button>
        )}
        {!board && !error && <p>{zh ? '正在读取待办…' : 'Loading tasks…'}</p>}
        {board?.total === 0 && (
          <p>{zh ? '还没有待办，先记下一件事吧。' : 'Add your first to-do below.'}</p>
        )}
        {board?.items.map((item) => (
          <div className="pet-todo" key={item.id}>
            <span>
              {item.title}
              {!!item.remindAt && (
                <small>
                  {new Date(item.remindAt).toLocaleString(zh ? 'zh-CN' : 'en', {
                    month: 'short',
                    day: 'numeric',
                    hour: '2-digit',
                    minute: '2-digit',
                  })}
                </small>
              )}
            </span>
            <button
              type="button"
              disabled={busy}
              onClick={() =>
                item.action === 'open'
                  ? onOpen()
                  : void update({
                      kind: item.action,
                      itemId: item.id,
                      revision: item.revision,
                      requestId: crypto.randomUUID(),
                    })
              }
            >
              {item.action === 'complete' ? (
                <>
                  <Checkmark16Regular />
                  {zh ? '完成' : 'Done'}
                </>
              ) : item.action === 'self' ? (
                zh ? (
                  '我来做'
                ) : (
                  'Take'
                )
              ) : zh ? (
                '查看'
              ) : (
                'View'
              )}
            </button>
          </div>
        ))}
      </div>
      <form
        className="pet-todo-add"
        onSubmit={(e) => {
          e.preventDefault()
          add()
        }}
      >
        <input
          maxLength={180}
          value={draft}
          onChange={(e) => setDraft(e.target.value)}
          disabled={busy}
          aria-label={zh ? '新待办' : 'New to-do'}
          placeholder={zh ? '记一件事…' : 'Add a to-do…'}
        />
        <select
          value={clock}
          disabled={busy}
          onChange={(e) => setClock(e.target.value)}
          aria-label={zh ? '提醒时间' : 'Reminder'}
        >
          <option value="none">{zh ? '不提醒' : 'No alert'}</option>
          <option value="15">{zh ? '15 分钟后' : 'In 15 min'}</option>
          <option value="60">{zh ? '1 小时后' : 'In 1 hour'}</option>
          <option value="tomorrow">{zh ? '明早 9 点' : 'Tomorrow 9 AM'}</option>
        </select>
        <button
          type="submit"
          className="pet-todo-submit"
          aria-label={zh ? '添加待办' : 'Add to-do'}
          disabled={busy || !draft.trim()}
        >
          <Add16Regular />
        </button>
      </form>
    </div>
  )
}
