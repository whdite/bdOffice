import { useEffect, useRef, useState, type ReactNode } from 'react'
import {
  Add16Regular,
  Search16Regular,
  CheckmarkCircle16Regular,
  Clock16Regular,
  Circle16Regular,
  Timer16Regular,
} from '@fluentui/react-icons'
import {
  BOT_LANES,
  botLane,
  projectBotBoard,
  type BotItem,
  type BotLane,
} from '@genoffice/project-store/bot-board'

const names: Record<BotLane, [string, string]> = {
  attention: ['待处理', 'Needs attention'],
  active: ['办理中', 'In progress'],
  scheduled: ['已安排', 'Scheduled'],
  closed: ['已结束', 'Closed'],
}
const laneIcons = {
  attention: Circle16Regular,
  active: Timer16Regular,
  scheduled: Clock16Regular,
  closed: CheckmarkCircle16Regular,
}
export function BotTodoBoard({
  items,
  zh,
  renderItem,
  composer,
  onNew,
  focusId,
}: {
  items: BotItem[]
  zh: boolean
  renderItem: (item: BotItem) => ReactNode
  composer: ReactNode
  onNew: () => void
  focusId?: string
}) {
  const [search, setSearch] = useState(''),
    [source, setSource] = useState<'' | 'local' | 'wechat'>('')
  const [limits, setLimits] = useState<Partial<Record<BotLane, number>>>({})
  const board = useRef<HTMLDivElement>(null)
  const now = Date.now()
  const page = projectBotBoard(items, { search, ...(source ? { source } : {}) }, now)
  const focused = useRef<string | undefined>(undefined)
  useEffect(() => {
    if (!focusId) {
      focused.current = undefined
      return
    }
    if (focused.current === focusId) return
    setSearch('')
    setSource('')
    const item = items.find((i) => i.id === focusId)
    if (item) setLimits((prior) => ({ ...prior, [botLane(item)]: Infinity }))
    const frame = requestAnimationFrame(() => {
      const row = Array.from(
        board.current?.querySelectorAll<HTMLElement>('[data-card]') ?? [],
      ).find((el) => el.dataset.card === focusId)
      if (row) {
        focused.current = focusId
        row.focus()
        row.scrollIntoView({ block: 'nearest' })
      }
    })
    return () => cancelAnimationFrame(frame)
    // A notice targets the card once; live updates must not steal focus.
  }, [focusId, items])
  const relevant = page.total - page.dismissed
  return (
    <section className="bot-kanban" ref={board} aria-label={zh ? '待办看板' : 'Task board'}>
      <header className="bot-kanban-toolbar">
        <h2>{zh ? '待办看板' : 'Task board'}</h2>
        <label className="bot-search">
          <Search16Regular aria-hidden="true" />
          <input
            type="search"
            aria-label={zh ? '搜索待办' : 'Search tasks'}
            placeholder={zh ? '搜索事项或附件' : 'Search tasks or files'}
            value={search}
            maxLength={200}
            onChange={(e) => setSearch(e.target.value)}
          />
        </label>
        <select
          aria-label={zh ? '事项来源' : 'Task source'}
          value={source}
          onChange={(e) => setSource(e.target.value as typeof source)}
        >
          <option value="">{zh ? '全部来源' : 'All sources'}</option>
          <option value="local">{zh ? '本地' : 'Local'}</option>
          <option value="wechat">{zh ? '微信' : 'WeChat'}</option>
        </select>
        <button type="button" className="bot-primary" onClick={onNew}>
          <Add16Regular aria-hidden="true" />
          {zh ? '新建待办' : 'New task'}
        </button>
      </header>
      {composer}
      <div className="bot-progress">
        <label>
          {zh ? '已完成' : 'Completed'} {page.completed} / {relevant}
          <progress
            aria-label={zh ? '完成进度' : 'Completion'}
            value={page.completed}
            max={Math.max(1, relevant)}
          />
        </label>
      </div>
      <div className="bot-lanes">
        {BOT_LANES.map((lane) => {
          const LaneIcon = laneIcons[lane]
          const rows = page.items.filter((i) => botLane(i, now) === lane),
            limit = limits[lane] ?? 24
          return (
            <section
              className={'bot-lane lane-' + lane}
              key={lane}
              data-lane={lane}
              aria-label={names[lane][zh ? 0 : 1]}
            >
              <h3>
                <LaneIcon aria-hidden="true" />
                {names[lane][zh ? 0 : 1]} <span key={page.counts[lane]}>{page.counts[lane]}</span>
              </h3>
              {rows.slice(0, limit).map((item) => (
                <div className="bot-kanban-card" tabIndex={-1} data-card={item.id} key={item.id}>
                  {renderItem(item)}
                </div>
              ))}
              {!rows.length && <p>{zh ? '暂无事项' : 'No tasks'}</p>}
              {rows.length > limit && (
                <button onClick={() => setLimits({ ...limits, [lane]: limit + 24 })}>
                  {zh ? '显示更多' : 'Show more'}
                </button>
              )}
            </section>
          )
        })}
      </div>
    </section>
  )
}
