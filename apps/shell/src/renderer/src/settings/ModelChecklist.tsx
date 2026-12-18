import { useId, useState } from 'react'
import './model-checklist.css'

/** The upstream directory is only a source of choices. Search and refresh
 * never change enabled models, including choices outside the current filter. */
export function ModelChecklist({
  models,
  selected,
  current,
  lang,
  disabled,
  onChange,
  initiallyOpen = false,
}: {
  models: readonly string[]
  selected: readonly string[]
  current: string
  lang: string
  disabled?: boolean
  initiallyOpen?: boolean
  onChange: (models: string[]) => void
}) {
  const zh = lang.startsWith('zh')
  const id = useId()
  const [open, setOpen] = useState(initiallyOpen)
  const [query, setQuery] = useState('')
  const all = [...new Set([...models, ...selected].filter(Boolean))]
  const chosen = new Set(selected)
  const matches = all.filter((item) => item.toLowerCase().includes(query.trim().toLowerCase()))
  const update = (ids: string[], check: boolean) => {
    const next = new Set(chosen)
    for (const model of ids) {
      if (check) next.add(model)
      else if (model !== current) next.delete(model)
    }
    onChange([...next])
  }
  if (!all.length) return null
  return (
    <section className="model-checklist">
      <button
        type="button"
        className="model-checklist-toggle"
        aria-expanded={open}
        aria-controls={id}
        onClick={() => setOpen(!open)}
      >
        <span>{zh ? '选择可调用模型' : 'Choose available models'}</span>
        <small>
          {zh ? '已选 ' : 'Selected '}
          {chosen.size} / {all.length}
        </small>
        <svg aria-hidden="true" viewBox="0 0 16 16" width="14" height="14">
          <path d="m4 6 4 4 4-4" stroke="currentColor" strokeWidth="1.5" fill="none" />
        </svg>
      </button>
      {open && (
        <div id={id}>
          <div className="model-checklist-tools">
            <input
              className="set-input"
              type="search"
              value={query}
              aria-label={zh ? '搜索可调用模型' : 'Search available models'}
              placeholder={zh ? '按模型 ID 搜索' : 'Search model IDs'}
              onChange={(e) => setQuery(e.target.value)}
            />
            <button
              type="button"
              disabled={disabled || !matches.some((m) => !chosen.has(m))}
              onClick={() => update(matches, true)}
            >
              {query.trim() ? (zh ? '全选匹配项' : 'Select matches') : zh ? '全选' : 'Select all'}
            </button>
            <button
              type="button"
              disabled={disabled || !matches.some((m) => m !== current && chosen.has(m))}
              onClick={() => update(matches, false)}
            >
              {query.trim()
                ? zh
                  ? '取消匹配项'
                  : 'Clear matches'
                : zh
                  ? '仅保留当前'
                  : 'Keep current'}
            </button>
          </div>
          <div className="model-checklist-items">
            {matches.map((model) => (
              <label key={model} title={model}>
                <input
                  type="checkbox"
                  checked={chosen.has(model)}
                  aria-label={model}
                  disabled={disabled || model === current}
                  onChange={(e) => update([model], e.target.checked)}
                />
                <span>{model}</span>
                {model === current && <small>{zh ? '当前' : 'Current'}</small>}
              </label>
            ))}
            {!matches.length && <p role="status">{zh ? '没有匹配的模型' : 'No matching models'}</p>}
          </div>
          <p>
            {zh
              ? '仅勾选的模型可快捷切换。切换后才能取消当前模型。'
              : 'Only checked models appear in quick switch. Switch models before removing the current one.'}
          </p>
        </div>
      )}
    </section>
  )
}
