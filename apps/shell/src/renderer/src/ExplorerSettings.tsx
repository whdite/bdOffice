import { useEffect, useState } from 'react'
import {
  actionsFor,
  cloudAction,
  explorerActions,
  familyNames,
  maxShortcuts,
  type ExplorerCustom,
  type ExplorerSettings,
  type ExplorerState,
} from '../../shared/explorer'
import './explorer-settings.css'

export function ExplorerSettingsPanel({ zh }: { zh: boolean }) {
  const api = window.bigDogExplorer
  const t = (cn: string, en: string) => (zh ? cn : en)
  const [state, setState] = useState<ExplorerState>()
  const [draft, setDraft] = useState<ExplorerSettings>()
  const [busy, setBusy] = useState(false)
  const [open, setOpen] = useState(false)
  const [error, setError] = useState('')
  const [done, setDone] = useState('')
  useEffect(() => {
    if (!api) return
    let mounted = true
    void api
      .get()
      .then((next) => {
        if (mounted) {
          setState(next)
          setDraft(next.settings)
        }
      })
      .catch((err) => {
        if (mounted) setError(String(err))
      })
    return () => {
      mounted = false
    }
  }, [api])
  if (!api) return null
  if (!draft || !state) return error ? <p role="alert">{error}</p> : null
  const cfg = draft
  const dirty = JSON.stringify(cfg) !== JSON.stringify(state.settings)
  const count = actionsFor({ ...cfg, enabled: true }, state.cloud).length
  const change = (fields: Partial<ExplorerSettings>) => {
    setError('')
    setDone('')
    setDraft({ ...cfg, ...fields })
  }
  const edit = (row: ExplorerCustom, patch: Partial<ExplorerCustom>) =>
    change({ custom: cfg.custom.map((c) => (c.id === row.id ? { ...c, ...patch } : c)) })
  const add = () => {
    change({
      custom: [
        ...cfg.custom,
        {
          id: 'user-' + crypto.randomUUID(),
          enabled: true,
          title: '',
          prompt: '',
          kind: 'all',
          deliver: true,
        },
      ],
    })
  }
  const save = async () => {
    if (cfg.custom.some((c) => !c.title.trim() || !c.prompt.trim())) {
      setOpen(true)
      return setError(
        t('请补全自定义任务的名称和指令。', 'Enter a name and instructions for each shortcut.'),
      )
    }
    if (cfg.enabled && cfg.destination === 'folder' && !cfg.folder) {
      setOpen(true)
      return setError(t('请选择输出目录。', 'Choose an output folder.'))
    }
    setBusy(true)
    try {
      const next = await api.save(cfg)
      if (next.error) {
        setOpen(true)
        setError(next.error)
        return
      }
      setState(next)
      setDraft(next.settings)
      setDone(
        !next.installed
          ? t('预览设置已保存。', 'Preview saved.')
          : next.settings.enabled
            ? t('菜单已应用。', 'Menu applied.')
            : t('快捷菜单已关闭。', 'Shortcuts disabled.'),
      )
    } catch (e) {
      setError(String(e))
    } finally {
      setBusy(false)
    }
  }
  const choose = async () => {
    setBusy(true)
    try {
      const folder = await api.chooseFolder()
      if (folder) change({ folder, destination: 'folder' })
    } catch (e) {
      setError(String(e))
    } finally {
      setBusy(false)
    }
  }
  const items = state.cloud ? [...explorerActions, cloudAction] : explorerActions
  const heading = t('Windows 右键菜单', 'Windows context menu')
  const groups = [
    ['new', t('在空白处新建', 'New in this folder')],
    ['offline', t('本地处理 · 不调用模型', 'Local actions · no model calls')],
    ['ai', t('AI 任务 · 自动加入工作记录', 'AI tasks · saved to work records')],
    ['share', t('分享', 'Share')],
  ]
  return (
    <section className="explorer-prefs" aria-label={heading}>
      <header>
        <div className="explorer-glyph" aria-hidden="true">
          <svg
            width="22"
            height="22"
            viewBox="0 0 24 24"
            stroke="currentColor"
            fill="none"
            strokeWidth="1.65"
            strokeLinecap="round"
            strokeLinejoin="round"
          >
            <path d="M9 18H5a2 2 0 0 1-2-2V6a2 2 0 0 1 2-2h14a2 2 0 0 1 2 2v5M3 9h18M7 6.5h.5M12 12l3 10 2.1-4 4.4-1.9z" />
          </svg>
        </div>
        <div className="explorer-copy">
          <strong>{heading}</strong>
          <div className="set-field-desc">
            {t(
              '在桌面或文件夹中新建文档，右键文件直接处理。',
              'Create documents and run file actions directly from Explorer.',
            )}
          </div>
        </div>
        <button
          className="set-switch"
          type="button"
          role="switch"
          aria-label={heading}
          disabled={busy}
          aria-checked={cfg.enabled}
          onClick={() => {
            change({ enabled: !cfg.enabled })
            if (!cfg.enabled) setOpen(true)
          }}
        />
      </header>
      {!state.installed && (
        <div className="set-field-desc">
          {t(
            '开发版仅保存预览设置，安装版可写入系统菜单。',
            'Preview only. Install the app to register these menus.',
          )}
        </div>
      )}
      <div className="explorer-flex">
        <button
          type="button"
          className="explorer-manage"
          aria-expanded={open}
          onClick={() => setOpen(!open)}
        >
          {open ? t('收起配置', 'Hide settings') : t('管理菜单', 'Manage menu')} · {count}{' '}
          {open ? '⌃' : '⌄'}
        </button>
        <span className="set-field-desc">
          {state.settings.enabled ? t('已启用', 'On') : t('已关闭', 'Off')}
          {dirty ? t(' · 有未应用的更改', ' · Pending changes') : ''}
        </span>
      </div>
      {open && (
        <fieldset disabled={busy}>
          <p className="set-field-desc">
            {t(
              'Windows 11 可在「显示更多选项」中查看。仅为当前用户添加菜单，保留默认打开方式。',
              'On Windows 11, check Show more options. Only this user’s menu changes. File defaults are preserved.',
            )}
          </p>
          <div className="explorer-group">
            <strong>{t('输出位置', 'Save copies to')}</strong>
            <div className="explorer-flex">
              <select
                aria-label={t('输出位置', 'Output folder')}
                value={cfg.destination}
                onChange={(e) =>
                  change({ destination: e.target.value as ExplorerSettings['destination'] })
                }
              >
                <option value="source">{t('原文件所在目录', 'Source folder')}</option>
                <option value="default">{t('大狗默认保存目录', 'App default folder')}</option>
                <option value="folder">{t('指定目录', 'Choose folder')}</option>
              </select>
              {cfg.destination === 'folder' && (
                <button type="button" className="set-btn" onClick={() => void choose()}>
                  {t('选择目录…', 'Browse…')}
                </button>
              )}
            </div>
            {cfg.destination === 'folder' && cfg.folder && (
              <div className="explorer-path">{cfg.folder}</div>
            )}
            <p className="set-field-desc">
              {t(
                '保留原文件，重名时自动改名。新建文档保存在当前目录，导入模板保存在我的模板。',
                'Originals are preserved. New documents stay in the selected folder. Imported templates go to My templates.',
              )}
            </p>
          </div>
          {groups.map(([group, label]) => {
            const list = items.filter((a) => a.group === group)
            if (!list.length) return null
            const all = list.every((a) => cfg.actions.includes(a.id))
            return (
              <div className="explorer-group" key={group}>
                <div className="explorer-flex">
                  <strong>{label}</strong>
                  <button
                    type="button"
                    className="explorer-manage"
                    onClick={() =>
                      change({
                        actions: all
                          ? cfg.actions.filter((id) => !list.some((a) => a.id === id))
                          : [...new Set([...cfg.actions, ...list.map((a) => a.id)])],
                      })
                    }
                  >
                    {all ? t('全不选', 'Clear') : t('全选', 'Select all')}
                  </button>
                </div>
                <div className="explorer-matrix">
                  {list.map((a) => (
                    <label key={a.id} title={a.extensions.join(' / ')}>
                      <input
                        type="checkbox"
                        checked={cfg.actions.includes(a.id)}
                        onChange={(e) =>
                          change({
                            actions: e.target.checked
                              ? [...cfg.actions, a.id]
                              : cfg.actions.filter((id) => id !== a.id),
                          })
                        }
                      />
                      {zh ? a.zh : a.en}
                    </label>
                  ))}
                </div>
                {group === 'offline' && (
                  <div className="explorer-flex">
                    {cfg.actions.includes('profile') && (
                      <label>
                        {t('排版预设', 'Word style')}
                        <select
                          value={cfg.profile}
                          onChange={(e) =>
                            change({ profile: e.target.value as ExplorerSettings['profile'] })
                          }
                        >
                          <option value="official">{t('公文', 'Official')}</option>
                          <option value="academic">{t('论文', 'Academic')}</option>
                          <option value="contract">{t('合同', 'Contract')}</option>
                        </select>
                      </label>
                    )}
                    {cfg.actions.includes('split') && (
                      <label>
                        {t('拆分列名', 'Split by')}
                        <input
                          type="text"
                          maxLength={128}
                          value={cfg.column}
                          onChange={(e) => change({ column: e.target.value })}
                        />
                      </label>
                    )}
                  </div>
                )}
                {group === 'ai' && (
                  <p className="set-field-desc">
                    {t(
                      '点击 AI 菜单后会将所选文件内容交给当前模型处理，可能产生模型费用。',
                      'Choosing an AI action sends selected content to your model. Usage charges may apply.',
                    )}
                  </p>
                )}
              </div>
            )
          })}
          <div className="explorer-group">
            <div className="explorer-flex">
              <strong>
                {t('自定义 AI 快捷任务', 'Custom AI tasks')} · {cfg.custom.length}/{maxShortcuts}
              </strong>
              <button
                type="button"
                className="set-btn"
                disabled={cfg.custom.length >= maxShortcuts}
                onClick={add}
              >
                {t('＋ 添加任务', '＋ Add task')}
              </button>
            </div>
            {cfg.custom.map((row) => (
              <div className="explorer-custom" key={row.id}>
                <div className="explorer-flex">
                  <label>
                    <input
                      type="checkbox"
                      checked={row.enabled}
                      onChange={(e) => edit(row, { enabled: e.target.checked })}
                    />
                    {t('启用', 'Enabled')}
                  </label>
                  <input
                    type="text"
                    aria-label={t('菜单名称', 'Menu name')}
                    maxLength={40}
                    value={row.title}
                    placeholder={t('例如 提取合同要点', 'Menu title')}
                    onChange={(e) => edit(row, { title: e.target.value })}
                  />
                  <button
                    type="button"
                    className="explorer-manage"
                    onClick={() => change({ custom: cfg.custom.filter((c) => c !== row) })}
                  >
                    {t('移除', 'Remove')}
                  </button>
                </div>
                <textarea
                  aria-label={t('任务指令', 'Instructions')}
                  rows={3}
                  maxLength={4000}
                  value={row.prompt}
                  placeholder={t(
                    '描述如何处理所选文件，例如提取付款节点并整理成一个 Excel 表格。',
                    'Describe what to do with the selected files.',
                  )}
                  onChange={(e) => edit(row, { prompt: e.target.value })}
                />
                <div className="explorer-flex">
                  <select
                    aria-label={t('适用文件', 'Applies to')}
                    value={row.kind}
                    onChange={(e) => edit(row, { kind: e.target.value as ExplorerCustom['kind'] })}
                  >
                    <option value="all">{t('所有支持的文件', 'All supported files')}</option>
                    {Object.entries(familyNames).map(([k, name]) => (
                      <option key={k} value={k}>
                        {name[zh ? 0 : 1]}
                      </option>
                    ))}
                  </select>
                  <select
                    aria-label={t('任务结果', 'Result')}
                    value={row.deliver ? 'file' : 'answer'}
                    onChange={(e) => edit(row, { deliver: e.target.value === 'file' })}
                  >
                    <option value="file">{t('生成新文件', 'Save a new file')}</option>
                    <option value="answer">{t('仅回复到会话', 'Reply in chat')}</option>
                  </select>
                </div>
              </div>
            ))}
          </div>
        </fieldset>
      )}
      {(open || dirty || error || done) && (
        <footer className="explorer-flex">
          <span
            role={error ? 'alert' : 'status'}
            className={error ? 'explorer-error' : 'set-field-desc'}
          >
            {error || done}
          </span>
          {dirty && (
            <button
              type="button"
              className="set-btn"
              disabled={busy}
              onClick={() => {
                setDraft(state.settings)
                setError('')
                setDone('')
              }}
            >
              {t('撤销更改', 'Revert')}
            </button>
          )}
          <button
            type="button"
            className="set-btn primary"
            disabled={busy}
            onClick={() => void save()}
          >
            {busy ? t('正在应用…', 'Applying…') : t('应用菜单', 'Apply menu')}
          </button>
        </footer>
      )}
    </section>
  )
}
