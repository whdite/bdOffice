import { useEffect, useState } from 'react'
import { Dropdown } from '@genoffice/ui'
import { ChevronDown16Regular, Search20Regular, Save20Regular } from '@fluentui/react-icons'
import { invalidApiKey } from '@genoffice/ai-provider/browser'
import {
  isCloudflareEndpoint,
  type DecisionEndpoint,
  type FileSearchSettings,
} from '../../shared/home-api'
import { useI18n } from './locale'

const services: Record<DecisionEndpoint, string> = {
  openrouter: 'Jev (OpenRouter)',
  direct: 'Jev (TypeSafe API)',
  perplexity: 'Perplexity Decider v1',
  'perplexity-v12': 'Perplexity Decider v1.2',
  'perplexity-flash': 'Perplexity Decider Flash v1.2',
  liquid: 'Liquid d1',
  'liquid-ultra': 'Liquid d1 Ultra',
  openai: 'OpenAI Decisions',
  gemini: 'Gemini Decision',
  cloudflare: 'Cloudflare Clef',
  'cloudflare-flash': 'Cloudflare Clef Flash',
  kev: 'Kev',
  rizzo: 'Rizzo',
  custom: 'Custom',
}

/** This is the document index's optional ranking service. It has a separate
 * persistence and test boundary from the internet search provider. */
export function LocalSearchOptions({ initiallyOpen }: { initiallyOpen: boolean }) {
  const { lang, t } = useI18n()
  const zh = lang.startsWith('zh')
  const [expanded, setExpanded] = useState(initiallyOpen)
  const [value, setValue] = useState<FileSearchSettings>()
  const [dirty, setDirty] = useState(false)
  const [busy, setBusy] = useState(false)
  const [result, setResult] = useState<{ ok: boolean; text: string }>()
  const [retry, setRetry] = useState(0)
  const [failed, setFailed] = useState(false)
  useEffect(() => {
    let alive = true
    if (!window.aiOffice.getFileSearchSettings) {
      setFailed(true)
      return
    }
    void window.aiOffice
      .getFileSearchSettings()
      .then((current) => {
        if (alive && current) {
          setValue(current)
          setFailed(false)
        }
      })
      .catch(() => {
        if (alive) setFailed(true)
      })
    return () => {
      alive = false
    }
  }, [retry])
  const edit = (patch: Partial<FileSearchSettings>) => {
    if (!value || busy) return
    setValue({ ...value, ...patch })
    setDirty(true)
    setResult(undefined)
  }
  const action = async (probe: boolean) => {
    if (!value || busy) return
    const key = value.keys[value.endpoint] ?? ''
    if (value.rerank && invalidApiKey(key)) {
      setResult({
        ok: false,
        text: zh ? '请检查 API Key 的字符。' : 'Check the characters in the API key.',
      })
      return
    }
    setBusy(true)
    setResult(undefined)
    try {
      if (probe) {
        const verdict = await window.aiOffice.testFileSearchRerank(value)
        const error = verdict.error === 'Enter an API key' && zh ? '请填写 API Key' : verdict.error
        setResult({
          ok: verdict.ok,
          text: verdict.ok
            ? zh
              ? '连接正常'
              : 'Connection OK'
            : error || (zh ? '连接失败' : 'Connection failed'),
        })
      } else {
        const saved = await window.aiOffice.setFileSearchSettings(value)
        setValue(saved)
        setDirty(false)
        setResult({ ok: true, text: zh ? '本地搜索设置已保存' : 'Saved' })
      }
    } catch {
      setResult({
        ok: false,
        text: zh ? '操作失败，请重试。' : 'Could not complete this action. Please retry.',
      })
    } finally {
      setBusy(false)
    }
  }
  const label = zh ? '本地文件搜索' : 'Local file search'
  return (
    <section className="local-search-options" aria-label={label}>
      <button
        className="local-search-head"
        type="button"
        aria-expanded={expanded}
        aria-controls="desktop-ranking"
        onClick={() => setExpanded(!expanded)}
      >
        <Search20Regular />
        <span>{label}</span>
        <small>
          {value?.rerank ? (zh ? '已启用排序' : 'Ranking on') : zh ? '默认本地检索' : 'Local index'}
        </small>
        <ChevronDown16Regular />
      </button>
      <div hidden={!expanded} id="desktop-ranking">
        {failed && (
          <button className="set-btn" type="button" onClick={() => setRetry((i) => i + 1)}>
            {zh ? '重新加载' : 'Try again'}
          </button>
        )}
        {value && (
          <>
            <div className="set-field">
              <div className="set-field-text">
                <div className="set-field-label">{t('setSearchRerank')}</div>
                <div className="set-field-desc">
                  {zh
                    ? '默认关闭。开启后，查询词、文件名、文件夹名和前 20 条结果的正文片段会发往所选服务。选择云端服务时，这些内容将离开本机。'
                    : 'Off by default. Ranking sends your query, file and folder names and excerpts from up to 20 matches to the selected service. Cloud services receive this data outside your computer.'}
                </div>
              </div>
              <button
                className="set-switch"
                type="button"
                aria-label={t('setSearchRerank')}
                role="switch"
                aria-checked={value.rerank}
                disabled={busy}
                onClick={() => edit({ rerank: !value.rerank })}
              />
            </div>
            {value.rerank && (
              <>
                <div className="set-field">
                  <div className="set-field-label">{t('setSearchRerankEndpoint')}</div>
                  <Dropdown
                    className="set-dd"
                    value={value.endpoint}
                    disabled={busy}
                    ariaLabel={t('setSearchRerankEndpoint')}
                    options={Object.entries(services).map(([id, name]) => ({
                      value: id,
                      label: id === 'custom' && zh ? '自定义' : name,
                    }))}
                    onPick={(endpoint) => edit({ endpoint: endpoint as DecisionEndpoint })}
                  />
                </div>
                {value.endpoint === 'custom' && (
                  <>
                    <label className="set-field">
                      <span className="set-field-label">{t('setSearchRerankCustomUrl')}</span>
                      <input
                        className="set-input"
                        value={value.customBaseUrl}
                        placeholder="https://…"
                        disabled={busy}
                        onChange={(e) =>
                          edit({
                            customBaseUrl: e.target.value.trim(),
                            keys: { ...value.keys, custom: '' },
                          })
                        }
                      />
                    </label>
                    <label className="set-field">
                      <span className="set-field-label">{t('setSearchRerankCustomModel')}</span>
                      <input
                        className="set-input"
                        value={value.customModel}
                        disabled={busy}
                        onChange={(e) => edit({ customModel: e.target.value })}
                      />
                    </label>
                  </>
                )}
                {isCloudflareEndpoint(value.endpoint) && (
                  <label className="set-field">
                    <span className="set-field-label">{t('setSearchRerankAccount')}</span>
                    <input
                      className="set-input"
                      disabled={busy}
                      value={value.cloudflareAccountId}
                      onChange={(e) => edit({ cloudflareAccountId: e.target.value.trim() })}
                    />
                  </label>
                )}
                {value.endpoint === 'cloudflare' && (
                  <label className="set-field">
                    <span className="set-field-label">{t('setSearchRerankCustomModel')}</span>
                    <input
                      className="set-input"
                      disabled={busy}
                      value={value.cloudflareModel}
                      onChange={(e) => edit({ cloudflareModel: e.target.value })}
                    />
                  </label>
                )}
                <label className="set-field">
                  <span className="set-field-label">{t('setAiApiKey')}</span>
                  <input
                    id="set-search-jev-key"
                    className="set-input"
                    disabled={busy}
                    autoComplete="off"
                    spellCheck={false}
                    type="password"
                    value={value.keys[value.endpoint] ?? ''}
                    onChange={(e) =>
                      edit({ keys: { ...value.keys, [value.endpoint]: e.target.value.trim() } })
                    }
                  />
                </label>
              </>
            )}
            <div className="local-search-actions">
              {result && (
                <span
                  className={'set-ai-status ' + (result.ok ? 'ok' : 'err')}
                  role={result.ok ? 'status' : 'alert'}
                >
                  {result.text}
                </span>
              )}
              {value.rerank && (
                <button
                  className="set-btn"
                  type="button"
                  disabled={busy}
                  onClick={() => void action(true)}
                >
                  {zh ? '测试排序服务' : 'Test ranking service'}
                </button>
              )}
              <button
                className="set-btn primary"
                type="button"
                disabled={busy || !dirty}
                onClick={() => void action(false)}
              >
                <Save20Regular />
                {zh ? '保存本地搜索' : 'Save local search'}
              </button>
            </div>
          </>
        )}
      </div>
    </section>
  )
}
