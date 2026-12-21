import { useEffect, useState } from 'react'
import { MyLocation16Regular } from '@fluentui/react-icons'
import type { PetPose, PetPreferences } from '../../../shared/desktop-pet-api'
import { DogArt } from './DogArt'
import './pet-settings.css'

const demos: PetPose[] = [
  'wave',
  'read',
  'write',
  'think',
  'done',
  'sleep',
  'carry',
  'wait',
  'error',
  'drag',
  'idle',
  'listen',
  'send',
  'verify',
  'message',
  'reply',
  'remind',
  'pause',
  'land',
  'lie',
  'stretch',
  'scratch',
  'coffee',
  'peek',
  'walk',
  'voice',
]

export function PetSettings({ zh }: { zh: boolean }) {
  const api = window.desktopPetSettings
  const [value, setValue] = useState<PetPreferences | null>(null)
  const [pose, setPose] = useState(0)
  const [pending, setPending] = useState(false)
  const [failed, setFailed] = useState(false)
  useEffect(() => {
    if (!api) return
    let live = true
    let received = false
    const off = api.onChange((next) => {
      received = true
      if (live) setValue(next)
    })
    void api
      .read()
      .then((next) => {
        if (live && !received) setValue(next)
      })
      .catch(() => {
        if (live) setFailed(true)
      })
    return () => {
      live = false
      off()
    }
  }, [api])
  if (!api) return null

  const update = async (patch?: Partial<PetPreferences> | 'guide') => {
    if (pending) return
    setPending(true)
    setFailed(false)
    try {
      if (patch === 'guide') await api.startGuide()
      else if (patch) setValue(await api.configure(patch))
      else await api.locate()
    } catch {
      setFailed(true)
    } finally {
      setPending(false)
    }
  }
  const title = zh ? '大狗桌宠' : 'Desktop pet'
  return (
    <section className="pet-settings" aria-label={title}>
      <div className="pet-settings-hero">
        <div className="pet-settings-copy">
          <h4>{title}</h4>
          <p>
            {zh
              ? '拖入文件或文字。编辑器中按 Ctrl+Alt+G 引用选区，语音听写后可修改。'
              : 'Drop files or text. Use Ctrl+Alt+G in an editor to attach a selection. Review dictation before sending.'}
          </p>
          <div className="pet-settings-actions">
            <button
              type="button"
              role="switch"
              aria-label={title}
              className="set-switch"
              aria-checked={!!value?.enabled}
              disabled={pending || !value}
              onClick={() => void update({ enabled: !value?.enabled })}
            />
            <span>
              {!value
                ? zh
                  ? '读取中…'
                  : 'Loading…'
                : value.enabled
                  ? zh
                    ? '已启用'
                    : 'On'
                  : zh
                    ? '已关闭'
                    : 'Off'}
            </span>
            {value?.enabled && (
              <button
                type="button"
                className="pet-locate"
                disabled={pending}
                onClick={() => void update()}
              >
                <MyLocation16Regular aria-hidden="true" />
                {zh ? '找回桌宠' : 'Locate pet'}
              </button>
            )}
            {value?.enabled && (
              <button
                type="button"
                className="pet-guide-replay"
                disabled={pending}
                onClick={() => void update('guide')}
              >
                {zh ? '重新引导' : 'Run setup'}
              </button>
            )}
          </div>
        </div>
        <button
          className="pet-preview"
          type="button"
          aria-label={zh ? '预览下一个动作' : 'Preview next animation'}
          title={zh ? '点我换个动作' : 'Show another pose'}
          onClick={() => setPose((n) => (n + 1) % demos.length)}
        >
          <DogArt pose={demos[pose]} />
        </button>
      </div>
      {value?.enabled && (
        <div className="pet-settings-controls">
          <div className="pet-settings-actions">
            <span>{zh ? '大小' : 'Size'}</span>
            <div
              className="pet-size-picker"
              role="group"
              aria-label={zh ? '桌宠大小' : 'Desktop pet size'}
            >
              {(['small', 'medium', 'large'] as const).map((size, i) => (
                <button
                  key={size}
                  type="button"
                  aria-pressed={value.size === size}
                  disabled={pending}
                  onClick={() => void update({ size })}
                >
                  {(zh ? ['小', '中', '大'] : ['S', 'M', 'L'])[i]}
                </button>
              ))}
            </div>
          </div>
          <div className="pet-settings-actions">
            <span>{zh ? '任务与 Bot 提醒' : 'Task and Bot alerts'}</span>
            <button
              type="button"
              className="set-switch"
              role="switch"
              aria-label={zh ? '任务与 Bot 提醒' : 'Task and Bot alerts'}
              aria-checked={value.alerts}
              disabled={pending}
              onClick={() => void update({ alerts: !value.alerts })}
            />
          </div>
          {(['suggestions', 'wandering'] as const).map((option) => {
            const label =
              option === 'suggestions'
                ? zh
                  ? '主动建议'
                  : 'Work suggestions'
                : zh
                  ? '左右走动'
                  : 'Roaming'
            return (
              <div key={option} className="pet-settings-actions">
                <span>{label}</span>
                <button
                  type="button"
                  role="switch"
                  className="set-switch"
                  aria-label={label}
                  aria-checked={
                    value[option] !== false && (option !== 'suggestions' || value.alerts)
                  }
                  disabled={pending || (option === 'suggestions' && !value.alerts)}
                  onClick={() => void update({ [option]: value[option] === false })}
                />
              </div>
            )
          })}
        </div>
      )}
      {failed && (
        <p role="alert">
          {zh
            ? '桌宠设置暂时无法更新，请重试。'
            : 'Could not update desktop pet settings. Please retry.'}
        </p>
      )}
    </section>
  )
}
