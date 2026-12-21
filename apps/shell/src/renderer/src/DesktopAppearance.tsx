import { useState } from 'react'
import {
  Checkmark16Filled,
  Desktop20Regular,
  WeatherMoon20Regular,
  WeatherSunny20Regular,
} from '@fluentui/react-icons'
import type { UiTheme } from '../../shared/home-api'
import {
  DEFAULT_DESKTOP_PALETTE,
  DESKTOP_PALETTES,
  isDesktopPalette,
  type DesktopPalette,
} from '../../shared/desktop-presentation'
import { useI18n } from './locale'

const swatches: Record<DesktopPalette, [string, string]> = {
  ink: ['墨炭琥珀', 'Ink'],
  ocean: ['海湾蓝', 'Ocean'],
  teal: ['松石青', 'Jade'],
  iris: ['鸢尾紫', 'Iris'],
  amber: ['琥珀橙', 'Amber'],
  rose: ['玫瑰红', 'Rose'],
  graphite: ['石墨灰', 'Graphite'],
}

export function DesktopAppearance({
  theme,
  onTheme,
  busy,
}: {
  theme: UiTheme
  onTheme: (mode: UiTheme) => void
  busy: boolean
}) {
  const { t, lang } = useI18n(),
    zh = lang.startsWith('zh')
  const [palette, setPalette] = useState<DesktopPalette>(() => {
    const value = document.documentElement.dataset.desktopPalette
    return isDesktopPalette(value) ? value : DEFAULT_DESKTOP_PALETTE
  })
  const [pending, setPending] = useState(false)
  const [error, setError] = useState(false)
  const choose = async (value: DesktopPalette) => {
    if (value === palette || pending) return
    setPending(true)
    setError(false)
    try {
      await window.aiOffice.setDesktopPalette(value)
      document.documentElement.dataset.desktopPalette = value
      setPalette(value)
    } catch {
      setError(true)
    } finally {
      setPending(false)
    }
  }
  const modes = [
    ['light', t('themeLight'), WeatherSunny20Regular],
    ['dark', t('themeDark'), WeatherMoon20Regular],
    ['system', t('themeSystem'), Desktop20Regular],
  ] as const
  return (
    <section className="desk-appearance" aria-label={zh ? '外观' : 'Appearance'}>
      <div className="desk-appearance-head">
        <h4>{t('theme')}</h4>
        <span>{zh ? '自动或手动切换明暗' : 'Choose how the app follows your display'}</span>
      </div>
      <div className="desk-modes" role="radiogroup" aria-label={t('theme')}>
        {modes.map(([mode, label, Icon]) => (
          <label key={mode} className="desk-mode-option" data-mode={mode}>
            <input
              type="radio"
              name="desktop-brightness"
              value={mode}
              disabled={busy}
              checked={theme === mode}
              onChange={() => onTheme(mode)}
            />
            <span className="desk-preview" aria-hidden="true">
              <i />
              <i />
              <i />
              <i />
              <i />
            </span>
            <span className="desk-mode-label">
              <Icon aria-hidden="true" />
              {label}
              {theme === mode && <Checkmark16Filled aria-hidden="true" />}
            </span>
          </label>
        ))}
      </div>
      <div className="desk-palette-line">
        <div>
          <h4>{zh ? '桌面配色' : 'Desktop palette'}</h4>
          <p>{zh ? '仅用于首页、工作台和设置' : 'Home, workspaces and settings only'}</p>
        </div>
        <div
          className="desk-swatches"
          role="radiogroup"
          aria-label={zh ? '桌面配色' : 'Desktop palette'}
        >
          {DESKTOP_PALETTES.map((key) => (
            <label
              className="desk-swatch"
              key={key}
              data-paint={key}
              title={swatches[key][zh ? 0 : 1]}
            >
              <input
                type="radio"
                name="desktop-palette"
                value={key}
                disabled={pending}
                checked={palette === key}
                onChange={() => void choose(key)}
              />
              <span className="desk-swatch-spot">
                {key === palette && <Checkmark16Filled aria-hidden="true" />}
              </span>
              <span>{swatches[key][zh ? 0 : 1]}</span>
            </label>
          ))}
        </div>
      </div>
      {error && (
        <span role="alert">
          {zh ? '未能保存配色，请重试。' : 'Could not save this palette. Try again.'}
        </span>
      )}
    </section>
  )
}
