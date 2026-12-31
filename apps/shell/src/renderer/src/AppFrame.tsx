import type { DesktopPresentation } from '../../shared/desktop-presentation'
import { WhatsNew } from './WhatsNew'
import { useEffect, useState, useCallback, useRef } from 'react'
import { Home } from './Home'
import { Onboarding } from './Onboarding'
import { TabBar } from './TabBar'
import { OPEN_ONBOARDING } from './onboarding-copy'
import type { OnboardingChoice } from '../../shared/connection-setup-api'
import type { TelemetryStatus } from '../../shared/telemetry-protocol'
import { TelemetryNotice } from './TelemetryNotice'
import { TELEMETRY_PREFERENCE_CHANGED } from './telemetry-copy'
interface AppFrameProps {
  /** resolved before first paint (main.tsx) so home never flashes under the overlay */
  initialOnboardingSeen: boolean
  initialDesktop?: DesktopPresentation
}

export function AppFrame({ initialOnboardingSeen, initialDesktop }: AppFrameProps) {
  const [releaseOpen, setReleaseOpen] = useState(initialDesktop?.showRelease === true)
  const [tabsReady, setTabsReady] = useState(false)
  const [noticeReady, setNoticeReady] = useState(false)
  const marked = useRef(false)
  const remember = useCallback(() => {
    if (marked.current) return
    marked.current = true
    void window.aiOffice.rememberRelease().catch(() => {
      marked.current = false
    })
  }, [])
  const [homeActive, setHomeActive] = useState(true)
  const [decorate, setDecorate] = useState(false)
  useEffect(() => {
    let generation = 0
    const refresh = () => {
      const request = ++generation
      if (document.hidden) {
        setDecorate(false)
        return
      }
      void window.aiOffice
        .isMemorySaverActive?.()
        .then((saving) => {
          if (generation === request) setDecorate(!saving)
        })
        .catch(() => {
          if (generation === request) setDecorate(false)
        })
    }
    refresh()
    document.addEventListener('visibilitychange', refresh)
    window.addEventListener('bdo-performance-changed', refresh)
    return () => {
      generation++
      document.removeEventListener('visibilitychange', refresh)
      window.removeEventListener('bdo-performance-changed', refresh)
    }
  }, [])
  const [showOnboarding, setShowOnboarding] = useState(!initialOnboardingSeen)
  const [connectionOnly, setConnectionOnly] = useState(false)
  const [telemetryStatus, setTelemetryStatus] = useState<TelemetryStatus | null>(null)
  useEffect(() => {
    let alive = true
    const refresh = () => {
      if (!window.aiOffice.getTelemetryStatus) {
        setNoticeReady(true)
        return
      }
      void window.aiOffice
        .getTelemetryStatus()
        .then((status) => {
          if (alive) setTelemetryStatus(status)
        })
        .catch(() => {})
        .finally(() => {
          if (alive) setNoticeReady(true)
        })
    }
    refresh()
    window.addEventListener(TELEMETRY_PREFERENCE_CHANGED, refresh)
    return () => {
      alive = false
      window.removeEventListener(TELEMETRY_PREFERENCE_CHANGED, refresh)
    }
  }, [])
  useEffect(() => {
    const open = (event: Event) => {
      setConnectionOnly(
        (event as CustomEvent<{ connectionOnly?: boolean }>).detail?.connectionOnly === true,
      )
      setShowOnboarding(true)
    }
    window.addEventListener(OPEN_ONBOARDING, open)
    return () => window.removeEventListener(OPEN_ONBOARDING, open)
  }, [])
  useEffect(() => {
    const applyTabs = (tabs: Awaited<ReturnType<typeof window.aiOfficeTabs.list>>) => {
      const active = tabs.find((tab) => tab.active)
      const home = !active || active.kind === 'home'
      if (!home && marked.current) setReleaseOpen(false)
      setHomeActive(home)
      setTabsReady(true)
    }
    let alive = true,
      changed = false
    const off = window.aiOfficeTabs.onChanged((tabs) => {
      changed = true
      applyTabs(tabs)
    })
    void window.aiOfficeTabs
      .list()
      .then((tabs) => {
        if (alive && !changed) applyTabs(tabs)
      })
      .catch(() => {
        if (alive) setTabsReady(true)
      })
    return () => {
      alive = false
      off()
    }
  }, [])

  const openAi = () => {
    void window.aiOfficeWorkspaceAgent?.openHome()
  }

  const finishOnboarding = async (choice: OnboardingChoice): Promise<boolean> => {
    try {
      const persisted = await window.aiOffice.setOnboardingSeen(choice)
      if (!persisted) return false
      setShowOnboarding(false)
      return true
    } catch {
      return false
    }
  }

  const showLog =
    homeActive &&
    tabsReady &&
    noticeReady &&
    releaseOpen &&
    !showOnboarding &&
    !telemetryStatus?.noticeRequired
  return (
    <div className="app-frame">
      <TabBar onToggleChat={openAi} />
      {/* docs/sheets tabs render as WebContentsView children of this window, positioned
       * by the main process to cover this area — only Home paints its own content here. */}
      <div
        className="app-frame-content"
        data-hero-motion={
          decorate && homeActive && tabsReady && !showOnboarding && !showLog ? 'on' : 'off'
        }
        inert={showLog || showOnboarding}
        style={{
          visibility: homeActive ? 'visible' : 'hidden',
          containerType: 'inline-size',
        }}
      >
        <Home
          allowStarPrompt={
            homeActive &&
            tabsReady &&
            noticeReady &&
            !showOnboarding &&
            !showLog &&
            !telemetryStatus?.noticeRequired
          }
        />
      </div>
      {showOnboarding && homeActive && (
        <Onboarding
          version={initialDesktop?.version}
          connectionOnly={connectionOnly}
          onDone={finishOnboarding}
        />
      )}
      {showLog && (
        <WhatsNew
          version={initialDesktop?.version ?? ''}
          onShown={remember}
          onClose={() => {
            remember()
            setReleaseOpen(false)
          }}
        />
      )}
      {homeActive && !showOnboarding && telemetryStatus?.noticeRequired && (
        <TelemetryNotice
          status={telemetryStatus}
          onAccept={async (experience) => {
            const saved = await window.aiOffice.acceptTelemetryNotice?.(experience)
            if (saved) {
              setTelemetryStatus({
                ...telemetryStatus,
                noticeRequired: false,
                noticeAccepted: true,
                experienceEnabled: experience,
              })
              window.dispatchEvent(new Event(TELEMETRY_PREFERENCE_CHANGED))
            }
            return saved === true
          }}
        />
      )}
    </div>
  )
}
