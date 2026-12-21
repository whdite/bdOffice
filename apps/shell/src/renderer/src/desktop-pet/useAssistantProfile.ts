import { useEffect, useState } from 'react'
import type { AssistantProfile } from '../../../shared/assistant-memory'

export function useAssistantProfile() {
  const [profile, setProfile] = useState<AssistantProfile | null>()
  useEffect(() => {
    const api = window.desktopPetSettings
    if (!api?.profile) return
    let live = true
    let received = false
    const off = api.onProfile((next) => {
      received = true
      if (live) setProfile(next)
    })
    void api
      .profile()
      .then((next) => {
        if (live && !received) setProfile(next)
      })
      .catch(() => {
        if (live && !received) setProfile(null)
      })
    return () => {
      live = false
      off()
    }
  }, [])
  return profile
}
