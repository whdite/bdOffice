// Keep the two sandboxed preloads self-contained. A shared runtime import
// would make Rollup emit a relative require() that the Electron sandbox rejects.
export const PET_SETTINGS_CHANNELS = {
  profile: 'desktop-pet:assistant-profile',
  saveProfile: 'desktop-pet:save-assistant-profile',
  profileChanged: 'desktop-pet:assistant-profile-changed',
  startGuide: 'desktop-pet:guide-start',
  settings: 'desktop-pet:settings',
  configure: 'desktop-pet:configure',
  locate: 'desktop-pet:locate',
  settingsChanged: 'desktop-pet:settings-changed',
} as const
