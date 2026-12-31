// Shared by the packager, runtime diagnostics and the integrations panel.
// Compare the numeric release triplet, retaining the chosen build's exact
// suffix. A standalone workspace build carries only the package version.
export function bundledCliVersionFor(packageVersion, appVersion) {
  const parse = (v) => {
    if (typeof v !== 'string' || !/^\d+\.\d+\.\d+(?:-[\da-zA-Z.-]+)?(?:\+[\da-zA-Z.-]+)?$/.test(v))
      return null
    const parts = v.split(/[.+-]/, 3).map(Number)
    return parts.every(Number.isSafeInteger) ? parts : null
  }
  const cli = parse(packageVersion)
  if (!cli) return null
  if (appVersion === undefined) return packageVersion
  const app = parse(appVersion)
  if (!app) return null
  for (let i = 0; i < 3; i++) {
    if (cli[i] !== app[i]) return cli[i] > app[i] ? packageVersion : appVersion
  }
  return appVersion
}
