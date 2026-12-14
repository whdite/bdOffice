import { createHash, randomUUID } from 'node:crypto'
import {
  existsSync,
  lstatSync,
  mkdirSync,
  rmdirSync,
  renameSync,
  unlinkSync,
  readFileSync,
  realpathSync,
  rmSync,
  statSync,
  writeFileSync,
} from 'node:fs'
import { homedir } from 'node:os'
import { dirname, join } from 'node:path'
import JSZip from 'jszip'

/**
 * Installing the bundled `bigdogoffice` skill into the coding agents found on this
 * machine, shared by Settings → Integrations and `bigdogoffice skill`. Every write
 * is a click in that pane or an explicit command; nothing installs on its own.
 * Pure functions over an injected home / env so the state table is
 * unit-testable without touching the real dotfolders.
 */

export const SKILL_NAME = 'bigdogoffice'

/** app-settings.json key under which every install this machine's BigDogOffice wrote is remembered */
export const LEDGER_KEY = 'agentSkillInstalls'

export type AgentId =
  | 'claude-code'
  | 'agents'
  | 'codex'
  | 'cursor'
  | 'gemini'
  | 'windsurf'
  | 'openclaw'
  | 'copilot'
  | 'opencode'
  | 'dsh'
  | 'orca'
  | 'antigravity'
  | 'grok'
  | 'pi'
  | 'kiro'
  | 'hermes'
  | 'workbuddy'

export interface AgentTarget {
  id: AgentId
  /** product name, shown as is (not translated) */
  label: string
  /** global skills directory the agent scans */
  skillsDir: string
  /** the products that read this shared directory, when the row stands for several */
  readers?: string[]
  /** Readers with an actual install hint on this host. */
  detectedReaders?: string[]
  aliases?: string[]
}

export type SkillInstallStatus =
  /** no bigdogoffice/ folder in the skills directory */
  | 'missing'
  /** written by this app, same version and bytes as the bundled skill */
  | 'installed'
  /** written by this app, older than the bundled skill */
  | 'outdated'
  /** written by this app, edited since (bytes differ from what was written) */
  | 'modified'
  /** our skill by front matter, but not written by this app (other host, npx, by hand) */
  | 'foreign'
  /** a newer skill version than the one bundled, whoever wrote it */
  | 'newer'
  /** bigdogoffice/ exists but does not hold our skill */
  | 'occupied'

export interface SkillInstallState {
  status: SkillInstallStatus
  /** `<skillsDir>/bigdogoffice/SKILL.md` */
  path: string
  installedVersion?: string
  /** installed version is older than the bundled one (foreign rows offer an update then) */
  older?: boolean
  /** Every packaged file is byte-identical, including a manual installation. */
  matchesBundle?: boolean
}

interface AgentDef {
  id: AgentId
  label: string
  /** the folder whose presence means the tool is installed */
  probe: (env: NodeJS.ProcessEnv, home: string) => string
  /** the skills directory, relative to the probe folder unless absolute */
  skills: (probe: string, env: NodeJS.ProcessEnv, home: string) => string
  /**
   * false for a row kept only so `agentConfigDir` still finds the dotfolder
   * (`bigdogoffice mcp` needs it): the tool reads `~/.agents/skills`, so installing
   * the skill there gets no per-tool row
   */
  skillsTarget: boolean
}

// Orca discovers the standard Agent Skills home and provider-specific
// homes. There is no separate product-owned .orca/skills tree.
function orcaHome(env: NodeJS.ProcessEnv, home: string) {
  const hints = [
    join(home, '.orca'),
    join(home, 'Library', 'Application Support', 'Orca'),
    join((!env.GENOFFICE_HOME && env.APPDATA) || join(home, 'AppData', 'Roaming'), 'orca'),
    join(env.XDG_CONFIG_HOME || join(home, '.config'), 'orca'),
  ]
  return hints.find(isDir) ?? hints[0]!
}

const AGENTS: readonly AgentDef[] = [
  {
    id: 'claude-code',
    label: 'Claude Code',
    probe: (env, home) => env.CLAUDE_CONFIG_DIR || join(home, '.claude'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    // the cross-tool skills directory: these tools read `~/.agents/skills` and
    // need no folder of their own, so one row installs for all of them
    id: 'agents',
    label: '.agents',
    probe: (env, home) => {
      const shared = join(home, '.agents')
      if (isDir(shared)) return shared
      const found = AGENTS.find((a) => !a.skillsTarget && isDir(a.probe(env, home)))
      return found ? found.probe(env, home) : shared
    },
    skills: (_p, _env, home) => join(home, '.agents', 'skills'),
    skillsTarget: true,
  },
  {
    id: 'windsurf',
    label: 'Windsurf',
    probe: (_env, home) => join(home, '.codeium', 'windsurf'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'openclaw',
    label: 'OpenClaw',
    probe: (_env, home) => join(home, '.openclaw'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'antigravity',
    label: 'Antigravity',
    probe: (_env, home) =>
      ['antigravity-cli', 'antigravity', 'config']
        .map((folder) => join(home, '.gemini', folder))
        .find(isDir) ?? join(home, '.gemini', 'config'),
    skills: (_p, _env, home) => join(home, '.gemini', 'config', 'skills'),
    skillsTarget: true,
  },
  {
    id: 'hermes',
    label: 'Hermes Agent',
    probe: (env, home) => env.HERMES_HOME || join(home, '.hermes'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'workbuddy',
    label: 'WorkBuddy',
    // WorkBuddy Desktop user skills are distinct from CodeBuddy project skills.
    probe: (_env, home) => join(home, '.workbuddy'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: true,
  },
  {
    id: 'codex',
    label: 'Codex',
    probe: (env, home) => env.CODEX_HOME || join(home, '.codex'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'cursor',
    label: 'Cursor',
    probe: (_env, home) => join(home, '.cursor'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'gemini',
    label: 'Gemini CLI',
    probe: (_env, home) => join(home, '.gemini'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'copilot',
    label: 'GitHub Copilot',
    probe: (_env, home) => join(home, '.copilot'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'opencode',
    label: 'OpenCode',
    probe: (env, home) => join(env.XDG_CONFIG_HOME || join(home, '.config'), 'opencode'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    // DSH_HOME (default ~/.dsh): the row exists so `agentConfigDir('dsh')`
    // finds the dotfolder and `bigdogoffice mcp` can write its Cordis patch
    id: 'dsh',
    label: 'DeepSeek Harness (dsh)',
    probe: (env, home) => env.DSH_HOME || join(home, '.dsh'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'orca',
    label: 'Orca',
    probe: orcaHome,
    skills: (_p, _env, home) => join(home, '.agents', 'skills'),
    skillsTarget: false,
  },
  {
    id: 'grok',
    label: 'Grok',
    probe: (env, home) => env.GROK_HOME || join(home, '.grok'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'pi',
    label: 'Pi',
    probe: (_env, home) => join(home, '.pi', 'agent'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
  {
    id: 'kiro',
    label: 'Kiro CLI',
    probe: (env, home) => env.KIRO_HOME || join(home, '.kiro'),
    skills: (p) => join(p, 'skills'),
    skillsTarget: false,
  },
]

const aliases: Record<string, AgentId> = {
  claude: 'claude-code',
  claudecode: 'claude-code',
  shared: 'agents',
  '.agents': 'agents',
  'github-copilot': 'copilot',
  'gemini-cli': 'gemini',
  deepseek: 'dsh',
  'deepseek-harness': 'dsh',
  'open-code': 'opencode',
  opencode2: 'opencode',
  agy: 'antigravity',
  'hermes-agent': 'hermes',
  'kiro-cli': 'kiro',
  'orca-ide': 'orca',
  'work-buddy': 'workbuddy',
}
export function skillAgentNames(): string[] {
  return [...AGENTS.map((a) => a.id), ...Object.keys(aliases)]
}
export function resolveSkillTarget(
  name: string,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
) {
  const requested = name.trim().toLowerCase()
  const id = Object.hasOwn(aliases, requested) ? aliases[requested] : requested
  const def = AGENTS.find((a) => a.id === id)
  if (!def) return null
  const physical = def.skillsTarget ? def : AGENTS.find((a) => a.id === 'agents')!
  const detected = agentPresent(def.id, env, home)
  return {
    reader: def.id,
    detected,
    target: target(physical, physical.probe(env, home), env, home),
  }
}

/**
 * The skills directories the layout before the shared `.agents` row wrote to.
 * Codex, Cursor, Gemini CLI, Copilot and OpenCode now read `~/.agents/skills`,
 * so a copy this app wrote in one of these folders is a stale duplicate: the
 * tool still finds it — Cursor loads `~/.codex` for compatibility, Gemini CLI
 * treats `~/.gemini/skills` as a tier of its own — and nothing ever updates
 * it again, while the pane reports the shared copy as current. Claude Code,
 * Windsurf and OpenClaw keep their own folders, so theirs are current.
 */
const LEGACY_SKILL_DIRS: readonly {
  id: AgentId
  dir: (env: NodeJS.ProcessEnv, home: string) => string
}[] = [
  { id: 'codex', dir: (env, home) => join(env.CODEX_HOME || join(home, '.codex'), 'skills') },
  { id: 'cursor', dir: (_env, home) => join(home, '.cursor', 'skills') },
  { id: 'gemini', dir: (_env, home) => join(home, '.gemini', 'skills') },
  { id: 'copilot', dir: (_env, home) => join(home, '.copilot', 'skills') },
  {
    id: 'opencode',
    dir: (env, home) => join(env.XDG_CONFIG_HOME || join(home, '.config'), 'opencode', 'skills'),
  },
]

/** The skills install targets, in pane order: the shared row first, per-tool rows after. */
export function agentIds(): AgentId[] {
  return AGENTS.filter((a) => a.skillsTarget).map((a) => a.id)
}

/** Install rows whose probe folder exists; the folder standing in for "installed" is a heuristic, so a stale one only adds a row. */
export function detectAgents(
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): AgentTarget[] {
  const out: AgentTarget[] = []
  for (const a of AGENTS) {
    if (!a.skillsTarget) continue
    const probe = a.probe(env, home)
    if (agentPresent(a.id, env, home)) out.push(target(a, probe, env, home))
  }
  return out
}

function target(a: AgentDef, probe: string, env: NodeJS.ProcessEnv, home: string): AgentTarget {
  const t: AgentTarget = { id: a.id, label: a.label, skillsDir: a.skills(probe, env, home) }
  if (a.id === 'agents') {
    const shared = AGENTS.filter((x) => !x.skillsTarget)
    t.readers = shared.map((x) => x.label)
    t.aliases = shared.map((x) => x.id)
    t.detectedReaders = shared.filter((x) => agentPresent(x.id, env, home)).map((x) => x.label)
  }
  return t
}

/** The label with the shared row's readers spelled out: `.agents (Codex, Cursor, …)`. */
export function agentDisplayLabel(t: AgentTarget): string {
  return t.readers ? `${t.label} (${t.readers.join(', ')})` : t.label
}

/** The dotfolder probed for `id` (env overrides applied): where the agent keeps its own config files. */
export function agentConfigDir(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): string | null {
  const a = AGENTS.find((x) => x.id === id)
  return a ? a.probe(env, home) : null
}

/** The product name for any id of the table, skills row or not. */
export function agentLabel(id: AgentId): string {
  return AGENTS.find((x) => x.id === id)?.label ?? id
}

/** Whether the dotfolder probed for `id` exists — the MCP twin of a detect row, for tools that install no skill row. */
export function agentPresent(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): boolean {
  const a = AGENTS.find((x) => x.id === id)
  if (!a) return false
  if (id === 'workbuddy' && !env.GENOFFICE_HOME && home === homedir()) {
    if (
      process.platform === 'win32' &&
      ((env.LOCALAPPDATA && isDir(join(env.LOCALAPPDATA, 'Programs', 'WorkBuddy'))) ||
        (env.APPDATA && isDir(join(env.APPDATA, 'WorkBuddy'))))
    )
      return true
    if (
      process.platform === 'darwin' &&
      (isDir('/Applications/WorkBuddy.app') || isDir(join(home, 'Applications', 'WorkBuddy.app')))
    )
      return true
  }
  if (
    (id === 'orca' || id === 'agents') &&
    env.ORCA_TERMINAL_HANDLE &&
    !env.GENOFFICE_HOME &&
    home === homedir()
  )
    return true
  return isDir(a.probe(env, home))
}

export function agentTarget(
  id: AgentId,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): AgentTarget | null {
  const a = AGENTS.find((x) => x.id === id)
  if (!a || !a.skillsTarget) return null
  return target(a, a.probe(env, home), env, home)
}

export interface SkillFrontmatter {
  name: string
  version: string
}

/** `name` and `metadata.version` from the YAML front matter; enough to tell our skill (and its version) from anything else. */
export function parseSkillFrontmatter(text: string): SkillFrontmatter | null {
  const m = /^---\r?\n([\s\S]*?)\r?\n---/.exec(text)
  if (!m) return null
  const name = /^name:\s*(\S+)\s*$/m.exec(m[1]!)?.[1]
  const version = /^\s+version:\s*['"]?(\d+\.\d+\.\d+)['"]?\s*$/m.exec(m[1]!)?.[1] ?? ''
  return name ? { name, version } : null
}

export function sha256(bytes: Uint8Array | string): string {
  return createHash('sha256').update(bytes).digest('hex')
}

/** semver-ish: numeric major.minor.patch; anything unparsable sorts lowest */
export function compareVersions(a: string, b: string): -1 | 0 | 1 {
  const pa = parts(a)
  const pb = parts(b)
  for (let i = 0; i < 3; i++) {
    if (pa[i]! < pb[i]!) return -1
    if (pa[i]! > pb[i]!) return 1
  }
  return 0
}

function parts(v: string): number[] {
  const m = /^(\d+)\.(\d+)\.(\d+)/.exec(v.trim())
  return m ? [Number(m[1]), Number(m[2]), Number(m[3])] : [-1, -1, -1]
}

export interface LedgerEntry {
  version: string
  sha256: string
  at: string
  channel: 'app' | 'zip' | 'cli'
  assets?: Partial<Record<SkillAsset, string>>
}

/** absolute SKILL.md path → what this app wrote there */
export type SkillLedger = Record<string, LedgerEntry>

export function ledgerFromSettings(settings: Record<string, unknown>): SkillLedger {
  const raw = settings[LEDGER_KEY]
  return raw && typeof raw === 'object' && !Array.isArray(raw) ? { ...(raw as SkillLedger) } : {}
}

export const skillAssets = ['references/commands.md', 'agents/openai.yaml'] as const
type SkillAsset = (typeof skillAssets)[number]

export interface BundledSkill {
  assets?: Partial<Record<SkillAsset, Uint8Array>>
  bytes: Uint8Array
  text: string
  version: string
  sha256: string
}

export function bundledSkillFrom(bytes: Uint8Array, entry?: string): BundledSkill {
  const text = Buffer.from(bytes).toString('utf-8')
  const fm = parseSkillFrontmatter(text)
  const skill: BundledSkill = {
    bytes,
    text,
    version: fm?.version ?? '0.0.0',
    sha256: sha256(bytes),
  }
  if (entry && text.includes('references/commands.md')) {
    if (fm?.name !== SKILL_NAME || !fm.version)
      throw new Error('Invalid bundled BigDogOffice skill.')
    skill.assets = {}
    // Explicit allowlist: never copy a developer's local files or a path from a document.
    for (const name of skillAssets) skill.assets[name] = readFileSync(join(dirname(entry), name))
  }
  return skill
}

export function skillFilePath(skillsDir: string): string {
  return join(skillsDir, SKILL_NAME, 'SKILL.md')
}

function safeEntry(path: string, directory: boolean) {
  try {
    const stat = lstatSync(path)
    if (
      stat.isSymbolicLink() ||
      (directory
        ? !stat.isDirectory()
        : !stat.isFile() || stat.nlink !== 1 || stat.size > 2 * 1024 * 1024)
    )
      throw new Error('Skill location contains an unsupported file or link: ' + path)
    return true
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code === 'ENOENT') return false
    throw error
  }
}

function inspectTree(skillsDir: string) {
  safeEntry(skillsDir, true)
  const dir = join(skillsDir, SKILL_NAME)
  if (!safeEntry(dir, true)) return false
  for (const name of skillAssets) {
    const path = join(dir, name)
    if (safeEntry(dirname(path), true)) safeEntry(path, false)
  }
  safeEntry(skillFilePath(skillsDir), false)
  return true
}

function ownedCopy(skillsDir: string, entry: LedgerEntry) {
  try {
    if (!inspectTree(skillsDir)) return false
    if (sha256(readFileSync(skillFilePath(skillsDir))) !== entry.sha256) return false
    return skillAssets.every((name) => {
      const hash = entry.assets?.[name]
      const file = join(skillsDir, SKILL_NAME, name)
      return !hash || !existsSync(file) || sha256(readFileSync(file)) === hash
    })
  } catch {
    return false
  }
}

export function readInstallState(
  skillsDir: string,
  bundled: BundledSkill,
  ledger: SkillLedger,
): SkillInstallState {
  const path = skillFilePath(skillsDir)
  const dir = dirname(path)
  try {
    if (!inspectTree(skillsDir)) return { status: 'missing', path }
    const bytes = readFileSync(path)
    const fm = parseSkillFrontmatter(bytes.toString('utf8'))
    if (!fm || fm.name !== SKILL_NAME) return { status: 'occupied', path }
    const installedVersion = fm.version
    const cmp = compareVersions(installedVersion, bundled.version)
    if (cmp > 0) return { status: 'newer', path, installedVersion }
    const ours = ledger[path]
    const matches =
      sha256(bytes) === bundled.sha256 &&
      skillAssets.every((name) => {
        const desired = bundled.assets?.[name]
        const item = join(dir, name)
        return !desired || (existsSync(item) && sha256(readFileSync(item)) === sha256(desired))
      })
    if (!ours)
      return {
        status: 'foreign',
        path,
        installedVersion,
        older: cmp < 0,
        ...(matches ? { matchesBundle: true } : {}),
      }
    const overwritten = skillAssets.some((name) => {
      const desired = bundled.assets?.[name]
      const item = join(dir, name)
      return (
        desired &&
        !ours.assets?.[name] &&
        existsSync(item) &&
        sha256(readFileSync(item)) !== sha256(desired)
      )
    })
    if (overwritten || !ownedCopy(skillsDir, ours))
      return { status: 'modified', path, installedVersion, older: cmp < 0 }
    if (!matches) return { status: 'outdated', path, installedVersion, older: true }
    return { status: 'installed', path, installedVersion }
  } catch {
    return { status: 'occupied', path }
  }
}

function replaceFile(path: string, bytes: Uint8Array) {
  const tmp = join(dirname(path), '.bigdog-' + randomUUID() + '.tmp')
  try {
    writeFileSync(tmp, bytes, { flag: 'wx', mode: 0o600 })
    renameSync(tmp, path)
  } finally {
    if (existsSync(tmp)) unlinkSync(tmp)
  }
}

function removeEmptyFolder(path: string) {
  // An editor or another manager may have placed other files in this folder.
  try {
    rmdirSync(path)
  } catch {
    /* never recursively remove a skill folder */
  }
}

/** Write references first, entry point last. Only known relative names are accepted. */
export function installSkill(
  skillsDir: string,
  bundled: BundledSkill,
  ledger: SkillLedger,
  channel: LedgerEntry['channel'] = 'app',
): string {
  const path = skillFilePath(skillsDir)
  const dir = dirname(path)
  inspectTree(skillsDir)
  if (existsSync(path) && readInstallState(skillsDir, bundled, ledger).status === 'occupied')
    throw new Error('Skill folder occupied: ' + dir)
  mkdirSync(dir, { recursive: true })
  const assets: Partial<Record<SkillAsset, string>> = {}
  for (const name of skillAssets) {
    const bytes = bundled.assets?.[name]
    if (!bytes) continue
    const item = join(dir, name)
    mkdirSync(dirname(item), { recursive: true })
    replaceFile(item, bytes)
    assets[name] = sha256(bytes)
  }
  replaceFile(path, bundled.bytes)
  ledger[path] = {
    version: bundled.version,
    sha256: bundled.sha256,
    at: new Date().toISOString(),
    channel,
    ...(Object.keys(assets).length ? { assets } : {}),
  }
  return path
}

/** A multi-destination operation has one preflight and one ledger write.
 * If a write fails, restore only files still matching this operation. */
export function installSkillBatch(
  dirs: readonly string[],
  skill: BundledSkill,
  ledger: SkillLedger,
  channel: LedgerEntry['channel'],
  save: (next: SkillLedger) => void,
  replace = false,
) {
  const plans = [...new Set(dirs)].map((dir) => ({
    dir,
    state: readInstallState(dir, skill, ledger),
  }))
  const rollback: Array<{ path: string; previous?: Buffer; written: string }> = []
  const created = new Set<string>()
  for (const { dir, state } of plans) {
    if (
      state.status === 'occupied' ||
      (!replace && !state.matchesBundle && ['foreign', 'modified', 'newer'].includes(state.status))
    )
      throw new Error('Skill needs review: ' + state.path)
    if (state.status === 'installed' || state.matchesBundle) continue
    const root = join(dir, SKILL_NAME)
    for (const [name, bytes] of [
      ...skillAssets.map((name) => [name, skill.assets?.[name]] as const),
      ['SKILL.md', skill.bytes] as const,
    ]) {
      if (!bytes) continue
      const path = join(root, name)
      if (!existsSync(root)) created.add(root)
      if (!existsSync(dirname(path))) created.add(dirname(path))
      rollback.push({
        path,
        written: sha256(bytes),
        ...(existsSync(path) ? { previous: readFileSync(path) } : {}),
      })
    }
  }
  const next = { ...ledger }
  try {
    for (const { dir, state } of plans) {
      if (state.status === 'installed' || state.matchesBundle) continue
      const current = readInstallState(dir, skill, ledger)
      if (current.status !== state.status || current.installedVersion !== state.installedVersion)
        throw new Error('Skill changed during install: ' + current.path)
      installSkill(dir, skill, next, channel)
      if (readInstallState(dir, skill, next).status !== 'installed')
        throw new Error('Skill verification failed: ' + state.path)
    }
    if (rollback.length) save(next)
    Object.assign(ledger, next)
  } catch (err) {
    const failed: string[] = []
    for (const item of rollback.reverse()) {
      try {
        if (
          !existsSync(item.path) ||
          !safeEntry(item.path, false) ||
          sha256(readFileSync(item.path)) !== item.written
        )
          continue
        if (item.previous) replaceFile(item.path, item.previous)
        else unlinkSync(item.path)
      } catch {
        failed.push(item.path)
      }
    }
    for (const path of [...created].reverse()) removeEmptyFolder(path)
    if (failed.length)
      throw new Error('Check installation files: ' + failed.join(', '), { cause: err })
    throw err
  }
  return plans.map(({ dir, state }) => ({
    dir,
    action:
      state.status === 'installed' || state.matchesBundle
        ? ('unchanged' as const)
        : ('written' as const),
  }))
}

export function uninstallSkill(skillsDir: string, ledger: SkillLedger): boolean {
  const path = skillFilePath(skillsDir)
  const entry = ledger[path]
  if (!entry) return false
  inspectTree(skillsDir)
  if (existsSync(path) && !ownedCopy(skillsDir, entry))
    throw new Error('The installed skill was modified; it was not removed.')
  for (const name of skillAssets) {
    const item = join(dirname(path), name)
    const hash = entry.assets?.[name]
    if (hash && existsSync(item) && sha256(readFileSync(item)) === hash) {
      unlinkSync(item)
      removeEmptyFolder(dirname(item))
    }
  }
  rmSync(path, { force: true })
  removeEmptyFolder(dirname(path))
  delete ledger[path]
  return true
}

/** Apply only verified removals. A failed settings update must not leave
 * registered folders empty or detach other agents from the shared copy. */
export function uninstallSkillBatch(
  dirs: readonly string[],
  ledger: SkillLedger,
  save: (next: SkillLedger) => void,
) {
  const next = { ...ledger }
  const undo: Array<{ dir: string; path: string; bytes: Buffer }> = []
  const targets = [...new Set(dirs)].filter((dir) => !!next[skillFilePath(dir)])
  if (!targets.length) return
  for (const dir of targets) {
    const entry = next[skillFilePath(dir)]!
    inspectTree(dir)
    if (existsSync(skillFilePath(dir)) && !ownedCopy(dir, entry))
      throw new Error('The installed skill was modified; it was not removed.')
    for (const name of ['SKILL.md', ...skillAssets] as const) {
      const file = join(dir, SKILL_NAME, name)
      const hash = name === 'SKILL.md' ? entry.sha256 : entry.assets?.[name]
      if (hash && existsSync(file)) {
        const bytes = readFileSync(file)
        if (sha256(bytes) !== hash) throw new Error('Skill changed during uninstall: ' + file)
        undo.push({ dir, path: file, bytes })
      }
    }
  }
  try {
    for (const dir of targets) uninstallSkill(dir, next)
    save(next)
    for (const dir of targets) delete ledger[skillFilePath(dir)]
  } catch (err) {
    const failed: string[] = []
    for (const item of undo.reverse()) {
      try {
        if (existsSync(item.path)) continue
        inspectTree(item.dir)
        mkdirSync(dirname(item.path), { recursive: true })
        writeFileSync(item.path, item.bytes, { flag: 'wx', mode: 0o600 })
      } catch {
        failed.push(item.path)
      }
    }
    if (failed.length) throw new Error('Check skill folders: ' + failed.join(', '), { cause: err })
    throw err
  }
}

export interface LegacySkillCopy {
  /** the tool whose dotfolder held the copy */
  agent: AgentId
  /** product name, shown as is */
  label: string
  /** the skills directory that holds the copy */
  skillsDir: string
  /** `<skillsDir>/bigdogoffice/SKILL.md` */
  path: string
  /** the copy still holds the bytes this app wrote */
  ours: boolean
}

export interface LegacySweep {
  /** the copies this app wrote and removed */
  removed: LegacySkillCopy[]
  /** the copies edited by hand: left in place, for the user to judge */
  kept: LegacySkillCopy[]
}

/**
 * The legacy per-tool copies this app wrote, read from the ledger. A path the
 * ledger does not know was not written by this app and is not ours to touch;
 * a ledger row whose file is already gone is dropped.
 */
export function findLegacySkillCopies(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): LegacySkillCopy[] {
  const out: LegacySkillCopy[] = []
  const shared = skillFilePath(join(home, '.agents', 'skills'))
  for (const legacy of LEGACY_SKILL_DIRS) {
    const skillsDir = legacy.dir(env, home)
    const path = skillFilePath(skillsDir)
    // A relocated agent home may be the shared directory itself.
    if (path === shared) continue
    if (existsSync(path) && existsSync(shared)) {
      try {
        if (realpathSync.native(path) === realpathSync.native(shared)) continue
      } catch {
        continue
      }
    }
    const entry = ledger[path]
    if (!entry) continue
    if (!existsSync(path)) {
      delete ledger[path]
      continue
    }
    const ours = ownedCopy(skillsDir, entry)
    out.push({ agent: legacy.id, label: agentLabel(legacy.id), skillsDir, path, ours })
  }
  return out
}

/**
 * Remove the legacy per-tool copies this app wrote. Only a copy the ledger
 * knows and whose bytes still match what was written goes: an edited copy is
 * the user's work, so it is kept and reported instead.
 */
export function sweepLegacySkillCopies(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): LegacySweep {
  const removed: LegacySkillCopy[] = []
  const kept: LegacySkillCopy[] = []
  for (const copy of findLegacySkillCopies(ledger, env, home)) {
    if (!copy.ours) {
      kept.push(copy)
      continue
    }
    const shared = ledger[skillFilePath(join(home, '.agents', 'skills'))]
    if (shared && compareVersions(ledger[copy.path]!.version, shared.version) > 0) {
      kept.push(copy)
      continue
    }
    uninstallSkill(copy.skillsDir, ledger)
    removed.push(copy)
  }
  return { removed, kept }
}

/**
 * Whether the shared `.agents` row holds a copy this app wrote. The legacy
 * copies are only removed once the current one is in place, so a machine never
 * goes from "the tool finds a skill" to "the tool finds nothing".
 */
export function currentSkillInstalled(
  ledger: SkillLedger,
  env: NodeJS.ProcessEnv = process.env,
  home = homedir(),
): boolean {
  const shared = AGENTS.find((a) => a.id === 'agents')
  if (!shared) return false
  const path = skillFilePath(shared.skills(shared.probe(env, home), env, home))
  const entry = ledger[path]
  return (
    !!entry &&
    ownedCopy(dirname(dirname(path)), entry) &&
    skillAssets.every((name) => !entry.assets?.[name] || existsSync(join(dirname(path), name)))
  )
}

/** `bigdogoffice/SKILL.md` inside a zip: the layout claude.ai and the desktop apps accept for an uploaded skill. */
export async function buildSkillZip(bundled: BundledSkill): Promise<Buffer> {
  const zip = new JSZip()
  // ZIP's DOS clock starts at 1980. The Unix epoch wraps to 2098.
  // Avoid implicit folder entries, which JSZip timestamps at export time.
  const options = { date: new Date(Date.UTC(1980, 0, 1)), createFolders: false }
  zip.file(`${SKILL_NAME}/SKILL.md`, bundled.bytes, options)
  for (const name of skillAssets) {
    const bytes = bundled.assets?.[name]
    if (bytes) zip.file(SKILL_NAME + '/' + name, bytes, options)
  }
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

function isDir(path: string): boolean {
  try {
    return statSync(path).isDirectory()
  } catch {
    return false
  }
}
