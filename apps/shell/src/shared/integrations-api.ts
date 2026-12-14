import type {
  AgentId,
  AgentTarget,
  LegacySkillCopy,
  SkillInstallState,
  SkillInstallStatus,
} from '@genoffice/cli/agent-skills'
import type {
  SetupProfile,
  SetupReport,
  FeaturedAgentId,
  SetupMode,
  McpTarget,
} from '@genoffice/cli/agent-setup'
export type { SetupProfile, SetupReport, FeaturedAgentId, SetupMode, McpTarget }
import type { OrcaSkillCheck } from '@genoffice/cli/orca-discovery'
import type { LauncherDiscovery } from '@genoffice/cli/launcher-discovery'
import type { InstallOutcome } from '@genoffice/cli/install'
import type { FoundSkill, RecommendedSkill } from './found-skill'

export type { AgentId, AgentTarget, LegacySkillCopy, SkillInstallState, SkillInstallStatus }

export interface CliStatus extends InstallOutcome {
  discovery?: LauncherDiscovery
  /** directory holding the bigdogoffice launcher (what `~/.bigdogoffice/launcher` points at) */
  launcherDir: string
  /** app runs from a dmg / AppImage mount: the launcher path will not survive a restart */
  ephemeral: boolean
  /** version of the bundled command line */
  version: string
}

export interface IntegrationsStatus {
  profiles?: SetupProfile[]
  mcpLaunch?: import('@genoffice/cli/mcp-launch').McpLaunch
  cli: CliStatus
  /** version of the bundled skill (skills/bigdogoffice/SKILL.md front matter) */
  skillVersion: string
  /** lowest CLI version that skill describes */
  skillNeedsCli: string
  agents: Array<AgentTarget & { state: SkillInstallState }>
  /**
   * the per-tool copies the shared `.agents` row replaced: still read by their
   * tool, never updated again, and invisible in the agent rows above
   */
  legacy: LegacySkillCopy[]
}

export interface LegacySweepResult {
  /** the copies this app wrote and removed */
  removed: LegacySkillCopy[]
  /** the copies edited by hand: left in place, for the user to judge */
  kept: LegacySkillCopy[]
}

export interface IntegrationsApi {
  /** probe the CLI link and every detected agent's skills directory (no writes) */
  status(): Promise<IntegrationsStatus>
  /** Explicit user action; never called on application startup. */
  installCli(): Promise<InstallOutcome>
  setupAgent(id: FeaturedAgentId | 'all', mode?: SetupMode): Promise<SetupReport>
  checkMcp(): Promise<import('@genoffice/cli/agent-setup').McpProbe>
  checkOrcaMcp(): Promise<McpTarget>
  removeAgentMcp(id: Exclude<FeaturedAgentId, 'orca'>): Promise<McpTarget>
  repairLauncher(): Promise<LauncherDiscovery>
  checkOrca(): Promise<OrcaSkillCheck>
  installDetected(ids: AgentId[]): Promise<SkillInstallState[]>
  /** write the bundled skill into one agent's skills directory (or a picked folder) */
  installSkill(
    target: ({ agentId: AgentId } | { dir: string }) & { replace?: boolean },
  ): Promise<SkillInstallState>
  /** remove a skill this app wrote */
  uninstallSkill(agentId: AgentId): Promise<SkillInstallState>
  /** remove the stale per-tool skill copies this app wrote */
  sweepLegacySkillCopies(): Promise<LegacySweepResult>
  /** folder picker for "install elsewhere"; null when cancelled */
  pickSkillDir(title: string): Promise<string | null>
  /** save dialog + write of bigdogoffice-skill-<version>.zip; the saved path, null when cancelled */
  saveSkillZip(title: string): Promise<string | null>
  /** put text on the clipboard (paths, the manual PATH command) */
  copyText(text: string): Promise<void>
  /** the skills in GenOffice's own folder; nothing else is scanned */
  listSkills(): Promise<FoundSkill[]>
  /** the body of one listed SKILL.md, frontmatter stripped */
  skillBody(path: string): Promise<string>
  /** open-dialog for a skill folder, then copy it in; null when cancelled */
  importSkillFolder(title: string): Promise<FoundSkill | null>
  /** open-dialog for a skill zip or a single SKILL.md, then bring it in; null when cancelled */
  importSkillZip(title: string): Promise<FoundSkill | null>
  /** the skills GenOffice ships as suggestions, with each one's install state */
  listRecommendedSkills(): Promise<RecommendedSkill[]>
  /** copy (or, when outdated, replace) one recommended skill into our folder */
  installRecommendedSkill(name: string): Promise<FoundSkill>
  /** delete one of our skills by its folder name */
  removeSkill(name: string): Promise<void>
}

declare global {
  interface Window {
    aiOfficeIntegrations: IntegrationsApi
  }
}

export const INTEGRATIONS_CHANNELS = {
  installCli: 'integrations:install-cli',
  setupAgent: 'integrations:setup-agent',
  checkMcp: 'integrations:check-mcp',
  checkOrcaMcp: 'integrations:check-orca-mcp',
  removeAgentMcp: 'integrations:remove-agent-mcp',
  repairLauncher: 'integrations:repair-launcher',
  checkOrca: 'integrations:check-orca',
  installDetected: 'integrations:install-detected',
  status: 'integrations:status',
  listSkills: 'integrations:list-skills',
  skillBody: 'integrations:skill-body',
  importSkillFolder: 'integrations:import-skill-folder',
  importSkillZip: 'integrations:import-skill-zip',
  listRecommendedSkills: 'integrations:list-recommended-skills',
  installRecommendedSkill: 'integrations:install-recommended-skill',
  removeSkill: 'integrations:remove-skill',
  installSkill: 'integrations:install-skill',
  uninstallSkill: 'integrations:uninstall-skill',
  sweepLegacySkillCopies: 'integrations:sweep-legacy-skill-copies',
  pickSkillDir: 'integrations:pick-skill-dir',
  saveSkillZip: 'integrations:save-skill-zip',
  copyText: 'integrations:copy-text',
} as const
