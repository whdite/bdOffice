import { randomUUID } from 'node:crypto'
import { mkdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import {
  agentDisplayLabel,
  agentIds,
  agentTarget,
  bundledSkillFrom,
  buildSkillZip,
  currentSkillInstalled,
  detectAgents,
  findLegacySkillCopies,
  installSkillBatch,
  LEDGER_KEY,
  ledgerFromSettings,
  readInstallState,
  resolveSkillTarget,
  skillAgentNames,
  sweepLegacySkillCopies,
  uninstallSkillBatch,
  type AgentTarget,
  type BundledSkill,
  type LegacySkillCopy,
  type SkillLedger,
} from '../agent-skills'
import { flagBool, flagString } from '../args'
import { assertAllowed, resolveOutput, writeOutput } from '../fs'
import { genofficeUserDataDir } from '../gui'
import { inspectLauncherDiscovery, skillHome, writeLauncherFile } from '../launcher-discovery'
import type { CommandContext, CommandDef } from '../registry'
import { bundledSkillPath, packagedResourcesDir } from '../resources'
import { CliError, EXIT, type Warning } from '../result'
import { didYouMean } from '../suggest'
import { launcherPath } from './install'
import { checkOrcaSkill } from '../orca-discovery'
import { setupAgents, isFeatured, type SetupMode } from '../agent-setup'

const verbs = ['list', 'doctor', 'setup', 'install', 'uninstall', 'pack', 'path']
function invalid(message: string): never {
  throw new CliError(EXIT.usage, message, undefined, { reason: 'invalid_argument' })
}

export const skillCommand: CommandDef = {
  name: 'skill',
  summary:
    'Use skill setup to configure the Skill, local CLI or MCP for Claude Code, Codex, Orca, OpenCode, WorkBuddy and other agents.',
  usage:
    'skill list | doctor [agent...] | setup <agent...|all> [--mode skill|mcp|both] [--orca-approval <fingerprint>] | install <agent...|all> | uninstall <agent...|all> | pack --out <skill.zip> | path',
  options: [
    {
      name: 'mode',
      value: 'skill|mcp|both',
      description:
        'setup only. Skill + user CLI (default), local MCP only, or both for the five featured assistants',
    },
    {
      name: 'orca-approval',
      value: 'fingerprint',
      description:
        'only for setup orca --mode mcp, after reviewing the exact declarative plugin and its local MCP command',
    },
    {
      name: 'verify',
      description:
        'skill doctor orca only: query the local Orca skill catalog without starting a chat',
    },
    { name: 'list', description: 'same as skill list' },
    {
      name: 'dir',
      value: 'path',
      description: 'use a custom skills directory instead of agent names',
    },
    { name: 'dry-run', description: 'preview setup, install or uninstall without changing files' },
    { name: 'out', value: 'file', description: 'destination for a portable skill ZIP' },
    {
      name: 'force',
      description:
        'install even if undetected or replace a known modified, newer or external copy. Never replaces unrelated files.',
    },
  ],
  async run(args, ctx) {
    const [verb = 'list', ...names] = args.positionals
    if (flagBool(args, 'list') && verb !== 'list') invalid('Use --list on its own.')
    if (!verbs.includes(verb))
      throw new CliError(
        EXIT.usage,
        'unknown skill subcommand: ' + verb,
        { supported: verbs },
        {
          reason: 'invalid_argument',
          suggestion: 'use skill ' + (didYouMean(verb, verbs) ?? 'list'),
        },
      )
    const mode = (flagString(args, 'mode') ?? 'skill') as SetupMode
    if (
      flagBool(args, 'mode') &&
      (verb !== 'setup' || !flagString(args, 'mode') || !['mcp', 'both', 'skill'].includes(mode))
    )
      invalid('Use skill setup --mode skill, mcp or both.')
    const approval = flagString(args, 'orca-approval')
    if (
      flagBool(args, 'orca-approval') &&
      (!approval ||
        !/^ap1-[a-f0-9]{32}$/.test(approval) ||
        verb !== 'setup' ||
        mode !== 'mcp' ||
        names.length !== 1 ||
        names[0] !== 'orca' ||
        flagBool(args, 'dry-run'))
    )
      invalid(
        'Only pass the fingerprint you reviewed to skill setup orca --mode mcp --orca-approval <fingerprint>.',
      )
    const verify = flagBool(args, 'verify')
    if (
      verify &&
      (verb !== 'doctor' || !names.some((n) => ['orca', 'orca-ide'].includes(n.toLowerCase())))
    )
      invalid('Use skill doctor orca --verify to check the local Orca catalog.')
    const dir = flagString(args, 'dir')
    const out = flagString(args, 'out')
    if (
      flagBool(args, 'dir') &&
      (!dir?.trim() || names.length || !['install', 'uninstall', 'doctor'].includes(verb))
    )
      invalid('Use --dir <skills directory> instead of agent names.')
    if (flagBool(args, 'out') && verb !== 'pack') invalid('--out requires skill pack.')
    if (flagBool(args, 'dry-run') && !['setup', 'install', 'uninstall'].includes(verb))
      invalid('--dry-run requires setup, install or uninstall.')
    if (flagBool(args, 'force') && !['install', 'pack'].includes(verb))
      invalid('--force only applies to install or pack.')
    if (names.length && ['list', 'path', 'pack'].includes(verb))
      invalid('Unexpected target for skill ' + verb)
    const path = bundledSkillPath()
    if (!path) throw new CliError(EXIT.app, 'Bundled bigdogoffice skill not found.')
    const skill = bundledSkillFrom(readFileSync(path), path)
    const files = ['SKILL.md', ...Object.keys(skill.assets ?? {})]
    if (verb === 'path') return { summary: path, detail: { path, version: skill.version, files } }
    if (verb === 'pack') {
      if (!out || !out.toLowerCase().endsWith('.zip')) invalid('Use skill pack --out <skill.zip>.')
      const outputPath = resolveOutput(out, ctx, { fresh: true, force: flagBool(args, 'force') })
      writeOutput(outputPath, await buildSkillZip(skill))
      return {
        outputPath,
        summary: 'Exported bigdogoffice ' + skill.version,
        detail: { files: files.map((f) => 'bigdogoffice/' + f) },
      }
    }
    const ledger = ledgerFromSettings(readSettings(ctx.env))
    const home = skillHome(ctx.env)
    const bin = launcherPath()
    if (verb === 'setup') {
      if (!names.length || names.length > 32 || (names.length > 1 && names.includes('all')))
        invalid('Use skill setup <agent...|all>.')
      for (const name of names)
        if (name !== 'all' && !resolveSkillTarget(name, ctx.env, home))
          throw new CliError(
            EXIT.usage,
            'Unknown assistant: ' + name,
            { supported: skillAgentNames() },
            { reason: 'unsupported', suggestion: 'run bigdogoffice skill list --json' },
          )
      if (
        mode !== 'skill' &&
        names.some(
          (name) => name !== 'all' && !isFeatured(resolveSkillTarget(name, ctx.env, home)?.reader),
        )
      )
        invalid(
          'For MCP setup choose claude-code, codex, orca, opencode or workbuddy. See mcp list for other clients.',
        )
      if (!bin) throw new CliError(EXIT.app, 'Cannot locate the BigDogOffice launcher.')
      const dryRun = flagBool(args, 'dry-run')
      if (!dryRun) {
        assertAllowed(settingsPath(ctx.env), ctx.env, 'write')
        if (ctx.env.GENOFFICE_ALLOWED_ROOTS || ctx.env.GENOFFICE_ALLOWED_WRITE_ROOTS)
          throw new CliError(
            EXIT.file,
            'A folder-limited session cannot change host integrations or the user PATH.',
            undefined,
            { reason: 'outside_allowed_roots' },
          )
      }
      const setup = await setupAgents(names, {
        env: ctx.env,
        cliDir: dirname(bin),
        skill,
        ledger,
        saveLedger: (next) => writeLedger(ctx.env, next),
        channel: 'cli',
        dryRun,
        mode,
        confirmOrca: async (grant) => !!approval && approval === grant.fingerprint,
        assertWrite: (file) => {
          assertAllowed(file, ctx.env, 'write')
        },
      })
      const grant = setup.mcp?.targets.find((t) => t.grant)?.grant
      const review = grant
        ? [
            'Review ' +
              grant.plugin +
              ' ' +
              grant.version +
              '. It adds one stdio server to local Orca and no worker or extra capabilities.',
            JSON.stringify(grant.launch),
            'Only after agreeing to this access, run bigdogoffice skill setup orca --mode mcp --orca-approval ' +
              grant.fingerprint,
          ]
        : []
      const detail = { bundled_version: skill.version, ...setup, ...(grant ? { review } : {}) }
      const summary = [
        dryRun
          ? 'Preview only. ' +
            (mode === 'mcp'
              ? 'Register local MCP only.'
              : mode === 'both'
                ? 'Configure Skill, CLI, user PATH and local MCP.'
                : 'Setup installs the Skill and configures the user CLI and PATH.')
          : setup.status === 'ready'
            ? mode === 'mcp'
              ? 'Registered and checked local MCP. Start a new chat.'
              : mode === 'both'
                ? 'Skill, CLI and MCP are ready. Start a new terminal or chat.'
                : 'BigDogOffice Skill and CLI are ready. Start a new terminal or chat.'
            : 'Check the remaining integration steps.',
        ...setup.targets.map(
          (t) => t.readers.join(', ') + ' · ' + (dryRun ? t.action : t.status) + ' · ' + t.path,
        ),
        'CLI · ' + setup.cli.launcher.launcher,
        ...(dryRun || mode === 'mcp' ? [] : ['PATH · ' + setup.cli.pathStatus]),
        ...(setup.mcp?.targets ?? []).map(
          (t) =>
            'MCP · ' +
            t.id +
            ' · ' +
            (dryRun ? t.action : t.status) +
            ' · ' +
            (t.file ?? 'Orca local plugin'),
        ),
        ...(setup.mcp?.probe
          ? ['MCP tools · ' + setup.mcp.probe.tools + ' · ' + setup.mcp.probe.state]
          : []),
        ...review,
        ...(setup.orca ? ['Orca · ' + setup.orca.state] : []),
        ...setup.issues,
      ].join('\n')
      if (setup.status === 'blocked')
        throw new CliError(
          setup.issues.includes('protected') ? EXIT.file : EXIT.app,
          summary,
          detail,
          { reason: setup.issues.includes('protected') ? 'output_exists' : 'app_unavailable' },
        )
      return {
        summary,
        detail,
        ...(setup.status === 'partial' ? { status: 'partial' as const } : {}),
      }
    }
    const discovery = () => inspectLauncherDiscovery(bin ? dirname(bin) : '', ctx.env)
    const detected = detectAgents(ctx.env, home)
    const warnings: Warning[] = []
    const collected = targetsFor(verb, names, dir, ctx, detected)
    const describe = (dest: Destination) => entry(dest, skill, ledger)
    const agents = collected.map(describe)
    const base = { bundled_version: skill.version, skill_path: path }
    if (verb === 'list' || verb === 'doctor') {
      const legacy = findLegacySkillCopies(ledger, ctx.env, home).map(legacyRow)
      const launcher = discovery()
      const selected = agents.filter((a) => a.detected || verb === 'doctor')
      const found = selected.filter((a) => a.up_to_date)
      const reachable = launcher.onPath || ['current', 'other'].includes(launcher.state)
      const catalog = verify ? await checkOrcaSkill(ctx.env) : undefined
      const ready =
        reachable &&
        selected.length > 0 &&
        selected.every((a) => a.matches_bundle) &&
        (!catalog || catalog.shared)
      const suggestions: string[] = []
      if (catalog && !catalog.shared)
        suggestions.push(
          'Orca catalog: ' +
            catalog.state +
            '. Check the local Orca session and shared skills directory.',
        )
      if (!reachable)
        suggestions.push('Repair the CLI discovery file in BigDogOffice Settings → Integrations.')
      for (const row of selected) {
        if (row.status === 'missing' || row.status === 'outdated')
          suggestions.push(
            row.agent
              ? 'bigdogoffice skill install ' + row.agent + ' --dry-run --json'
              : 'Check the selected skills directory and run skill install --dir there.',
          )
        else if (!row.matches_bundle)
          suggestions.push('Review ' + row.status + ' copy: ' + row.path)
      }
      const orca = selected.some(
        (a) => a.requested?.includes('orca') || a.detected_readers?.includes('Orca'),
      )
      const command =
        launcher.onPath || !launcher.available
          ? 'bigdogoffice'
          : process.platform === 'win32'
            ? "& '" + launcher.launcher.replaceAll("'", "''") + "'"
            : "'" + launcher.launcher.replaceAll("'", "'\\''") + "'"
      const validation = [
        ...(orca ? ['orca skills installed --environment local --json'] : []),
        command + ' capabilities --json',
      ]
      const summary =
        verb === 'doctor'
          ? [
              ready ? 'Local skill files and launcher found' : 'Check the local skill setup',
              ...selected.map(
                (a) => (a.requested?.join(', ') || a.label) + ' · ' + a.status + ' · ' + a.path,
              ),
              'launcher ' + launcher.state + ' · ' + launcher.file,
              ...(catalog ? ['Orca · ' + catalog.state] : []),
              ...suggestions,
              ...validation,
            ].join('\n')
          : [
              selected.length
                ? selected.length +
                  ' agent(s) detected, ' +
                  found.length +
                  ' with current skill: ' +
                  selected.map((a) => a.label + ' ' + (a.installed_version ?? '-')).join(', ')
                : 'no coding agent detected on this machine',
              legacy.length ? legacy.length + ' legacy per-tool skill copy/copies left over' : '',
            ]
              .filter(Boolean)
              .join('; ')
      return {
        summary,
        detail: {
          ...base,
          agents,
          legacy,
          launcher,
          ready,
          validation,
          suggestions,
          supported: skillAgentNames(),
          ...(catalog ? { orca: catalog } : {}),
        },
      }
    }
    const removing = verb === 'uninstall'
    const force = flagBool(args, 'force'),
      dryRun = flagBool(args, 'dry-run')
    const sharedAlias = collected.find(
      (t) => t.target?.id === 'agents' && !t.requested.includes('agents'),
    )
    if (removing && sharedAlias && !dryRun) {
      throw new CliError(
        EXIT.usage,
        'This agent uses the shared skill. Removing it affects all readers.',
        { readers: sharedAlias.target?.readers, skills_dir: sharedAlias.skillsDir },
        {
          reason: 'invalid_argument',
          suggestion:
            'review bigdogoffice skill uninstall agents --dry-run, then explicitly name agents to remove the shared copy',
        },
      )
    }
    const actions = collected.map((t, i) => {
      const row = agents[i]!
      const status = row.status
      const name = t.target?.id ?? t.skillsDir
      if (!removing && !t.detected && !force)
        throw new CliError(
          EXIT.usage,
          name + ' was not detected on this machine.',
          { agent: name, skills_dir: t.skillsDir },
          { reason: 'unsupported', suggestion: 'repeat with --force to create the folder anyway' },
        )
      if (
        status === 'occupied' ||
        (removing &&
          status !== 'missing' &&
          (!ledger[row.path] || status === 'modified' || status === 'newer')) ||
        (!removing &&
          !force &&
          ['modified', 'foreign', 'newer'].includes(status) &&
          !row.matches_bundle)
      ) {
        throw new CliError(
          EXIT.file,
          name + ': ' + status + ' skill copy at ' + row.path,
          { agent: row.agent, skills_dir: t.skillsDir, status },
          {
            reason: 'output_exists',
            suggestion:
              removing || status === 'occupied'
                ? 'leave this file in place and inspect it manually'
                : 'review this copy before explicitly using --force',
          },
        )
      }
      assertAllowed(row.path, ctx.env, 'write')
      if (removing) return status === 'missing' ? 'unchanged' : 'removed'
      return status === 'installed' || row.matches_bundle ? 'unchanged' : 'written'
    })
    const shared = collected.some((t) => t.target?.id === 'agents')
    const sweepCandidates = shared && !removing ? findLegacySkillCopies(ledger, ctx.env, home) : []
    for (const copy of sweepCandidates) if (copy.ours) assertAllowed(copy.path, ctx.env, 'write')
    if (dryRun) {
      return {
        summary: [
          'Preview only',
          ...agents.map(
            (row, i) =>
              ({ written: 'Would install', unchanged: 'Unchanged', removed: 'Would remove' })[
                actions[i]!
              ] +
              ' · ' +
              row.path,
          ),
          ...(removing && shared
            ? ['The shared copy serves all readers. Use the agents target to remove it.']
            : []),
          ...sweepCandidates.map(
            (c) =>
              (c.ours ? 'Check for legacy migration' : 'Preserve modified copy') + ' · ' + c.path,
          ),
        ].join('\n'),
        detail: {
          ...base,
          dry_run: true,
          agents: agents.map((row, i) => ({ ...row, action: actions[i] })),
          legacy: sweepCandidates.map(legacyRow),
          launcher: discovery(),
        },
      }
    }
    assertAllowed(settingsPath(ctx.env), ctx.env, 'write')
    if (removing) {
      uninstallSkillBatch(
        collected.map((t) => t.skillsDir),
        ledger,
        (l) => writeLedger(ctx.env, l),
      )
    } else {
      installSkillBatch(
        collected.map((t) => t.skillsDir),
        skill,
        ledger,
        'cli',
        (l) => writeLedger(ctx.env, l),
        force,
      )
      // Do not publish the checkout's bin directory over a stable packaged installation.
      const snapshot = discovery()
      if (
        bin &&
        packagedResourcesDir() &&
        snapshot.available &&
        !snapshot.ephemeral &&
        ['missing', 'stale'].includes(snapshot.state)
      ) {
        try {
          assertAllowed(snapshot.file, ctx.env, 'write')
          writeLauncherFile(snapshot.file, dirname(bin))
        } catch {
          warnings.push({
            code: 'launcher_not_written',
            message: 'The skill is installed. Check the CLI discovery path in Settings.',
          })
        }
      }
      if (sweepCandidates.length && currentSkillInstalled(ledger, ctx.env, home)) {
        const sweep = sweepLegacySkillCopies(ledger, ctx.env, home)
        if (sweep.removed.length) writeLedger(ctx.env, ledger)
        for (const c of sweep.removed)
          warnings.push({
            code: 'legacy_copy_removed',
            message: c.label + ': removed the stale copy at ' + c.path,
          })
        for (const c of sweep.kept)
          warnings.push({
            code: 'legacy_copy_kept',
            message: c.label + ': preserved a modified or newer copy at ' + c.path,
          })
      }
    }
    const rows = collected.map((dest, i) => ({ ...describe(dest), action: actions[i] }))
    const affected = rows.filter((a) => a.action !== 'unchanged')
    if (!removing && !affected.length)
      warnings.push({
        code: 'already_up_to_date',
        message: 'BigDogOffice skill ' + skill.version + ' already installed',
      })
    const title = affected.length
      ? (removing ? 'Removed' : 'Installed') +
        ' skill ' +
        skill.version +
        ' for ' +
        affected.map((r) => r.label).join(', ')
      : removing
        ? 'No managed copies to remove'
        : 'Skill ' + skill.version + ' already up to date'
    return {
      summary: title,
      ...(warnings.length ? { warnings } : {}),
      detail: { ...base, agents: rows, launcher: discovery() },
    }
  },
}

interface Destination {
  target: AgentTarget | null
  skillsDir: string
  detected: boolean
  requested: string[]
}

function targetsFor(
  verb: string,
  names: string[],
  dir: string | undefined,
  ctx: CommandContext,
  detected: AgentTarget[],
): Destination[] {
  const home = skillHome(ctx.env)
  if (dir)
    return [{ target: null, skillsDir: resolve(ctx.cwd, dir), detected: true, requested: [] }]
  if (names.includes('all') && names.length !== 1)
    invalid('Use all without additional agent names.')
  if (verb === 'list' || (!names.length && verb === 'doctor') || names[0] === 'all') {
    const rows =
      verb === 'list' ? agentIds().map((id) => agentTarget(id, ctx.env, home)!) : detected
    if (!rows.length && verb !== 'doctor')
      throw new CliError(EXIT.usage, 'no coding agent detected on this machine', undefined, {
        reason: 'unsupported',
        suggestion: 'use --dir <skills directory>',
      })
    return rows.map((t) => ({
      target: t,
      skillsDir: t.skillsDir,
      detected: detected.some((a) => a.id === t.id),
      requested: [t.id],
    }))
  }
  if (!names.length)
    throw new CliError(EXIT.usage, 'skill ' + verb + ' needs an agent, all, or --dir', undefined, {
      reason: 'missing_argument',
    })
  const unique = new Map<string, Destination>()
  for (const name of names) {
    const resolved = resolveSkillTarget(name, ctx.env, home)
    if (!resolved) {
      const supported = skillAgentNames()
      const guess = didYouMean(name, supported)
      throw new CliError(
        EXIT.usage,
        'unknown agent: ' + name,
        { supported: [...supported, 'all'] },
        {
          reason: 'unsupported',
          suggestion: guess ? 'did you mean ' + guess + '?' : 'run bigdogoffice skill list --json',
        },
      )
    }
    const { target, reader } = resolved
    const key = process.platform === 'win32' ? target.skillsDir.toLowerCase() : target.skillsDir
    const d = unique.get(key) ?? {
      target,
      skillsDir: target.skillsDir,
      requested: [],
      detected: false,
    }
    if (!d.requested.includes(reader)) d.requested.push(reader)
    d.detected ||= resolved.detected
    unique.set(key, d)
  }
  return [...unique.values()]
}

function legacyRow(copy: LegacySkillCopy) {
  return {
    agent: copy.agent,
    label: copy.label,
    skills_dir: copy.skillsDir,
    path: copy.path,
    ours: copy.ours,
  }
}
function entry(dest: Destination, skill: BundledSkill, ledger: SkillLedger) {
  const { target, detected, skillsDir } = dest
  const state = readInstallState(skillsDir, skill, ledger)
  return {
    agent: target?.id ?? null,
    label: target ? agentDisplayLabel(target) : skillsDir,
    detected,
    requested: dest.requested,
    skills_dir: skillsDir,
    path: state.path,
    status: state.status,
    installed_version: state.installedVersion ?? null,
    up_to_date: state.status === 'installed' || state.status === 'newer' || !!state.matchesBundle,
    matches_bundle: state.status === 'installed' || !!state.matchesBundle,
    ...(target?.readers
      ? {
          readers: target.readers,
          detected_readers: target.detectedReaders,
          aliases: target.aliases,
        }
      : {}),
  }
}

function settingsPath(env: NodeJS.ProcessEnv): string {
  const isolated = env.GENOFFICE_HOME && !env.GENOFFICE_USER_DATA
  return join(
    genofficeUserDataDir(
      isolated
        ? { ...env, HOME: env.GENOFFICE_HOME, APPDATA: undefined, XDG_CONFIG_HOME: undefined }
        : env,
    ),
    'app-settings.json',
  )
}

function readSettings(env: NodeJS.ProcessEnv): Record<string, unknown> {
  const path = settingsPath(env)
  try {
    const raw: unknown = JSON.parse(readFileSync(path, 'utf8'))
    if (raw && typeof raw === 'object' && !Array.isArray(raw)) return raw as Record<string, unknown>
  } catch (e) {
    if ((e as NodeJS.ErrnoException).code === 'ENOENT') return {}
  }
  throw new CliError(
    EXIT.file,
    'Cannot read application settings safely. No changes were made.',
    { path },
    { reason: 'invalid_json' },
  )
}

function writeLedger(env: NodeJS.ProcessEnv, ledger: SkillLedger): void {
  const path = settingsPath(env)
  const next = { ...readSettings(env), [LEDGER_KEY]: ledger }
  const tmp = path + '.' + randomUUID() + '.tmp'
  mkdirSync(dirname(path), { recursive: true })
  try {
    writeFileSync(tmp, JSON.stringify(next, null, 2), { encoding: 'utf8', flag: 'wx', mode: 0o600 })
    renameSync(tmp, path)
  } catch (err) {
    try {
      unlinkSync(tmp)
    } catch {}
    throw err
  }
}
