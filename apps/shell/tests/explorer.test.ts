import { describe, it, expect, vi, afterEach } from 'vitest'
import { randomUUID, createHash } from 'node:crypto'
import { execFileSync } from 'node:child_process'
import { tmpdir } from 'node:os'
import { join, resolve, basename } from 'node:path'
import { realpath, mkdtemp, mkdir, writeFile, readFile, readdir, rm } from 'node:fs/promises'
import { PDFDocument } from 'pdf-lib'
import { officeWorkflows, workflowError } from '@genoffice/agent-core/office-workflows'
import { runTools } from '@genoffice/pipelines/office/pipeline'
import {
  defaultExplorerSettings,
  actionsFor,
  allExtensions,
  explorerActions,
} from '../src/shared/explorer'
import {
  parseExplorerLaunch,
  readSelection,
  localPlan,
  dispatchSelection,
  offeredAction,
  SelectionQueue,
  type JobHost,
} from '../src/main/explorer/commands'
import {
  applyExplorerRegistry,
  registryPlan,
  localExplorerPath,
  savePreferences,
  preferences,
  configSchema,
} from '../src/main/explorer/registry'
import { checkExplorerCall } from '../src/main/explorer/scope'

const exe = 'C:\\Apps & 本地\\bigdogoffice.exe'
const source = 'C:\\文件 夹\\项目 & 核对.docx'
const cfg = { ...defaultExplorerSettings(), enabled: true }
const custom = {
  id: 'user-' + randomUUID(),
  title: '费用 & 汇总',
  prompt: '不要把这条指令写入注册表',
  enabled: true,
  kind: 'word' as const,
  deliver: true,
}
const roots: string[] = []
afterEach(async () => {
  for (const root of roots.splice(0))
    await rm(root, { recursive: true, force: true, maxRetries: 4 })
})
async function root() {
  const result = await realpath(await mkdtemp(join(tmpdir(), 'bdo-electron-')))
  roots.push(result)
  return result
}
const fixtures = async () => {
  const scratch = await root()
  const src = join(scratch, '输入 & 文档'),
    dest = join(scratch, 'out')
  await mkdir(src)
  await mkdir(dest)
  const host: JobHost = {
    zh: true,
    directory: dest,
    templates: resolve(import.meta.dirname, '../build/shell-new'),
    chooseReference: async () => undefined,
    submit: vi.fn(async () => 'task-id'),
    workflow: {
      scratch,
      library: join(scratch, 'library'),
      allowed: () => true,
      dirty: async () => false,
      resolve: async (p) => p,
      defaultFolder: () => dest,
      transform: (t) => runTools(t),
      runner: () => {
        throw Error('unexpected CLI')
      },
    },
  }
  const dispatch = (action: string, paths: string[], options = {}) =>
    dispatchSelection({ action, paths }, { ...cfg, ...options }, host, new AbortController().signal)
  return { host, src, dest, dispatch }
}

describe('Explorer command and registration contracts', () => {
  it('keeps the menu opt-in, limits verbs to their file kind, and does not register prompts', () => {
    const base = registryPlan(defaultExplorerSettings(), exe, false, true)
    expect(base.menus.every((m) => !m.verbs.length)).toBe(true)
    const plan = registryPlan(
      { ...cfg, actions: [...cfg.actions, 'upload'], custom: [custom] },
      exe,
      false,
      true,
    )
    const newItems = plan.menus.filter((m) => m.direct)
    const [newMenu] = newItems
    expect(newItems.map((m) => m.label)).toEqual([
      '大狗 Office · 新建 Word 文档',
      '大狗 Office · 新建 Excel 工作簿',
      '大狗 Office · 新建 PPT 演示文稿',
    ])
    expect(newMenu.verbs[0].command).toBe('"' + exe + '" --bdo-explorer=new-docx -- "%V\\."')
    const word = plan.menus.find((m) => m.path.includes('\\.docx\\'))!
    expect(word.verbs.some((v) => v.key.endsWith(custom.id))).toBe(true)
    expect(word.verbs.some((v) => v.key.endsWith('split'))).toBe(false)
    expect(word.verbs[0].command).toBe('"' + exe + '" --bdo-explorer=pdf -- "%1"')
    expect(
      plan.menus
        .find((m) => m.path.includes('\\.xlsx\\'))!
        .verbs.some((v) => v.key.endsWith(custom.id)),
    ).toBe(false)
    expect(JSON.stringify(plan)).not.toContain(custom.prompt)
    expect(JSON.stringify(plan)).not.toContain('--bdo-explorer=upload')
    expect(actionsFor({ ...cfg, actions: ['upload'] }, true)).toHaveLength(1)
    expect(configSchema.safeParse({ ...cfg, custom: [custom, custom] }).success).toBe(false)
    expect(
      configSchema.safeParse({ ...cfg, custom: [{ ...custom, id: 'user-1 & cmd' }] }).success,
    ).toBe(false)
  })
  it('keeps ordinary launches intact and fails closed on malformed, disabled and mismatched actions', () => {
    expect(parseExplorerLaunch([exe, source])).toBeUndefined()
    for (const path of [
      'x.docx',
      '\\\\server\\share\\info.docx',
      'C:\\..\\file.docx',
      'C:\\f.docx:stream',
      'C:\\evil" /x',
      'file:///C:/a.pdf',
    ]) {
      expect(localExplorerPath(path)).toBe(false)
      expect(parseExplorerLaunch([exe, '--bdo-explorer=pdf', '--', path])).toBeNull()
    }
    expect(readSelection({ action: 'unknown', paths: [source] })).toBeNull()
    expect(readSelection({ action: 'split', paths: [source, source] })).toBeNull()
    expect(() => offeredAction(cfg, { action: 'to-docx', paths: [source] }, false)).toThrow()
    expect(() =>
      offeredAction({ ...cfg, enabled: false }, { action: 'pdf', paths: [source] }, false),
    ).toThrow()
  })
  it('maps local actions to exactly the nine existing workflow schemas', () => {
    const plans = explorerActions
      .filter((a) => a.group === 'offline')
      .map((a) => localPlan(a.id, [source], cfg, 'sample.docx'))
    expect(new Set(plans.map((p) => p.name))).toEqual(new Set(officeWorkflows.map((o) => o.name)))
    for (const p of plans) expect(workflowError(p.name, p.input)).toBeFalsy()
  })
  it('rolls back the menu if registration fails, retaining unrelated app settings', async () => {
    const path = join(await root(), 'app-settings.json')
    await writeFile(path, '{"language":"zh-CN"}')
    const apply = vi.fn(async () => {}).mockRejectedValueOnce(Error('write'))
    await expect(savePreferences(path, cfg, apply)).rejects.toThrow('write')
    expect(apply).toHaveBeenLastCalledWith(defaultExplorerSettings())
    expect(preferences(path).enabled).toBe(false)
    await savePreferences(path, cfg, apply)
    expect(preferences(path)).toEqual(cfg)
    expect(JSON.parse(await readFile(path, 'utf8')).language).toEqual('zh-CN')
  })
  it('coalesces only sibling files of one command, never unrelated selections', async () => {
    const run = vi.fn(async (_selection: { paths: string[] }) => {})
    const queue = new SelectionQueue(run, 20)
    for (const name of ['one.docx', 'one.docx', 'two.docx', 'three/a.docx'])
      queue.add({ action: 'pdf', paths: [resolve(name)] })
    queue.add({ action: 'print', paths: [resolve('two.docx')] })
    await vi.waitFor(() => expect(run).toHaveBeenCalledTimes(3))
    expect(run.mock.calls[0][0].paths.map((p) => basename(p))).toEqual(['one.docx', 'two.docx'])
    queue.close()
  })
  it('has uninstall coverage for every registered extension and checks the installation owner', async () => {
    const nsis = await readFile(
      resolve(import.meta.dirname, '../build/windows-associations.nsh'),
      'utf8',
    )
    for (const ext of allExtensions)
      expect(nsis).toContain('BigDogRemoveExplorerMenu "SystemFileAssociations\\.' + ext + '"')
    for (const suffix of ['.01-docx', '.02-xlsx', '.03-pptx'])
      expect(nsis).toContain('BigDogRemoveExplorerVerb "Directory\\Background" "' + suffix + '"')
    expect(nsis).toContain('${If} $0 == "$INSTDIR\\bigdogoffice.exe"')
  })
  it('keeps local reads and fresh output writes inside the task scope', async () => {
    const folder = await root(),
      file = join(folder, 'a.docx'),
      other = join(folder, 'private.docx')
    await writeFile(file, 'a')
    await writeFile(other, 'b')
    const scope = { folder, inputs: [file], created: new Set<string>(), deliver: true }
    const run = (name: string, input: Record<string, unknown>) =>
      checkExplorerCall(scope, { name, id: 'x', input }, async (p) => resolve(p))
    expect(await run('docx.read', { path: file })).toBeUndefined()
    expect(await run('docx.read', { path: other })).toBeTruthy()
    expect(await run('docx.create', { path: join(folder, 'out.docx') })).toBeUndefined()
    for (const path of [file, other, resolve(folder, '..', 'out.docx')])
      expect(await run('docx.create', { path })).toBeTruthy()
    expect(await run('docx.apply_reference', { files: [file], reference: other })).toBeTruthy()
    expect(await run('office.batch_convert', { files: [file], outputDir: tmpdir() })).toBeTruthy()
    expect(await run('shell.exec', { command: 'ignored' })).toBeTruthy()
    expect(await run('docx.edit', { path: file })).toBeTruthy()
    const unexpected = vi.fn(async (p: string) => p)
    const network = await checkExplorerCall(
      scope,
      { id: 'n', name: 'docx.read', input: { path: '\\\\host\\docs\\a.docx' } },
      unexpected,
    )
    expect(network).toBeTruthy()
    expect(unexpected).toHaveBeenCalledTimes(1)
    scope.deliver = false
    expect(await run('docx.create', { path: join(folder, 'reply.docx') })).toBeTruthy()
    expect(await run('office.batch_convert', { files: [file] })).toBeTruthy()
  })
})

describe.skipIf(process.platform !== 'win32')('Windows integration', () => {
  it('executes the actual registry writer under a disposable hive without touching Explorer', async () => {
    const id = randomUUID().replace(/-/g, '')
    const base = 'Software\\BigDogExplorerTests\\' + id
    const ps = (s: string) =>
      execFileSync(
        join(process.env.SystemRoot!, 'System32', 'WindowsPowerShell', 'v1.0', 'powershell.exe'),
        [
          '-NoProfile',
          '-NonInteractive',
          '-Command',
          "$ErrorActionPreference='Stop';$cu=[Microsoft.Win32.Registry]::CurrentUser;$k='" +
            base +
            "';" +
            s,
        ],
        { windowsHide: true, encoding: 'utf8' },
      ).trim()
    const read = String.raw`$r=$cu.OpenSubKey($k+'\Classes');$w=$r.OpenSubKey('SystemFileAssociations\.docx\shell\BigDogOffice.QuickActions');$s=$r.OpenSubKey('.docx\BigDogOffice.docx\ShellNew');$f=$r.OpenSubKey('.docx\ShellNew').GetValue('FileName');$a=$r.OpenSubKey('.docx').GetValue('');`
    try {
      ps(
        String.raw`$cu.CreateSubKey($k+'\Classes\.docx\ShellNew').SetValue('FileName','WPS.docx');$cu.CreateSubKey($k+'\Classes\.docx').SetValue('','Word.Document.12')`,
      )
      await applyExplorerRegistry({ ...cfg, custom: [custom] }, exe, false, true, id)
      const info = ps(
        read +
          String.raw`$command=$w.OpenSubKey('shell\01-pdf\command').GetValue('');[Console]::Write([Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($command)))`,
      )
      expect(Buffer.from(info, 'base64').toString()).toBe(
        '"' + exe + '" --bdo-explorer=pdf -- "%1"',
      )
      expect(ps(read + '[Console]::Write([bool]$s)')).toBe('True')
      await expect(
        applyExplorerRegistry(cfg, 'C:\\other\\bigdogoffice.exe', false, true, id),
      ).rejects.toThrow()
      await applyExplorerRegistry({ ...cfg, actions: ['new-xlsx'] }, exe, false, true, id)
      expect(
        ps(
          read + "[Console]::Write(([bool]$s).ToString()+'|'+([bool]$w).ToString()+'|'+$a+'|'+$f)",
        ),
      ).toBe('False|False|Word.Document.12|WPS.docx')
      await applyExplorerRegistry(defaultExplorerSettings(), exe, false, true, id)
      expect(
        ps(
          read +
            String.raw`[Console]::Write([bool]$r.OpenSubKey('Directory\Background\shell\BigDogOffice.QuickActions.02-xlsx'))`,
        ),
      ).toBe('False')
    } finally {
      if (/^[a-f0-9]{32}$/.test(id)) ps('$cu.DeleteSubKeyTree($k,$false)')
    }
  }, 55000)
  it('makes real Word, Excel and PPT files without touching a namesake or a model', async () => {
    const { host, src, dispatch } = await fixtures()
    for (const ext of ['docx', 'xlsx', 'pptx']) {
      const launch = parseExplorerLaunch([exe, '--bdo-explorer=new-' + ext, '--', src + '\\.'])!
      const first = await dispatch(launch.action, launch.paths)
      const again = await dispatch(launch.action, launch.paths)
      expect(first.files?.[0].path).not.toBe(again.files?.[0].path)
      expect(await readFile(first.files![0].path)).toEqual(
        await readFile(join(host.templates, 'blank.' + ext)),
      )
    }
    expect(host.submit).not.toHaveBeenCalled()
  })
  it('combines PDFs in a chosen folder and verifies receipts, rejecting dirty files', async () => {
    const { host, src, dest, dispatch } = await fixtures()
    const pdf = await PDFDocument.create()
    pdf.addPage([220, 350])
    const bytes = await pdf.save()
    const paths = ['a.pdf', 'b.pdf'].map((n) => join(src, n))
    for (const path of paths) await writeFile(path, bytes)
    const result = await dispatch('print', paths, { destination: 'folder', folder: dest })
    expect(result).toMatchObject({ state: 'ready' })
    const output = result.files![0],
      data = await readFile(output.path)
    expect((await PDFDocument.load(data)).getPageCount()).toBe(2)
    expect(output.digest).toBe(createHash('sha256').update(data).digest('hex'))
    expect(await readdir(dest)).toEqual([basename(output.path)])
    expect(host.submit).not.toHaveBeenCalled()
    host.workflow.dirty = async () => true
    await expect(dispatch('print', paths)).rejects.toThrow(/未保存/)
  })
  it('dispatches custom prompts as task input with selected files and no shell interpolation', async () => {
    const { src, dest, dispatch, host } = await fixtures()
    const file = join(src, '招标.docx')
    await writeFile(file, 'test')
    const value = await dispatch(custom.id, [file], { destination: 'default', custom: [custom] })
    expect(value.task).toBe('task-id')
    expect(host.submit).toHaveBeenCalledWith(
      expect.any(String),
      expect.objectContaining({
        text: custom.prompt,
        requiredResult: 'saved_artifact',
        explorerOutput: dest,
        references: [{ kind: 'file', label: '招标.docx', path: file }],
      }),
    )
  })
})
