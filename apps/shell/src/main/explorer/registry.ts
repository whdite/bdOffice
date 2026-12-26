import { execFile } from 'node:child_process'
import { join, win32 } from 'node:path'
import { z } from 'zod'
import {
  actionsFor,
  allExtensions,
  cloudAction,
  customPattern,
  EXPLORER_FLAG,
  explorerActions,
  maxShortcuts,
  newFormats,
  type ExplorerSettings,
} from '../../shared/explorer'
import { readAppSettings, writeAppSetting } from '../app-settings'
import { defaultExplorerSettings } from '../../shared/explorer'

const accepted = new Set([...explorerActions, cloudAction].map((a) => a.id))
const nameSchema = z
  .string()
  .trim()
  .min(1)
  .max(40)
  .regex(/^[^\x00-\x1f\x7f]+$/)
export const configSchema = z
  .object({
    enabled: z.boolean(),
    actions: z.array(z.string().refine((name) => accepted.has(name))).max(accepted.size),
    destination: z.enum(['source', 'default', 'folder']),
    folder: z.string().trim().max(4096),
    column: z.string().trim().max(128),
    profile: z.enum(['official', 'academic', 'contract']),
    custom: z
      .array(
        z
          .object({
            id: z.string().regex(customPattern),
            enabled: z.boolean(),
            title: nameSchema,
            prompt: z
              .string()
              .trim()
              .min(1)
              .max(4000)
              .refine((value) => !value.includes('\0')),
            kind: z.enum(['all', 'word', 'sheet', 'slides', 'pdf', 'text']),
            deliver: z.boolean(),
          })
          .strict(),
      )
      .max(maxShortcuts),
  })
  .strict()
  .refine(
    (s) =>
      new Set(s.custom.map((row) => row.id)).size === s.custom.length &&
      new Set(s.custom.map((row) => row.title.toLowerCase())).size === s.custom.length,
    '快捷任务名称或标识重复',
  )
export const configKey = 'explorerMenu'
export function preferences(path: string): ExplorerSettings {
  const raw = readAppSettings(path)[configKey]
  const result = configSchema.safeParse(raw)
  return result.success ? result.data : defaultExplorerSettings()
}
export function localExplorerPath(value: string) {
  return (
    typeof value === 'string' &&
    value.length <= 4096 &&
    /^[a-z]:\\/i.test(value) &&
    !/[:\x00-\x1f"*?<>|/]/.test(value.slice(2)) &&
    !value.split('\\').includes('..')
  )
}
export interface RegistryMenu {
  direct?: boolean
  path: string
  label: string
  verbs: { key: string; title: string; command: string; multi: boolean }[]
}
const menuId = 'BigDogOffice.QuickActions'
export function registryPlan(settings: ExplorerSettings, exe: string, cloud: boolean, zh: boolean) {
  if (!localExplorerPath(exe) || win32.basename(exe).toLowerCase() !== 'bigdogoffice.exe')
    throw Error('请使用已安装的大狗 Office 设置菜单。')
  const actions = actionsFor(settings, cloud)
  const menus: RegistryMenu[] = []
  // With no selected shell item Windows can return an empty nested menu.
  // Register three independent background verbs, keeping file actions grouped.
  for (const [index, ext] of newFormats.entries()) {
    const id = 'new-' + ext
    const action = actions.find((a) => a.id === id)
    const label = action
      ? zh
        ? '大狗 Office · 新建 ' + action.zh
        : 'BigDogOffice · New ' + action.en
      : ''
    menus.push({
      path: 'Directory\\Background\\shell\\' + menuId + '.0' + (index + 1) + '-' + ext,
      direct: true,
      label,
      // A final dot keeps a drive root from escaping the closing quote.
      verbs: action
        ? [
            {
              key: id,
              title: label,
              command: '"' + exe + '" ' + EXPLORER_FLAG + id + ' -- "%V\\."',
              multi: false,
            },
          ]
        : [],
    })
  }
  for (const ext of allExtensions) {
    menus.push({
      path: 'SystemFileAssociations\\.' + ext + '\\shell\\' + menuId,
      label: zh ? '大狗 Office' : 'BigDogOffice',
      verbs: actions
        .filter((a) => a.extensions.includes(ext))
        .map((a, i) => {
          let title = zh ? a.zh : a.en
          if (a.id === 'split') title += zh ? ' · ' + settings.column : ' · ' + settings.column
          if (a.id === 'profile')
            title +=
              ' · ' +
              (zh
                ? { official: '公文', academic: '论文', contract: '合同' }[settings.profile]
                : settings.profile)
          return {
            key: String(i + 1).padStart(2, '0') + '-' + a.id,
            title: title.replace(/&/g, '&&'),
            // Explorer invokes the executable directly, with a path and a closed action ID.
            command: '"' + exe + '" ' + EXPLORER_FLAG + a.id + ' -- "%1"',
            multi: a.id !== 'split',
          }
        }),
    })
  }
  return {
    exe,
    menus,
    templates: newFormats.map((ext) => ({
      ext,
      path: '.' + ext + '\\BigDogOffice.' + ext + '\\ShellNew',
      file: win32.join(win32.dirname(exe), 'resources', 'shell-new', 'blank.' + ext),
      enabled: actions.some((a) => a.id === 'new-' + ext),
    })),
  }
}

// The script is constant. Neither filenames nor prompts are PowerShell source.
// Only replace keys we own. Never touch the shell default or UserChoice.
const program = String.raw`
$ErrorActionPreference='Stop'
[Console]::InputEncoding=[Text.Encoding]::UTF8
$plan=[Console]::In.ReadToEnd() | ConvertFrom-Json
$base=[Microsoft.Win32.Registry]::CurrentUser.CreateSubKey($plan.root)
try {
 $old=$base.OpenSubKey('BigDogOffice.QuickActions')
 if ($null -ne $old) {
   try {
     if ($old.GetValue('BigDogOwner','') -ne $plan.exe) { throw 'Owner mismatch' }
   } finally {$old.Dispose()}
 }
 foreach ($m in $plan.menus) {
   $existing=$base.OpenSubKey($m.path)
   if ($null -ne $existing) {
     try {
       if ($existing.GetValue('BigDogOwner','') -ne $plan.exe) { throw 'Owner mismatch' }
     } finally { $existing.Dispose() }
   }
 }
 foreach ($t in $plan.templates) {
   $existing=$base.OpenSubKey($t.path)
   if ($null -ne $existing) {
     try {
       if ($existing.GetValue('FileName','') -ne $t.file) { throw 'Template conflict' }
     } finally { $existing.Dispose() }
   }
 }
 foreach ($m in $plan.menus) {
   $base.DeleteSubKeyTree($m.path,$false)
   if ($m.verbs.Count -eq 0) {continue}
   $menu=$base.CreateSubKey($m.path)
   try {
     $menu.SetValue('BigDogOwner',$plan.exe)
     $menu.SetValue('MUIVerb',$m.label)
     $menu.SetValue('Icon','"'+$plan.exe+'",0')
     if ($m.direct) {
       $child=$menu.CreateSubKey('command')
       try {
         $child.SetValue('',$m.verbs[0].command)
         if ($child.GetValue('') -cne $m.verbs[0].command) {throw 'Write mismatch'}
       } finally {$child.Dispose()}
       continue
     }
     $menu.SetValue('SubCommands','')
     $menu.SetValue('MultiSelectModel','Document')
     foreach ($verb in $m.verbs) {
       $action=$menu.CreateSubKey('shell\'+$verb.key)
       try {
         $action.SetValue('MUIVerb',$verb.title)
         if ($verb.multi) { $action.SetValue('MultiSelectModel','Document') }
         else { $action.SetValue('MultiSelectModel','Single') }
         $child=$action.CreateSubKey('command')
         try {
           $child.SetValue('',$verb.command)
           if ($child.GetValue('') -cne $verb.command) {throw 'Write mismatch'}
         } finally {$child.Dispose()}
       } finally {$action.Dispose()}
     }
   } finally {$menu.Dispose()}
 }
 foreach ($t in $plan.templates) {
   if ($t.enabled) {
     $entry=$base.CreateSubKey($t.path)
     try {$entry.SetValue('FileName',$t.file)} finally {$entry.Dispose()}
   } else {
     $entry=$base.OpenSubKey($t.path,$true)
     if ($null -ne $entry) {
       $empty=$false
       try {
         if ($entry.GetValue('FileName','') -eq $t.file) {$entry.DeleteValue('FileName',$false)}
         $empty=$entry.ValueCount -eq 0 -and $entry.SubKeyCount -eq 0
       } finally {$entry.Dispose()}
       if ($empty) { $base.DeleteSubKey($t.path,$false) }
     }
   }
 }
 $saved=$base.CreateSubKey('BigDogOffice.QuickActions')
 try {
   $saved.SetValue('BigDogOwner',$plan.exe)
   foreach ($t in $plan.templates) {
     $saved.SetValue('New-'+$t.ext,$(if ($t.enabled) {'on'} else {'off'}))
   }
 } finally {$saved.Dispose()}
} finally { $base.Dispose() }
if ($plan.root -eq 'Software\Classes') {
  try {
    Add-Type -Name ShellChanges -Namespace BigDog -MemberDefinition '[System.Runtime.InteropServices.DllImport("shell32.dll")] public static extern void SHChangeNotify(int wEventId, uint uFlags, System.IntPtr a, System.IntPtr b);'
    [BigDog.ShellChanges]::SHChangeNotify(0x08000000,0,[IntPtr]::Zero,[IntPtr]::Zero)
  } catch {}
}
[Console]::Write('registered')
`

export async function applyExplorerRegistry(
  settings: ExplorerSettings,
  exe: string,
  cloud: boolean,
  zh: boolean,
  // Test fixtures live outside the Explorer classes tree. Never read this from IPC.
  fixture?: string,
): Promise<void> {
  if (process.platform !== 'win32' || !process.env.SystemRoot) throw Error('Windows only')
  if (fixture !== undefined && !/^[a-f0-9]{32}$/.test(fixture)) throw Error('Invalid test registry')
  const root = fixture
    ? 'Software\\BigDogExplorerTests\\' + fixture + '\\Classes'
    : 'Software\\Classes'
  const plan = registryPlan(configSchema.parse(settings), exe, cloud, zh)
  const bin = join(
    process.env.SystemRoot,
    'System32',
    'WindowsPowerShell',
    'v1.0',
    'powershell.exe',
  )
  await new Promise<void>((resolve, reject) => {
    const child = execFile(
      bin,
      ['-NoProfile', '-NonInteractive', '-Command', program],
      {
        windowsHide: true,
        encoding: 'utf8',
        timeout: 25000,
        maxBuffer: 64000,
      },
      (err, stdout, stderr) => {
        if (err || stdout.trim() !== 'registered') {
          reject(
            Error(
              /Owner mismatch|Template conflict/.test(stderr)
                ? '菜单属于其他安装位置，未覆盖。'
                : '资源管理器菜单写入失败，请检查当前用户的注册表权限。',
            ),
          )
        } else resolve()
      },
    )
    child.stdin?.on('error', () => {})
    child.stdin?.end(JSON.stringify({ ...plan, root }), 'utf8')
  })
}
export async function savePreferences(
  path: string,
  next: ExplorerSettings,
  apply: (value: ExplorerSettings) => Promise<void>,
) {
  const prior = preferences(path)
  try {
    await apply(next)
    writeAppSetting(path, configKey, next)
  } catch (e) {
    try {
      await apply(prior)
    } catch {
      /* The original error describes the failed change. */
    }
    throw e
  }
}
