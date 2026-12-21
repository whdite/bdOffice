import { constants } from 'node:fs'
import { copyFile, mkdtemp, rm, stat } from 'node:fs/promises'
import { basename, delimiter, dirname, extname, join } from 'node:path'
import type { BrowserWindow, MenuItemConstructorOptions } from 'electron'
import { app, dialog, shell } from 'electron'
import { showSaveDialogWithMemory } from '@genoffice/electron-utils'
import {
  isWpsFormat,
  WPS_INTERCHANGE,
  wpsTargets,
  type WpsFormat,
} from '@genoffice/file-parse/file-types'
import type { CliRunner } from './mcp/cli-runner'

type OfficeFormat = (typeof WPS_INTERCHANGE)[WpsFormat]
type Target = WpsFormat | OfficeFormat

export function exportTargets(path: string, platform: NodeJS.Platform): Target[] {
  const native = wpsTargets(extname(path).slice(1).toLowerCase())
  const common = native.map((name) => WPS_INTERCHANGE[name])
  return platform === 'win32' ? [...common, ...native] : common
}

export async function runWpsConversion(
  runner: CliRunner,
  input: string,
  output: string,
  format: Target,
  signal?: AbortSignal,
): Promise<void> {
  if (
    !exportTargets(input, process.platform).includes(format) ||
    extname(output).toLowerCase() !== '.' + format
  )
    throw new Error('Unsupported WPS export route')
  if (extname(input).toLowerCase() === '.' + format) {
    // Standard Office documents already are WPS-compatible. Never rewrite the
    // original or change its extension to simulate a native format.
    await copyFile(input, output, constants.COPYFILE_EXCL)
    return
  }
  const result = await runner.run(['convert', input, '--to', format, '--out', output], {
    timeoutMs: 240000,
    signal,
    env: {
      GENOFFICE_ALLOWED_ROOTS: [...new Set([dirname(input), dirname(output)])].join(delimiter),
      ...(app.isPackaged ? { GENOFFICE_APP_BIN: process.execPath } : {}),
    },
  })
  if (
    !result.ok ||
    result.json?.status !== 'ok' ||
    (isWpsFormat(format) && result.json.detail?.verified !== true)
  ) {
    throw new Error(result.json?.status === 'error' ? result.json.message : 'WPS conversion failed')
  }
}

interface WpsMenuOptions {
  path: string
  zh: boolean
  window: BrowserWindow
  runner: () => CliRunner
  /** Revalidate after dialogs and after conversion, including for a background tab. */
  isCurrent: () => Promise<boolean>
  allowed: (path: string) => boolean
}

export async function writeWpsCopy(
  source: string,
  target: string,
  isCurrent: WpsMenuOptions['isCurrent'],
  convert: (temp: string) => Promise<void>,
): Promise<void> {
  const before = await stat(source, { bigint: true })
  if (!before.isFile() || !(await isCurrent())) throw new Error('not_current')
  // Fail quickly on existing names. COPYFILE_EXCL below also closes the race
  // if another process creates the target while WPS is running.
  try {
    await stat(target)
    throw Object.assign(new Error('existing_output'), { code: 'EEXIST' })
  } catch (error) {
    if ((error as NodeJS.ErrnoException).code !== 'ENOENT') throw error
  }
  const dir = await mkdtemp(join(dirname(target), '.bigdog-wps-'))
  try {
    const tmp = join(dir, 'export' + extname(target))
    await convert(tmp)
    const file = await stat(tmp)
    if (!file.isFile() || !file.size) throw new Error('empty_output')
    const after = await stat(source, { bigint: true })
    if (
      before.size !== after.size ||
      before.mtimeNs !== after.mtimeNs ||
      before.ino !== after.ino ||
      !(await isCurrent())
    )
      throw new Error('not_current')
    await copyFile(tmp, target, constants.COPYFILE_EXCL)
  } finally {
    await rm(dir, { recursive: true, force: true, maxRetries: 3 })
  }
}

async function exportTab(options: WpsMenuOptions, format: Target): Promise<void> {
  const { zh, path, window, isCurrent, allowed, runner } = options
  try {
    if (!allowed(path) || !(await isCurrent())) throw new Error('not_current')
    const picked = await showSaveDialogWithMemory(dialog, window, {
      title: zh ? '导出 WPS 副本' : 'Export a WPS copy',
      defaultPath: join(dirname(path), basename(path, extname(path)) + '-WPS.' + format),
      filters: [{ name: 'WPS Office', extensions: [format] }],
    })
    if (picked.canceled || !picked.filePath) return
    const output = extname(picked.filePath) ? picked.filePath : picked.filePath + '.' + format
    if (!allowed(output) || extname(output).toLowerCase() !== '.' + format)
      throw new Error('invalid_output')
    await writeWpsCopy(path, output, isCurrent, (tmp) =>
      runWpsConversion(runner(), path, tmp, format),
    )
    shell.showItemInFolder(output)
  } catch (e) {
    if (window.isDestroyed()) return
    const reason = e instanceof Error ? e.message : ''
    let message = zh ? '导出失败，原文件未更改。' : 'Export failed. The source file is unchanged.'
    if ((e as NodeJS.ErrnoException)?.code === 'EEXIST')
      message = zh
        ? '该文件已存在，请换一个文件名。'
        : 'Choose a new file name. The destination already exists.'
    else if (reason === 'not_current')
      message = zh
        ? '文档发生变化，请先保存当前版本后再导出。'
        : 'Save the current version before exporting.'
    else if (reason === 'invalid_output')
      message = zh
        ? `请使用允许的目录和 .${format} 扩展名。`
        : `Choose an allowed folder and a .${format} file name.`
    else if (reason.includes('DPS cannot preserve'))
      message = zh
        ? 'DPS 可能把视频或音频变成静态图片。请保留 PPTX，原文件未更改。'
        : 'Keep the PPTX to retain audio and video playback. No DPS copy was written.'
    else if (reason.includes('DPS content verification failed'))
      message = zh
        ? 'DPS 回读发现内容、对象、备注或动画有变化，已停止导出。请保留 PPTX。'
        : 'DPS verification failed. Keep the PPTX to retain the original content.'
    else if (reason.includes('active content or external data connections'))
      message = zh
        ? '此文档含有宏、嵌入对象或外部数据连接。请导出通用格式，保留原有内容。'
        : 'Active or linked content detected. Export a compatible Office copy instead.'
    else if (reason.includes('during busy'))
      message = zh
        ? '无法启动独立的 WPS 会话，请稍后重试或选择通用格式。'
        : 'A separate WPS session is unavailable. Retry or use a compatible Office format.'
    else if (isWpsFormat(format)) {
      const ext = WPS_INTERCHANGE[format]
      message = zh
        ? `本机 WPS 未能完成转换或回读。请检查 WPS 安装，或导出 .${ext} 通用副本。`
        : `WPS could not convert or verify this file. Check WPS Office or export a .${ext} copy.`
    }
    await dialog.showMessageBox(window, { type: 'warning', message, title: 'WPS Office' })
  }
}

export function wpsMenu(options: WpsMenuOptions): MenuItemConstructorOptions[] {
  const { path, zh } = options
  const targets = exportTargets(path, process.platform)
  if (!targets.length || !options.allowed(path)) return []
  const labels = {
    wps: zh ? 'WPS 文字' : 'WPS Writer',
    et: zh ? 'WPS 表格' : 'WPS Spreadsheets',
    dps: zh ? 'WPS 演示' : 'WPS Presentation',
  }
  return [
    {
      id: 'wps-export',
      label: zh ? '导出 WPS 副本' : 'Export WPS copy',
      submenu: targets.map((format) => ({
        id: 'wps-export-' + format,
        label: isWpsFormat(format)
          ? `${labels[format]} (.${format})`
          : `${zh ? '通用格式' : 'Compatible copy'} (.${format})`,
        click: () => {
          void exportTab(options, format)
        },
      })),
    },
  ]
}
