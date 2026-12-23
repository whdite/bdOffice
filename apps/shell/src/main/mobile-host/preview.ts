import { createHash } from 'node:crypto'
import { mkdtemp, mkdir, readFile, writeFile, rm } from 'node:fs/promises'
import { join, delimiter } from 'node:path'
import { exportViaApp } from '@genoffice/cli/app-export'
import { convertOfficeImport } from '@genoffice/file-parse'
import { fileCapability } from '@genoffice/file-parse/file-types'
import { inspectImageFile } from '@genoffice/file-parse/image-file'
import type { LocalImageDecoder } from '../local-file-reader'
/** Office rendering uses the existing headless editor against immutable artifact bytes. */
export function createMobilePreview(
  userData: string,
  appBinary?: string,
  decodeImage?: LocalImageDecoder,
) {
  const pending = new Map<string, Promise<Buffer>>()
  return (name: string, bytes: Buffer) => {
    const cap = fileCapability(name)
    // eslint-disable-next-line no-control-regex -- Reject control bytes at the filesystem/auth boundary.
    if (/[\\/\x00-\x1f]/.test(name) || (!cap.mobilePdfPreview && cap.preview !== 'image'))
      return Promise.reject(new Error('Unsupported preview'))
    const key = createHash('sha256').update(name).update(bytes).digest('hex')
    const existing = pending.get(key)
    if (existing) return existing
    const work = (async () => {
      if (cap.preview === 'image') {
        if (!decodeImage || !inspectImageFile(name, bytes))
          throw new Error('Unsupported image preview')
        const result = await decodeImage({
          mime: cap.mime!,
          base64: bytes.toString('base64'),
          maxDimension: 2048,
          maxBytes: 2 * 1024 * 1024 - 4,
        })
        const png = Buffer.from(result.base64, 'base64')
        if (!inspectImageFile('preview.png', png)) throw new Error('Invalid image preview')
        return png
      }
      const root = join(userData, 'mobile', 'previews')
      await mkdir(root, { recursive: true })
      const directory = await mkdtemp(join(root, 'view-'))
      try {
        const input = join(directory, name),
          output = join(directory, 'preview.pdf')
        await writeFile(input, bytes)
        let source = input
        if (cap.importAdapter && cap.importAdapter !== 'delimited') {
          const imported = await convertOfficeImport(input)
          source = join(directory, 'working-copy.' + imported.format)
          await writeFile(source, imported.bytes, { flag: 'wx' })
        }
        await exportViaApp(source, 'pdf', output, {
          timeoutMs: 120_000,
          env: {
            ...process.env,
            // This module is bundled inside app.asar, not beside the CLI's wasm directory.
            ...(appBinary ? { GENOFFICE_APP_BIN: appBinary } : {}),
            GENOFFICE_USER_DATA: userData,
            GENOFFICE_ALLOWED_ROOTS: [directory].join(delimiter),
          },
        })
        return await readFile(output)
      } finally {
        await rm(directory, { recursive: true, force: true })
      }
    })().finally(() => pending.delete(key))
    pending.set(key, work)
    return work
  }
}
