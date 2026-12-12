import { randomUUID } from 'node:crypto'
import { mkdir, readFile, readdir, rename, stat, unlink, writeFile } from 'node:fs/promises'
import { basename, extname, join } from 'node:path'
import {
  MAX_USER_TEMPLATE_BYTES,
  openUserTemplate,
  type OpenUserTemplate,
} from './user-template-deck'
import { isUserSlideTemplateId, type UserSlideTemplate } from './user-template-contract'

export { buildUserTemplateDeck, MAX_USER_TEMPLATE_PAGES } from './user-template-deck'
export type { OpenUserTemplate } from './user-template-deck'
export type {
  UserSlideTemplate,
  UserTemplateLayout,
  UserTemplatePage,
  UserTemplateSlot,
  UserTemplateVerification,
} from './user-template-contract'

function missing(error: unknown) {
  return (error as NodeJS.ErrnoException)?.code === 'ENOENT'
}

async function writeAtomic(path: string, bytes: string | Uint8Array) {
  const temporary = path + '.' + randomUUID() + '.tmp'
  try {
    await writeFile(temporary, bytes, { flag: 'wx' })
    await rename(temporary, path)
  } finally {
    await unlink(temporary).catch(() => undefined)
  }
}

/** Templates live in the application profile. The ID identifies immutable source bytes. */
export class UserSlideTemplateStore {
  private readonly directory: string
  private pending: Promise<void> = Promise.resolve()

  constructor(userDataPath: string) {
    this.directory = join(userDataPath, 'slide-templates')
  }

  private file(id: string, suffix: '.json' | '.source') {
    if (!isUserSlideTemplateId(id)) throw new Error('Invalid user template ID.')
    return join(this.directory, id.slice('user:'.length) + suffix)
  }

  private serialize<T>(operation: () => Promise<T>): Promise<T> {
    const next = this.pending.then(operation)
    this.pending = next.then(
      () => undefined,
      () => undefined,
    )
    return next
  }

  async get(id: string): Promise<UserSlideTemplate | undefined> {
    if (!isUserSlideTemplateId(id)) return
    try {
      const { version, template } = JSON.parse(await readFile(this.file(id, '.json'), 'utf8')) as {
        version?: number
        template?: UserSlideTemplate
      }
      if (
        version !== 1 ||
        template?.id !== id ||
        typeof template.name !== 'string' ||
        !['pptx', 'potx'].includes(template.format) ||
        !Array.isArray(template.layouts) ||
        !template.canvas?.width ||
        !template.canvas?.height
      )
        return
      if (!(await stat(this.file(id, '.source'))).isFile()) return
      return template
    } catch (error) {
      if (missing(error) || error instanceof SyntaxError) return
      throw error
    }
  }

  async list(query = ''): Promise<UserSlideTemplate[]> {
    const names = await readdir(this.directory).catch((error: unknown) => {
      if (missing(error)) return []
      throw error
    })
    const term = query.normalize('NFKC').toLocaleLowerCase().trim()
    const templates = await Promise.all(
      names
        .filter((name) => /^[a-f0-9]{64}\.json$/.test(name))
        .map((name) => this.get('user:' + name.slice(0, -5))),
    )
    return templates
      .filter(
        (template): template is UserSlideTemplate =>
          !!template &&
          (!term || template.name.normalize('NFKC').toLocaleLowerCase().includes(term)),
      )
      .sort((a, b) => a.name.localeCompare(b.name) || a.id.localeCompare(b.id))
  }

  async importFile(path: string): Promise<UserSlideTemplate> {
    const extension = extname(path).toLowerCase()
    if (extension !== '.pptx' && extension !== '.potx')
      throw new Error('Choose a .pptx or .potx file.')
    const file = await stat(path)
    if (!file.isFile() || file.size > MAX_USER_TEMPLATE_BYTES)
      throw new Error('Choose a PowerPoint template up to 50 MB.')
    const bytes = await readFile(path)
    const { template } = await openUserTemplate(bytes, {
      name: basename(path, extname(path)).trim().slice(0, 100) || 'PowerPoint template',
      format: extension === '.pptx' ? 'pptx' : 'potx',
      importedAt: new Date().toISOString(),
    })
    return this.serialize(async () => {
      const existing = await this.get(template.id)
      if (existing) return existing
      await mkdir(this.directory, { recursive: true })
      await writeAtomic(this.file(template.id, '.source'), bytes)
      await writeAtomic(this.file(template.id, '.json'), JSON.stringify({ version: 1, template }))
      return template
    })
  }

  rename(id: string, name: string): Promise<UserSlideTemplate> {
    return this.serialize(async () => {
      const template = await this.get(id)
      const trimmed = typeof name === 'string' ? name.trim() : ''
      if (!template || !trimmed || trimmed.length > 100)
        throw new Error('Choose a template and a name up to 100 characters.')
      const renamed = { ...template, name: trimmed }
      await writeAtomic(this.file(id, '.json'), JSON.stringify({ version: 1, template: renamed }))
      return renamed
    })
  }

  remove(id: string): Promise<void> {
    return this.serialize(async () => {
      await unlink(this.file(id, '.source')).catch((error: unknown) => {
        if (!missing(error)) throw error
      })
      // A leftover manifest is inert once its source has been removed.
      await unlink(this.file(id, '.json')).catch(() => undefined)
    })
  }

  async open(id: string): Promise<OpenUserTemplate> {
    const template = await this.get(id)
    if (!template) throw new Error('The imported PowerPoint template is no longer available.')
    const source = await openUserTemplate(await readFile(this.file(id, '.source')), template)
    if (source.template.id !== id) throw new Error('The template source changed. Import it again.')
    return source
  }
}
