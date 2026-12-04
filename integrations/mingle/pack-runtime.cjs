const { createHash } = require('node:crypto')
const { createReadStream } = require('node:fs')
const { mkdir, readdir, realpath, stat, writeFile } = require('node:fs/promises')
const { isAbsolute, join, relative, sep } = require('node:path')
const tar = require('tar')

// Windows consumers can read regular files without symlink privileges, including when
// the production tree is assembled by pnpm on a Unix build host.
async function archiveMembers(source) {
  const root = await realpath(source)
  const members = []
  async function visit(directory, name, ancestors) {
    const entries = await readdir(directory, { withFileTypes: true })
    entries.sort((a, b) => (a.name < b.name ? -1 : a.name > b.name ? 1 : 0))
    for (const entry of entries) {
      const member = name ? name + '/' + entry.name : entry.name
      let file = join(directory, entry.name)
      let info = entry
      if (entry.isSymbolicLink()) {
        file = await realpath(file)
        const path = relative(root, file)
        if (
          path === '..' ||
          path.startsWith('..' + sep) ||
          isAbsolute(path) ||
          ancestors.includes(file)
        )
          throw Error('Invalid link in the managed gateway: ' + member)
        info = await stat(file)
      }
      if (!info.isFile() && !info.isDirectory())
        throw Error('Unsupported gateway member: ' + member)
      members.push(member)
      if (info.isDirectory()) await visit(file, member, [...ancestors, file])
    }
  }
  await visit(root, '', [root])
  return members
}

module.exports = async function packMingleRuntime(source, resources) {
  await mkdir(resources, { recursive: true })
  const archive = join(resources, 'mingle-runtime.tgz')
  const members = await archiveMembers(source)
  // The pnpm tree contains hard links. Serial packing keeps their targets ahead of
  // their references even when thousands of small SDK files are queued together.
  tar.create(
    {
      cwd: source,
      file: archive,
      gzip: true,
      portable: true,
      noMtime: true,
      sync: true,
      noDirRecurse: true,
      follow: true,
      strict: true,
    },
    members,
  )
  let written = 0
  await tar.list({
    file: archive,
    strict: true,
    onReadEntry: () => {
      written++
    },
  })
  if (written !== members.length)
    throw Error(`Incomplete managed gateway archive (${written}/${members.length} entries).`)
  const hash = createHash('sha256')
  for await (const chunk of createReadStream(archive)) hash.update(chunk)
  await writeFile(archive + '.sha256', hash.digest('hex') + '\n')
}
