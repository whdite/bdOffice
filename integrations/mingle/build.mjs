import { createHash, randomUUID } from 'node:crypto'
import { execFileSync } from 'node:child_process'
import {
  cpSync,
  existsSync,
  mkdirSync,
  mkdtempSync,
  readFileSync,
  renameSync,
  writeFileSync,
} from 'node:fs'
import { join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'

const here = fileURLToPath(new URL('.', import.meta.url)),
  root = resolve(here, '../..')
const upstream = '50efebbb86cdbb357bec26410f68e674b6b26ed7'
let work = join(root, '.build', 'mingle-managed')
const patch = join(here, 'managed.patch'),
  overlay = join(here, 'office-gateway.ts')
const release = join(root, 'packages', 'office-coordinator', 'dist', 'mingle')
const fingerprint = createHash('sha256')
  .update(upstream)
  .update(readFileSync(patch))
  .update(readFileSync(overlay))
  .update(process.platform + process.arch)
  .digest('hex')
function run(command, args, cwd = work, pipe = false) {
  return execFileSync(command, args, {
    cwd,
    windowsHide: true,
    encoding: 'utf8',
    stdio: pipe ? 'pipe' : 'inherit',
    env: { ...process.env, COREPACK_ENABLE_DOWNLOAD_PROMPT: '0' },
  })
}
function pnpm(args, cwd = work) {
  // The Windows corepack shim lives beside Node and accepts only these fixed build arguments.
  if (process.platform === 'win32')
    run(
      process.execPath,
      [
        join(resolve(process.execPath, '..'), 'node_modules', 'corepack', 'dist', 'corepack.js'),
        'pnpm',
        ...args,
      ],
      cwd,
    )
  else run('corepack', ['pnpm', ...args], cwd)
}
if (
  existsSync(join(release, '.managed-build')) &&
  readFileSync(join(release, '.managed-build'), 'utf8') === fingerprint &&
  existsSync(join(release, 'dist', 'cli', 'main.js')) &&
  existsSync(join(release, 'node_modules', '@botiverse', 'oar', 'package.json'))
)
  process.exit(0)
mkdirSync(join(root, '.build'), { recursive: true })
if (!existsSync(work))
  run(
    'git',
    [
      '-c',
      'core.longpaths=true',
      'clone',
      '--depth',
      '1',
      '--branch',
      'v0.4.16',
      'https://github.com/earayu/Mingle.git',
      work,
    ],
    root,
  )
if (run('git', ['rev-parse', 'HEAD'], work, true).trim() !== upstream)
  throw Error('Unexpected Mingle source revision')
function applies(reverse = false) {
  try {
    run('git', ['apply', ...(reverse ? ['--reverse'] : []), '--check', patch], work, true)
    return true
  } catch {
    return false
  }
}
if (!applies(true)) {
  if (!applies()) {
    // Preserve an older managed checkout or local experiments. Build this patch
    // from the pinned object in that clone without changing its source tree.
    const previous = work
    work = join(root, '.build', 'mingle-source-' + fingerprint.slice(0, 20))
    if (!existsSync(work)) {
      run('git', ['clone', '--no-checkout', '--local', previous, work], root)
      run('git', ['checkout', '--detach', upstream])
    }
    if (run('git', ['rev-parse', 'HEAD'], work, true).trim() !== upstream)
      throw Error('Unexpected cached Mingle revision')
  }
  if (!applies(true)) {
    run('git', ['apply', '--check', patch])
    run('git', ['apply', patch])
  }
}
cpSync(overlay, join(work, 'src', 'core', 'office-gateway.ts'))
pnpm(['install', '--frozen-lockfile'])
pnpm(['run', 'build:web'])
pnpm(['exec', 'tsc', '-p', 'tsconfig.build.json'])
run(process.execPath, ['scripts/copy-assets.mjs'])
run(process.execPath, ['scripts/package-remote.mjs'])
const stage = mkdtempSync(join(root, '.build', 'mingle-package-'))
for (const name of [
  'dist',
  'patches',
  'LICENSE',
  'package.json',
  'pnpm-lock.yaml',
  'pnpm-workspace.yaml',
])
  cpSync(join(work, name), join(stage, name), { recursive: true })
pnpm(['install', '--prod', '--frozen-lockfile', '--node-linker=hoisted', '--ignore-scripts'], stage)
writeFileSync(join(stage, '.managed-build'), fingerprint)
mkdirSync(resolve(release, '..'), { recursive: true })
if (existsSync(release))
  renameSync(release, join(root, '.build', 'mingle-previous-' + randomUUID()))
renameSync(stage, release)
console.log('Built managed Mingle', upstream)
