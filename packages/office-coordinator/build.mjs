import { build } from 'esbuild'
import { fileURLToPath } from 'node:url'

await build({
  absWorkingDir: fileURLToPath(new URL('.', import.meta.url)),
  entryPoints: { host: 'src/main.ts', gateway: 'src/gateway.ts' },
  outdir: 'dist',
  outExtension: { '.js': '.mjs' },
  bundle: true,
  platform: 'node',
  target: 'node22',
  format: 'esm',
  logLevel: 'warning',
  banner: {
    js: "import { createRequire as __makeRequire } from 'node:module'; const require=__makeRequire(import.meta.url);",
  },
})
