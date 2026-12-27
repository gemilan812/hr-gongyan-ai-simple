import { build } from 'esbuild'
import { cp } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'

const root = fileURLToPath(new URL('.', import.meta.url))
await build({
  absWorkingDir: root,
  entryPoints: { app: 'src/main.tsx' },
  bundle: true,
  minify: true,
  target: 'es2022',
  outdir: 'web',
})
await cp(new URL('./public', import.meta.url), new URL('./web', import.meta.url), { recursive: true })
