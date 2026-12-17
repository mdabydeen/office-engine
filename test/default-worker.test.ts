import { describe, expect, test } from 'bun:test'
import react from '@vitejs/plugin-react'
import { build, type Rollup } from 'vite'
import { defaultWorker } from '#default-worker'

const src = `${import.meta.dir}/../src`

/**
 * The JavaScript of a production build (Vite, as the playground and the site are built) of `entry`, a module that
 * imports from src/ the way an app does.
 */
async function bundle(entry: string): Promise<string> {
  const id = '\0default-worker-entry'
  const out = (await build({
    configFile: false,
    logLevel: 'silent',
    plugins: [react(), { name: 'entry', resolveId: (s) => (s === 'entry' ? id : undefined), load: (s) => (s === id ? entry : undefined) }],
    worker: { format: 'es' },
    build: { write: false, minify: false, rollupOptions: { input: 'entry', external: [/^react(-dom)?(\/|$)/] } },
  })) as Rollup.RolldownOutput | Rollup.RolldownOutput[]
  return [out]
    .flat()
    .flatMap((o) => o.output)
    .map((f) => (f.type === 'chunk' ? f.code : ''))
    .join('\n')
}

const workers = (js: string) => js.match(/new Worker\(/g)?.length ?? 0

describe('the default worker', () => {
  // The worker used to be registered by `import './core/default-worker'` in src/index.ts. That barrel is not in
  // `sideEffects`, so a production build that resolved `DocViewer` past it dropped the import, and the engine ran on
  // the main thread (the GitHub Pages playground did). Dev servers do not bundle, so only a build shows it.
  test('is in a production build of a viewer imported through the package root', async () => {
    const js = await bundle(`import { DocViewer } from '${src}/index.ts'; console.log(DocViewer)`)
    expect(workers(js)).toBeGreaterThan(0)
  }, 120_000)

  test('is in a production build that opens documents through office-engine/core', async () => {
    const js = await bundle(`import { DocumentClient } from '${src}/core/index.ts'; DocumentClient.open('/a.docx')`)
    expect(workers(js)).toBeGreaterThan(0)
  }, 120_000)

  test('stays out of a build that opens no document', async () => {
    const js = await bundle(`import { highlight } from '${src}/core/index.ts'; console.log(highlight('let a = 1', 'js'))`)
    expect(workers(js)).toBe(0)
  }, 120_000)

  test('is none outside a browser bundle (unit tests, Node): the engine runs on the calling thread', () => {
    expect(defaultWorker).toBeUndefined()
  })
})
