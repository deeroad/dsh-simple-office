/** Shared esbuild configuration for the Client bundles and the notices generator. */
import { readFile } from 'node:fs/promises'
import path from 'node:path'
import { fileURLToPath } from 'node:url'

export const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
export const ID = 'dsh-simple-office'

/** Host-provided modules that must not be bundled twice. */
export const HOST_EXTERNALS = [
  'react',
  'react-dom',
  'react-dom/client',
  'react-dom/server',
  'react/jsx-runtime',
  'react/jsx-dev-runtime',
]

/**
 * The HarfBuzz runtime module uses top-level await, so ship it as its own
 * package-local async chunk. The engine's dynamic import becomes a DSH
 * `require.async()` call; the chunk wrapper supplies that helper.
 */
export const ASYNC_IMPORT_HELPER = '__DSH_SIMPLE_OFFICE_IMPORT_CHUNK__'
const REQUIRED_SHAPER_IMPORT = "import('./dist-TAILTLUC.js')"
const HARFBUZZ_CHUNK = `${ASYNC_IMPORT_HELPER}('./client.harfbuzz.js')`

const HARFBUZZ_IMPORT = {
  name: 'harfbuzz-async-chunk',
  setup(build) {
    build.onLoad({ filter: /@docx-editor\.dev[\\/]+core[\\/]+dist[\\/]+chunk-[^\\/]+\.js$/ }, async (args) => {
      const source = await readFile(args.path, 'utf8')
      if (!source.includes(REQUIRED_SHAPER_IMPORT)) return { contents: source, loader: 'js' }
      return {
        contents: source.replaceAll(REQUIRED_SHAPER_IMPORT, HARFBUZZ_CHUNK),
        loader: 'js',
      }
    })
  },
}

export const COMMON = {
  absWorkingDir: root,
  bundle: true,
  write: false,
  format: 'cjs',
  platform: 'browser',
  target: ['es2022'],
  jsx: 'automatic',
  external: HOST_EXTERNALS,
  loader: { '.css': 'text' },
  define: { 'process.env.NODE_ENV': '"production"' },
  minify: true,
  legalComments: 'inline',
  charset: 'utf8',
  logLevel: 'warning',
  plugins: [HARFBUZZ_IMPORT],
}
