/** Shared esbuild configuration for the Client bundles and the notices generator. */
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

/** Phase 1 passes `fonts={[]}`, so shaping never initializes; keep its top-level-await module out of the CJS bundle. */
const STUB_HARFBUZZ = {
  name: 'stub-harfbuzz',
  setup(build) {
    build.onResolve({ filter: /dist-TAILTLUC\.js$/ }, () => ({
      path: path.join(root, 'src/client/harfbuzz-stub.js'),
    }))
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
  plugins: [STUB_HARFBUZZ],
}
