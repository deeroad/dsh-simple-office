/**
 * Phase 1 passes `fonts={[]}`. Documents without embedded fonts therefore skip
 * shaping and lay out text with browser measurement. The upstream HarfBuzz
 * Emscripten module uses top-level await, which cannot execute inside the
 * synchronous DSH module factory; this stub keeps it out of the bundle until
 * shaping is integrated through an asynchronous asset path. A document that
 * carries embedded fonts reaches this stub, where shaping initialization fails
 * and the editor keeps its browser-measurement fallback.
 */
export function versionString() {
  throw new Error('HarfBuzz shaping is unavailable in the preview-only build of dsh-simple-office.')
}
