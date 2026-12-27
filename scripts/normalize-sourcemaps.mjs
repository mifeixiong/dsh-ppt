import { readdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'

/**
 * Canonicalize every sourcemap so a build on Windows (CRLF checkout) and a
 * build on Linux CI (LF checkout) produce identical bytes: sourcesContent
 * uses LF and the JSON is written in one canonical serialization.
 */
const libDir = fileURLToPath(new URL('../lib/', import.meta.url))
let normalized = 0
for (const name of readdirSync(libDir)) {
  if (!name.endsWith('.map')) continue
  const path = join(libDir, name)
  const map = JSON.parse(readFileSync(path, 'utf8'))
  if (Array.isArray(map.sourcesContent)) {
    map.sourcesContent = map.sourcesContent.map((source) => typeof source === 'string' ? source.replace(/\r\n/gu, '\n') : source)
  }
  const canonical = JSON.stringify(map)
  if (readFileSync(path, 'utf8') !== canonical) {
    writeFileSync(path, canonical)
    normalized += 1
  }
}
console.log(`normalized ${normalized} source map(s)`);
