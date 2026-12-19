#!/usr/bin/env node
/**
 * pack-manifest.mjs — swap a package's manifest to its published form for the
 * duration of `bun pm pack` / `bun publish` / `npm pack` / `npm publish`.
 *
 * In the repo `exports` / `main` / `types` point at `src/` (TypeScript), so
 * workspace tools and `file:` consumers read source with no build. The tarball
 * ships `dist/` only, so on `prepack` this script:
 *   - backs `package.json` up to `.package.json.pack-backup`;
 *   - hoists `publishConfig.{exports,main,module,types,typings,bin}` to the top
 *     level (pnpm's semantics; bun and npm do not apply them themselves);
 *   - rewrites `workspace:` ranges to the sibling package's real version
 *     (`workspace:^` → `^x.y.z`), so plain `npm publish` works too;
 * and on `postpack` restores the backup. Both package managers re-read the
 * manifest after `prepack`, so the swapped one is what lands in the tarball.
 *
 *   node ../../scripts/pack-manifest.mjs swap | restore    (cwd = the package)
 */
import { readFileSync, writeFileSync, existsSync, renameSync, readdirSync } from 'node:fs'
import { join, resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'

const MANIFEST = 'package.json'
const BACKUP = '.package.json.pack-backup'
const HOIST = ['exports', 'main', 'module', 'types', 'typings', 'bin']

const mode = process.argv[2]
const cwd = process.cwd()
const manifestPath = join(cwd, MANIFEST)
const backupPath = join(cwd, BACKUP)

function workspaceVersions() {
  const root = resolve(dirname(fileURLToPath(import.meta.url)), '..', 'packages')
  const out = {}
  for (const dir of readdirSync(root)) {
    const p = join(root, dir, MANIFEST)
    if (!existsSync(p)) continue
    const m = JSON.parse(readFileSync(p, 'utf8'))
    out[m.name] = m.version
  }
  return out
}

function swap() {
  // A backup left by an interrupted run holds the real source manifest.
  if (existsSync(backupPath)) renameSync(backupPath, manifestPath)
  const text = readFileSync(manifestPath, 'utf8')
  const m = JSON.parse(text)
  const pub = { ...(m.publishConfig ?? {}) }
  for (const k of HOIST) {
    if (k in pub) {
      m[k] = pub[k]
      delete pub[k]
    }
  }
  m.publishConfig = pub
  const versions = workspaceVersions()
  for (const field of ['dependencies', 'peerDependencies', 'optionalDependencies', 'devDependencies']) {
    const deps = m[field]
    if (!deps) continue
    for (const [name, range] of Object.entries(deps)) {
      if (typeof range !== 'string' || !range.startsWith('workspace:')) continue
      const v = versions[name]
      if (!v) throw new Error(`pack-manifest: ${name} is not a workspace package`)
      const spec = range.slice('workspace:'.length)
      deps[name] = spec === '*' || spec === '' ? v : spec === '^' || spec === '~' ? spec + v : spec
    }
  }
  writeFileSync(backupPath, text)
  writeFileSync(manifestPath, JSON.stringify(m, null, 2) + '\n')
}

function restore() {
  if (existsSync(backupPath)) renameSync(backupPath, manifestPath)
}

if (mode === 'swap') swap()
else if (mode === 'restore') restore()
else {
  console.error('usage: pack-manifest.mjs swap | restore')
  process.exit(2)
}
