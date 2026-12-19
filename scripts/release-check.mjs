#!/usr/bin/env node
/**
 * release-check.mjs — guards for the release workflow.
 *
 *   node scripts/release-check.mjs version <tag>        every published package's version == tag (v-prefix optional)
 *   node scripts/release-check.mjs tarballs <dir> <tag>  each .tgz in <dir>: version == tag, dist-only manifest,
 *                                                        no `workspace:` ranges, only dist/ + README/LICENSE/CHANGELOG
 */
import { readFileSync, readdirSync } from 'node:fs'
import { join, resolve, dirname } from 'node:path'
import { fileURLToPath } from 'node:url'
import { execFileSync } from 'node:child_process'

const PUBLISHED = ['core', 'charts', 'shapes']
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const [mode, arg, tagArg] = process.argv.slice(2)
const errors = []
const want = (tag) => {
  if (!tag) throw new Error('missing tag')
  return tag.replace(/^refs\/tags\//, '').replace(/^v/, '')
}

if (mode === 'version') {
  const v = want(arg)
  for (const p of PUBLISHED) {
    const m = JSON.parse(readFileSync(join(root, 'packages', p, 'package.json'), 'utf8'))
    if (m.private) errors.push(`${m.name} is private`)
    if (m.version !== v) errors.push(`${m.name} is ${m.version}, tag says ${v}`)
  }
} else if (mode === 'tarballs') {
  const v = want(tagArg)
  const dir = resolve(arg)
  const tgz = readdirSync(dir).filter((f) => f.endsWith('.tgz'))
  if (tgz.length !== PUBLISHED.length) errors.push(`expected ${PUBLISHED.length} tarballs in ${dir}, found ${tgz.length}`)
  const allowed = /^package\/(dist\/.+|package\.json|README\.md|LICENSE|CHANGELOG\.md)$/
  for (const f of tgz) {
    const path = join(dir, f)
    const files = execFileSync('tar', ['-tzf', path], { encoding: 'utf8' }).trim().split('\n')
    for (const name of files) if (!allowed.test(name)) errors.push(`${f}: unexpected file ${name}`)
    const m = JSON.parse(execFileSync('tar', ['-xzOf', path, 'package/package.json'], { encoding: 'utf8' }))
    if (m.version !== v) errors.push(`${f}: version ${m.version}, tag says ${v}`)
    const text = JSON.stringify({ main: m.main, module: m.module, types: m.types, exports: m.exports })
    if (/\.\/src\//.test(text)) errors.push(`${f}: manifest still points at src/`)
    if (!/\.\/dist\//.test(text)) errors.push(`${f}: manifest has no dist/ entry points`)
    for (const field of ['dependencies', 'peerDependencies', 'optionalDependencies']) {
      for (const [name, range] of Object.entries(m[field] ?? {})) {
        if (String(range).startsWith('workspace:')) errors.push(`${f}: ${field}.${name} = ${range}`)
        if (name.startsWith('@office-graphics/') && range !== `^${v}`) errors.push(`${f}: ${name}@${range}, expected ^${v}`)
      }
    }
    if (m.publishConfig?.exports) errors.push(`${f}: publishConfig was not applied`)
    console.log(`${f}: ${m.name}@${m.version}, ${files.length} files`)
  }
} else {
  console.error('usage: release-check.mjs version <tag> | tarballs <dir> <tag>')
  process.exit(2)
}

if (errors.length) {
  for (const e of errors) console.error('✗ ' + e)
  process.exit(1)
}
console.log('release-check: ok')
