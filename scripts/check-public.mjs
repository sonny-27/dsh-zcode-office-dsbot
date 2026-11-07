import assert from 'node:assert/strict'
import { readdir, readFile, lstat } from 'node:fs/promises'
import { resolve, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const skip = new Set(['.git', 'node_modules', '__pycache__', '.venv', '.test-output', 'test-results', 'playwright-report'])
const expectedSkills = ['documents', 'Spreadsheets', 'Presentations', 'pdf', 'artifact-template-project-review', 'artifact-template-project-budget', 'artifact-template-project-brief'].sort()
const skills = (await readdir(join(root, 'skills'), { withFileTypes: true })).filter(item => item.isDirectory()).map(item => item.name).sort()
assert.deepEqual(skills, expectedSkills)
let count = 0
async function scan(path, prefix = '') {
  for (const entry of await readdir(path, { withFileTypes: true })) {
    if (skip.has(entry.name)) continue
    const full = join(path, entry.name), relative = prefix + entry.name
    assert.ok(!(await lstat(full)).isSymbolicLink(), 'No public symlinks: ' + relative)
    if (entry.isDirectory()) {
      assert.ok(!['vendor', 'sessions', 'memory', 'backups', 'payload', 'storages'].includes(entry.name), 'No private/vendored tree: ' + relative)
      await scan(full, relative + '/')
      continue
    }
    if (entry.name.endsWith('.tgz')) continue
    assert.ok(!/^(?:\.env(?:\..*)?|\.npmrc|auth\.json|.*credentials.*|.*session.*\.jsonl)$/i.test(entry.name), 'No credential/runtime file: ' + relative)
    if (/\.(?:js|mjs|py|md|json|ya?ml|txt)$/.test(entry.name)) {
      const text = await readFile(full, 'utf8')
      assert.doesNotMatch(text, /(?:gh[pousr]_[A-Za-z0-9]{30,}|github_pat_[A-Za-z0-9_]{40,}|sk-(?:proj-|ant-)?[A-Za-z0-9_-]{24,})/, 'Secret signature: ' + relative)
      assert.doesNotMatch(text, /C:[\\/]+Users[\\/]+woyis|192\.168\.50\.104/, 'Private source path: ' + relative)
    }
    count++
  }
}
await scan(root)
const readme = await readFile(join(root, 'README.md'), 'utf8')
for (const path of [...readme.matchAll(/!\[[^\]]*\]\(([^)]+)\)/g)].map(item => item[1])) {
  const png = await readFile(join(root, path))
  assert.equal(png.subarray(0, 8).toString('hex'), '89504e470d0a1a0a')
  assert.ok(png.readUInt32BE(16) >= 300 && png.readUInt32BE(20) >= 200)
}
assert.ok((await readFile(join(root, 'LICENSE'), 'utf8')).includes('Apache License'))
console.log(`Public inventory: ${count} source/docs/original-asset files, 7 original skill directories, README images and license checked; excluded trees absent. This is a heuristic publication check, not a guarantee of secret detection.`)
