import assert from 'node:assert/strict'
import test from 'node:test'
import { mkdtemp, readFile, readdir, rm, writeFile, mkdir, symlink } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, relative, isAbsolute } from 'node:path'
import { createHash } from 'node:crypto'
import { createServer } from 'node:http'
import { createTemplateLibrary } from '../template-library.js'
import { createTemplateMutationHandler } from '../template-http.js'
import { createTemplateTool } from '../template-tool.js'
import { createCatalog } from '../catalog.js'

const png = Buffer.from('89504e470d0a1a0a00000000', 'hex')
const input = title => ({ file: { name: 'example.xlsx', data: Buffer.from('isolated reference fixture') }, metadata: { title, category: '预算', tags: ['月度'], origin: '自制' } })
async function fixture(t, overrides = {}) {
  const directory = await mkdtemp(join(tmpdir(), 'dsh-office-library-test-'))
  t.after(async () => {
    const rel = relative(tmpdir(), directory)
    assert.ok(rel && !isAbsolute(rel) && !rel.startsWith('..') && rel.startsWith('dsh-office-library-test-'))
    await rm(directory, { recursive: true, force: true })
  })
  const assets = { validate: async () => ({ allowPreview: true }), validatePng: async () => {}, render: async (_path, _kind, output) => writeFile(output, png), ...overrides }
  const library = createTemplateLibrary({ root: join(directory, 'library'), assets, serializeYaml: JSON.stringify })
  return { directory, library }
}

test('import is an exact independent copy with metadata, generated skill and preview', async t => {
  const { library } = await fixture(t)
  const value = input('每月预算'), item = await library.import(value)
  assert.deepEqual(await readFile(item.referencePath), value.file.data)
  assert.equal(item.sha256, createHash('sha256').update(value.file.data).digest('hex'))
  assert.equal(item.source, 'user'); assert.equal(item.mutable, true)
  assert.match(await readFile(item.skillPath, 'utf8'), /参考件只读/)
  assert.deepEqual(await library.preview(item.id), png)
  assert.equal((await library.list()).items.length, 1)
})
test('duplicates require an explicit independent-copy request', async t => {
  const { library } = await fixture(t)
  const first = await library.import(input('One'))
  await assert.rejects(library.import(input('Two')), error => error.status === 409 && error.duplicateId === first.id)
  const second = await library.import({ ...input('Two'), allowDuplicate: true })
  assert.notEqual(first.id, second.id)
})
test('metadata updates preserve prior revisions and reject stale concurrent edits', async t => {
  const { library } = await fixture(t)
  const first = await library.import(input('Original'))
  const results = await Promise.allSettled([
    library.update({ id: first.id, expectedRevision: 1, metadata: { title: 'Updated' } }),
    library.update({ id: first.id, expectedRevision: 1, metadata: { title: 'Stale' } }),
  ])
  assert.equal(results[0].status, 'fulfilled'); assert.equal(results[1].reason.status, 409)
  const second = results[0].value
  assert.equal(second.revision, 2); assert.notEqual(first.referencePath, second.referencePath)
  assert.deepEqual(await readFile(first.referencePath), await readFile(second.referencePath))
  assert.equal((await library.get(first.id)).title, 'Updated')
  assert.notEqual(first.previewUrl, second.previewUrl)
})
test('replacement references cannot switch formats and do not overwrite old references', async t => {
  const { library } = await fixture(t)
  const first = await library.import(input('Original'))
  await assert.rejects(library.update({ id: first.id, expectedRevision: 1, file: { name: 'x.docx', data: Buffer.from('new') } }), { status: 400 })
  const second = await library.update({ id: first.id, expectedRevision: 1, file: { name: 'new.xlsx', data: Buffer.from('new reference') } })
  assert.equal((await readFile(first.referencePath)).toString(), 'isolated reference fixture')
  assert.equal((await readFile(second.referencePath)).toString(), 'new reference')
})
test('archive and restore are reversible and preserve all reference bytes', async t => {
  const { library } = await fixture(t)
  const item = await library.import(input('Archive me'))
  const archived = await library.archive(item.id, item.revision)
  assert.equal(archived.available, false); assert.equal((await library.list()).items.length, 0)
  assert.deepEqual(await library.preview(item.id, true), png)
  const restored = await library.restore(item.id, item.revision)
  assert.equal(restored.available, true)
  assert.deepEqual(await readFile(restored.referencePath), input('').file.data)
})
test('invalid references never publish a template and only private staging is cleaned', async t => {
  const { library } = await fixture(t, { validate: async () => { throw new Error('invalid Office fixture') } })
  await assert.rejects(library.import(input('Bad')), /invalid Office/)
  assert.equal((await library.list()).items.length, 0)
  assert.deepEqual(await readdir(library.root), [])
})
test('preview failures are nonfatal and unsafe automatic rendering is skipped', async t => {
  let renders = 0
  const { library } = await fixture(t, { validate: async () => ({ allowPreview: false, reason: 'external relationship' }), render: async () => { renders++ } })
  const item = await library.import(input('No preview'))
  assert.equal(renders, 0); assert.equal(item.previewUrl, null); assert.equal(item.previewWarning, 'external relationship')
  const other = await fixture(t, { render: async () => { throw new Error('LibreOffice unavailable') } })
  assert.match((await other.library.import(input('Fallback'))).previewWarning, /未生成/)
})
test('builtin and traversal IDs, oversized fields and macro formats are rejected', async t => {
  const { library } = await fixture(t)
  for (const id of ['artifact-template-design-report', '../outside', 'user-../../outside']) await assert.rejects(library.get(id))
  await assert.rejects(library.import({ ...input('Bad'), file: { name: 'book.xlsm', data: Buffer.from('x') } }), { status: 400 })
  await assert.rejects(library.import({ ...input('x'.repeat(101)) }), { status: 400 })
  await assert.rejects(library.import({ ...input('Bad'), metadata: { title: 'Bad', tags: 'not an array' } }), { status: 400 })
})
test('aborted imports do not create a library or publish a new revision', async t => {
  const { library } = await fixture(t)
  const controller = new AbortController(); controller.abort(new Error('cancelled fixture'))
  await assert.rejects(library.import(input('Cancelled'), controller.signal), /cancelled/)
  assert.equal((await library.list()).items.length, 0)
})
test('user library has no cache and archived entries never become generation templates', async t => {
  const { library, directory } = await fixture(t)
  await mkdir(join(directory, 'plugin/skills'), { recursive: true })
  const catalog = createCatalog({ root: join(directory, 'plugin'), parseYaml: JSON.parse, library })
  assert.equal((await catalog.list()).items.length, 0)
  const item = await library.import(input('New'))
  assert.equal((await catalog.list()).items.length, 1)
  await library.archive(item.id, 1)
  const data = await catalog.list()
  assert.equal(data.items.length, 0); assert.equal(data.archivedItems.length, 1)
})
test('symbolic links cannot redirect a user template outside the library', async t => {
  const { library, directory } = await fixture(t)
  const item = await library.import(input('Safe'))
  const outside = join(directory, 'outside'); await mkdir(outside)
  const base = join(library.root, item.id)
  const saved = join(directory, 'saved-template')
  const { rename } = await import('node:fs/promises')
  await rename(base, saved)
  try { await symlink(outside, base, process.platform === 'win32' ? 'junction' : 'dir') }
  catch (error) { if (['EPERM', 'EACCES'].includes(error.code)) { t.skip('Host does not permit test symlinks'); return }; throw error }
  await assert.rejects(library.get(item.id), { status: 403 })
})
test('a broken user-library root cannot disable builtin Office skills', async t => {
  const { directory } = await fixture(t)
  const root = join(directory, 'plugin')
  await mkdir(join(root, 'skills/documents'), { recursive: true })
  await writeFile(join(root, 'skills/documents/SKILL.md'), '---\n{"name":"Documents"}\n---\nFixture')
  const catalog = createCatalog({ root, parseYaml: JSON.parse, library: { root: 'unavailable fixture', list: async () => { throw new Error('denied fixture') } } })
  const result = await catalog.list()
  assert.equal(result.items[0].id, 'documents'); assert.equal(result.warnings.length, 2)
})

async function httpFixture(t) {
  const { library } = await fixture(t)
  const server = createServer(createTemplateMutationHandler(library))
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
  t.after(() => new Promise(resolve => { server.closeAllConnections(); server.close(resolve) }))
  return { library, url: `http://127.0.0.1:${server.address().port}` }
}
function form(title = 'Uploaded') {
  const value = new FormData()
  value.set('action', 'import'); value.set('metadata', JSON.stringify({ title }))
  value.set('file', new Blob([input('').file.data]), 'uploaded.xlsx')
  return value
}
test('multipart uploads and JSON archive operations use the shared library', async t => {
  const { library, url } = await httpFixture(t)
  const response = await fetch(url, { method: 'POST', body: form() })
  assert.equal(response.status, 200)
  const { item } = await response.json()
  const archived = await fetch(url, { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ action: 'archive', id: item.id, expectedRevision: 1 }) })
  assert.equal(archived.status, 200); assert.equal((await library.list()).items.length, 0)
})
test('cross-site, malformed and duplicate upload fields are rejected without writes', async t => {
  const { library, url } = await httpFixture(t)
  assert.equal((await fetch(url, { method: 'POST', headers: { origin: 'https://foreign.invalid' }, body: form() })).status, 403)
  assert.equal((await fetch(url, { method: 'POST', headers: { 'content-type': 'application/json' }, body: '{' })).status, 400)
  const duplicate = form(); duplicate.append('action', 'update')
  assert.equal((await fetch(url, { method: 'POST', body: duplicate })).status, 400)
  assert.equal((await library.list()).items.length, 0)
})

test('agent writes are denied under read-only mode before any file read or mutation', async () => {
  const tool = createTemplateTool({ ctx: { get: () => ({ resolve: () => ({ mode: 'read-only' }) }) },
    library: { root: join(tmpdir(), 'fake-library'), import() { assert.fail('No write') } }, catalog: {}, defineTool: value => value,
    validateEscalationArgs() {}, writableRoots: () => [], FsError: Error })
  await assert.rejects(tool.execute({ action: 'import', filePath: 'private.xlsx' }, { signal: new AbortController().signal }), /审批/)
})
test('agent import uses host file service and native one-call approval', async t => {
  const { library } = await fixture(t)
  let approvals = 0, reads = 0
  const ctx = { get: name => name === 'sandboxPolicy' ? { resolve: () => ({ mode: 'read-only' }) } : {},
    fs: { resolve: async path => ({ displayPath: path }), stat: async () => ({ type: 'file', size: 4 }), readBytes: async () => { reads++; return Buffer.from('data') } } }
  const tool = createTemplateTool({ ctx, library, catalog: {}, defineTool: value => value, validateEscalationArgs() {}, writableRoots: () => [], FsError: Error,
    approveEscalation: async request => { approvals++; assert.equal(request.requestedMode, 'danger-full-access'); return 'danger-full-access' } })
  const result = await tool.execute({ action: 'import', filePath: 'report.xlsx', title: 'Agent import', sandbox_permissions: 'danger-full-access', justification: 'Add requested template to the global library' }, { signal: new AbortController().signal, agent: { session: { header: { cwd: 'D:/isolated' } } } })
  assert.equal(approvals, 1); assert.equal(reads, 1); assert.equal(result.item.title, 'Agent import')
})
test('denied agent approval never reads a source file', async () => {
  const tool = createTemplateTool({ ctx: { get: () => ({ resolve: () => ({ mode: 'read-only' }) }) }, library: {}, catalog: {}, defineTool: value => value,
    validateEscalationArgs() {}, writableRoots: () => [], FsError: Error, approveEscalation: async () => { throw new Error('user rejected') } })
  await assert.rejects(tool.execute({ action: 'import', filePath: 'x.xlsx', sandbox_permissions: 'danger-full-access', justification: 'request' }, { signal: new AbortController().signal }), /user rejected/)
})
