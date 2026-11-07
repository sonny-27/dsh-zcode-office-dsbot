import assert from 'node:assert/strict'
import test from 'node:test'
import vm from 'node:vm'
import { readFile, mkdtemp, writeFile, rm } from 'node:fs/promises'
import { randomUUID } from 'node:crypto'
import { createServer } from 'node:http'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { createContentInspector, createContentInspectHandler } from '../content-inspect.js'

let plugin
vm.runInNewContext(await readFile(new URL('../client.js', import.meta.url), 'utf8'), {
  window: { __ModuleLoader__: { load(registration) { plugin = registration.factory(() => ({})) } } },
  setTimeout, crypto: { randomUUID },
})
test('Word feedback identifies a specific image and selected text by source anchors', () => {
  const location = plugin.wordLocation([
    { kind: 'image', part: 'word/document.xml', path: '/w:document/w:body/w:p[3]/w:r/w:drawing', label: 'Architecture', relationshipId: 'rId9', imagePart: 'word/media/image1.png', drawingId: '7' },
    { kind: 'paragraph', part: 'word/document.xml', path: '/w:document/w:body/w:p[2]', quote: 'selected phrase', textStart: 10, textEnd: 25 },
  ])
  assert.match(location, /rId9/); assert.match(location, /image1.png/); assert.match(location, /selected phrase/)
  const hash = 'a'.repeat(64)
  const prompt = plugin.buildFileEditPrompt('D:/isolated/report.docx', location, 'Replace only the selected picture and phrase', hash)
  assert.match(prompt, /SHA256=/); assert.match(prompt, /不按旧序号盲改/); assert.match(prompt, /_updated.docx/)
})
test('Excel addresses remain exact across reversed drags, merged cells and distant columns', () => {
  assert.equal(plugin.rangeAddress(plugin.cellRange({ row: 8, column: 28 }, { row: 3, column: 26 })), 'Z3:AB8')
  assert.equal(plugin.rangeAddress(plugin.cellRange({ r1: 1, r2: 1, c1: 1, c2: 4 })), 'A1:D1')
  assert.match(plugin.excelLocation("O'Brien", [{ r1: 1, r2: 2, c1: 16384, c2: 16384 }]), /XFD1:XFD2/)
  assert.equal(plugin.wordLocation([]), ''); assert.equal(plugin.excelLocation('Budget', []), '')
})
async function inspectorFixture(t, execute) {
  const root = await mkdtemp(join(tmpdir(), 'dsh-content-inspect-test-'))
  t.after(() => rm(root, { recursive: true, force: true }))
  const path = join(root, 'fixture.docx'); await writeFile(path, 'isolated mocked Office fixture')
  return { path, inspector: createContentInspector({ root, python: 'fake-python', execute }) }
}
test('content inspection validates path, kind and bounded viewport options', async t => {
  const { path, inspector } = await inspectorFixture(t, async () => JSON.stringify({ kind: 'document', sha256: 'a'.repeat(64), items: [] }))
  await assert.rejects(inspector.inspect({ path: 'relative.docx', kind: 'document' }))
  await assert.rejects(inspector.inspect({ path, kind: 'spreadsheet' }))
  await assert.rejects(inspector.inspect({ path, kind: 'document', count: 1000 }))
  assert.equal((await inspector.inspect({ path, kind: 'document' })).source.sha256, 'a'.repeat(64))
})
test('a file modified during read-only inspection is never accepted as a stable snapshot', async t => {
  let fixture
  fixture = await inspectorFixture(t, async () => { await writeFile(fixture.path, 'changed fixture with a different length'); return JSON.stringify({ kind: 'document', sha256: 'b'.repeat(64) }) })
  await assert.rejects(fixture.inspector.inspect({ path: fixture.path, kind: 'document' }), { status: 409 })
})
test('only completed snapshots are cached and source changes invalidate them', async t => {
  let calls = 0
  const { path, inspector } = await inspectorFixture(t, async () => { calls++; return JSON.stringify({ kind: 'document', sha256: 'a'.repeat(64), items: [] }) })
  const first = await inspector.inspect({ path, kind: 'document' })
  assert.equal(await inspector.inspect({ path, kind: 'document' }), first)
  assert.equal(calls, 1)
  await writeFile(path, 'a new isolated fixture with different bytes and length')
  assert.notEqual(await inspector.inspect({ path, kind: 'document' }), first)
  assert.equal(calls, 2)
})
test('cancelling one pending inspection cannot cancel a separately queued request', async t => {
  let calls = 0, started
  const ready = new Promise(resolve => { started = resolve })
  const { path, inspector } = await inspectorFixture(t, async (_python, _args, _timeout, signal) => {
    if (++calls === 1) {
      started()
      await new Promise((_resolve, reject) => signal.addEventListener('abort', () => reject(signal.reason), { once: true }))
    }
    return JSON.stringify({ kind: 'document', sha256: 'a'.repeat(64), items: [] })
  })
  const controller = new AbortController()
  const cancelled = inspector.inspect({ path, kind: 'document' }, controller.signal)
  const rejected = assert.rejects(cancelled, /isolated cancellation/)
  await ready
  const next = inspector.inspect({ path, kind: 'document' }, new AbortController().signal)
  controller.abort(new Error('isolated cancellation'))
  await rejected
  assert.equal((await next).kind, 'document')
  assert.equal(calls, 2)
})
test('content HTTP boundary rejects cross-site, malformed and oversized requests before inspection', async t => {
  let calls = 0
  const server = createServer(createContentInspectHandler({ async inspect() { calls++; return { kind: 'document' } } }))
  await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
  t.after(() => new Promise(resolve => { server.close(resolve); server.closeAllConnections() }))
  const url = `http://127.0.0.1:${server.address().port}/inspect-content`
  const post = (body, headers = {}) => fetch(url, { method: 'POST', headers: { 'content-type': 'application/json', ...headers }, body })
  assert.equal((await post('{}', { origin: 'http://other.invalid' })).status, 403)
  assert.equal((await post('{}', { origin: 'not a URL' })).status, 403)
  assert.equal((await post('{}', { 'sec-fetch-site': 'cross-site' })).status, 403)
  assert.equal((await post('{}', { 'content-type': 'text/plain' })).status, 415)
  assert.equal((await post('{')).status, 400)
  assert.equal((await post('[]')).status, 400)
  assert.equal((await post(JSON.stringify({ oversized: 'x'.repeat(65536) }))).status, 413)
  assert.equal(calls, 0)
  assert.equal((await post('{}', { origin: url })).status, 200)
  assert.equal(calls, 1)
})
function sessionFixture() {
  const calls = [], drafts = { original: 'Keep original draft' }, list = { byId: { original: { id: 'original', retainedBy: { mainView: 1 } } } }
  let selection = { sessionId: 'original' }, releases = 0, failDraft = false, failCreate = false
  const workspaces = { phase: 'ready', items: [{ workspaceId: 'workspace-a', path: 'D:/A', sessionIds: ['original'] }, { workspaceId: 'workspace-b', path: 'D:/B', sessionIds: [] }] }
  const navigation = { selection: { getSnapshot: () => selection }, openSession(id) { selection = { sessionId: id }; for (const row of Object.values(list.byId)) row.retainedBy = { mainView: row.id === id ? 1 : 0 } } }
  const ctx = {
    workspaces: { list: { getSnapshot: () => workspaces } },
    sessions: { binding: id => ({ ctx: { sessionId: id } }), list: { getSnapshot: () => list }, async create(options) { calls.push(options); if (failCreate) throw new Error('native create failed'); list.byId[options.sessionId] = { id: options.sessionId }; drafts[options.sessionId] = ''; return options.sessionId },
      retain() { return { ready: Promise.resolve(), release() { releases++ } } } },
    get(key) { return key === 'uiWorkspace' ? navigation : key === 'conversation' ? { input: { for: ({ sessionId: id }) => ({ state: { getSnapshot: () => ({ draft: drafts[id] }) }, setDraft(text) { if (failDraft) throw new Error('draft unavailable'); drafts[id] = text } }) }, send() { assert.fail('Never submit automatically') } } : undefined },
  }
  return { ctx, calls, drafts, workspaces, navigation, get releases() { return releases }, failDraft: value => { failDraft = value }, failCreate: value => { failCreate = value } }
}
test('template creation uses the explicitly chosen workspace and only fills the new draft', async () => {
  const h = sessionFixture(), cache = {}
  const id = await plugin.createSessionDraft(h.ctx, 'workspace-b', 'Create an Excel budget from this template', cache)
  assert.equal(h.calls[0].workspaceId, 'workspace-b'); assert.equal(h.calls[0].sessionId, id)
  assert.equal(h.drafts[id], 'Create an Excel budget from this template'); assert.equal(h.drafts.original, 'Keep original draft'); assert.equal(h.releases, 1)
  const next = await plugin.createSessionDraft(h.ctx, 'workspace-b', 'Create an Excel budget from this template', cache)
  assert.notEqual(id, next, 'A completed New Session command creates a fresh session on the next explicit click')
})
test('failed draft retries reuse the same newly created session', async () => {
  const h = sessionFixture(), cache = {}; h.failDraft(true)
  await assert.rejects(plugin.createSessionDraft(h.ctx, 'workspace-b', 'Template request', cache), /复用/)
  const first = cache.id; h.failDraft(false)
  assert.equal(await plugin.createSessionDraft(h.ctx, 'workspace-b', 'Template request', cache), first)
  assert.equal(h.calls.length, 1); assert.equal(h.drafts.original, 'Keep original draft')
})
test('unselected, deleted or unavailable workspaces never cause a guessed create', async () => {
  const h = sessionFixture()
  await assert.rejects(plugin.createSessionDraft(h.ctx, '', 'request'))
  await assert.rejects(plugin.createSessionDraft(h.ctx, 'deleted', 'request'))
  h.workspaces.phase = 'loading'
  await assert.rejects(plugin.createSessionDraft(h.ctx, 'workspace-a', 'request'))
  assert.equal(h.calls.length, 0)
})
test('creation errors and selection races cannot overwrite the old session draft', async () => {
  const h = sessionFixture(); h.failCreate(true)
  await assert.rejects(plugin.createSessionDraft(h.ctx, 'workspace-b', 'request'), /native create failed/)
  assert.equal(h.drafts.original, 'Keep original draft')
  h.failCreate(false)
  h.ctx.sessions.retain = () => { h.navigation.openSession('user-selected-another-session'); return { ready: Promise.resolve(), release() {} } }
  await assert.rejects(plugin.createSessionDraft(h.ctx, 'workspace-b', 'request'), /已切换/)
  assert.equal(h.drafts.original, 'Keep original draft')
})
