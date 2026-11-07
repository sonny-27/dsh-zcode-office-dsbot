import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import test from 'node:test'
import vm from 'node:vm'
import { Readable } from 'node:stream'
import { createInspectHandler } from '../inspect.js'

let plugin
const registrations = []
const guides = []
const sandbox = {
  window: { __ModuleLoader__: { load(registration) { plugin = registration.factory(() => ({})) } } },
  document: { createElement: () => ({ dataset: {}, remove() {} }), head: { appendChild() {} } },
  setTimeout,
}
vm.runInNewContext(await readFile(new URL('../client.js', import.meta.url), 'utf8'), sandbox)

test('small visible objects beat full-slide backgrounds; misses select nothing', () => {
  const shapes = [{ index: 0, x: 0, y: 0, w: 1280, h: 720 }, { index: 1, x: 100, y: 50, w: 250, h: 60 }]
  assert.equal(plugin.hitShapes(shapes, 150, 80)[0].index, 1)
  assert.equal(plugin.hitShapes(shapes, 1300, 900).length, 0)
})

test('single selection, additive selection and deselection are deterministic', () => {
  assert.deepEqual(Array.from(plugin.toggleSelection(['1'], '2', false)), ['2'])
  assert.deepEqual(Array.from(plugin.toggleSelection(['1'], '2', true)), ['1', '2'])
  assert.deepEqual(Array.from(plugin.toggleSelection(['1', '2'], '1', true)), ['2'])
})

test('edit prompts identify the exact page and objects and preserve the original', () => {
  const shapes = [{ id: 3, index: 2, name: 'Title', kind: 'Shape', text: 'Original title' }]
  const result = plugin.buildEditPrompt('D:/deck.PPTX', 4, shapes, 'Replace the title')
  assert.match(result, /shape_id=3, index=2/)
  assert.match(result, /第 4 页/)
  assert.match(result, /D:\/deck_updated\.pptx/)
  assert.match(result, /Replace the title/)
  assert.match(result, /不覆盖原文件/)
  assert.equal(plugin.buildEditPrompt('D:/deck.pptx', 1, [], 'Change'), '')
  assert.equal(plugin.buildEditPrompt('D:/deck.pptx', 1, shapes, '  '), '')
})

test('draft handoff appends to existing text and never submits a prompt', async () => {
  const opened = []
  let draft = 'Existing draft'
  const shell = { state: { getSnapshot: () => ({ draft }) }, setDraft(text) { draft = text } }
  const ctx = { sessions: { binding: id => ({ ctx: { sessionId: id } }) }, get(key) {
    if (key === 'uiWorkspace') return { openSession: id => opened.push(id) }
    if (key === 'conversation') return { input: { for: () => shell }, send() { assert.fail('Must not send') } }
  } }
  await plugin.prepareDraft(ctx, 'parent', 'Change title')
  await plugin.prepareDraft(ctx, 'parent', 'Change title')
  assert.equal(draft, 'Existing draft\n\nChange title')
  assert.deepEqual(opened, ['parent', 'parent'])
})

test('point selection has a manual native tab and never claims file resources', () => {
  plugin.apply({
    effect: callback => callback(),
    slots: { inject(_name, callback) { for (const disposer of callback()) assert.equal(typeof disposer, 'function') },
      register(options, component) { registrations.push({ options, component }); return () => {} } },
    sidebarRightTabs: { register(options) { guides.push(options); return () => {} } },
  })
  assert.ok(registrations.some(row => row.options.name === 'main' && row.options.key === 'zcode-office'))
  assert.equal(guides[0].kind, 'zcode-office-pointselect')
  assert.equal(guides[0].patterns, undefined)
  assert.equal(guides[0].guide[0].title(), 'PPT 点选')
  assert.equal(guides[1].kind, 'zcode-office-workbench')
  assert.equal(guides[1].patterns, undefined)
  assert.equal(guides[1].guide[0].title(), 'Office 制作')
})

async function request(body, inspector) {
  let status, payload
  await createInspectHandler(inspector)(Readable.from([Buffer.from(body)]), {
    writeHead(code) { status = code }, end(text) { payload = JSON.parse(text) },
  })
  return { status, payload }
}

test('inspect rejects malformed JSON and forwards the exact requested page', async () => {
  const inspector = { async inspect(path, slide) { return { path, slide } } }
  assert.equal((await request('invalid', inspector)).status, 400)
  assert.equal((await request('null', inspector)).status, 400)
  assert.equal((await request('[]', inspector)).status, 400)
  const result = await request('{"path":"D:/test.pptx","slide":5}', inspector)
  assert.equal(result.status, 200)
  assert.equal(result.payload.slide, 5)
})

test('inspect returns actionable worker errors rather than an empty successful page', async () => {
  const result = await request('{}', { inspect() { throw Object.assign(new Error('Missing file'), { status: 404 }) } })
  assert.equal(result.status, 404)
  assert.equal(result.payload.error, 'Missing file')
})
