import assert from 'node:assert/strict'
import test from 'node:test'
import vm from 'node:vm'
import { mkdtemp, mkdir, readFile, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join, relative, isAbsolute } from 'node:path'
import { createCatalog, createCatalogHandlers } from '../catalog.js'

let plugin
vm.runInNewContext(await readFile(new URL('../client.js', import.meta.url), 'utf8'), {
  window: { __ModuleLoader__: { load(registration) { plugin = registration.factory(() => ({})) } } },
  setTimeout,
})
const items = [['documents', 'document'], ['Spreadsheets', 'spreadsheet'], ['Presentations', 'presentation'], ['pdf', 'pdf']]
  .map(([id, kind]) => ({ id, kind, template: false, skillPath: `D:/skills/${id}/SKILL.md` }))
const options = { kind: 'document', brief: '制作中文项目报告', sources: 'D:/inputs/research.txt', output: 'outputs/report.docx' }

test('creation requests select the right installed skill for all four Office formats', () => {
  for (const [kind, id, extension] of [['document', 'documents', 'docx'], ['spreadsheet', 'Spreadsheets', 'xlsx'], ['presentation', 'Presentations', 'pptx'], ['pdf', 'pdf', 'pdf']]) {
    const result = plugin.buildCreatePrompt({ ...options, kind, output: `outputs/report.${extension}` }, items)
    assert.ok(result.includes(`Office 技能 ${id}`))
    assert.ok(result.includes(`D:/skills/${id}/SKILL.md`))
    assert.ok(result.includes(`outputs/report.${extension}`))
    assert.match(result, /不要覆盖已有文件/)
    assert.match(result, /不扩大文件权限/)
  }
})

test('creation rejects blank requirements, mismatched output, missing skills and template overwrite', () => {
  assert.equal(plugin.buildCreatePrompt({ ...options, brief: ' ' }, items), '')
  assert.equal(plugin.buildCreatePrompt({ ...options, output: 'report.xlsx' }, items), '')
  assert.equal(plugin.buildCreatePrompt({ ...options, output: '.docx' }, items), '')
  assert.equal(plugin.buildCreatePrompt(options, []), '')
  const template = { available: true, kind: 'document', referencePath: 'D:/templates/reference.docx', skillPath: 'D:/templates/SKILL.md' }
  assert.match(plugin.creationError({ ...options, template, output: 'd:\\templates\\REFERENCE.docx' }, items), /不能覆盖/)
  assert.match(plugin.creationError({ ...options, template: { ...template, kind: 'spreadsheet' } }, items), /不匹配/)
})

test('template requests retain real reference paths and data-source instructions', () => {
  const template = { id: 'template', name: 'template', available: true, kind: 'document', referencePath: 'D:/templates/reference.docx', skillPath: 'D:/templates/SKILL.md' }
  const result = plugin.buildCreatePrompt({ ...options, template }, items)
  assert.match(result, /D:\/templates\/reference.docx/)
  assert.match(result, /参考文件只读/)
  assert.match(result, /research.txt/)
  assert.match(plugin.buildCreatePrompt({ ...options, sources: '' }, items), /不编造数据/)
})

test('empty handoffs never open or submit a session', async () => {
  const ctx = { get() { assert.fail('Must validate before accessing navigation') } }
  await assert.rejects(plugin.prepareDraft(ctx, '', 'prompt'))
  await assert.rejects(plugin.prepareDraft(ctx, 'parent', ' '))
})

test('draft handoff waits without blocking when the input shell is initially undefined', async () => {
  let ready = false
  let draft = 'Keep existing text'
  const shell = { state: { getSnapshot: () => ({ draft }) }, setDraft(text) { draft = text } }
  const timer = setTimeout(() => { ready = true }, 10)
  const ctx = { sessions: { binding: id => ({ ctx: { sessionId: id } }) }, get(key) {
    if (key === 'uiWorkspace') return { openSession() {} }
    if (key === 'conversation') return { input: { for: () => ready ? shell : undefined } }
  } }
  try {
    await plugin.prepareDraft(ctx, 'word', 'Word request')
    assert.equal(draft, 'Keep existing text\n\nWord request')
  } finally { clearTimeout(timer) }
})

test('handoff awaits navigation and refuses to replace an unreadable existing draft', async () => {
  const navigationError = new Error('Navigation unavailable')
  const brokenNavigation = { get(key) {
    if (key === 'uiWorkspace') return { openSession: () => Promise.reject(navigationError) }
    return { input: { for() { assert.fail('Do not touch the draft after navigation failure') } } }
  } }
  await assert.rejects(plugin.prepareDraft(brokenNavigation, 'word', 'request'), /Navigation unavailable/)
  const unreadableDraft = { sessions: { binding: id => ({ ctx: { sessionId: id } }) }, get(key) {
    if (key === 'uiWorkspace') return { openSession() {} }
    return { input: { for: () => ({ setDraft() { assert.fail('Unreadable draft must not be overwritten') } }) } }
  } }
  await assert.rejects(plugin.prepareDraft(unreadableDraft, 'word', 'request'), /草稿/)
})

test('creation does not silently drop a missing selected template or an unavailable generator', () => {
  assert.ok(plugin.creationError({ ...options, templateId: 'missing' }, items))
  assert.ok(plugin.creationError(options, items.map(item => ({ ...item, available: false }))))
  assert.ok(plugin.creationError(options, items.map(item => ({ ...item, skillPath: '' }))))
})

test('Windows output paths reject device names, invalid colons and trailing-dot directories', () => {
  for (const output of ['CON.docx', 'outputs/NUL.docx', 'report:copy.docx', 'C:report.docx', 'outputs./report.docx']) {
    assert.ok(plugin.creationError({ ...options, output }, items), output)
  }
  for (const output of ['C:\\用户资料\\报告.docx', 'outputs/中文 报告.docx', '\\\\server\\share\\report.docx']) {
    assert.equal(plugin.creationError({ ...options, output }, items), '', output)
  }
})

test('automatic targeting follows official selection and never guesses from recency', () => {
  const a = { id: 'a', origin: 'main', retainedBy: { mainView: 1 } }
  const b = { id: 'b', origin: 'main', updatedAt: 999 }
  const list = { byId: { a, b } }
  assert.equal(plugin.currentSession(list, { sessionId: 'b' }, 'a').id, 'b')
  assert.equal(plugin.currentSession(list, {}, 'a'), null)
  assert.equal(plugin.currentSession(list, { sessionId: 'missing' }, 'a'), null)
  assert.equal(plugin.currentSession(list, null, 'a'), null)
  assert.equal(plugin.currentSession(list, undefined, 'b').id, 'a')
  assert.equal(plugin.currentSession(list, undefined).id, 'a')
  assert.equal(plugin.currentSession({ byId: { a: { ...a, retainedBy: {} }, b } }, undefined), null)
  assert.equal(plugin.currentSession({ byId: { a, b: { ...b, retainedBy: { mainView: 1 } } } }, undefined), null)
})

test('automatic draft feedback does not navigate and preserves the current session draft', async () => {
  let draft = 'Current text'
  const shell = { state: { getSnapshot: () => ({ draft }) }, setDraft(text) { draft = text } }
  const ctx = { sessions: { binding: id => ({ ctx: { sessionId: id } }), list: { getSnapshot: () => ({ byId: { word: { id: 'word', retainedBy: { mainView: 1 } } } }) } }, get(key) {
    if (key === 'uiWorkspace') return { selection: { getSnapshot: () => ({ sessionId: 'word' }) }, openSession() { assert.fail('Do not navigate away from current feedback') } }
    return { input: { for: () => shell } }
  } }
  assert.equal(plugin.resolveDraftTarget(ctx, '', 'old'), 'word')
  await plugin.prepareDraft(ctx, 'word', 'Word feedback', { currentOnly: true })
  assert.equal(draft, 'Current text\n\nWord feedback')
  assert.throws(() => plugin.resolveDraftTarget(ctx, 'missing'), /不可用/)
})

test('switching the current session during input binding cannot write to the previous session', async () => {
  let selected = 'word', ready = false
  const shell = { state: { getSnapshot: () => ({ draft: 'Keep' }) }, setDraft() { assert.fail('Session changed; do not write') } }
  const timer = setTimeout(() => { selected = 'excel'; ready = true }, 10)
  const ctx = { sessions: { binding: id => ({ ctx: { sessionId: id } }), list: { getSnapshot: () => ({ byId: { word: { id: 'word', retainedBy: { mainView: selected === 'word' ? 1 : 0 } }, excel: { id: 'excel', retainedBy: { mainView: selected === 'excel' ? 1 : 0 } } } }) } }, get(key) {
    if (key === 'uiWorkspace') return { selection: { getSnapshot: () => ({ sessionId: selected }) } }
    return { input: { for: () => ready ? shell : undefined } }
  } }
  try { await assert.rejects(plugin.prepareDraft(ctx, 'word', 'feedback', { currentOnly: true }), /会话已切换/) }
  finally { clearTimeout(timer) }
})

async function fixture(t) {
  const dir = await mkdtemp(join(tmpdir(), 'office-catalog-test-'))
  const rel = relative(tmpdir(), dir)
  assert.ok(rel.startsWith('office-catalog-test-') && !rel.includes('..') && !isAbsolute(rel))
  t.after(() => rm(dir, { recursive: true, force: true }))
  const skill = join(dir, 'skills', 'artifact-template-example')
  await mkdir(join(skill, 'assets'), { recursive: true })
  await writeFile(join(skill, 'SKILL.md'), '---\n{"name":"Example","description":"First line\\nSecond line"}\n---\n# Example')
  await writeFile(join(skill, 'artifact-template.json'), JSON.stringify({ schemaVersion: 1, kind: 'document', reference: 'assets/reference.docx', preview: 'assets/preview.png' }))
  await writeFile(join(skill, 'assets', 'reference.docx'), 'fixture')
  await writeFile(join(skill, 'assets', 'preview.png'), Buffer.from('89504e470d0a1a0a00000000', 'hex'))
  return { dir, skill, catalog: createCatalog({ root: dir, parseYaml: JSON.parse }) }
}

test('catalog uses structured metadata, real reference paths and allowlisted preview IDs', async t => {
  const { catalog } = await fixture(t)
  const data = await catalog.list()
  assert.equal(data.items.length, 1)
  assert.equal(data.items[0].description, 'First line\nSecond line')
  assert.equal(data.items[0].kind, 'document')
  assert.ok(data.items[0].referencePath.endsWith('reference.docx'))
  assert.match(data.items[0].previewUrl, /id=artifact-template-example/)
  assert.equal((await catalog.preview('artifact-template-example')).subarray(0, 8).toString('hex'), '89504e470d0a1a0a')
  await assert.rejects(catalog.preview('../../private.png'), { status: 404 })
})

test('catalog rejects references that escape the template directory or mismatch its format', async t => {
  const { dir, skill } = await fixture(t)
  for (const reference of ['../../private.docx', 'assets/reference.xlsx']) {
    await writeFile(join(skill, 'artifact-template.json'), JSON.stringify({ schemaVersion: 1, kind: 'document', reference, preview: 'assets/preview.png' }))
    const data = await createCatalog({ root: dir, parseYaml: JSON.parse }).list()
    assert.equal(data.items.length, 0)
    assert.equal(data.warnings.length, 1)
  }
})

test('preview route serves PNG only and returns a useful 404 for unknown IDs', async t => {
  const { catalog } = await fixture(t)
  const handlers = createCatalogHandlers(catalog)
  const responses = []
  for (const id of ['artifact-template-example', '../secret']) {
    const response = {}
    await handlers.preview({ url: '/api/dsh-zcode-office/template-preview?id=' + encodeURIComponent(id) }, {
      writeHead(status, headers) { response.status = status; response.headers = headers },
      end(body) { response.body = body },
    })
    responses.push(response)
  }
  assert.equal(responses[0].headers['content-type'], 'image/png')
  assert.equal(responses[0].headers['x-content-type-options'], 'nosniff')
  assert.equal(responses[1].status, 404)
})

test('missing or escaping preview metadata does not prevent using a valid template reference', async t => {
  const { dir, skill } = await fixture(t)
  await writeFile(join(skill, 'artifact-template.json'), JSON.stringify({ schemaVersion: 1, kind: 'document', reference: 'assets/reference.docx', preview: '../private.png' }))
  const catalog = createCatalog({ root: dir, parseYaml: JSON.parse })
  const data = await catalog.list()
  assert.equal(data.items.length, 1)
  assert.equal(data.items[0].previewUrl, null)
  await assert.rejects(catalog.preview('artifact-template-example'), { status: 404 })
})

test('preview reads reject corrupt PNG signatures and oversized files, including after caching', async t => {
  const { catalog, skill } = await fixture(t)
  await catalog.list()
  await writeFile(join(skill, 'assets', 'preview.png'), 'Not a PNG')
  await assert.rejects(catalog.preview('artifact-template-example'), { status: 415 })
  await writeFile(join(skill, 'assets', 'preview.png'), Buffer.alloc(10 * 1024 * 1024 + 1))
  await assert.rejects(catalog.preview('artifact-template-example'), { status: 413 })
})

test('template references cannot follow a directory junction outside the skill directory', async t => {
  const { dir, skill } = await fixture(t)
  const outside = join(dir, 'outside')
  await mkdir(outside)
  await writeFile(join(outside, 'reference.docx'), 'Outside fixture')
  try { await symlink(outside, join(skill, 'assets', 'linked'), 'junction') }
  catch (failure) {
    if (failure.code === 'EPERM' || failure.code === 'EACCES') { t.skip('OS did not allow the test junction'); return }
    throw failure
  }
  await writeFile(join(skill, 'artifact-template.json'), JSON.stringify({ schemaVersion: 1, kind: 'document', reference: 'assets/linked/reference.docx', preview: 'assets/preview.png' }))
  const data = await createCatalog({ root: dir, parseYaml: JSON.parse }).list()
  assert.equal(data.items.length, 0)
  assert.equal(data.warnings.length, 1)
})
