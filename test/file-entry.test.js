import assert from 'node:assert/strict'
import { readFile } from 'node:fs/promises'
import test from 'node:test'
import vm from 'node:vm'

let plugin
vm.runInNewContext(await readFile(new URL('../client.js', import.meta.url), 'utf8'), {
  window: { __ModuleLoader__: { load(registration) { plugin = registration.factory(() => ({})) } } }, URL, setTimeout,
})

test('file actions recognize only supported Office formats and resolve relative paths from the workspace', () => {
  assert.equal(plugin.officeKind('D:/demo/报告.DOCX'), 'document')
  assert.equal(plugin.officeKind('D:/demo/data.xlsx'), 'spreadsheet')
  assert.equal(plugin.officeKind('D:/demo/deck.pptx'), 'presentation')
  assert.equal(plugin.officeKind('D:/demo/file.pdf'), 'pdf')
  assert.equal(plugin.officeKind('D:/demo/run.exe'), null)
  assert.equal(plugin.officeKind('D:/demo/deck.pptx\n'), null)
  assert.equal(plugin.absoluteOfficePath('outputs/report.docx', 'D:/demo/'), 'D:/demo/outputs/report.docx')
  assert.equal(plugin.absoluteOfficePath('report.docx'), null)
})

test('native file action coordinates must belong to the same session and be exact integers', () => {
  const url = 'api/present.open?sessionId=parent&seq=12&index=0'
  assert.equal(plugin.deliveryKey(url, 'parent'), '["parent",12,0]')
  assert.equal(plugin.deliveryKey('/' + url, 'parent'), '["parent",12,0]')
  assert.equal(plugin.deliveryKey(url, 'other'), null)
  assert.equal(plugin.deliveryKey('https://external.invalid/' + url, 'parent'), null)
  assert.equal(plugin.deliveryKey('//external.invalid/' + url, 'parent'), null)
  assert.equal(plugin.deliveryKey('/api/other?sessionId=parent&seq=12&index=0', 'parent'), null)
  assert.equal(plugin.deliveryKey('api/present.open?sessionId=parent&seq=12.5&index=0', 'parent'), null)
  assert.equal(plugin.deliveryKey('api/present.open?sessionId=parent&seq=12&index=-1', 'parent'), null)
})

test('closing-turn delivery records include only declared Office files before that reply', () => {
  const owner = { sessionId: 'parent', seq: 20, turn: { data: new Map([['deliverables', { presented: [
    { seq: 12, index: 0, path: 'D:/demo/deck.pptx' },
    { seq: 13, index: 1, path: 'outputs/report.docx' },
    { seq: 21, index: 0, path: 'D:/demo/future.xlsx' },
    { seq: 14, index: 0, path: 'D:/demo/run.exe' },
  ] }]]) } }
  const rows = Array.from(plugin.turnOfficeFiles(owner, 'D:/demo'))
  assert.equal(rows.length, 2)
  assert.equal(rows[0].path, 'D:/demo/deck.pptx')
  assert.equal(rows[1].path, 'D:/demo/outputs/report.docx')
  assert.equal(rows[0].key, '["parent",12,0]')
})

test('file records are retained only while their declaring views are mounted', () => {
  const row = { key: '["parent",12,0]', path: 'D:/demo/deck.pptx', sessionId: 'parent' }
  const releaseA = plugin.registerFileRecords([row])
  const releaseB = plugin.registerFileRecords([row])
  assert.equal(plugin.lookupDeliveredFile(row.key).path, row.path)
  releaseA()
  assert.ok(plugin.lookupDeliveredFile(row.key))
  releaseB()
  assert.equal(plugin.lookupDeliveredFile(row.key), undefined)
})

test('opening a file uses an explicit editor tab and never takes over official file preview', () => {
  const opened = []
  const ctx = { sessions: { list: { getSnapshot: () => ({ byId: { parent: { id: 'parent', retainedBy: { mainView: 1 } }, other: { id: 'other' } } }) } },
    get: () => ({ selection: { getSnapshot: () => ({ sessionId: 'parent' }) } }),
    sidebarRight: { openTab: (...args) => opened.push(args), openResource() { assert.fail('Do not replace the native preview') } } }
  plugin.openOfficeFile(ctx, 'D:/demo/deck.pptx', 'parent')
  assert.equal(opened[0][0], 'zcode-office-file-editor')
  assert.equal(opened[0][1].params.path, 'D:/demo/deck.pptx')
  assert.throws(() => plugin.openOfficeFile(ctx, 'D:/demo/deck.pptx', 'other'), /会话已切换/)
  assert.throws(() => plugin.openOfficeFile(ctx, 'D:/demo/run.exe', 'parent'), /不支持编辑/)
  assert.equal(opened.length, 1)
})

test('Word, Excel and PDF file editing feedback preserves source files and exact requested locations', () => {
  for (const extension of ['docx', 'xlsx', 'pdf']) {
    const prompt = plugin.buildFileEditPrompt(`D:/demo/report.${extension}`, 'Sheet1!A1:D4', '调整指定内容')
    assert.ok(prompt.includes(`D:/demo/report_updated.${extension}`))
    assert.match(prompt, /Sheet1!A1:D4/)
    assert.match(prompt, /不覆盖原文件/)
    assert.match(prompt, /不扩大权限/)
  }
  assert.equal(plugin.buildFileEditPrompt('D:/demo/run.exe', '', 'change'), '')
  assert.equal(plugin.buildFileEditPrompt('D:/demo/report.docx', '', ' '), '')
})
