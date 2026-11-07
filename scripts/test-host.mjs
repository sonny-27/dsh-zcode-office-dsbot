import assert from 'node:assert/strict'
import { mkdtemp, readFile, rm, stat } from 'node:fs/promises'
import { join, dirname, resolve } from 'node:path'
import { tmpdir } from 'node:os'
import { fileURLToPath } from 'node:url'
import { Context } from '@deepseek-ai/cordis'
import Tools from '@deepseek-ai/dsh-tools'
import WebServer from '@deepseek-ai/dsh-host-webserver'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const home = await mkdtemp(join(tmpdir(), 'dsh-office-public-host-'))
process.env.DSH_HOME = home
const ctx = new Context()
let mode = 'read-only', reads = 0, fiber
try {
  // Only external policy/filesystem facts are fixtures; routing and tool registration are real SDK services.
  ctx.provide('systemPrompt', { tools: () => () => {} })
  ctx.provide('sandboxPolicy', { resolve: () => ({ mode, workspaceRoot: home }) })
  ctx.provide('fs', {
    resolve: async path => { assert.ok(path.startsWith(root)); return { displayPath: path } },
    stat: async target => ({ type: 'file', size: (await stat(target.displayPath)).size }),
    readBytes: async target => { reads++; return readFile(target.displayPath) },
  })
  await ctx.plugin(Tools)
  await ctx.plugin(WebServer, { host: '127.0.0.1', port: 0 })
  fiber = await ctx.plugin(await import('../index.js'))
  const deadline = Date.now() + 3000
  while (!ctx.tools.get('office_templates') && Date.now() < deadline) await new Promise(resolve => setTimeout(resolve, 10))
  const tool = ctx.tools.get('office_templates')
  assert.ok(tool)
  assert.equal(tool.parameters.properties.action.enum.length, 5)
  const url = ctx.webServer.getOrigin()
  let response = await fetch(url + '/api/dsh-zcode-office/list')
  assert.equal(response.status, 200)
  const list = await response.json()
  assert.equal(list.items.filter(item => item.template).length, 3)
  assert.equal(list.items.filter(item => !item.template).length, 4)
  assert.equal(list.warnings.length, 0)
  assert.ok(list.libraryRoot.startsWith(home))
  assert.equal((await fetch(url + '/api/dsh-zcode-office/list', { method: 'POST' })).status, 405)
  assert.equal((await fetch(url + '/api/dsh-zcode-office/list/extra')).status, 404)
  const exec = { signal: new AbortController().signal, callId: 'isolated-import' }
  const filePath = join(root, 'skills/artifact-template-project-budget/assets/reference.xlsx')
  const args = { action: 'import', filePath, title: 'Fictional host test' }
  await assert.rejects(tool.execute(args, exec), error => error.code === 'FS_SANDBOX_DENIED')
  assert.equal(reads, 0)
  mode = 'danger-full-access'
  const imported = await tool.execute(args, exec)
  assert.equal(imported.item.title, 'Fictional host test')
  assert.equal(reads, 1)
  const libraries = await tool.execute({ action: 'list', source: 'user' }, exec)
  assert.equal(libraries.total, 1)
  response = await fetch(url + '/api/dsh-zcode-office/inspect-content', {
    method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify({ path: filePath, kind: 'spreadsheet' }),
  })
  assert.equal(response.status, 200)
  assert.ok((await response.json()).cells.length > 0)
  await fiber.dispose()
  assert.equal(ctx.tools.get('office_templates'), undefined)
  assert.equal((await fetch(url + '/api/dsh-zcode-office/list')).status, 404)
  console.log('DSH 0.2.1-rc.5: real Cordis + HTTP routing + Tools registration, exact paths/methods, sandbox refusal, original-template import/list, real XLSX parsing and unload cleanup passed; zero model requests.')
} finally {
  await ctx.fiber.dispose()
  await rm(home, { recursive: true, force: true })
}
