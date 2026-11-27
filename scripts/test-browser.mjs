import assert from 'node:assert/strict'
import { createRequire } from 'node:module'
import { createServer } from 'node:http'
import { readFile, mkdir, mkdtemp, rm } from 'node:fs/promises'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { tmpdir } from 'node:os'
import { createCatalog, createCatalogHandlers } from '../catalog.js'
import { createContentInspector } from '../content-inspect.js'
import { createPptInspector } from '../inspect.js'
import { createTemplateLibrary } from '../template-library.js'
import { createTemplateAssets } from '../template-assets.js'
import { createTemplateMutationHandler } from '../template-http.js'
import { resolveOfficeRuntime } from '../runtime.js'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(process.env.OFFICE_DEV_REQUIRE ?? join(root, 'package.json'))
const { chromium } = require('playwright')
const { build } = require('esbuild')
const react = (await build({ stdin: { contents: "globalThis.React = require('react'); globalThis.ReactDOM = require('react-dom/client');", resolveDir: root }, bundle: true, platform: 'browser', write: false })).outputFiles[0].text
const yaml = require('js-yaml')
const runtime = resolveOfficeRuntime()
const temporary = await mkdtemp(join(tmpdir(), 'dsh-office-public-browser-'))
const assets = { document: 'project-review', spreadsheet: 'project-budget', presentation: 'project-brief' }
const extensions = { document: 'docx', spreadsheet: 'xlsx', presentation: 'pptx' }
const actual = Object.fromEntries(Object.entries(assets).map(([kind, slug]) => [kind, join(root, 'skills/artifact-template-' + slug + '/assets/reference.' + extensions[kind])]))
const aliases = Object.fromEntries(Object.keys(actual).map(kind => [kind, 'C:/OfficeDemo/project.' + extensions[kind]]))
const inspector = createContentInspector({ root, python: runtime.python })
const ppt = createPptInspector({ root, python: runtime.python, soffice: runtime.soffice })
const library = createTemplateLibrary({ root: join(temporary, 'templates'), assets: createTemplateAssets({ root, ...runtime }), serializeYaml: value => yaml.dump(value) })
const catalog = createCatalog({ root, library, parseYaml: value => yaml.load(value) })
const handlers = createCatalogHandlers(catalog)
const mutation = createTemplateMutationHandler(library)
const errors = []
const screenshots = join(root, 'docs/images')
await mkdir(screenshots, { recursive: true })
const server = createServer(async (req, res) => {
  const url = new URL(req.url, 'http://' + req.headers.host)
  try {
    if (url.pathname.endsWith('/template-preview')) return await handlers.preview(req, res)
    if (url.pathname.endsWith('/templates')) return await mutation(req, res)
    if (url.pathname.endsWith('/list')) {
      const data = await catalog.list()
      data.libraryRoot = 'C:/OfficeDemo/templates'
      for (const item of data.items) {
        item.skillPath = 'C:/OfficeDemo/skills/' + item.id + '/SKILL.md'
        if (item.referencePath) item.referencePath = aliases[item.kind] ?? 'C:/OfficeDemo/reference.pdf'
      }
      res.setHeader('content-type', 'application/json')
      return res.end(JSON.stringify(data))
    }
    if (url.pathname.endsWith('/inspect-content') || url.pathname.endsWith('/inspect')) {
      let body = ''
      for await (const chunk of req) { body += chunk; if (body.length > 65536) throw new Error('Demo request too large') }
      const input = JSON.parse(body)
      const kind = Object.keys(aliases).find(kind => aliases[kind] === input.path)
      assert.ok(kind, 'Only repository examples may be read')
      const result = kind === 'presentation' ? await ppt.inspect(actual[kind], input.page) : await inspector.inspect({ ...input, path: actual[kind] })
      // Prevent development-machine paths from appearing in public screenshots.
      const output = JSON.stringify(result).replaceAll(JSON.stringify(actual[kind]).slice(1, -1), aliases[kind])
      res.setHeader('content-type', 'application/json')
      return res.end(output)
    }
    if (req.url === '/react.js') { res.writeHead(200, {'content-type':'text/javascript'}); return res.end(react) }
    const scripts = { '/client.js': join(root, 'client.js') }
    if (scripts[url.pathname]) { res.setHeader('content-type', 'text/javascript'); return res.end(await readFile(scripts[url.pathname])) }
    const kind = url.searchParams.get('kind')
    res.setHeader('content-type', 'text/html; charset=utf-8')
    res.end(`<!doctype html><html lang="zh"><meta charset="utf-8"><title>DSH Office - isolated demo</title><style>html,body,#root{margin:0;height:100%;font-family:Arial,'Microsoft YaHei',sans-serif;font-size:14px}button,input,select,textarea{font-family:inherit}</style><div id="root"></div><script src="/react.js"></script><script>
      const UI=new Proxy({},{get:(_target,key)=>props=>React.createElement('span',{'aria-hidden':true,style:{fontSize:16,display:'inline-block',width:16,textAlign:'center'}},/Plus/.test(key)?'+':/Refresh/.test(key)?'↻':/Copy/.test(key)?'▣':/Send|ArrowUp/.test(key)?'↑':/Close/.test(key)?'×':/ChevronBack/.test(key)?'‹':/ChevronForward/.test(key)?'›':'·')});
      window.__ModuleLoader__={load:r=>window.plugin=r.factory(name=>name==='react'?React:UI)};
      window.__drafts={demo:'原有草稿：保留这一段。'};window.__created=[];window.__sent=0;
      let selected={sessionId:'demo'},state={byId:{demo:{id:'demo',displayTitle:'Office 演示会话',cwd:'C:/OfficeDemo',retainedBy:{mainView:1}}}};
      const listeners=new Set(),subs=new Set();
      const navigation={openSession:id=>{selected={sessionId:id};state={byId:Object.fromEntries(Object.entries(state.byId).map(([key,row])=>[key,{...row,retainedBy:{mainView:key===id?1:0}}]))};for(const fn of listeners)fn()}};
      const workspaces={phase:'ready',items:[{workspaceId:'demo-workspace',title:'Office 演示',path:'C:/OfficeDemo',sessionIds:['demo']}]};
      const sessions={list:{getSnapshot:()=>state,subscribe:fn=>{listeners.add(fn);return()=>listeners.delete(fn)}},binding:id=>({sessionId:id,ctx:{sessionId:id}}),create:async options=>{__created.push(options);state={byId:{...state.byId,[options.sessionId]:{id:options.sessionId,displayTitle:'新建 Office 会话',cwd:'C:/OfficeDemo'}}};__drafts[options.sessionId]='';for(const fn of listeners)fn();return options.sessionId},retain:()=>({ready:Promise.resolve(),release(){}})};
      const conversation={input:{for:scope=>({state:{getSnapshot:()=>({draft:__drafts[scope.sessionId],phase:'plain'})},setDraft:text=>__drafts[scope.sessionId]=text}),requestDraftInitialization:(binding,options)=>{__drafts[binding.sessionId]+=(__drafts[binding.sessionId]?'\\n\\n':'')+options.prompt;return'applied'}},send:()=>__sent++};
      const ctx={sessions,workspaces:{list:{getSnapshot:()=>workspaces,subscribe:()=>()=>{}}},get:key=>key==='uiWorkspace'?navigation:key==='conversation'?conversation:undefined,effect:fn=>fn(),sidebarRightTabs:{register:()=>()=>{}},slots:{inject:(_name,fn)=>{for(const x of fn()){}},register:(options,component)=>{if(options.name==='main')window.Main=component;if(options.key==='zcode-office-file-editor'&&options.name==='sidebar.right.pane.tab')window.FileEditor=component;return()=>{}}}};
      Object.defineProperty(navigator,'clipboard',{value:{writeText:async text=>window.__copied=text}});
    </script><script src="/client.js"></script><script>plugin.apply(ctx);ReactDOM.createRoot(document.getElementById('root')).render(${kind ? `React.createElement(FileEditor,{ctx,sessionId:'demo',initialPath:${JSON.stringify(aliases[kind])}})` : 'React.createElement(Main,{ctx})'});</script></html>`)
  } catch (error) { res.writeHead(500, { 'content-type': 'application/json' }); res.end(JSON.stringify({ error: error.message })) }
})
await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
let browser
try {
  browser = await chromium.launch({ headless: true, ...(process.env.OFFICE_BROWSER_CHANNEL === 'chromium' ? {} : { channel: 'chrome' }) })
  const page = await browser.newPage({ viewport: { width: 1280, height: 900 } })
  page.on('pageerror', error => errors.push(error.message))
  const base = 'http://127.0.0.1:' + server.address().port
  await page.goto(base)
  await page.getByLabel('制作要求', { exact: true }).fill('制作项目复盘报告，保留表格与图片，使用我提供的数据。')
  await page.getByLabel('输出文件', { exact: true }).fill('outputs/project-review.docx')
  await page.getByRole('button', { name: '填入会话', exact: true }).click()
  await page.getByRole('status').filter({ hasText: '已填入会话草稿' }).waitFor()
  assert.match(await page.evaluate(() => __drafts.demo), /^原有草稿/)
  assert.equal(await page.evaluate(() => __sent), 0)
  await page.screenshot({ path: join(screenshots, 'workbench.png') })
  await page.getByRole('button', { name: '新建会话并填入', exact: true }).click()
  await page.getByRole('status').filter({ hasText: '已新建会话并填入草稿' }).waitFor()
  assert.equal(await page.evaluate(() => __created.length), 1)
  await page.getByRole('tab', { name: '模板', exact: true }).click()
  await page.getByRole('button', { name: '使用模板：Project Budget' }).waitFor()
  await page.screenshot({ path: join(screenshots, 'templates.png') })
  for (const kind of ['document', 'spreadsheet', 'presentation']) {
    console.log('Checking browser editor:', kind)
    await page.goto(base + '/?kind=' + kind)
    if (kind === 'document') {
      await page.locator('.zco-word-image').first().click()
    } else if (kind === 'spreadsheet') {
      await page.locator('.zco-sheet td').filter({ hasText: /^Design$/ }).click()
    } else {
      await page.locator('.zco-canvas img').waitFor()
      const image = page.locator('.zco-canvas img')
      const box = await image.boundingBox()
      assert.ok(box && box.width > 100)
      await page.mouse.click(box.x + box.width * .32, box.y + box.height * .2)
    }
    await page.getByLabel(kind === 'presentation' ? '修改要求' : '文件修改要求', { exact: true }).fill(kind === 'document' ? '把这张图换成实际项目阶段图，保留正文和表格。' : kind === 'spreadsheet' ? '更新所选预算项目的说明，保留金额公式和格式。' : '调整所选标题的措辞，其他对象保持不变。')
    const button = page.getByRole('button', { name: '填入会话', exact: true })
    await assert.doesNotReject(() => button.waitFor())
    await button.click()
    await page.getByRole('status').filter({ hasText: '已填入' }).waitFor()
    assert.equal(await page.evaluate(() => __sent), 0)
    await page.screenshot({ path: join(screenshots, ({ document: 'word', spreadsheet: 'excel', presentation: 'ppt' })[kind] + '.png') })
    for (const width of [420, 320]) {
      await page.setViewportSize({ width, height: 950 })
      assert.equal(await page.evaluate(() => document.documentElement.scrollWidth > innerWidth + 1), false, 'No page overflow: ' + kind + ' at ' + width)
    }
    await page.setViewportSize({ width: 1280, height: 900 })
  }
  assert.deepEqual(errors, [])
  console.log('Browser: workbench, original templates, workspace create, Word image, Excel cell, PPT shape, append-only drafts, zero sends and desktop/420/320 layouts passed.')
} finally {
  await browser?.close()
  await new Promise(resolve => server.close(resolve))
  await rm(temporary, { recursive: true, force: true })
}
