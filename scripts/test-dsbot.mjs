import assert from 'node:assert/strict'
import { spawn, execFileSync } from 'node:child_process'
import { mkdir, mkdtemp, rm, symlink, writeFile } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { chromium } from 'playwright'

const root = fileURLToPath(new URL('../', import.meta.url))
const executable = process.env.DSBOT_EXECUTABLE ?? join(process.env.LOCALAPPDATA ?? '', 'Programs', 'DS Bot', 'DS Bot.exe')
const resources = join(dirname(executable), 'resources')
const isolatedHome = await mkdtemp(join(tmpdir(), 'office-dsbot-integration-'))
const profile = join(isolatedHome, 'profiles', 'ds-bot')
const bundle = 'dsh-zcode-office'
const modules = join(profile, 'node_modules')
await mkdir(modules, { recursive: true })
await symlink(root, join(modules, bundle), process.platform === 'win32' ? 'junction' : 'dir')
await writeFile(join(profile, 'package.json'), JSON.stringify({ name: 'office-compatibility-test', private: true,
  dependencies: { [bundle]: `link:${root.replaceAll('\\', '/')}` }, dsh: { profile: { bundles: [bundle] } } }))
await writeFile(join(profile, 'cordis.yml'), '[]\n')
let magpie = false
if (process.env.DSBOT_TEST_MAGPIE_DIR) {
  execFileSync(process.execPath, [join(process.env.DSBOT_TEST_MAGPIE_DIR,'scripts','install-local.mjs'), '--home', isolatedHome, '--profile', 'ds-bot'], { stdio: 'ignore' })
  magpie = true
}
const child = spawn(executable, ['--expose-internals', join(resources, 'app.asar', 'src', 'host.mjs')], {
  cwd: isolatedHome,
  env: { ...process.env, ELECTRON_RUN_AS_NODE: '1', DSH_HOME: isolatedHome, DS_BOT_APP: '1', DS_BOT_PORT: '0', DS_BOT_RUNTIME_DIR: resources },
  stdio: ['ignore', 'pipe', 'pipe', 'ipc'],
})
let browser, hostLog = ''
const redact = text => text.replace(/https?:\/\/[^\s"']+/g, '[url]')
child.stderr.on('data', data => { hostLog = (hostLog + data).slice(-5000) })
child.stdout.resume()
try {
  const ready = await new Promise((yes, no) => {
    const finish = (cb, value) => { clearTimeout(deadline); cb(value) }
    const deadline = setTimeout(() => no(new Error('DS Bot test host did not start')), 40000)
    child.once('error', error => finish(no, error)); child.once('exit', code => finish(no, new Error(`Host exited ${code}`)))
    child.on('message', msg => {
      if (msg.type === 'ready') finish(yes, msg)
      if (msg.type === 'fatal') finish(no, new Error(redact(msg.message)))
    })
  })
  const origin = new URL(ready.url).origin
  const manifestStatus = (await fetch(origin + '/api/ui-plugins/manifest')).status
  const nativeUiLoader = manifestStatus === 401
  for (const path of ['/', '/api/dsh-zcode-office/list', nativeUiLoader ? '/api/ui-plugins/manifest' : '/api/dsh-zcode-office/dsbot-ui']) {
    assert.equal((await fetch(origin + path)).status, 401, path)
  }
  browser = await chromium.launch(process.env.OFFICE_BROWSER_CHANNEL === 'chromium' ? {} : { channel: 'chrome' })
  const page = await browser.newPage()
  const errors = []
  page.on('pageerror', error => errors.push(redact(error.message)))
  page.on('console', message => { if (/Office 工作台加载失败|slot view failed/i.test(message.text())) errors.push(redact(message.text())) })
  await page.goto(ready.url)
  await page.waitForFunction(() => globalThis.dsBotPlugins?.getSnapshot?.()?.some(entry => (entry.id === 'bundle:dsh-zcode-office' || entry.id === 'dsh-zcode-office') && entry.status === 'active'))
  if (magpie) await page.waitForFunction(() => globalThis.dsBotPlugins?.getSnapshot?.()?.some(entry => (entry.id === 'bundle:dsh-magpie-catalog-sync' || entry.id === 'magpie-subscription') && entry.status === 'active'))
  const privacy = page.getByRole('button', { name: /^(全部关闭|Turn all off)$/ })
  await privacy.waitFor({ timeout: 2500 }).catch(() => {})
  if (await privacy.isVisible()) await privacy.click()
  page.setDefaultTimeout(10000)
  await page.getByRole('button', { name: /^(账户|Account)$/ }).last().press('Enter')
  await page.getByRole('menuitem', { name: /^(设置|Settings)$/ }).press('Enter')
  const entry = page.locator('.bt-settings-nav').getByRole('button', { name: 'Office 工作台', exact: true })
  await entry.waitFor()
  if (magpie) {
    const magpieEntry = page.locator('.bt-settings-nav').getByRole('button', { name: 'Magpie 订阅', exact: true })
    await magpieEntry.waitFor()
    await magpieEntry.dispatchEvent('click')
    await page.locator('.bt-settings-main').getByRole('textbox', { name: 'Magpie API 地址' }).waitFor()
  }
  await entry.dispatchEvent('click')
  const settings = page.locator('.bt-settings-main')
  await settings.getByRole('textbox', { name: '制作要求' }).waitFor()
  await settings.getByRole('button', { name: '在右侧打开' }).dispatchEvent('click')
  const panel = page.locator('.dsb-ws-pane').getByRole('textbox', { name: '制作要求' })
  await panel.waitFor()
  const composer = page.locator('textarea[data-bt-composer-input], textarea[data-composer-input]').filter({ visible: true })
  const canDraft = await composer.isEnabled()
  if (canDraft) await composer.fill('Existing quick draft.')
  await panel.fill('Create a fictional test summary.')
  if (canDraft) {
    await page.locator('.dsb-ws-pane').getByRole('button', { name: '填入会话', exact: true }).click()
    assert.match(await composer.inputValue(), /^Existing quick draft\.\n\n.*Create a fictional test summary\./s)
  }
  const book = resolve(root, 'skills/artifact-template-project-budget/assets/reference.xlsx')
  const filePath = page.locator('.dsb-ws-pane').getByRole('textbox', { name: 'Office 文件路径' })
  await filePath.fill(book)
  await page.locator('.dsb-ws-pane').getByRole('button', { name: '点选文件', exact: true }).click()
  await page.locator('.dsb-ws-pane').getByRole('grid', { name: '工作表单元格' }).waitFor().catch(async error => {
    console.error((await page.locator('.dsb-ws-pane:visible').allInnerTexts()).map(text => text.slice(0,1100)))
    throw error
  })
  assert.deepEqual(errors, [])
  console.log(`DS Bot standalone verified: settings, native right panel, real XLSX inspection, owner authentication${canDraft ? ', draft append' : ''}${magpie ? ', Magpie coexistence' : ''}.`)
} catch (error) {
  if (browser) {
    const page = browser.contexts()[0]?.pages()[0]
    const status = await page?.evaluate(() => globalThis.dsBotPlugins?.getSnapshot?.()).catch(() => undefined)
    if (status) console.error('UI plugin status:', status)
  }
  console.error(redact(hostLog))
  throw error
} finally {
  await browser?.close()
  if (child.exitCode === null && child.connected) {
    await new Promise(yes => {
      const deadline = setTimeout(() => { child.kill(); yes() }, 5000)
      child.once('exit', () => { clearTimeout(deadline); yes() })
      child.send({ type: 'shutdown' })
    })
  }
  await rm(isolatedHome, { recursive: true, force: true, maxRetries: 5, retryDelay: 100 })
}
