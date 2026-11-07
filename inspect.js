import { execFile } from 'node:child_process'
import { mkdtemp, readFile, stat } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, isAbsolute, join } from 'node:path'
import { pathToFileURL } from 'node:url'

function failure(status, message) {
  return Object.assign(new Error(message), { status })
}

export function run(command, args, timeout = 90000, signal) {
  return new Promise((resolve, reject) => {
    execFile(command, args, { windowsHide: true, timeout, signal, maxBuffer: 32 * 1024 * 1024, env: { ...process.env, PYTHONUTF8: '1', PYTHONDONTWRITEBYTECODE: '1' } }, (error, stdout, stderr) => {
      if (error) reject(Object.assign(error, { stderr: String(stderr) }))
      else resolve(String(stdout))
    })
  })
}

export function createPptInspector({ root, python, soffice, execute = run }) {
  const cache = new Map()
  // LibreOffice conversions use a private profile and run serially; page
  // rasterization is independent, so multiple readers can share one PDF.
  let converting = Promise.resolve()

  async function prepare(path) {
    if (typeof path !== 'string' || !isAbsolute(path) || !/\.pptx$/i.test(path)) {
      throw failure(400, '请选择 .pptx 文件的绝对路径')
    }
    const source = await stat(path).catch(error => { throw failure(error.code === 'ENOENT' ? 404 : 403,
      error.code === 'ENOENT' ? '找不到所选 PPT 文件' : '无法读取所选 PPT 文件，请检查文件访问权限') })
    if (!source.isFile()) throw failure(400, '所选路径不是文件')
    if (source.size > 100 * 1024 * 1024) throw failure(413, 'PPT 超过 100 MB，无法检查')
    const key = JSON.stringify([path, source.size, source.mtimeMs])
    if (cache.has(key)) return cache.get(key)
    const pending = (async () => {
      const geometry = JSON.parse(await execute(python, [join(root, 'native', 'inspect_pptx.py'), path]))
      if (!geometry.slides?.length) throw failure(400, 'PPT 中没有幻灯片')
      const dir = await mkdtemp(join(tmpdir(), 'zcode-office-'))
      const pdfPath = join(dir, basename(path).replace(/\.pptx$/i, '.pdf'))
      const conversion = converting.catch(() => {}).then(() => execute(soffice, [
        `-env:UserInstallation=${pathToFileURL(join(dir, 'lo-profile')).href}`,
        '--headless', '--convert-to', 'pdf', '--outdir', dir, path,
      ]))
      converting = conversion
      await conversion
      await stat(pdfPath)
      const after = await stat(path)
      if (after.size !== source.size || after.mtimeMs !== source.mtimeMs) throw failure(409, 'PPT 在渲染期间发生变化，请重新加载')
      return { ...geometry, dir, pdfPath, pages: new Map() }
    })().catch(error => { cache.delete(key); throw error })
    cache.set(key, pending)
    if (cache.size > 4) cache.delete(cache.keys().next().value)
    return pending
  }

  return {
    async inspect(path, slideNumber = 1) {
      if (!Number.isSafeInteger(slideNumber) || slideNumber < 1) throw failure(400, '页码必须为正整数')
      const deck = await prepare(path)
      const slide = deck.slides.find(item => item.number === slideNumber)
      if (!slide) throw failure(400, '页码超出幻灯片范围')
      if (!deck.pages.has(slideNumber)) {
        const pending = (async () => {
          const pngPath = join(deck.dir, `slide-${slideNumber}.png`)
          await execute(python, [join(root, 'native', 'render_page.py'), deck.pdfPath, String(slideNumber), pngPath])
          return readFile(pngPath)
        })().catch(error => { deck.pages.delete(slideNumber); throw error })
        deck.pages.set(slideNumber, pending)
        if (deck.pages.size > 8) deck.pages.delete(deck.pages.keys().next().value)
      }
      const png = await deck.pages.get(slideNumber)
      return {
        slide: slideNumber, slideCount: deck.slides.length,
        width: deck.width, height: deck.height,
        shapes: slide.shapes,
        slides: deck.slides.map(item => ({ number: item.number, title: item.shapes.find(shape => shape.text)?.text?.split('\n')[0] ?? '' })),
        pagePng: `data:image/png;base64,${png.toString('base64')}`,
      }
    },
  }
}

export function createInspectHandler(inspector) {
  return async (req, res) => {
    const send = (status, payload) => {
      res.writeHead(status, { 'content-type': 'application/json; charset=utf-8' })
      res.end(JSON.stringify(payload))
    }
    try {
      const chunks = []
      let length = 0
      for await (const chunk of req) {
        length += Buffer.byteLength(chunk)
        if (length > 65536) throw failure(413, '请求过大')
        chunks.push(Buffer.from(chunk))
      }
      let body
      try { body = JSON.parse(Buffer.concat(chunks).toString('utf8')) } catch { throw failure(400, '请求不是有效 JSON') }
      if (body === null || typeof body !== 'object' || Array.isArray(body)) throw failure(400, '请求格式无效')
      return send(200, await inspector.inspect(body.path, body.slide ?? 1))
    } catch (error) {
      return send(error.status ?? 500, { error: String(error.message ?? error), stderr: String(error.stderr ?? '').slice(0, 400) })
    }
  }
}
