import { stat } from 'node:fs/promises'
import { extname, isAbsolute, join } from 'node:path'
import { run } from './inspect.js'
import { templateError } from './template-library.js'

export function createContentInspector({ root, python, execute = run }) {
  const cache = new Map()
  let processing = Promise.resolve()
  return {
    async inspect(input, signal) {
      const { path, kind } = input
      if (typeof path !== 'string' || !isAbsolute(path) || !['document', 'spreadsheet'].includes(kind) || extname(path).toLowerCase() !== (kind === 'document' ? '.docx' : '.xlsx')) throw templateError(400, '请选择对应的 DOCX 或 XLSX 绝对路径')
      const options = {}
      for (const [key, minimum, maximum, fallback] of kind === 'document' ? [['start', 1, 1000000, 1], ['count', 1, 60, 40]] : [['row', 1, 1048576, 1], ['column', 1, 16384, 1], ['rows', 1, 120, 80], ['columns', 1, 40, 20]]) {
        const value = input[key] ?? fallback
        if (!Number.isSafeInteger(value) || value < minimum || value > maximum) throw templateError(400, `${key} 超出预览范围`)
        options[key] = value
      }
      if (kind === 'document' && input.region !== undefined) {
        if (typeof input.region !== 'string' || input.region.length > 200) throw templateError(400, '文档部件无效')
        options.region = input.region
      }
      if (kind === 'spreadsheet' && input.sheet !== undefined) {
        if (typeof input.sheet !== 'string' || input.sheet.length > 100) throw templateError(400, '工作表无效')
        options.sheet = input.sheet
      }
      signal?.throwIfAborted()
      const before = await stat(path).catch(error => { throw templateError(error.code === 'ENOENT' ? 404 : 403, '无法读取所选文件') })
      if (!before.isFile() || before.size <= 0 || before.size > 50 * 1024 * 1024) throw templateError(413, '所选文件不是普通文件或超过 50 MB')
      const key = JSON.stringify([path, before.size, before.mtimeMs, kind, options])
      if (cache.has(key)) return cache.get(key)
      const operation = processing.catch(() => {}).then(async () => {
        signal?.throwIfAborted()
        if (cache.has(key)) return cache.get(key)
        const data = JSON.parse(await execute(python, [join(root, 'native/inspect_content.py'), path, kind, JSON.stringify(options)], 60000, signal))
        const after = await stat(path)
        if (before.size !== after.size || before.mtimeMs !== after.mtimeMs) throw templateError(409, '文件在预览期间发生变化，请重新加载')
        if (data.kind !== kind || !/^[a-f0-9]{64}$/.test(data.sha256 ?? '')) throw templateError(500, '内容解析结果无效')
        const result = { ...data, source: { sha256: data.sha256, size: before.size, mtimeMs: before.mtimeMs } }
        cache.set(key, result)
        if (cache.size > 4) cache.delete(cache.keys().next().value)
        return result
      })
      processing = operation
      return operation
    },
  }
}

export function createContentInspectHandler(inspector) {
  return async (req, res) => {
    const controller = new AbortController(), abort = () => controller.abort(new Error('预览已取消'))
    const closed = () => { if (!res.writableEnded) abort() }
    req.on('aborted', abort); res.on('close', closed)
    try {
      if (!/^application\/json(?:;|$)/i.test(req.headers['content-type'] ?? '')) throw templateError(415, '预览请求必须为 JSON')
      if (req.headers.origin) {
        let origin
        try { origin = new URL(req.headers.origin) } catch { throw templateError(403, '请求来源无效') }
        if (origin.host !== req.headers.host) throw templateError(403, '不允许跨站读取文件')
      }
      if (req.headers['sec-fetch-site'] === 'cross-site') throw templateError(403, '不允许跨站读取文件')
      const chunks = []; let size = 0
      for await (const chunk of req) {
        size += Buffer.byteLength(chunk)
        if (size > 65536) throw templateError(413, '预览请求过大')
        chunks.push(Buffer.from(chunk))
      }
      const input = JSON.parse(Buffer.concat(chunks).toString('utf8'))
      if (!input || typeof input !== 'object' || Array.isArray(input)) throw templateError(400, '预览请求无效')
      const data = await inspector.inspect(input, controller.signal)
      if (!res.destroyed) { res.writeHead(200, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' }); res.end(JSON.stringify(data)) }
    } catch (error) {
      if (!res.destroyed) { res.writeHead(error.status ?? (error instanceof SyntaxError ? 400 : 500), { 'content-type': 'application/json; charset=utf-8' }); res.end(JSON.stringify({ error: String(error.message ?? error).slice(0, 800), stderr: String(error.stderr ?? '').slice(0, 800) })) }
    } finally { req.off('aborted', abort); res.off('close', closed) }
  }
}
