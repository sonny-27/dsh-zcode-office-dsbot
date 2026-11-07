import { MAX_PREVIEW_BYTES, MAX_REFERENCE_BYTES, templateError } from './template-library.js'

async function bodyBytes(req, maximum, signal) {
  const declared = Number(req.headers['content-length'])
  if (Number.isFinite(declared) && declared > maximum) throw templateError(413, '上传内容过大')
  const chunks = []
  let size = 0
  for await (const chunk of req) {
    signal.throwIfAborted()
    size += Buffer.byteLength(chunk)
    if (size > maximum) throw templateError(413, '上传内容过大')
    chunks.push(Buffer.from(chunk))
  }
  return Buffer.concat(chunks)
}
async function upload(form, name, maximum) {
  const value = form.get(name)
  if (value === null || value === '') return undefined
  if (typeof value.name !== 'string' || typeof value.arrayBuffer !== 'function' || value.size > maximum) throw templateError(400, '上传文件无效或过大')
  return { name: value.name, data: Buffer.from(await value.arrayBuffer()) }
}
export function createTemplateMutationHandler(library) {
  return async (req, res) => {
    const controller = new AbortController()
    const aborted = () => controller.abort(new Error('上传已取消'))
    const closed = () => { if (!res.writableEnded) aborted() }
    req.on('aborted', aborted); res.on('close', closed)
    const send = (status, data) => {
      if (res.destroyed) return
      res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
      res.end(JSON.stringify(data))
    }
    try {
      if (req.headers.origin) {
        let origin
        try { origin = new URL(req.headers.origin) } catch { throw templateError(403, '请求来源无效') }
        if (origin.host !== req.headers.host) throw templateError(403, '不允许跨站模板写入')
      }
      if (req.headers['sec-fetch-site'] === 'cross-site') throw templateError(403, '不允许跨站模板写入')
      const contentType = req.headers['content-type'] ?? ''
      let input
      if (/^multipart\/form-data;/i.test(contentType)) {
        const bytes = await bodyBytes(req, MAX_REFERENCE_BYTES + MAX_PREVIEW_BYTES + 1024 * 1024, controller.signal)
        const form = await new Response(bytes, { headers: { 'content-type': contentType } }).formData()
        const allowed = new Set(['action', 'id', 'expectedRevision', 'metadata', 'allowDuplicate', 'file', 'preview'])
        for (const key of form.keys()) if (!allowed.has(key) || form.getAll(key).length !== 1) throw templateError(400, '上传字段无效或重复')
        if (typeof form.get('metadata') !== 'string' || form.get('metadata').length > 16384) throw templateError(400, '模板信息无效')
        input = {
          action: form.get('action'), id: form.get('id'), expectedRevision: Number(form.get('expectedRevision')),
          metadata: JSON.parse(form.get('metadata')), allowDuplicate: form.get('allowDuplicate') === 'true',
          file: await upload(form, 'file', MAX_REFERENCE_BYTES), preview: await upload(form, 'preview', MAX_PREVIEW_BYTES),
        }
      } else if (/^application\/json(?:;|$)/i.test(contentType)) {
        input = JSON.parse((await bodyBytes(req, 65536, controller.signal)).toString('utf8'))
        if (!input || typeof input !== 'object' || Array.isArray(input)) throw templateError(400, '请求格式无效')
        if (input.file || input.preview) throw templateError(400, '文件请通过上传接口提供')
      } else throw templateError(415, '不支持的请求格式')
      const { signal } = controller
      let item
      if (input.action === 'import') item = await library.import(input, signal)
      else if (input.action === 'update') item = await library.update(input, signal)
      else if (input.action === 'archive') item = await library.archive(input.id, input.expectedRevision, signal)
      else if (input.action === 'restore') item = await library.restore(input.id, input.expectedRevision, signal)
      else throw templateError(400, '未知模板操作')
      send(200, { item })
    } catch (error) {
      send(error.status ?? (error instanceof SyntaxError ? 400 : 500), { error: String(error.message ?? error).slice(0, 800), ...(error.duplicateId ? { duplicateId: error.duplicateId } : {}) })
    } finally { req.off('aborted', aborted); res.off('close', closed) }
  }
}
