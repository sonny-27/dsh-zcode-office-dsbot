import { createHash, randomUUID } from 'node:crypto'
import { lstat, mkdir, readFile, readdir, realpath, rename, rm, writeFile } from 'node:fs/promises'
import { basename, extname, isAbsolute, join, relative, resolve, sep } from 'node:path'

export const TEMPLATE_FORMATS = { document: '.docx', spreadsheet: '.xlsx', presentation: '.pptx', pdf: '.pdf' }
export const MAX_REFERENCE_BYTES = 50 * 1024 * 1024
export const MAX_PREVIEW_BYTES = 10 * 1024 * 1024
const UUID = '[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}'
const USER_ID = new RegExp(`^user-${UUID}$`)
const REVISION_ID = new RegExp(`^${UUID}$`)
export const templateError = (status, message, extra = {}) => Object.assign(new Error(message), { status, ...extra })
export const isUserTemplate = id => typeof id === 'string' && USER_ID.test(id)
const digest = data => createHash('sha256').update(data).digest('hex')

function under(root, path) {
  const rel = relative(root, resolve(path))
  if (!rel || rel === '..' || rel.startsWith('..' + sep) || isAbsolute(rel)) throw templateError(400, '模板路径越界')
  return resolve(path)
}
function text(value, name, max, fallback = '') {
  if (value === undefined) return fallback
  if (typeof value !== 'string' || value.length > max || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/.test(value)) throw templateError(400, `${name}格式无效或过长`)
  return value.trim()
}
function metadata(input, previous = {}) {
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw templateError(400, '模板信息格式无效')
  const title = text(input.title, '名称', 100, previous.title)
  if (!title) throw templateError(400, '请填写模板名称')
  const tags = input.tags ?? previous.tags ?? []
  if (!Array.isArray(tags) || tags.length > 20 || tags.some(tag => typeof tag !== 'string' || !tag.trim() || tag.length > 40 || /[\r\n\u0000]/.test(tag))) throw templateError(400, '标签最多 20 个，每个不超过 40 字')
  return {
    title, description: text(input.description, '说明', 2000, previous.description ?? ''),
    category: text(input.category, '分类', 60, previous.category ?? '') || '未分类',
    tags: [...new Set(tags.map(tag => tag.trim()))],
    origin: text(input.origin, '来源', 500, previous.origin ?? ''),
    license: text(input.license, '许可', 1000, previous.license ?? '个人使用，未声明再分发许可'),
  }
}
function fileInput(file) {
  if (!file || typeof file.name !== 'string' || !Buffer.isBuffer(file.data)) throw templateError(400, '请选择模板文件')
  const extension = extname(file.name).toLowerCase()
  const kind = Object.keys(TEMPLATE_FORMATS).find(key => TEMPLATE_FORMATS[key] === extension)
  if (!kind) throw templateError(400, '仅支持 DOCX、XLSX、PPTX、PDF；旧格式或宏文件请先另存为对应格式')
  if (!file.data.length || file.data.length > MAX_REFERENCE_BYTES) throw templateError(413, '模板文件必须为 1 字节至 50 MB')
  return { ...file, kind, extension }
}

export function createTemplateLibrary({ root, assets, serializeYaml }) {
  root = resolve(root)
  if (!assets?.validate || !assets?.validatePng || typeof serializeYaml !== 'function') throw new Error('Template asset validation and YAML serializer are required')
  let anchor, queue = Promise.resolve()
  const exclusive = operation => {
    const next = queue.catch(() => {}).then(operation)
    queue = next
    return next
  }
  async function checkRoot(create = false) {
    if (create) await mkdir(root, { recursive: true })
    const info = await lstat(root).catch(error => { if (error.code === 'ENOENT') return null; throw error })
    if (!info) return false
    if (!info.isDirectory() || info.isSymbolicLink()) throw templateError(403, '模板库根目录必须为普通目录')
    const current = await realpath(root)
    if (anchor && current !== anchor) throw templateError(409, '模板库位置已变化，请重新加载插件')
    anchor = current
    return true
  }
  async function safe(path, { file = false, max = Infinity } = {}) {
    under(root, path)
    const parts = relative(root, path).split(sep)
    let current = root
    for (const part of parts) {
      current = join(current, part)
      const info = await lstat(current)
      if (info.isSymbolicLink()) throw templateError(403, '模板库不允许符号链接')
    }
    const canonical = await realpath(path)
    under(anchor, canonical)
    const info = await lstat(path)
    if (file && (!info.isFile() || info.size > max)) throw templateError(400, '模板文件类型或大小无效')
    return path
  }
  async function json(path) { return JSON.parse(await readFile(await safe(path, { file: true, max: 65536 }), 'utf8')) }
  function basePath(id, archived = false) {
    if (!isUserTemplate(id)) throw templateError(403, '内置模板只读；请选择用户模板')
    return under(root, join(root, ...(archived ? ['.archive'] : []), id))
  }
  async function load(id, archived = false) {
    if (!await checkRoot()) throw templateError(404, '模板不存在')
    const base = basePath(id, archived)
    try {
      const pointer = await json(join(base, 'current.json'))
      if (!REVISION_ID.test(pointer.revisionId ?? '')) throw templateError(400, '模板版本指针无效')
      const dir = join(base, 'revisions', pointer.revisionId)
      const record = await json(join(dir, 'artifact-template.json'))
      if (record.schemaVersion !== 1 || record.id !== id || record.revisionId !== pointer.revisionId || !Number.isSafeInteger(record.revision) || record.revision < 1
        || !TEMPLATE_FORMATS[record.kind] || record.reference !== `assets/reference${TEMPLATE_FORMATS[record.kind]}` || !/^[a-f0-9]{64}$/.test(record.sha256 ?? '')
        || (record.preview !== null && record.preview !== 'assets/preview.png')) throw templateError(400, '模板元数据无效')
      metadata(record)
      const referencePath = await safe(join(dir, record.reference), { file: true, max: MAX_REFERENCE_BYTES })
      const skillPath = await safe(join(dir, 'SKILL.md'), { file: true, max: 65536 })
      return { record, base, dir, item: {
        ...record, name: record.title, template: true, source: 'user', mutable: true, archived,
        available: !archived, extension: TEMPLATE_FORMATS[record.kind], referencePath, skillPath,
        previewUrl: record.preview ? `/api/dsh-zcode-office/template-preview?id=${id}&revision=${record.revision}${archived ? '&archived=1' : ''}` : null,
      } }
    } catch (error) {
      if (error.code === 'ENOENT') throw templateError(404, '模板不存在')
      throw error
    }
  }
  async function list(archived = false) {
    if (!await checkRoot()) return { items: [], warnings: [] }
    const directory = archived ? join(root, '.archive') : root
    if (archived) {
      try { await safe(directory) } catch (error) { if (error.code === 'ENOENT') return { items: [], warnings: [] }; throw error }
    }
    const entries = await readdir(directory, { withFileTypes: true })
    const items = [], warnings = []
    for (const entry of entries.filter(entry => isUserTemplate(entry.name))) {
      try { items.push((await load(entry.name, archived)).item) }
      catch (error) { warnings.push({ id: entry.name, error: String(error.message).slice(0, 500) }) }
    }
    items.sort((a, b) => b.updatedAt.localeCompare(a.updatedAt) || a.id.localeCompare(b.id))
    return { items, warnings }
  }
  async function cleanStage(stage) {
    // Only private, unpublished staging directories created by this operation are removed.
    if (!basename(stage).startsWith('.staging-')) throw new Error('Refusing to remove a non-staging path')
    await checkRoot()
    await safe(stage)
    await rm(under(root, stage), { recursive: true, force: true })
  }
  async function build(dir, record, file, preview, signal) {
    signal?.throwIfAborted()
    await mkdir(join(dir, 'assets'), { recursive: true })
    const reference = join(dir, record.reference)
    await writeFile(reference, file.data, { flag: 'wx', signal })
    const validation = await assets.validate(reference, record.kind, signal)
    const previewPath = join(dir, 'assets/preview.png')
    if (preview) {
      if (!Buffer.isBuffer(preview.data) || !preview.data.length || preview.data.length > MAX_PREVIEW_BYTES || extname(preview.name).toLowerCase() !== '.png') throw templateError(400, '预览必须为不超过 10 MB 的 PNG')
      await writeFile(previewPath, preview.data, { flag: 'wx', signal })
      await assets.validatePng(previewPath, signal)
      record.preview = 'assets/preview.png'
    } else if (validation.allowPreview !== false && assets.render) {
      try {
        await assets.render(reference, record.kind, previewPath, signal)
        await assets.validatePng(previewPath, signal)
        record.preview = 'assets/preview.png'
      } catch (error) {
        signal?.throwIfAborted()
        record.previewWarning = '自动预览未生成，可编辑模板并上传 PNG 预览。'
      }
    } else record.previewWarning = validation.reason ?? '此文件未生成自动预览。'
    signal?.throwIfAborted()
    const frontmatter = serializeYaml({ name: record.title, description: record.description || `${record.category} ${record.title} Office 模板` }).trimEnd()
    const skill = `---\n${frontmatter}\n---\n\n# 用户 Office 模板\n\n读取同目录 artifact-template.json，使用其 reference 指定的参考件。参考件只读，复制到新的输出路径再修改，不覆盖模板或原文件。\n保留版式、公式、数据验证和图表；根据用户要求替换内容，不编造业务数据。按对应 Office 格式的生成技能执行检查。\n来源与使用许可见 artifact-template.json；入库不会自动清除原文件里的业务数据。\n`
    await writeFile(join(dir, 'SKILL.md'), skill, { flag: 'wx', signal })
    await writeFile(join(dir, 'artifact-template.json'), JSON.stringify(record, null, 2) + '\n', { flag: 'wx', signal })
  }
  function guardRevision(record, expected) {
    if (!Number.isSafeInteger(expected) || expected !== record.revision) throw templateError(409, '模板已变化，请刷新后再操作')
  }
  async function pointer(base, revisionId, signal) {
    const temp = join(base, `.pointer-${randomUUID()}.json`)
    await writeFile(temp, JSON.stringify({ revisionId }) + '\n', { flag: 'wx', signal })
    try { signal?.throwIfAborted(); await safe(base); await rename(temp, join(base, 'current.json')) }
    finally { await rm(under(root, temp), { force: true }) }
  }
  return {
    root, list, get: async (id, archived = false) => (await load(id, archived)).item,
    async preview(id, archived = false) {
      const { record, dir } = await load(id, archived)
      if (!record.preview) throw templateError(404, '此模板没有预览')
      const data = await readFile(await safe(join(dir, record.preview), { file: true, max: MAX_PREVIEW_BYTES }))
      if (data.subarray(0, 8).toString('hex') !== '89504e470d0a1a0a') throw templateError(415, '预览不是 PNG')
      return data
    },
    import(input, signal) { return exclusive(async () => {
      const file = fileInput(input.file), meta = metadata(input.metadata)
      signal?.throwIfAborted()
      await checkRoot(true)
      const sha256 = digest(file.data)
      const duplicate = (await list()).items.find(item => item.sha256 === sha256 && item.kind === file.kind)
      if (duplicate && input.allowDuplicate !== true) throw templateError(409, `此文件已入库：${duplicate.title}`, { duplicateId: duplicate.id })
      const id = `user-${randomUUID()}`, revisionId = randomUUID(), now = new Date().toISOString()
      const stage = under(root, join(root, `.staging-${randomUUID()}`))
      await mkdir(stage)
      try {
        const record = { schemaVersion: 1, id, revision: 1, revisionId, createdAt: now, updatedAt: now, ...meta, kind: file.kind, sha256, reference: `assets/reference${file.extension}`, preview: null }
        await build(join(stage, 'revisions', revisionId), record, file, input.preview, signal)
        await writeFile(join(stage, 'current.json'), JSON.stringify({ revisionId }) + '\n', { flag: 'wx', signal })
        signal?.throwIfAborted(); await checkRoot(); await safe(stage)
        await rename(stage, basePath(id))
        return (await load(id)).item
      } finally { if (await lstat(stage).catch(() => null)) await cleanStage(stage) }
    }) },
    update(input, signal) { return exclusive(async () => {
      const { record: old, base, dir } = await load(input.id)
      guardRevision(old, input.expectedRevision)
      const file = input.file ? fileInput(input.file) : { name: old.reference, kind: old.kind, extension: TEMPLATE_FORMATS[old.kind], data: await readFile(await safe(join(dir, old.reference), { file: true, max: MAX_REFERENCE_BYTES })) }
      if (file.kind !== old.kind) throw templateError(400, '替换文件必须保持模板格式不变')
      if (!input.file && digest(file.data) !== old.sha256) throw templateError(409, '参考件在模板库外被改动，请显式选择替换文件')
      const preview = input.preview ?? (!input.file && old.preview ? { name: 'preview.png', data: await readFile(await safe(join(dir, old.preview), { file: true, max: MAX_PREVIEW_BYTES })) } : undefined)
      const revisionId = randomUUID(), stage = under(root, join(base, 'revisions', `.staging-${randomUUID()}`))
      await safe(base); await mkdir(stage)
      try {
        const record = { ...old, ...metadata(input.metadata ?? {}, old), revision: old.revision + 1, revisionId, updatedAt: new Date().toISOString(), sha256: digest(file.data), preview: null }
        delete record.previewWarning
        await build(stage, record, file, preview, signal)
        signal?.throwIfAborted(); await safe(stage)
        await rename(stage, join(base, 'revisions', revisionId))
        await pointer(base, revisionId, signal)
        return (await load(input.id)).item
      } finally { if (await lstat(stage).catch(() => null)) await cleanStage(stage) }
    }) },
    archive(id, expectedRevision, signal) { return exclusive(async () => {
      const { record, base } = await load(id)
      guardRevision(record, expectedRevision); signal?.throwIfAborted()
      await mkdir(join(root, '.archive'), { recursive: true }); await safe(join(root, '.archive')); await safe(base)
      const destination = basePath(id, true)
      if (await lstat(destination).catch(() => null)) throw templateError(409, '归档中已有同名模板')
      await rename(base, destination)
      return (await load(id, true)).item
    }) },
    restore(id, expectedRevision, signal) { return exclusive(async () => {
      const { record, base } = await load(id, true)
      guardRevision(record, expectedRevision); signal?.throwIfAborted(); await safe(base)
      const destination = basePath(id)
      if (await lstat(destination).catch(() => null)) throw templateError(409, '模板库中已有同名模板')
      await rename(base, destination)
      return (await load(id)).item
    }) },
  }
}
