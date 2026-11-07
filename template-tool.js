import { realpath } from 'node:fs/promises'
import { basename, dirname, isAbsolute, relative, resolve, sep } from 'node:path'
import { MAX_REFERENCE_BYTES, MAX_PREVIEW_BYTES, templateError } from './template-library.js'

async function canonicalDestination(path) {
  const absolute = resolve(path)
  let parent = absolute
  while (true) {
    try { return resolve(await realpath(parent), relative(parent, absolute)) }
    catch (error) {
      if (error.code !== 'ENOENT' || dirname(parent) === parent) throw error
      parent = dirname(parent)
    }
  }
}
function contains(root, path) {
  const rel = relative(root, path)
  return !isAbsolute(rel) && rel !== '..' && !rel.startsWith('..' + sep)
}
export function createTemplateTool({ ctx, library, catalog, defineTool, approveEscalation, validateEscalationArgs, writableRoots, FsError }) {
  async function authorize(args, exec) {
    validateEscalationArgs(args.sandbox_permissions, args.justification)
    const policy = ctx.get('sandboxPolicy')?.resolve({ ...(exec.agent ? { session: exec.agent.session } : {}) })
    if (!policy) throw new FsError('模板库写入需要宿主 sandboxPolicy 服务', 'FS_SANDBOX_DENIED')
    let mode = policy.mode
    if (args.sandbox_permissions !== undefined) mode = await approveEscalation({
      requestedMode: args.sandbox_permissions, effectiveMode: mode, justification: args.justification, subject: 'operation',
    }, { approver: ctx.get('approval'), agent: exec.agent, callId: exec.callId, toolName: 'office_templates', signal: exec.signal })
    if (mode === 'danger-full-access') return
    const target = await canonicalDestination(library.root)
    if (mode === 'workspace-write') {
      for (const root of writableRoots({ ...policy, mode })) if (contains(await canonicalDestination(root), target)) return
    }
    throw new FsError(`模板库位于当前工作区之外或当前为只读模式。请用 sandbox_permissions="danger-full-access" 和 justification 申请本次写入授权；不要绕过宿主审批。`, 'FS_SANDBOX_DENIED')
  }
  async function file(path, exec, maximum) {
    const target = await ctx.fs.resolve(path, { ...(exec.agent?.session.header.cwd ? { cwd: exec.agent.session.header.cwd } : {}), signal: exec.signal })
    const info = await ctx.fs.stat(target, exec.signal)
    if (!info || info.type !== 'file') throw templateError(400, '所选路径不是可读取的普通文件')
    if (info.size > maximum) throw templateError(413, '所选文件过大')
    return { name: basename(path), data: Buffer.from(await ctx.fs.readBytes(target, exec.signal, maximum)) }
  }
  return defineTool({
    name: 'office_templates',
    description: '管理 Office 模板库。list 查询内置/用户模板；import 将已整理好的 DOCX/XLSX/PPTX/PDF 原样复制入用户库并生成预览和模板说明；update 修改用户模板信息或替换同格式参考件；archive/restore 可逆归档/恢复。只在用户明确要求时写入，不覆盖原件或内置模板。入库不会清理业务数据：先用相应 Office 技能制作可复用样板，再入库。写入全局模板库必须遵守当前沙箱，必要时使用宿主审批。可用返回的 skillPath/referencePath 生成新文件，参考件只读。',
    timeoutMs: 180000,
    parameters: {
      action: { type: 'string', enum: ['list', 'import', 'update', 'archive', 'restore'], required: true },
      id: { type: 'string', description: '用户模板 ID，update/archive/restore 必填。' },
      expectedRevision: { type: 'integer', description: '从 list 获得的当前版本，update/archive/restore 必填。' },
      filePath: { type: 'string', description: '已整理的参考件路径，import 必填，update 可选；通过宿主文件服务读取。' },
      previewPath: { type: 'string', description: '可选 PNG 预览文件路径。未提供时尝试自动渲染。' },
      title: { type: 'string' }, description: { type: 'string' }, category: { type: 'string' },
      tags: { type: 'array', items: { type: 'string' } }, origin: { type: 'string' }, license: { type: 'string' },
      allowDuplicate: { type: 'boolean', description: '明确需要同一文件的独立模板副本时才设 true。' },
      query: { type: 'string' }, source: { type: 'string', enum: ['all', 'user', 'builtin', 'archived'] },
      offset: { type: 'integer' }, limit: { type: 'integer' },
      sandbox_permissions: { type: 'string', enum: ['workspace-write', 'danger-full-access'], description: '只对本次操作申请更宽权限，必须同时提供 justification，并由宿主审批。' },
      justification: { type: 'string' },
    },
    output: { schema: { type: 'json' }, render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }] },
    isConcurrencySafe: args => args.action === 'list',
    async execute(args, exec) {
      exec.signal.throwIfAborted()
      if (args.action === 'list') {
        const offset = args.offset ?? 0, limit = args.limit ?? 25
        if (!Number.isSafeInteger(offset) || offset < 0 || !Number.isSafeInteger(limit) || limit < 1 || limit > 100) throw templateError(400, 'offset 必须非负，limit 必须为 1 至 100')
        const data = await catalog.list(), query = (args.query ?? '').toLowerCase()
        const candidates = args.source === 'archived' ? data.archivedItems : data.items
        const items = candidates.filter(item => item.template && (!args.source || ['all', 'archived'].includes(args.source) || item.source === args.source)
          && [item.title, item.description, item.category, ...(item.tags ?? [])].join(' ').toLowerCase().includes(query))
        return { libraryRoot: library.root, total: items.length, offset, items: items.slice(offset, offset + limit), warnings: data.warnings }
      }
      await authorize(args, exec)
      const metadata = Object.fromEntries(['title', 'description', 'category', 'tags', 'origin', 'license'].filter(key => args[key] !== undefined).map(key => [key, args[key]]))
      const input = { id: args.id, expectedRevision: args.expectedRevision, metadata, allowDuplicate: args.allowDuplicate,
        ...(args.filePath ? { file: await file(args.filePath, exec, MAX_REFERENCE_BYTES) } : {}),
        ...(args.previewPath ? { preview: await file(args.previewPath, exec, MAX_PREVIEW_BYTES) } : {}),
      }
      let item
      if (args.action === 'import') item = await library.import(input, exec.signal)
      else if (args.action === 'update') item = await library.update(input, exec.signal)
      else if (args.action === 'archive') item = await library.archive(args.id, args.expectedRevision, exec.signal)
      else if (args.action === 'restore') item = await library.restore(args.id, args.expectedRevision, exec.signal)
      else throw templateError(400, '未知模板操作')
      return { item, libraryRoot: library.root }
    },
  })
}
