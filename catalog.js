import { readFile, readdir, realpath, stat } from 'node:fs/promises'
import { extname, isAbsolute, join, relative, resolve } from 'node:path'

const labels = {
  'analytics-dashboard': ['分析仪表盘', '指标总览、趋势与业务分析'],
  'business-review': ['业务复盘', '业务结果、关键指标与行动计划'],
  'design-report': ['设计报告', '设计方案、研究发现与交付说明'],
  'experiment-analysis': ['实验分析', '实验设计、结果分析与结论'],
  'financial-budget': ['财务预算', '预算、预测、差异与现金规划'],
  'investment-committee-memo': ['投资委员会备忘录', '投资论点、估值与风险评估'],
  'legal-memorandum': ['法律备忘录', '事实、法律问题与分析意见'],
  'market-trends-report': ['市场趋势报告', '市场动态、竞争格局与机会'],
  'minimal-letterhead': ['简洁信笺', '正式函件与品牌信头'],
  'operating-calendar': ['运营日历', '排期、负责人及阶段安排'],
  'operating-review': ['运营复盘', '运营表现、问题与改进计划'],
  'project-kickoff': ['项目启动', '目标、范围、分工与里程碑'],
  'project-tracker': ['项目跟踪', '任务、进度、负责人及风险'],
  'sales-pipeline': ['销售管线', '商机、阶段、金额与预测'],
  'simple-dark-mode': ['深色演示', '深色主题的通用演示文稿'],
  'simple-light-mode': ['浅色演示', '浅色主题的通用演示文稿'],
  'strategy-memorandum': ['战略备忘录', '战略选择、依据与执行安排'],
  'system-design': ['系统设计', '系统架构、接口与设计权衡'],
  'team-alignment': ['团队对齐', '共同目标、职责与协作方式'],
  'three-statement-forecast': ['三表预测', '利润表、资产负债表与现金流预测'],
}
const formats = { document: '.docx', spreadsheet: '.xlsx', presentation: '.pptx', pdf: '.pdf' }
const generators = { documents: 'document', Spreadsheets: 'spreadsheet', Presentations: 'presentation', pdf: 'pdf' }
const error = (status, message) => Object.assign(new Error(message), { status })

function inside(root, file) {
  const rel = relative(root, file)
  return rel && !rel.startsWith('..') && !isAbsolute(rel)
}

async function asset(dir, name, extension) {
  if (typeof name !== 'string' || isAbsolute(name)) throw new Error('Invalid template asset path')
  const candidate = resolve(dir, name)
  if (!inside(dir, candidate) || extname(candidate).toLowerCase() !== extension) throw new Error('Invalid template asset type or path')
  const canonical = await realpath(candidate)
  if (!inside(await realpath(dir), canonical)) throw new Error('Template asset escapes its skill directory')
  const info = await stat(canonical)
  if (!info.isFile()) throw new Error('Template asset is not a file')
  return canonical
}

export function createCatalog({ root, parseYaml, library }) {
  let pending
  const previews = new Map()
  async function load() {
    const items = []
    const warnings = []
    const entries = await readdir(join(root, 'skills'), { withFileTypes: true })
    for (const entry of entries.filter(item => item.isDirectory())) {
      try {
        const dir = join(root, 'skills', entry.name)
        const skillPath = join(dir, 'SKILL.md')
        const text = await readFile(skillPath, 'utf8')
        if (text.length > 256000) throw new Error('Skill metadata is too large')
        const match = /^---\r?\n([\s\S]*?)\r?\n---(?:\r?\n|$)/.exec(text)
        const meta = match ? parseYaml(match[1]) : {}
        const short = entry.name.replace(/^artifact-template-/, '')
        const item = {
          id: entry.name, name: String(meta?.name ?? entry.name),
          title: labels[short]?.[0] ?? String(meta?.name ?? entry.name),
          description: labels[short]?.[1] ?? String(meta?.description ?? '').slice(0, 1000),
          skillPath, template: entry.name.startsWith('artifact-template-'),
          kind: generators[entry.name] ?? null, available: true, source: 'builtin', mutable: false, category: '', tags: [],
        }
        if (item.template) {
          const config = JSON.parse(await readFile(join(dir, 'artifact-template.json'), 'utf8'))
          if (config.schemaVersion !== 1 || !formats[config.kind]) throw new Error('Unsupported template metadata')
          item.kind = config.kind
          item.referencePath = await asset(dir, config.reference, formats[item.kind])
          try {
            previews.set(item.id, await asset(dir, config.preview, '.png'))
            item.previewUrl = `/api/dsh-zcode-office/template-preview?id=${encodeURIComponent(item.id)}`
          } catch { item.previewUrl = null }
        }
        item.extension = formats[item.kind] ?? null
        items.push(item)
      } catch (failure) {
        warnings.push({ id: entry.name, error: String(failure.message ?? failure) })
      }
    }
    items.sort((a, b) => a.id.localeCompare(b.id))
    return { items, warnings, source: 'Office templates' }
  }
  const builtin = () => pending ??= load().catch(failure => { pending = undefined; throw failure })
  const list = async () => {
    const data = await builtin()
    if (!library) return { ...data, archivedItems: [] }
    const userList = async archived => {
      try { return await library.list(archived) }
      catch (error) { return { items: [], warnings: [{ id: archived ? 'user-library-archive' : 'user-library', error: String(error.message ?? error).slice(0, 500) }] } }
    }
    const active = await userList(false), archived = await userList(true)
    return { ...data, items: [...data.items, ...active.items], archivedItems: archived.items,
      warnings: [...data.warnings, ...active.warnings, ...archived.warnings], libraryRoot: library.root }
  }
  return {
    list,
    async preview(id, archived = false) {
      if (library && typeof id === 'string' && id.startsWith('user-')) return library.preview(id, archived)
      await builtin()
      const file = previews.get(id)
      if (!file) throw error(404, '找不到该模板预览')
      if ((await stat(file)).size > 10 * 1024 * 1024) throw error(413, '模板预览过大')
      const bytes = await readFile(file)
      if (bytes.subarray(0, 8).toString('hex') !== '89504e470d0a1a0a') throw error(415, '模板预览不是有效 PNG')
      return bytes
    },
  }
}

export function createCatalogHandlers(catalog) {
  const json = (res, status, body) => {
    res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
    res.end(JSON.stringify(body))
  }
  return {
    async list(_req, res) {
      try { json(res, 200, await catalog.list()) }
      catch (failure) { json(res, failure.status ?? 500, { error: String(failure.message ?? failure) }) }
    },
    async preview(req, res) {
      try {
        const query = new URL(req.url, 'http://localhost').searchParams
        const bytes = await catalog.preview(query.get('id'), query.get('archived') === '1')
        res.writeHead(200, { 'content-type': 'image/png', 'cache-control': 'private, max-age=300', 'x-content-type-options': 'nosniff' })
        res.end(bytes)
      } catch (failure) { json(res, failure.status ?? 500, { error: String(failure.message ?? failure) }) }
    },
  }
}
