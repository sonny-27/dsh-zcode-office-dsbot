// Host half of dsh-zcode-office: template catalog (GET list) and the PPT
// point-select inspection (POST inspect): render slide images with LibreOffice
// and extract per-shape geometry with python-pptx. Skill discovery is wired by
// the skill-filesystem row in cordis.patch.yml.
import { createRequire } from 'node:module'
import { dirname } from 'node:path'
import { createPptInspector, createInspectHandler } from './inspect.js'
import { createCatalog, createCatalogHandlers } from './catalog.js'
import { dshHomePath } from '@deepseek-ai/dsh-home-paths'
import { defineTool } from '@deepseek-ai/dsh-tools'
import { FsError } from '@deepseek-ai/dsh-fs'
import { approveEscalation, validateEscalationArgs, writableRoots } from '@deepseek-ai/dsh-sandbox'
import { createTemplateLibrary } from './template-library.js'
import { createTemplateAssets } from './template-assets.js'
import { createTemplateMutationHandler } from './template-http.js'
import { createTemplateTool } from './template-tool.js'
import { resolveOfficeRuntime } from './runtime.js'
import { createContentInspector, createContentInspectHandler } from './content-inspect.js'
import { installDsBotUI, isStandaloneDsBot, officeAdmission } from './dsbot-host.js'

export const name = 'dsh-zcode-office'
export const inject = ['webServer']

export function apply(ctx) {
  const standalone = isStandaloneDsBot(ctx)
  if (standalone) installDsBotUI(ctx)
  const require = createRequire(import.meta.url)
  const root = dirname(require.resolve('./package.json'))
  const { python, soffice } = resolveOfficeRuntime()
  const inspector = createPptInspector({ root, python, soffice })
  const contentInspector = createContentInspector({ root, python })
  const yaml = require('js-yaml')
  const library = createTemplateLibrary({ root: dshHomePath('dsh-zcode-office', 'templates'),
    assets: createTemplateAssets({ root, python, soffice }), serializeYaml: value => yaml.dump(value, { schema: yaml.JSON_SCHEMA, lineWidth: -1 }) })
  const directory = createCatalog({ root, parseYaml: text => yaml.load(text, { schema: yaml.JSON_SCHEMA }), library })
  const catalog = createCatalogHandlers(directory)

  const routes = [
    {
      path: '/api/dsh-zcode-office/list',
      method: 'get',
      handler: catalog.list,
    },
    {
      path: '/api/dsh-zcode-office/template-preview',
      method: 'get',
      handler: catalog.preview,
    },
    {
      path: '/api/dsh-zcode-office/inspect-content',
      method: 'post',
      handler: createContentInspectHandler(contentInspector),
    },
    {
      path: '/api/dsh-zcode-office/templates',
      method: 'post',
      handler: createTemplateMutationHandler(library),
    },
    {
      path: '/api/dsh-zcode-office/inspect',
      method: 'post',
      handler: createInspectHandler(inspector),
    },
  ]
  const disposers = routes.map(({ path, method, handler }) => ctx.webServer.register({
    kind: 'exact', path,
    handler(req, res, peer) {
      const refusal = officeAdmission(ctx, req, standalone, peer)
      if (refusal) { res.writeHead(refusal); return res.end() }
      if (req.method !== method.toUpperCase()) {
        res.writeHead(405, { allow: method.toUpperCase(), 'content-type': 'application/json; charset=utf-8' })
        return res.end(JSON.stringify({ error: 'Method not allowed' }))
      }
      return handler(req, res)
    },
  }))
  ctx.effect(() => () => { for (const dispose of disposers) if (typeof dispose === 'function') dispose() })
  ctx.inject(['tools', 'fs', 'sandboxPolicy'], scoped => scoped.effect(() => scoped.tools.register(createTemplateTool({
    ctx: scoped, library, catalog: directory, defineTool, approveEscalation, validateEscalationArgs, writableRoots, FsError,
  }))))
}
