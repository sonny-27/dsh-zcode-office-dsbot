import { readFileSync } from 'node:fs'
import { join } from 'node:path'

export const officeAsset = '/api/dsh-zcode-office/dsbot-ui'
const nativeUiManifest = '/api/ui-plugins/manifest'

export function isStandaloneDsBot(ctx) {
  const dir = ctx.get('profileContext')?.dir
  if (!dir) return false
  try {
    const manifest = JSON.parse(readFileSync(join(dir, 'package.json'), 'utf8'))
    return manifest.dsh?.profile?.bundles?.includes('dsbot-engine') === true
  } catch {
    return false
  }
}

export function hasNativeDsBotUiLoader(webServer) {
  return typeof webServer?.responderFor === 'function' && typeof webServer.responderFor(nativeUiManifest)?.resource === 'function'
}

export function officeAdmission(ctx, request, standalone, peer) {
  // DSH >= 0.2.2-rc.2 hands the already-admitted Peer to the handler. Routes
  // default to auth: 'required', so a handler that runs with a Peer has been
  // authenticated; browserPeer is reserved for in-process calls and never
  // equals a network request's Peer.
  if (peer) return undefined
  const connection = ctx.get('connection')
  if (!connection || typeof connection.admit !== 'function') return standalone ? 401 : undefined
  const admission = connection.admit(request)
  if (admission.rejection) return admission.rejection
  // Older carriers passed no Peer to handlers; keep the historical check there.
  if (!connection.browserPeer) return undefined
  return admission.peer === connection.browserPeer ? undefined : 403
}

export function installDsBotUI(ctx) {
  ctx.inject(['connection'], scope => scope.effect(() => {
    const { connection, webServer } = scope
    // DS Bot 0.5+ discovers `package.json` `dsBot.ui` natively via /api/ui-plugins/manifest.
    if (hasNativeDsBotUiLoader(webServer)) return () => {}

    const asset = readFileSync(new URL('./dsbot-client.js', import.meta.url))
    const disposeAsset = webServer.register({ kind: 'exact', path: officeAsset, resource(request, peer) {
      const refusal = officeAdmission(scope, request, true, peer)
      return refusal ? new Response(null, { status: refusal }) : new Response(asset, { headers: {
        'content-type': 'text/javascript; charset=utf-8', 'cache-control': 'no-store', 'x-content-type-options': 'nosniff',
      } })
    } })
    let disposeEntry, stopped = false, retry
    async function locateEntry() {
      const index = await webServer.readResource(new Request('http://localhost/index.html'), connection.browserPeer)
      if (!index.ok) return false
      const html = await index.text()
      const match = html.match(/<script\b(?=[^>]*\btype=["']module["'])(?=[^>]*\bsrc=["'](\/?(?:\.\/)?assets\/[\w.-]+\.js)["'])[^>]*>/i)
      if (!match) throw new Error('未找到 DSBot 的模块入口')
      const path = new URL(match[1], 'http://localhost/').pathname
      const original = webServer.responderFor(path)
      if (typeof original?.resource !== 'function') return false
      if (stopped) return true
      // Attach to the standalone application module so other plugins can compose
      // their own index HTML without competing for the root route.
      disposeEntry = webServer.register({ kind: 'exact', path, async resource(request, peer) {
        const upstream = await original.resource(request, peer)
        if (![200, 304].includes(upstream.status)) return upstream
        const headers = new Headers(upstream.headers)
        headers.delete('content-length')
        headers.delete('etag')
        headers.set('cache-control', 'no-store')
        if (request.method === 'HEAD') return new Response(null, { headers })
        if (upstream.status === 304) {
          const freshHeaders = new Headers(request.headers)
          freshHeaders.delete('if-none-match')
          const fresh = await original.resource(new Request(request, { headers: freshHeaders }), peer)
          if (!fresh.ok) return fresh
          return new Response((await fresh.text()) + bootstrap, { headers })
        }
        return new Response((await upstream.text()) + bootstrap, { headers })
      } })
      return true
    }
    const bootstrap = `\nvoid import(${JSON.stringify(`${officeAsset}?legacy=1`)}).catch(error => console.warn('Office 工作台加载失败', error.message));\n`
    async function mount(attempt) {
      if (stopped) return
      try {
        if (await locateEntry() || stopped) return
        if (attempt < 30) retry = setTimeout(() => void mount(attempt + 1), 100)
        else scope.logger.warn('DSBot Office 工作台入口未能挂载')
      } catch (error) { if (!stopped) scope.logger.warn(String(error.message ?? error)) }
    }
    void mount(0)
    return () => { stopped = true; clearTimeout(retry); disposeEntry?.(); disposeAsset() }
  }, 'dsh-zcode-office:dsbot-ui'))
}
