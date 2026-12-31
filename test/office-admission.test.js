import assert from 'node:assert/strict'
import test from 'node:test'
import { hasNativeDsBotUiLoader, installDsBotUI, officeAdmission } from '../dsbot-host.js'

const ctxWith = connection => ({ get: name => (name === 'connection' ? connection : undefined) })

test('an admitted Peer from the WebServer is accepted without a second check', () => {
  // DSH >= 0.2.2-rc.2: the handler only runs after admission and receives that
  // Peer, which is never `connection.browserPeer` for a network request.
  const connection = { browserPeer: { id: 'in-process' }, admit: () => assert.fail('must not re-admit') }
  assert.equal(officeAdmission(ctxWith(connection), {}, false, { id: 'page-peer' }), undefined)
})

test('without a Peer the historical admit + browserPeer check still applies', () => {
  const admitted = { id: 'page-peer' }
  const browserPeer = { id: 'in-process' }
  const connection = { browserPeer, admit: () => ({ peer: admitted }) }
  assert.equal(officeAdmission(ctxWith(connection), {}, false), 403)

  const samePeer = { browserPeer, admit: () => ({ peer: browserPeer }) }
  assert.equal(officeAdmission(ctxWith(samePeer), {}, false), undefined)
})

test('rejections and missing Connection keep their previous results', () => {
  const denying = { browserPeer: {}, admit: () => ({ rejection: 401 }) }
  assert.equal(officeAdmission(ctxWith(denying), {}, false), 401)
  assert.equal(officeAdmission(ctxWith(undefined), {}, true), 401)
  assert.equal(officeAdmission(ctxWith(undefined), {}, false), undefined)
})

test('installDsBotUI skips legacy module-entry patching when DS Bot 0.5 native UI plugin loader is active', () => {
  const registered = []
  const webServer = {
    responderFor: path => path === '/api/ui-plugins/manifest' ? { resource: () => new Response('{}') } : undefined,
    register: route => { registered.push(route); return () => {} },
  }
  assert.equal(hasNativeDsBotUiLoader(webServer), true)
  installDsBotUI({
    inject(_deps, fn) { fn({ connection: {}, webServer, effect: cb => cb() }) },
  })
  assert.deepEqual(registered, [])
})
