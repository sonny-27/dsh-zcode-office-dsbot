import assert from 'node:assert/strict'
import test from 'node:test'
import vm from 'node:vm'
import { readFile } from 'node:fs/promises'

let plugin
vm.runInNewContext(await readFile(new URL('../client.js', import.meta.url), 'utf8'), {
  window: { __ModuleLoader__: { load: registration => { plugin = registration.factory(() => ({})) } } }, setTimeout,
})

test('native append initialization preserves rich content and never sends or replaces it', async () => {
  const rich = { draft: 'Keep @reference and quote', occurrences: [{ source: 'file' }], attachmentIds: ['image'], phase: 'plain' }
  const binding = { ctx: {} }, calls = []
  const ctx = { sessions: { binding: () => binding }, get: key => key === 'uiWorkspace' ? { openSession() {} } : {
    input: {
      for: () => ({ state: { getSnapshot: () => rich }, setDraft() { assert.fail('Never replace rich draft') } }),
      requestDraftInitialization(target, options) { calls.push({ target, options }); return 'applied' },
    }, send() { assert.fail('Never send') },
  } }
  await plugin.prepareDraft(ctx, 'selected', 'Office feedback')
  assert.equal(calls[0].target, binding)
  assert.equal(calls[0].options.whenDraftExists, 'append')
  assert.equal(calls[0].options.prompt, 'Office feedback')
  assert.deepEqual(rich.attachmentIds, ['image'])
})

test('blocked native initialization is a visible failure with no destructive fallback', async () => {
  const ctx = { sessions: { binding: () => ({ ctx: {} }) }, get: key => key === 'uiWorkspace' ? { openSession() {} } : {
    input: { for: () => ({ state: { getSnapshot: () => ({ draft: 'Keep' }) }, setDraft() { assert.fail('No fallback after refusal') } }), requestDraftInitialization: () => 'blocked' },
  } }
  await assert.rejects(plugin.prepareDraft(ctx, 'selected', 'Office feedback'), /不可编辑/)
})

test('older input API refuses to flatten reference chips or write during submission', async () => {
  for (const state of [{ phase: 'sending' }, { occurrences: [{}] }, { quotes: [{}] }, { claim: {} }]) {
    const ctx = { sessions: { binding: () => ({ ctx: {} }) }, get: key => key === 'uiWorkspace' ? { openSession() {} } : {
      input: { for: () => ({ state: { getSnapshot: () => ({ draft: 'Keep', ...state }) }, setDraft() { assert.fail('Keep input intact') } }) },
    } }
    await assert.rejects(plugin.prepareDraft(ctx, 'selected', 'Office feedback'), /已保留原内容/)
  }
})
