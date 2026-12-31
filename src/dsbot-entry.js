import React from 'react'
import { createRoot } from 'react-dom/client'
import officeSource from '../client.js'

const h = React.createElement
const prefix = 'zcode-office-workbench'
const slot = 'sidebar.right.pane.tab'
const settingsName = 'Office 工作台'
const empty = { byId: {} }
const paths = {
  FolderOpen: 'M2 6h6l2 2h12v12H2z', Copy: 'M8 8h12v12H8z M4 16V4h12',
  Edit: 'M4 20l4-1L20 7l-3-3L5 16z', Inspect: 'M4 4h12v12H4z M14 14l6 6',
  ChevronLeft: 'm15 5-7 7 7 7', ChevronRight: 'm9 5 7 7-7 7', Close: 'M6 6l12 12M18 6 6 18',
  Plus: 'M12 5v14M5 12h14', Refresh: 'M20 8V3m0 5h-5m5 0a8 8 0 1 0 0 8',
  Archive: 'M4 4h16v4H4zm2 4v12h12V8m-8 4h4', ArchiveOff: 'M4 4h16v4H4zm2 4v12h12V8m-9 7 3-3 3 3',
  Send: 'm3 4 18 8-18 8 5-8zm5 8h13',
}
const icon = name => function Icon({ size = 16 }) {
  return h('svg', { width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 1.6, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true }, h('path', { d: paths[name] }))
}
const primitives = Object.fromEntries(Object.keys(paths).map(name => ['Icon' + name + (name === 'FolderOpen' ? 'Regular' : 'OutlineRegular'), icon(name)]))
let office
// Evaluate the existing DSH client factory as a local module, without registering it in DS Bot's loader.
officeSource({ __ModuleLoader__: { load(row) { office = row.factory(name => name === 'react' ? React : primitives) } } })

function draftContext(team, id) {
  const current = () => team?.snapshots?.shown?.() === id && !team.snapshots.roster()?.readOnly
  const session = () => {
    const snapshot = team?.snapshots?.roster?.()
    const row = [...(snapshot?.bots ?? []), ...(snapshot?.rooms ?? []), ...(snapshot?.agents ?? [])]
      .find(item => item.id === id || item.sessionId === id)
    return id ? { byId: { [id]: { id, displayTitle: row?.name ?? row?.title ?? '当前会话', retainedBy: { mainView: 1 } } } } : empty
  }
  return {
    sessions: { list: { subscribe: () => () => {}, getSnapshot: (() => { const value = session(); return () => value })() } },
    dsBot: { appendDraft(target, prompt) {
      if (!id || target !== id || !current()) throw new Error('当前会话已切换，请回到原会话或复制指令。')
      // DS Bot 0.5 uses `data-bt-composer-input`; DS Bot 0.4 used `data-composer-input`.
      const candidates = [...document.querySelectorAll('textarea[data-bt-composer-input], textarea[data-composer-input]')]
        .filter(element => !element.disabled && !element.readOnly && element.getClientRects().length > 0)
      if (candidates.length !== 1) throw new Error('当前输入框不可用，请复制指令。')
      const field = candidates[0]
      if (field.value.includes(prompt)) return
      const next = field.value ? field.value + '\n\n' + prompt : prompt
      Object.getOwnPropertyDescriptor(HTMLTextAreaElement.prototype, 'value').set.call(field, next)
      field.dispatchEvent(new InputEvent('input', { bubbles: true, inputType: 'insertText', data: prompt }))
    } },
  }
}

let workspaceActions
function CaptureActions({ actions }) {
  if (actions?.setRightPanelTab) workspaceActions = actions
  return null
}

function Workbench({ team, sessionId, actions }) {
  if (actions?.setRightPanelTab) workspaceActions = actions
  const [pathInput, setPath] = React.useState('')
  const [selected, select] = React.useState('')
  const [feedback, setFeedback] = React.useState('')
  const ctx = React.useMemo(() => draftContext(team, sessionId), [team, sessionId])
  const rightPanel = team?.snapshots?.ui?.()?.rightPanel
  const chosen = rightPanel?.previews?.[rightPanel?.tab]?.path || rightPanel?.file
  const choose = input => {
    const value = input?.trim().replace(/^"(.*)"$/, '$1')
    if (!office.absoluteOfficePath(value)) { setFeedback('请输入 Office 文件的绝对路径。'); return }
    setFeedback(''); select(value)
  }
  return h('div', { className: 'zco-dsbot-shell' },
    h('form', { className: 'zco-dsbot-open', onSubmit: event => { event.preventDefault(); choose(new FormData(event.currentTarget).get('officePath')) } },
      h('input', { name: 'officePath', 'aria-label': 'Office 文件路径', placeholder: 'Office 文件的绝对路径', value: pathInput, onChange: event => setPath(event.target.value) }),
      h('button', { type: 'submit', className: 'zco-command' }, '点选文件'),
      office.absoluteOfficePath(chosen) ? h('button', { type: 'button', className: 'zco-command', onClick: () => choose(chosen) }, '点选当前预览') : null,
      selected ? h('button', { type: 'button', className: 'zco-command', onClick: () => select('') }, '返回工作台') : null),
    feedback && h('p', { role: 'alert' }, feedback),
    selected ? h(office.FileEditor, { key: selected, ctx, sessionId, initialPath: selected }) : h(office.Page, { ctx, sessionId }))
}

function isolated(Component) {
  const mounts = new WeakMap()
  return function Slot(props) {
    const mount = element => {
      if (!element) return
      let record = mounts.get(element)
      if (!record) {
        record = { root: createRoot(element), release: null }
        mounts.set(element, record)
      }
      const release = () => queueMicrotask(() => {
        if (record.release !== release) return
        mounts.delete(element)
        record.root.unmount()
      })
      record.release = release
      record.root.render(h(Component, props))
      return release
    }
    return h('div', { ref: mount, className: 'zco-dsbot-root' })
  }
}

function Settings({ readOnly, close }) {
  if (readOnly) return h('p', null, '请从本机 DSBot 打开 Office 工作台。')
  return h(React.Fragment, null,
    h('button', { type: 'button', className: 'zco-command', style: { marginBottom: 12 }, onClick: () => {
      if (!workspaceActions) return
      close?.()
      workspaceActions.setRightPanelTab(`plugin:${prefix}`)
    }, disabled: !workspaceActions }, '在右侧打开'),
    h(Workbench, {}))
}

// Native DS Bot 0.5+ UI plugin entry (`package.json` `dsBot.ui`).
export function apply(ctx) {
  ctx.effect(() => {
    const style = document.createElement('style')
    style.textContent = office.css + '\n.zco-dsbot-root{min-width:0;max-width:100%;height:100%;overflow:auto}.zco-dsbot-shell{min-width:0}.zco-dsbot-open{display:flex;flex-wrap:wrap;gap:6px;padding:8px}.zco-dsbot-open input{flex:1;min-width:120px;color:inherit;background:transparent;border:1px solid var(--bt-line-2,#8886);border-radius:6px;padding:6px}.zco-dsbot-shell [hidden]{display:none!important}'
    document.head.append(style)
    return () => style.remove()
  })
  ctx.slot({ name: 'shell.overlay', id: 'office-actions' }, CaptureActions)
  ctx.slot({ name: slot, id: prefix, meta: { label: settingsName, icon: office.Logo } }, isolated(Workbench))
  ctx.slot({ name: 'settings.section', id: prefix, priority: 85, meta: { label: settingsName, sync: true } }, isolated(Settings))
}

export default apply

// Legacy DS Bot 0.4.1 fallback when injected via `?legacy=1`.
function registerLegacy() {
  const runtime = globalThis.dsBotPlugins
  if (!runtime?.use) return
  runtime.use({ id: 'dsh-zcode-office', name: settingsName }, apply)
}

try {
  if (typeof import.meta?.url === 'string' && new URL(import.meta.url).searchParams.get('legacy') === '1') {
    registerLegacy()
  }
} catch { /* Non-browser / test evaluation. */ }
