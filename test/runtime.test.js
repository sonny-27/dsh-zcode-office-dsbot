import assert from 'node:assert/strict'
import test from 'node:test'
import { join } from 'node:path'
import { resolveOfficeRuntime } from '../runtime.js'

test('explicit runtime overrides take precedence', () => {
  assert.deepEqual(resolveOfficeRuntime({ env: { DSH_OFFICE_PYTHON: 'R:/python/python.exe', DSH_OFFICE_SOFFICE: 'R:/office/soffice.exe' }, exists: () => false }),
    { python: 'R:/python/python.exe', soffice: 'R:/office/soffice.exe' })
})
test('default desktop installation is discovered from LOCALAPPDATA', () => {
  const expected = join('R:/Local', 'Programs', 'DeepSeek Harness', 'resources', 'runtime/primary-runtime/dependencies', 'python', 'python.exe')
  assert.equal(resolveOfficeRuntime({ env: { LOCALAPPDATA: 'R:/Local' }, exists: path => path === expected }).python, expected)
})
test('custom application and LibreOffice installations can be discovered', () => {
  const expected = join('R:/Apps', 'LibreOffice', 'program', 'soffice.com')
  assert.equal(resolveOfficeRuntime({ env: { ProgramFiles: 'R:/Apps' }, exists: path => path === expected }).soffice, expected)
  const python = join('R:/DSH', 'resources', 'runtime/primary-runtime/dependencies', 'python', 'python.exe')
  assert.equal(resolveOfficeRuntime({ env: { DSH_DESKTOP_APP_DIR: 'R:/DSH' }, exists: path => path === python }).python, python)
})
test('missing bundled executables fall back to PATH commands', () => {
  const runtime = resolveOfficeRuntime({ env: {}, exists: () => false })
  assert.equal(runtime.python, process.platform === 'win32' ? 'python.exe' : 'python3')
  assert.equal(runtime.soffice, process.platform === 'win32' ? 'soffice.exe' : 'libreoffice')
})
