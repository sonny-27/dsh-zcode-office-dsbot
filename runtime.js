import { existsSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'

export function resolveOfficeRuntime({ env = process.env, execPath = process.execPath, resourcesPath = process.resourcesPath, exists = existsSync } = {}) {
  const app = env.DSH_DESKTOP_APP_DIR ?? (env.LOCALAPPDATA ? join(env.LOCALAPPDATA, 'Programs', 'DeepSeek Harness') : '')
  const executable = process.platform === 'win32' ? 'python.exe' : 'bin/python3'
  const runtime = 'runtime/primary-runtime/dependencies'
  const choose = (override, candidates, fallback) => override || candidates.filter(Boolean).find(exists) || fallback
  return {
    python: choose(env.DSH_OFFICE_PYTHON, [
      env.DS_BOT_RUNTIME_DIR && join(env.DS_BOT_RUNTIME_DIR, 'primary-runtime', 'dependencies', 'python', executable),
      resourcesPath && join(resourcesPath, 'primary-runtime', 'dependencies', 'python', executable),
      app && join(app, 'resources', runtime, 'python', 'python.exe'),
      resourcesPath && join(resourcesPath, runtime, 'python', 'python.exe'),
      resolve(dirname(execPath), '../../python/python.exe'),
    ], process.platform === 'win32' ? 'python.exe' : 'python3'),
    soffice: choose(env.DSH_OFFICE_SOFFICE, [
      ...[env.ProgramW6432, env.ProgramFiles, env['ProgramFiles(x86)']].filter(Boolean)
        .flatMap(root => [join(root, 'LibreOffice', 'program', 'soffice.com'), join(root, 'LibreOffice', 'program', 'soffice.exe')]),
    ], process.platform === 'win32' ? 'soffice.exe' : 'libreoffice'),
  }
}
