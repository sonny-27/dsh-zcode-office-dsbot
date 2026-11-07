import { execFile } from 'node:child_process'
import { mkdtemp, lstat, realpath, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { basename, isAbsolute, join, relative, resolve } from 'node:path'
import { pathToFileURL } from 'node:url'
import { templateError } from './template-library.js'

function execute(command, args, signal, timeout = 30000) {
  return new Promise((resolve, reject) => {
    execFile(command, args, { signal, timeout, windowsHide: true, maxBuffer: 65536, env: { ...process.env, PYTHONUTF8: '1' } }, (error, stdout, stderr) => {
      if (error) reject(templateError(400, String(stderr || error.message).trim().slice(0, 600)))
      else resolve(String(stdout))
    })
  })
}
export function createTemplateAssets({ root, python, soffice, run = execute }) {
  let converting = Promise.resolve()
  const validate = async (path, kind, signal) => JSON.parse(await run(python, [join(root, 'native/template_assets.py'), path, kind], signal))
  return {
    validate,
    validatePng: (path, signal) => validate(path, 'png', signal),
    async render(reference, kind, output, signal) {
      const operation = converting.catch(() => {}).then(async () => {
        signal?.throwIfAborted()
        const dir = await mkdtemp(join(tmpdir(), 'dsh-office-template-'))
        try {
          let pdf = reference
          if (kind !== 'pdf') {
            await run(soffice, [`-env:UserInstallation=${pathToFileURL(join(dir, 'lo-profile')).href}`, '--headless', '--nologo', '--nodefault', '--convert-to', 'pdf', '--outdir', dir, reference], signal, 90000)
            pdf = join(dir, basename(reference).replace(/\.[^.]+$/, '.pdf'))
          }
          await run(python, [join(root, 'native/render_page.py'), pdf, '1', output], signal)
        } finally {
          const parent = await realpath(tmpdir()), actual = await realpath(dir)
          const rel = relative(parent, actual)
          if (rel && !isAbsolute(rel) && !rel.startsWith('..') && basename(actual).startsWith('dsh-office-template-') && !(await lstat(dir)).isSymbolicLink()) await rm(resolve(actual), { recursive: true, force: true })
        }
      })
      converting = operation
      return operation
    },
  }
}
