import { build } from 'esbuild'
import { readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { resolve } from 'node:path'

const root = fileURLToPath(new URL('../', import.meta.url))
const license = (await readFile(resolve(root, 'node_modules/react/LICENSE'), 'utf8')).trim()
const output = await build({
  absWorkingDir: root, entryPoints: ['src/dsbot-entry.js'], bundle: true, platform: 'browser',
  format: 'esm', target: 'es2022', minify: true, write: false, legalComments: 'inline',
  define: { 'process.env.NODE_ENV': '"production"' },
  banner: { js: `/*! React, React DOM, and Scheduler\n${license}\n*/` },
  plugins: [{ name: 'reuse-office-client', setup(build) {
    build.onResolve({ filter: /^\.\.\/client\.js$/ }, () => ({ path: resolve(root, 'client.js'), namespace: 'office-client' }))
    build.onLoad({ filter: /.*/, namespace: 'office-client' }, async args => ({ loader: 'js', contents: `export default function(window) {\n${await readFile(args.path, 'utf8')}\n}` }))
  } }],
})
const file = resolve(root, 'dsbot-client.js')
if (process.argv.includes('--check')) {
  if (await readFile(file, 'utf8') !== output.outputFiles[0].text) throw new Error('Run npm run build to update dsbot-client.js')
} else await writeFile(file, output.outputFiles[0].text)
