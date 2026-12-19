// Prepare the static downloads with the same Python functions as Streamlit.
// Pyodide runs under Node here, so building also works without a Python installation.
import { copyFileSync, mkdirSync, readFileSync, writeFileSync, readdirSync } from 'node:fs'
import { loadPyodide } from 'pyodide'

const py = await loadPyodide()
mkdirSync('public/runtime', { recursive: true })
mkdirSync('public/templates', { recursive: true })
for (const file of ['pyodide.mjs', 'pyodide.asm.mjs', 'pyodide.asm.wasm', 'python_stdlib.zip', 'pyodide-lock.json']) {
  copyFileSync('node_modules/pyodide/' + file, 'public/runtime/' + file)
}
copyFileSync('../LICENSE', 'public/LICENSE.txt')
for (const logo of ['pse-press.png', 'systems-control-transactions.png']) {
  copyFileSync('../' + logo, 'public/' + logo)
}
copyFileSync('node_modules/fflate/LICENSE', 'public/fflate-LICENSE.txt')
const { version } = JSON.parse(readFileSync('node_modules/pyodide/package.json', 'utf8'))
writeFileSync('public/runtime/NOTICE.txt', [
  'Pyodide ' + version + ' (MPL-2.0), distributed unchanged.',
  'Source: https://github.com/pyodide/pyodide/tree/' + version,
  'License: https://www.mozilla.org/MPL/2.0/',
  'Python: https://docs.python.org/3/license.html',
].join('\n'))
for (const file of ['conference_templates.py', 'conferences.json', 'PSEkeywords.txt']) {
  py.FS.writeFile(file, readFileSync('../' + file))
}
for (const dir of ['latex_template', 'latex_template/fonts', 'latex_template/media']) {
  py.FS.mkdir(dir)
  for (const name of readdirSync('../' + dir)) {
    if (/\.(tex|sty|cls|bib|ttf|png)$/.test(name)) {
      py.FS.writeFile(dir + '/' + name, readFileSync('../' + dir + '/' + name))
    }
  }
}
py.runPython('from conference_templates import latex_archive, CATALOG, Path')
const catalog = JSON.parse(readFileSync('../conferences.json', 'utf8'))
for (const [key, item] of Object.entries(catalog)) {
  py.globals.set('key', key)
  py.runPython("Path('download.zip').write_bytes(latex_archive(key))")
  writeFileSync('public/templates/' + key + '-latex.zip', py.FS.readFile('download.zip'))
  copyFileSync('../' + item.template, 'public/templates/' + key + '.docx')
}
