import catalog from '../conferences.json'
import conferences from '../conference_templates.py?raw'
import manuscript from '../manuscript.py?raw'
import converter from '../latex_to_word.py?raw'

async function convert({ base, key, file, source, keywords }) {
  const indexURL = new URL('runtime/', base).href
  const { loadPyodide } = await import(/* @vite-ignore */ indexURL + 'pyodide.mjs')
  const template = catalog[key].template
  const [py, response] = await Promise.all([
    loadPyodide({ indexURL }),
    fetch(new URL('templates/' + key + '.docx', base)),
  ])
  if (!response.ok) throw new Error('The conference template is unavailable.')
  self.postMessage({ status: 'Converting your manuscript…' })
  py.FS.writeFile('conference_templates.py', conferences)
  py.FS.writeFile('manuscript.py', manuscript)
  py.FS.writeFile('latex_to_word.py', converter)
  py.FS.writeFile('conferences.json', JSON.stringify(catalog))
  py.FS.mkdirTree(template.slice(0, template.lastIndexOf('/') + 1) || '.')
  py.FS.writeFile(template, new Uint8Array(await response.arrayBuffer()))
  py.FS.writeFile('project.zip', new Uint8Array(await file.arrayBuffer()))
  py.globals.set('settings', JSON.stringify({ key, source, keywords }))
  const name = py.runPython(`
import json
from pathlib import Path
from manuscript import convert_manuscript
args = json.loads(settings)
data, name = convert_manuscript(Path('project.zip').read_bytes(), args['source'], args['keywords'], args['key'])
Path('output.docx').write_bytes(data)
name
`)
  const bytes = py.FS.readFile('output.docx')
  self.postMessage({ bytes, name }, [bytes.buffer])
}

self.onmessage = ({ data }) => {
  convert(data).catch(error => {
    self.postMessage({ error: error.message.trim().split('\n').at(-1) })
  })
}
