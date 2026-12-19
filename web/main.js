import { unzipSync } from 'fflate'
import catalog from '../conferences.json'
import terms from '../PSEkeywords.txt?raw'

const el = id => document.getElementById(id)
const conference = el('conference')
const source = el('source')
const download = el('download')
const button = el('convert')
const status = el('status')
let file, worker

for (const [key, item] of Object.entries(catalog)) conference.add(new Option(item.label, key))
for (const keyword of new Set(terms.split(/[\r\n\t]/).map(s => s.trim()).filter(Boolean))) {
  el('suggestions').add(new Option(keyword))
}

function reset() {
  worker?.terminate()
  worker = null
  if (download.hasAttribute('href')) URL.revokeObjectURL(download.href)
  download.removeAttribute('href')
  download.hidden = true
  button.hidden = false
  button.disabled = !source.value
  button.textContent = 'Convert to Word'
  status.textContent = ''
  status.className = ''
}

function selectConference() {
  reset()
  const item = catalog[conference.value]
  el('name').textContent = item.name
  el('location').textContent = item.location
  el('target').textContent = 'Word template for ' + item.label
  el('template').href = 'templates/' + conference.value + '-latex.zip'
}

function fail(message) {
  reset()
  status.className = 'error'
  status.textContent = message
}

async function selectFile(next) {
  file = next
  source.replaceChildren()
  el('options').hidden = true
  el('filename').textContent = file?.name || 'Choose a project ZIP or drop it here'
  reset()
  if (!next) return
  status.textContent = 'Checking project files…'
  try {
    const bytes = new Uint8Array(await next.arrayBuffer())
    if (file !== next) return
    const names = new Set()
    // Inspect only the directory. Decompression is left to the isolated converter.
    unzipSync(bytes, { filter: ({ name }) => {
      const parts = name.split('/')
      if (!parts.includes('__MACOSX') && !parts.at(-1).startsWith('.') && /\.tex$/i.test(name)) names.add(name)
      return false
    } })
    if (!names.size) return fail('This ZIP contains no .tex files. Choose your LaTeX project.')
    const files = [...names].sort()
    for (const name of files) source.add(new Option(name))
    source.value = files.find(n => /(^|\/)main\.tex$/i.test(n))
      || files.find(n => /(^|\/)template\.tex$/i.test(n)) || files[0]
    el('options').hidden = false
    reset()
  } catch {
    if (file === next) fail('Unable to read this file. Choose a valid ZIP archive.')
  }
}

function convert() {
  if (worker) return reset()
  const keywords = el('override').checked ? [...new Set([
    ...Array.from(el('suggestions').selectedOptions, option => option.value),
    ...el('other').value.split(/[,;]/).map(s => s.trim()).filter(Boolean),
  ])] : []
  if (el('override').checked && !keywords.length) return fail('Choose a keyword or clear the replacement option.')
  reset()
  const task = new Worker(new URL('./converter.js', import.meta.url), { type: 'module' })
  worker = task
  button.textContent = 'Cancel conversion'
  status.textContent = 'Loading the converter and Word template…'
  task.onerror = () => fail('The converter could not load. Check your connection and try again.')
  task.onmessage = ({ data }) => {
    if (worker !== task) return
    if (data.status) {
      status.textContent = data.status
      return
    }
    if (data.error) return fail('Conversion failed. ' + data.error)
    reset()
    const blob = new Blob([data.bytes], {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    })
    download.download = data.name
    download.href = URL.createObjectURL(blob)
    download.hidden = false
    button.hidden = true
    status.textContent = 'Your Word document is ready. Review formatting before submission.'
  }
  task.postMessage({ base: document.baseURI, key: conference.value, file, source: source.value, keywords })
}

conference.onchange = selectConference
selectConference()
el('file').onchange = event => selectFile(event.target.files[0])
const drop = el('drop')
drop.ondragover = event => {
  event.preventDefault()
  drop.classList.add('active')
}
drop.ondragleave = () => drop.classList.remove('active')
drop.ondrop = event => {
  event.preventDefault()
  drop.classList.remove('active')
  el('file').value = ''
  selectFile(event.dataTransfer.files[0])
}
el('options').oninput = () => {
  el('keywords').hidden = !el('override').checked
  reset()
}
button.onclick = convert
