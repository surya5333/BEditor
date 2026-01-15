import express from 'express'
import path from 'path'
import fs from 'fs'
import JSZip from 'jszip'
import { XMLParser, XMLBuilder } from 'fast-xml-parser'

const app = express()
app.use(express.json({ limit: '5mb' }))
app.use('/public', express.static(path.join(process.cwd(), 'public')))

const DOCX_PATH = path.join(process.cwd(), 'edittempppp.docx')
const OUTPUT_PATH = path.join(process.cwd(), 'edittempppp_out.docx')

const parser = new XMLParser({ ignoreAttributes: false })
const builder = new XMLBuilder({ ignoreAttributes: false })

function toArray(v) {
  if (!v) return []
  return Array.isArray(v) ? v : [v]
}

async function loadDocx() {
  const buffer = fs.readFileSync(DOCX_PATH)
  const zip = await JSZip.loadAsync(buffer)
  const xml = await zip.file('word/document.xml').async('string')
  return { zip, xml }
}

function collectRegions(doc) {
  const regions = []
  const body = doc['w:document']?.['w:body']
  if (!body) return regions
  const paragraphs = toArray(body['w:p'])
  const tables = toArray(body['w:tbl'])
  paragraphs.forEach((p, pIdx) => {
    const runs = toArray(p['w:r'])
    let group = null
    let rIdx = 0
    runs.forEach((r) => {
      const rPr = r['w:rPr']
      const hl = rPr && rPr['w:highlight']
      const isHl = !!hl
      const t = r['w:t']
      const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
      if (isHl) {
        const bold = !!(rPr && rPr['w:b'])
        const italic = !!(rPr && rPr['w:i'])
        const underline = !!(rPr && rPr['w:u'])
        if (!group) group = { id: `p/${pIdx}/rGroup/${rIdx}`, runs: [], text: '', styles: { bold: false, italic: false, underline: false } }
        group.runs.push({ pIdx, rIdx })
        group.text += text
        group.styles.bold = group.styles.bold || bold
        group.styles.italic = group.styles.italic || italic
        group.styles.underline = group.styles.underline || underline
      } else if (group) {
        regions.push(group)
        group = null
      }
      rIdx += 1
    })
    if (group) regions.push(group)
  })
  tables.forEach((tbl, tIdx) => {
    const rows = toArray(tbl['w:tr'])
    rows.forEach((tr, trIdx) => {
      const cells = toArray(tr['w:tc'])
      cells.forEach((tc, tcIdx) => {
        const paras = toArray(tc['w:p'])
        paras.forEach((p, pIdx) => {
          const runs = toArray(p['w:r'])
          let group = null
          let rIdx = 0
          runs.forEach((r) => {
            const rPr = r['w:rPr']
            const hl = rPr && rPr['w:highlight']
            const isHl = !!hl
            const t = r['w:t']
            const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
            if (isHl) {
              const bold = !!(rPr && rPr['w:b'])
              const italic = !!(rPr && rPr['w:i'])
              const underline = !!(rPr && rPr['w:u'])
              if (!group) group = { id: `tbl/${tIdx}/tr/${trIdx}/tc/${tcIdx}/p/${pIdx}/rGroup/${rIdx}`, runs: [], text: '', styles: { bold: false, italic: false, underline: false } }
              group.runs.push({ tIdx, trIdx, tcIdx, pIdx, rIdx })
              group.text += text
              group.styles.bold = group.styles.bold || bold
              group.styles.italic = group.styles.italic || italic
              group.styles.underline = group.styles.underline || underline
            } else if (group) {
              regions.push(group)
              group = null
            }
            rIdx += 1
          })
          if (group) regions.push(group)
        })
      })
    })
  })
  return regions
}

function buildPreviewHTML(doc) {
  const body = doc['w:document']?.['w:body']
  const parts = []
  const paragraphs = toArray(body['w:p'])
  const tables = toArray(body['w:tbl'])
  paragraphs.forEach((p, pIdx) => {
    const runs = toArray(p['w:r'])
    const spanParts = []
    let group = null
    let rIdx = 0
    runs.forEach((r) => {
      const rPr = r['w:rPr']
      const hl = rPr && rPr['w:highlight']
      const isHl = !!hl
      const t = r['w:t']
      const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
      if (isHl) {
        const bold = !!(rPr && rPr['w:b'])
        const italic = !!(rPr && rPr['w:i'])
        const underline = !!(rPr && rPr['w:u'])
        if (!group) group = { id: `p/${pIdx}/rGroup/${rIdx}`, text: '', styles: { bold, italic, underline } }
        group.text += text
      } else {
        if (group) {
          const style = `${group.styles.bold ? 'font-weight:bold;' : ''}${group.styles.italic ? 'font-style:italic;' : ''}${group.styles.underline ? 'text-decoration:underline;' : ''}`
          spanParts.push(`<span class="editable" style="${style}" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
          group = null
        }
        spanParts.push(`<span class="readonly">${text}</span>`)
      }
      rIdx += 1
    })
    if (group) {
      const style = `${group.styles.bold ? 'font-weight:bold;' : ''}${group.styles.italic ? 'font-style:italic;' : ''}${group.styles.underline ? 'text-decoration:underline;' : ''}`
      spanParts.push(`<span class="editable" style="${style}" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
      group = null
    }
    parts.push(`<p>${spanParts.join('')}</p>`)
  })
  tables.forEach((tbl, tIdx) => {
    const rowParts = []
    const rows = toArray(tbl['w:tr'])
    rows.forEach((tr, trIdx) => {
      const cellParts = []
      const cells = toArray(tr['w:tc'])
      cells.forEach((tc, tcIdx) => {
        const paras = toArray(tc['w:p'])
        const paraParts = []
        paras.forEach((p, pIdx) => {
          const runs = toArray(p['w:r'])
          const spanParts = []
          let group = null
          let rIdx = 0
          runs.forEach((r) => {
            const rPr = r['w:rPr']
            const hl = rPr && rPr['w:highlight']
            const isHl = !!hl
            const t = r['w:t']
            const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
            if (isHl) {
              const bold = !!(rPr && rPr['w:b'])
              const italic = !!(rPr && rPr['w:i'])
              const underline = !!(rPr && rPr['w:u'])
              if (!group) group = { id: `tbl/${tIdx}/tr/${trIdx}/tc/${tcIdx}/p/${pIdx}/rGroup/${rIdx}`, text: '', styles: { bold, italic, underline } }
              group.text += text
            } else {
              if (group) {
                const style = `${group.styles.bold ? 'font-weight:bold;' : ''}${group.styles.italic ? 'font-style:italic;' : ''}${group.styles.underline ? 'text-decoration:underline;' : ''}`
                spanParts.push(`<span class="editable" style="${style}" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
                group = null
              }
              spanParts.push(`<span class="readonly">${text}</span>`)
            }
            rIdx += 1
          })
          if (group) {
            const style = `${group.styles.bold ? 'font-weight:bold;' : ''}${group.styles.italic ? 'font-style:italic;' : ''}${group.styles.underline ? 'text-decoration:underline;' : ''}`
            spanParts.push(`<span class="editable" style="${style}" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
            group = null
          }
          paraParts.push(`<div class="cell-paragraph">${spanParts.join('')}</div>`)
        })
        cellParts.push(`<td>${paraParts.join('')}</td>`)
      })
      rowParts.push(`<tr>${cellParts.join('')}</tr>`)
    })
    parts.push(`<div class="table-wrapper"><table>${rowParts.join('')}</table><button class="add-row" data-table-index="${tIdx}">Add Row</button></div>`)
  })
  const html = `
  <!doctype html>
  <html>
    <head>
      <meta charset="utf-8">
      <title>DOCX Highlight Editor</title>
      <link rel="stylesheet" href="/public/style.css">
    </head>
    <body>
      <div class="toolbar">
        <button id="saveBtn">Save Changes</button>
        <a id="downloadLink" href="/download" target="_blank">Download Updated DOCX</a>
      </div>
      <div id="doc">${parts.join('')}</div>
      <script src="/public/client.js"></script>
    </body>
  </html>`
  return html
}

function buildDocFragmentHTML(doc) {
  const body = doc['w:document']?.['w:body']
  const parts = []
  const paragraphs = toArray(body['w:p'])
  const tables = toArray(body['w:tbl'])
  paragraphs.forEach((p, pIdx) => {
    const runs = toArray(p['w:r'])
    const spanParts = []
    let group = null
    let rIdx = 0
    runs.forEach((r) => {
      const rPr = r['w:rPr']
      const hl = rPr && rPr['w:highlight']
      const isHl = !!hl
      const t = r['w:t']
      const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
      if (isHl) {
        if (!group) group = { id: `p/${pIdx}/rGroup/${rIdx}`, text: '' }
        group.text += text
      } else {
        if (group) {
          spanParts.push(`<span class="editable" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
          group = null
        }
        spanParts.push(`<span class="readonly">${text}</span>`)
      }
      rIdx += 1
    })
    if (group) {
      spanParts.push(`<span class="editable" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
    }
    parts.push(`<p>${spanParts.join('')}</p>`)
  })
  tables.forEach((tbl, tIdx) => {
    const rowParts = []
    const rows = toArray(tbl['w:tr'])
    rows.forEach((tr, trIdx) => {
      const cellParts = []
      const cells = toArray(tr['w:tc'])
      cells.forEach((tc, tcIdx) => {
        const paras = toArray(tc['w:p'])
        const paraParts = []
        paras.forEach((p, pIdx) => {
          const runs = toArray(p['w:r'])
          const spanParts = []
          let group = null
          let rIdx = 0
          runs.forEach((r) => {
            const rPr = r['w:rPr']
            const hl = rPr && rPr['w:highlight']
            const isHl = !!hl
            const t = r['w:t']
            const text = typeof t === 'string' ? t : t?.['#text'] ?? ''
            if (isHl) {
              if (!group) group = { id: `tbl/${tIdx}/tr/${trIdx}/tc/${tcIdx}/p/${pIdx}/rGroup/${rIdx}`, text: '' }
              group.text += text
            } else {
              if (group) {
                spanParts.push(`<span class="editable" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
                group = null
              }
              spanParts.push(`<span class="readonly">${text}</span>`)
            }
            rIdx += 1
          })
          if (group) {
            spanParts.push(`<span class="editable" contenteditable="true" data-region-id="${group.id}">${group.text}</span>`)
          }
          paraParts.push(`<div class="cell-paragraph">${spanParts.join('')}</div>`)
        })
        cellParts.push(`<td>${paraParts.join('')}</td>`)
      })
      rowParts.push(`<tr>${cellParts.join('')}</tr>`)
    })
    parts.push(`<div class="table-wrapper"><table>${rowParts.join('')}</table><button class="add-row" data-table-index="${tIdx}">Add Row</button></div>`)
  })
  return parts.join('')
}

function applyUpdates(doc, updates) {
  const body = doc['w:document']?.['w:body']
  const paragraphs = toArray(body['w:p'])
  const tables = toArray(body['w:tbl'])
  paragraphs.forEach((p, pIdx) => {
    const runs = toArray(p['w:r'])
    let group = null
    let rIdx = 0
    runs.forEach((r, idx) => {
      const rPr = r['w:rPr']
      const hl = rPr && rPr['w:highlight']
      const isHl = !!hl
      if (isHl) {
        if (!group) group = { id: `p/${pIdx}/rGroup/${rIdx}`, runIndexes: [] }
        group.runIndexes.push(idx)
      } else if (group) {
        const upd = updates.find(u => u.regionId === group.id)
        if (upd) {
          const firstIdx = group.runIndexes[0]
          runs[firstIdx]['w:t'] = upd.text
          group.runIndexes.slice(1).forEach(i => { runs[i]['w:t'] = '' })
          const rPr = runs[firstIdx]['w:rPr'] || {}
          if (upd.bold === true) rPr['w:b'] = {}
          else delete rPr['w:b']
          if (upd.italic === true) rPr['w:i'] = {}
          else delete rPr['w:i']
          if (upd.underline === true) rPr['w:u'] = { '@_w:val': 'single' }
          else delete rPr['w:u']
          runs[firstIdx]['w:rPr'] = rPr
        }
        group = null
      }
      rIdx += 1
    })
    if (group) {
      const upd = updates.find(u => u.regionId === group.id)
      if (upd) {
        const firstIdx = group.runIndexes[0]
        runs[firstIdx]['w:t'] = upd.text
        group.runIndexes.slice(1).forEach(i => { runs[i]['w:t'] = '' })
        const rPr = runs[firstIdx]['w:rPr'] || {}
        if (upd.bold === true) rPr['w:b'] = {}
        else delete rPr['w:b']
        if (upd.italic === true) rPr['w:i'] = {}
        else delete rPr['w:i']
        if (upd.underline === true) rPr['w:u'] = { '@_w:val': 'single' }
        else delete rPr['w:u']
        runs[firstIdx]['w:rPr'] = rPr
      }
    }
    p['w:r'] = runs
  })
  tables.forEach((tbl, tIdx) => {
    const rows = toArray(tbl['w:tr'])
    rows.forEach((tr, trIdx) => {
      const cells = toArray(tr['w:tc'])
      cells.forEach((tc, tcIdx) => {
        const paras = toArray(tc['w:p'])
        paras.forEach((p, pIdx) => {
          const runs = toArray(p['w:r'])
          let group = null
          let rIdx = 0
          runs.forEach((r, idx) => {
            const rPr = r['w:rPr']
            const hl = rPr && rPr['w:highlight']
            const isHl = !!hl
            if (isHl) {
              if (!group) group = { id: `tbl/${tIdx}/tr/${trIdx}/tc/${tcIdx}/p/${pIdx}/rGroup/${rIdx}`, runIndexes: [] }
              group.runIndexes.push(idx)
            } else if (group) {
              const upd = updates.find(u => u.regionId === group.id)
              if (upd) {
                const firstIdx = group.runIndexes[0]
                runs[firstIdx]['w:t'] = upd.text
                group.runIndexes.slice(1).forEach(i => { runs[i]['w:t'] = '' })
                const rPr = runs[firstIdx]['w:rPr'] || {}
                if (upd.bold === true) rPr['w:b'] = {}
                else delete rPr['w:b']
                if (upd.italic === true) rPr['w:i'] = {}
                else delete rPr['w:i']
                if (upd.underline === true) rPr['w:u'] = { '@_w:val': 'single' }
                else delete rPr['w:u']
                runs[firstIdx]['w:rPr'] = rPr
              }
              group = null
            }
            rIdx += 1
          })
          if (group) {
            const upd = updates.find(u => u.regionId === group.id)
            if (upd) {
              const firstIdx = group.runIndexes[0]
              runs[firstIdx]['w:t'] = upd.text
              group.runIndexes.slice(1).forEach(i => { runs[i]['w:t'] = '' })
              const rPr = runs[firstIdx]['w:rPr'] || {}
              if (upd.bold === true) rPr['w:b'] = {}
              else delete rPr['w:b']
              if (upd.italic === true) rPr['w:i'] = {}
              else delete rPr['w:i']
              if (upd.underline === true) rPr['w:u'] = { '@_w:val': 'single' }
              else delete rPr['w:u']
              runs[firstIdx]['w:rPr'] = rPr
            }
          }
          p['w:r'] = runs
        })
        tc['w:p'] = paras
      })
      tr['w:tc'] = cells
    })
    tbl['w:tr'] = rows
  })
  body['w:p'] = paragraphs
  body['w:tbl'] = tables
  return doc
}

function addRow(doc, tableIndex, anchorRowIndex, position = 'after') {
  const body = doc['w:document']?.['w:body']
  const tables = toArray(body['w:tbl'])
  const tbl = tables[tableIndex]
  if (!tbl) return doc
  const rows = toArray(tbl['w:tr'])
  const anchor = rows[anchorRowIndex]
  if (!anchor) return doc
  const clone = JSON.parse(JSON.stringify(anchor))
  const cells = toArray(clone['w:tc'])
  cells.forEach((tc) => {
    const paras = toArray(tc['w:p'])
    paras.forEach((p) => {
      const runs = toArray(p['w:r'])
      runs.forEach((r) => {
        if (r['w:t']) r['w:t'] = ''
      })
      p['w:r'] = runs
    })
    tc['w:p'] = paras
  })
  clone['w:tc'] = cells
  const idx = position === 'after' ? anchorRowIndex + 1 : anchorRowIndex
  rows.splice(idx, 0, clone)
  tbl['w:tr'] = rows
  tables[tableIndex] = tbl
  body['w:tbl'] = tables
  doc['w:document']['w:body'] = body
  return doc
}

app.get('/', async (req, res) => {
  try {
    const { xml } = await loadDocx()
    const doc = parser.parse(xml)
    const html = buildPreviewHTML(doc)
    res.status(200).send(html)
  } catch (e) {
    res.status(500).send('Failed to load document')
  }
})

app.get('/doc-html', async (req, res) => {
  try {
    const { xml } = await loadDocx()
    const doc = parser.parse(xml)
    const fragment = buildDocFragmentHTML(doc)
    res.status(200).send(fragment)
  } catch (e) {
    res.status(500).send('Failed to build doc html')
  }
})

app.get('/structure', async (req, res) => {
  try {
    const { xml } = await loadDocx()
    const doc = parser.parse(xml)
    const regions = collectRegions(doc)
    res.json({ regions })
  } catch (e) {
    res.status(500).json({ error: 'Failed to parse structure' })
  }
})

app.post('/update', async (req, res) => {
  try {
    const updates = toArray(req.body.updates)
    const { zip, xml } = await loadDocx()
    const doc = parser.parse(xml)
    const updatedDoc = applyUpdates(doc, updates)
    const updatedXml = builder.build(updatedDoc)
    zip.file('word/document.xml', updatedXml)
    const outBuffer = await zip.generateAsync({ type: 'nodebuffer' })
    fs.writeFileSync(OUTPUT_PATH, outBuffer)
    res.json({ ok: true })
  } catch (e) {
    res.status(500).json({ error: 'Failed to apply updates' })
  }
})

app.post('/table/add-row', async (req, res) => {
  try {
    const { tableIndex = 0, anchorRowIndex = -1, position = 'after' } = req.body
    const { zip, xml } = await loadDocx()
    const doc = parser.parse(xml)
    const body = doc['w:document']?.['w:body']
    const tables = toArray(body['w:tbl'])
    const rows = toArray(tables[tableIndex]?.['w:tr'])
    const anchorIdx = anchorRowIndex >= 0 ? anchorRowIndex : Math.max(0, rows.length - 1)
    const newDoc = addRow(doc, tableIndex, anchorIdx, position)
    const updatedXml = builder.build(newDoc)
    zip.file('word/document.xml', updatedXml)
    const outBuffer = await zip.generateAsync({ type: 'nodebuffer' })
    fs.writeFileSync(OUTPUT_PATH, outBuffer)
    res.json({ ok: true })
  } catch (e) {
    res.status(500).json({ error: 'Failed to add row' })
  }
})

app.get('/download', async (req, res) => {
  try {
    if (!fs.existsSync(OUTPUT_PATH)) {
      const { zip } = await loadDocx()
      const buf = await zip.generateAsync({ type: 'nodebuffer' })
      fs.writeFileSync(OUTPUT_PATH, buf)
    }
    res.sendFile(OUTPUT_PATH)
  } catch {
    res.status(500).send('Failed to prepare download')
  }
})

const PORT = 3000
app.listen(PORT, () => {
  console.log(`Server running at http://localhost:${PORT}/`)
})
