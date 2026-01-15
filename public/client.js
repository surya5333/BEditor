async function fetchStructure() {
  const res = await fetch('/structure')
  const data = await res.json()
  return data.regions || []
}

async function fetchDocHtml() {
  const res = await fetch('/doc-html')
  return await res.text()
}

function renderFields(regions) {
  const container = document.getElementById('fields')
  container.innerHTML = ''
  regions.forEach((r, idx) => {
    const field = document.createElement('div')
    field.className = 'field'
    const label = document.createElement('label')
    label.textContent = `Field ${idx + 1}`
    label.setAttribute('for', `field-${idx}`)
    const input = document.createElement('textarea')
    input.id = `field-${idx}`
    input.rows = 2
    input.dataset.regionId = r.id
    input.value = r.text || ''
    input.addEventListener('input', () => {
      const target = document.querySelector(`.editable[data-region-id="${r.id}"]`)
      if (target) target.textContent = input.value
    })
    const controls = document.createElement('div')
    const b = document.createElement('input')
    b.type = 'checkbox'
    b.id = `b-${idx}`
    b.checked = !!(r.styles && r.styles.bold)
    const bLabel = document.createElement('label')
    bLabel.setAttribute('for', `b-${idx}`)
    bLabel.textContent = 'Bold'
    const i = document.createElement('input')
    i.type = 'checkbox'
    i.id = `i-${idx}`
    i.checked = !!(r.styles && r.styles.italic)
    const iLabel = document.createElement('label')
    iLabel.setAttribute('for', `i-${idx}`)
    iLabel.textContent = 'Italic'
    const u = document.createElement('input')
    u.type = 'checkbox'
    u.id = `u-${idx}`
    u.checked = !!(r.styles && r.styles.underline)
    const uLabel = document.createElement('label')
    uLabel.setAttribute('for', `u-${idx}`)
    uLabel.textContent = 'Underline'
    function applyStyle() {
      const target = document.querySelector(`.editable[data-region-id="${r.id}"]`)
      if (!target) return
      target.style.fontWeight = b.checked ? 'bold' : 'normal'
      target.style.fontStyle = i.checked ? 'italic' : 'normal'
      target.style.textDecoration = u.checked ? 'underline' : 'none'
    }
    b.addEventListener('change', applyStyle)
    i.addEventListener('change', applyStyle)
    u.addEventListener('change', applyStyle)
    controls.appendChild(b)
    controls.appendChild(bLabel)
    controls.appendChild(i)
    controls.appendChild(iLabel)
    controls.appendChild(u)
    controls.appendChild(uLabel)
    field.appendChild(label)
    field.appendChild(input)
    field.appendChild(controls)
    container.appendChild(field)
    applyStyle()
  })
}

function wirePreviewControls() {
  document.querySelectorAll('.add-row').forEach(btn => {
    btn.addEventListener('click', async () => {
      const tableIndex = parseInt(btn.dataset.tableIndex, 10)
      const res = await fetch('/table/add-row', {
        method: 'POST',
        headers: { 'Content-Type': 'application/json' },
        body: JSON.stringify({ tableIndex })
      })
      if (res.ok) {
        await init()
      } else {
        alert('Failed to add row.')
      }
    })
  })
}

async function saveChanges() {
  const inputs = Array.from(document.querySelectorAll('#fields [data-region-id]'))
  const updates = inputs.map(el => {
    const field = el.closest('.field')
    const idx = el.id.split('-')[1]
    const b = field.querySelector(`#b-${idx}`)
    const i = field.querySelector(`#i-${idx}`)
    const u = field.querySelector(`#u-${idx}`)
    return {
      regionId: el.dataset.regionId,
      text: el.value,
      bold: b?.checked || false,
      italic: i?.checked || false,
      underline: u?.checked || false
    }
  })
  const res = await fetch('/update', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ updates })
  })
  if (res.ok) {
    alert('Saved. You can download the updated DOCX.')
  } else {
    alert('Save failed.')
  }
}

async function init() {
  const [regions, docHtml] = await Promise.all([fetchStructure(), fetchDocHtml()])
  renderFields(regions)
  const doc = document.getElementById('doc')
  doc.innerHTML = docHtml
  wirePreviewControls()
}

function wireButtons() {
  const saveBtn = document.getElementById('saveBtn')
  saveBtn.addEventListener('click', saveChanges)
}

document.addEventListener('DOMContentLoaded', () => {
  wireButtons()
  init()
})
