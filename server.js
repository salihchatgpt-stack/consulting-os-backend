const express = require('express')
const cors = require('cors')
const ExcelJS = require('exceljs')
const { Document, Packer, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType, BorderStyle, AlignmentType } = require('docx')
const PptxGenJS = require('pptxgenjs')
const path = require('path')

const app = express()
app.use(cors())
app.use(express.json({ limit: '10mb' }))

const PORT = process.env.PORT || 3000
const API_KEY = process.env.ANTHROPIC_API_KEY || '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'

// ─── HEALTH CHECK ───────────────────────────────────────────────
app.get('/', (req, res) => res.json({ status: 'Consulting OS Backend running', version: '1.0', apiKeySet: !!API_KEY }))

// ─── CHAT ENDPOINT ──────────────────────────────────────────────
app.post('/api/chat', async (req, res) => {
  try {
    const { messages, system } = req.body
    const response = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': API_KEY,
        'anthropic-version': '2023-06-01'
      },
      body: JSON.stringify({
        model: 'claude-sonnet-4-20250514',
        max_tokens: 1500,
        system,
        messages
      })
    })
    const data = await response.json()
    res.json(data)
  } catch (e) {
    res.status(500).json({ error: e.message })
  }
})

// ─── FILE GENERATION ENDPOINT ───────────────────────────────────
app.post('/api/generate-file', async (req, res) => {
  const { fileType, userRequest, projectContext, projectName } = req.body

  try {
    // Step 1: Ask Claude to generate the file content as JSON
    const prompt = `You are a consulting file content generator for TASAMA management consultancy.

Generate detailed, professional content for a ${fileType} file.
Project: ${projectName}
Request: ${userRequest}
Context: ${projectContext ? projectContext.substring(0, 500) : ''}

Respond ONLY with valid JSON, no markdown, no backticks:
{
  "filename": "short-descriptive-name",
  "title": "Full Document Title",
  "sheets": [
    {
      "name": "Sheet Name",
      "headers": ["Column1","Column2","Column3","Column4","Column5"],
      "rows": [
        ["value1","value2","value3","value4","value5"]
      ]
    }
  ],
  "sections": [
    { "heading": "Section Title", "content": "Full detailed content paragraph" }
  ],
  "slides": [
    { "title": "Slide Title", "bullets": ["Point 1","Point 2","Point 3"], "notes": "Speaker notes" }
  ]
}

Rules:
- For Excel: 3-5 sheets with realistic consulting data, 5-8 rows each
- For Word: 4-6 sections with full professional paragraphs  
- For PPT: 5-8 slides with clear titles and 3-5 bullets each
- All content must be specific to the project and request
- Keep individual string values under 80 characters`

    const aiResponse = await fetch('https://api.anthropic.com/v1/messages', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json',
        'x-api-key': API_KEY,
        'anthropic-version': '2023-06-01'
      },
      body: JSON.stringify({
        model: 'claude-sonnet-4-20250514',
        max_tokens: 4000,
        messages: [{ role: 'user', content: prompt }]
      })
    })

    const aiData = await aiResponse.json()
    let raw = aiData.content?.find(b => b.type === 'text')?.text || ''
    raw = raw.replace(/```json\s*/gi, '').replace(/```\s*/g, '').trim()
    const jsonMatch = raw.match(/\{[\s\S]*\}/)
    if (jsonMatch) raw = jsonMatch[0]

    let fileData
    try {
      fileData = JSON.parse(raw)
    } catch (e) {
      fileData = buildFallback(fileType, userRequest, projectName)
    }

    // Step 2: Build the actual file
    if (fileType === 'excel') {
      const buffer = await buildExcel(fileData, projectName)
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
      res.setHeader('Content-Disposition', `attachment; filename="${fileData.filename || 'report'}.xlsx"`)
      res.send(buffer)

    } else if (fileType === 'word') {
      const buffer = await buildWord(fileData, projectName)
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
      res.setHeader('Content-Disposition', `attachment; filename="${fileData.filename || 'report'}.docx"`)
      res.send(buffer)

    } else if (fileType === 'ppt') {
      const buffer = await buildPPT(fileData, projectName)
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.presentationml.presentation')
      res.setHeader('Content-Disposition', `attachment; filename="${fileData.filename || 'presentation'}.pptx"`)
      res.send(buffer)

    } else if (fileType === 'pdf') {
      const buffer = await buildWord(fileData, projectName)
      res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document')
      res.setHeader('Content-Disposition', `attachment; filename="${fileData.filename || 'report'}.docx"`)
      res.send(buffer)
    }

  } catch (e) {
    console.error('File generation error:', e)
    res.status(500).json({ error: e.message })
  }
})

// ─── EXCEL BUILDER ──────────────────────────────────────────────
async function buildExcel(fileData, projectName) {
  const workbook = new ExcelJS.Workbook()
  workbook.creator = 'TASAMA Consulting OS'
  workbook.created = new Date()

  const RAG_COLORS = {
    'green': { bg: 'FF22C55E', font: 'FFFFFFFF' },
    'on track': { bg: 'FF22C55E', font: 'FFFFFFFF' },
    'complete': { bg: 'FF22C55E', font: 'FFFFFFFF' },
    'done': { bg: 'FF22C55E', font: 'FFFFFFFF' },
    'amber': { bg: 'FFF59E0B', font: 'FF1A1A18' },
    'in progress': { bg: 'FFF59E0B', font: 'FF1A1A18' },
    'planned': { bg: 'FFF59E0B', font: 'FF1A1A18' },
    'warning': { bg: 'FFF59E0B', font: 'FF1A1A18' },
    'red': { bg: 'FFEF4444', font: 'FFFFFFFF' },
    'at risk': { bg: 'FFEF4444', font: 'FFFFFFFF' },
    'overdue': { bg: 'FFEF4444', font: 'FFFFFFFF' },
    'critical': { bg: 'FFEF4444', font: 'FFFFFFFF' },
  }

  const sheets = fileData.sheets || []
  if (!sheets.length) sheets.push({ name: 'Data', headers: ['Item', 'Status', 'Owner', 'Due', 'Notes'], rows: [] })

  sheets.forEach(sheetData => {
    const ws = workbook.addWorksheet(sheetData.name || 'Sheet', {
      pageSetup: { fitToPage: true, fitToWidth: 1 }
    })

    // Title row
    ws.mergeCells(1, 1, 1, (sheetData.headers || []).length || 5)
    const titleCell = ws.getCell('A1')
    titleCell.value = `${fileData.title || 'Report'} — ${sheetData.name}`
    titleCell.font = { name: 'Calibri', size: 14, bold: true, color: { argb: 'FF1A2E1E' } }
    titleCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F6F2' } }
    titleCell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1 }
    ws.getRow(1).height = 28

    // Meta row
    ws.mergeCells(2, 1, 2, (sheetData.headers || []).length || 5)
    const metaCell = ws.getCell('A2')
    metaCell.value = `TASAMA × ${projectName} · ${new Date().toLocaleDateString()} · Confidential`
    metaCell.font = { name: 'Calibri', size: 9, color: { argb: 'FF8A8780' } }
    metaCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF7F6F2' } }
    ws.getRow(2).height = 16

    // Header row
    const headerRow = ws.getRow(3)
    headerRow.height = 24
    ;(sheetData.headers || []).forEach((h, i) => {
      const cell = headerRow.getCell(i + 1)
      cell.value = h
      cell.font = { name: 'Calibri', size: 11, bold: true, color: { argb: 'FFFFFFFF' } }
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1A2E1E' } }
      cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true }
      cell.border = { bottom: { style: 'thin', color: { argb: 'FF0F1D12' } } }
    })

    // Data rows
    ;(sheetData.rows || []).forEach((row, ri) => {
      const dataRow = ws.getRow(ri + 4)
      dataRow.height = 20
      const isEven = ri % 2 === 1
      row.forEach((val, ci) => {
        const cell = dataRow.getCell(ci + 1)
        cell.value = val
        cell.font = { name: 'Calibri', size: 10 }
        cell.alignment = { vertical: 'middle', horizontal: 'left', indent: 1, wrapText: true }

        // RAG coloring
        const valLower = String(val).toLowerCase().trim()
        const ragStyle = RAG_COLORS[valLower]
        if (ragStyle) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: ragStyle.bg } }
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: ragStyle.font } }
          cell.alignment = { vertical: 'middle', horizontal: 'center' }
        } else if (isEven) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF2F2ED' } }
        }
        cell.border = {
          bottom: { style: 'thin', color: { argb: 'FFE4E2DC' } },
          right: { style: 'thin', color: { argb: 'FFE4E2DC' } }
        }
      })
    })

    // Column widths
    ;(sheetData.headers || []).forEach((h, i) => {
      const col = ws.getColumn(i + 1)
      const maxLen = Math.max(h.length, ...((sheetData.rows || []).map(r => String(r[i] || '').length)))
      col.width = Math.min(Math.max(maxLen + 4, 12), 40)
    })

    // Freeze header
    ws.views = [{ state: 'frozen', ySplit: 3 }]
  })

  return workbook.xlsx.writeBuffer()
}

// ─── WORD BUILDER ───────────────────────────────────────────────
async function buildWord(fileData, projectName) {
  const sections = fileData.sections || [{ heading: 'Content', content: 'Document content.' }]

  const children = [
    new Paragraph({
      text: fileData.title || 'Document',
      heading: HeadingLevel.TITLE,
      spacing: { after: 200 }
    }),
    new Paragraph({
      children: [
        new TextRun({ text: `TASAMA × ${projectName}  ·  ${new Date().toLocaleDateString()}  ·  Confidential — Draft v1.0`, size: 18, color: '8A8780' })
      ],
      spacing: { after: 400 }
    })
  ]

  sections.forEach(section => {
    children.push(
      new Paragraph({
        text: section.heading,
        heading: HeadingLevel.HEADING_1,
        spacing: { before: 400, after: 120 }
      })
    )
    const paragraphs = section.content.split('\n').filter(p => p.trim())
    paragraphs.forEach(para => {
      children.push(
        new Paragraph({
          children: [new TextRun({ text: para, size: 22, font: 'Calibri' })],
          spacing: { after: 160 },
          indent: { left: 0 }
        })
      )
    })
  })

  const doc = new Document({
    styles: {
      default: {
        document: { run: { font: 'Calibri', size: 22 } }
      },
      paragraphStyles: [
        {
          id: 'Title',
          name: 'Title',
          run: { font: 'Calibri', size: 52, bold: true, color: '1A2E1E' }
        },
        {
          id: 'Heading1',
          name: 'Heading 1',
          run: { font: 'Calibri', size: 28, bold: true, color: '1A2E1E' },
          paragraph: { border: { bottom: { style: BorderStyle.SINGLE, size: 6, color: '1A2E1E', space: 4 } } }
        }
      ]
    },
    sections: [{ children }]
  })

  return Packer.toBuffer(doc)
}

// ─── PPT BUILDER ────────────────────────────────────────────────
async function buildPPT(fileData, projectName) {
  const pptx = new PptxGenJS()
  pptx.layout = 'LAYOUT_WIDE'
  pptx.author = 'TASAMA Consulting OS'
  pptx.subject = fileData.title || 'Presentation'

  const COLORS = { dark: '1A2E1E', mid: '2A4A3A', light: '3D6B50', white: 'FFFFFF', gray: 'F7F6F2', text: '1C1C1A', sub: '4A4845' }

  const slides = fileData.slides || []
  if (!slides.length) slides.push({ title: fileData.title || 'Presentation', bullets: ['Content'] })

  slides.forEach((slide, idx) => {
    const s = pptx.addSlide()

    if (idx === 0) {
      // Cover slide
      s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: '100%', fill: { color: COLORS.dark } })
      s.addShape(pptx.ShapeType.rect, { x: 0, y: 3.5, w: '100%', h: 0.08, fill: { color: COLORS.light } })
      s.addText(slide.title, { x: 0.6, y: 1.2, w: 8, h: 1.4, fontSize: 36, bold: true, color: COLORS.white, fontFace: 'Calibri' })
      s.addText(projectName, { x: 0.6, y: 2.8, w: 8, h: 0.5, fontSize: 18, color: 'AACCBB', fontFace: 'Calibri' })
      s.addText(`TASAMA · Confidential · ${new Date().toLocaleDateString()}`, { x: 0.6, y: 4.8, w: 8, h: 0.4, fontSize: 11, color: '6A8A7A', fontFace: 'Calibri' })
    } else {
      // Content slide
      s.addShape(pptx.ShapeType.rect, { x: 0, y: 0, w: '100%', h: 1.0, fill: { color: COLORS.dark } })
      s.addShape(pptx.ShapeType.rect, { x: 0, y: 1.0, w: 0.08, h: 4.5, fill: { color: COLORS.light } })
      s.addText(`${idx}`, { x: 8.8, y: 0.2, w: 0.8, h: 0.5, fontSize: 11, color: '6A8A7A', fontFace: 'Calibri', align: 'right' })
      s.addText(slide.title, { x: 0.3, y: 0.12, w: 8.5, h: 0.75, fontSize: 22, bold: true, color: COLORS.white, fontFace: 'Calibri', valign: 'middle' })

      const bullets = slide.bullets || []
      bullets.forEach((bullet, bi) => {
        const y = 1.2 + (bi * 0.65)
        s.addShape(pptx.ShapeType.rect, { x: 0.25, y: y + 0.18, w: 0.08, h: 0.08, fill: { color: COLORS.light } })
        s.addText(bullet, { x: 0.5, y, w: 8.8, h: 0.6, fontSize: 14, color: COLORS.text, fontFace: 'Calibri', valign: 'middle' })
      })

      if (slide.notes) {
        s.addNotes(slide.notes)
      }

      s.addText(`TASAMA × ${projectName}`, { x: 0.3, y: 5.0, w: 9, h: 0.3, fontSize: 9, color: 'AAAAAA', fontFace: 'Calibri' })
    }
  })

  return pptx.write({ outputType: 'nodebuffer' })
}

// ─── FALLBACK DATA ──────────────────────────────────────────────
function buildFallback(fileType, request, projectName) {
  const isKPI = /(kpi|dashboard|metric|performance)/i.test(request)
  const isRAID = /(raid|risk|issue)/i.test(request)
  const isRoadmap = /(roadmap|plan|timeline)/i.test(request)

  if (fileType === 'excel') {
    if (isKPI) return {
      filename: 'KPI-Dashboard', title: `${projectName} KPI Dashboard`,
      sheets: [
        { name: 'KPI Summary', headers: ['Pillar', 'KPI', 'Target', 'Actual', 'RAG', 'Owner'], rows: [
          ['Data', 'Data quality score', '90%', '72%', 'Amber', 'Data Lead'],
          ['People', 'Training completion', '100%', '45%', 'Red', 'HR Lead'],
          ['Technology', 'System uptime', '99%', '97%', 'Green', 'Tech Lead'],
          ['Process', 'Process compliance', '85%', '80%', 'Amber', 'PMO Lead'],
          ['Transformation', 'Initiatives on track', '80%', '65%', 'Amber', 'CTO']
        ]},
        { name: 'Weekly Tracker', headers: ['Week', 'Milestone', 'Status', 'Owner', 'Due'], rows: [
          ['1', 'TMO Charter signed', 'In Progress', 'TASAMA', 'W2'],
          ['2', 'Stakeholder mapping', 'Planned', 'TASAMA', 'W2'],
          ['3', 'AS-IS assessment', 'Planned', 'TASAMA', 'W4'],
          ['5', 'TOM design kickoff', 'Planned', 'CTO', 'W8'],
          ['10', 'Governance sign-off', 'Planned', 'Board', 'W10']
        ]},
        { name: 'Initiative RAG', headers: ['ID', 'Initiative', 'Pillar', 'Horizon', 'RAG', 'Week'], rows: [
          ['I01', 'Liquidity management', 'Process', 'H1', 'Amber', '1'],
          ['I02', 'Overhead optimization', 'Tech', 'H1', 'Green', '1'],
          ['I03', 'BL ownership clarity', 'People', 'H1', 'Red', '1'],
          ['I04', 'Contract review', 'Data', 'H1', 'Amber', '1'],
          ['I15', 'SAFE governance model', 'Process', 'H2', 'Green', '1']
        ]}
      ]
    }
    if (isRAID) return {
      filename: 'RAID-Log', title: `${projectName} RAID Log`,
      sheets: [
        { name: 'Risks', headers: ['ID', 'Risk', 'Probability', 'Impact', 'RAG', 'Mitigation', 'Owner'], rows: [
          ['R01', 'TMO mandate unclear', 'High', 'High', 'Red', 'Define charter week 1', 'CTO'],
          ['R02', 'Low staff capability', 'Medium', 'High', 'Amber', 'KT plan embedded', 'TASAMA'],
          ['R03', 'Exec sponsor disengaged', 'Low', 'High', 'Amber', 'Weekly sponsor sync', 'CTO']
        ]},
        { name: 'Issues', headers: ['ID', 'Issue', 'Priority', 'Status', 'Action', 'Owner'], rows: [
          ['I01', 'PMO baseline data missing', 'High', 'Open', 'Request from PMO', 'PMO Lead'],
          ['I02', 'SAFE org chart outdated', 'Medium', 'Open', 'Obtain latest version', 'HR']
        ]},
        { name: 'Dependencies', headers: ['ID', 'Dependency', 'From', 'To', 'Status'], rows: [
          ['D01', 'Charter signed before TOM', 'Week 2', 'Week 5', 'Pending'],
          ['D02', 'AS-IS before design', 'Week 4', 'Week 5', 'Pending']
        ]}
      ]
    }
    return {
      filename: 'Project-Tracker', title: `${projectName} Project Tracker`,
      sheets: [{ name: 'Overview', headers: ['Item', 'Status', 'Owner', 'Due', 'Notes'], rows: [
        ['TMO Charter', 'In Progress', 'TASAMA', 'W2', 'Needs CEO signature'],
        ['Governance Framework', 'Done', 'TASAMA', 'W10', 'v1.0 complete'],
        ['TOM Design', 'Done', 'TASAMA', 'W8', 'v1.0 complete'],
        ['17 Initiatives', 'In Progress', 'TMO', 'W14', 'Mapping complete'],
        ['Benefits Register', 'Planned', 'Programme Dir', 'W16', 'Template ready']
      ]}]
    }
  }

  if (fileType === 'word' || fileType === 'pdf') return {
    filename: 'Consulting-Report', title: `${projectName} — Consulting Report`,
    sections: [
      { heading: 'Executive Summary', content: `This report provides an overview of the ${projectName} engagement. TASAMA has been engaged to design, build, and hand over a fully operational Transformation Management Office (TMO) to the client's internal team within 26 weeks.` },
      { heading: 'Engagement Scope', content: 'The engagement covers four transformation pillars: Data, People, Technology, and Process. The TMO will govern all 17 strategic initiatives identified during the diagnostic phase, ensuring alignment with the organization\'s strategic objectives.' },
      { heading: 'Current Status', content: 'Week 1 of 26. Mobilisation phase underway. TMO Charter pending CEO and Executive Sponsor signature. Stakeholder mapping in progress. Internal nominees for knowledge transfer being identified across all four pillars.' },
      { heading: 'Key Deliverables', content: 'TMO Charter, Target Operating Model v1.0, Governance Framework, Enhanced PMO Design, 17 Initiatives Tracker, Knowledge Transfer Strategy, Benefits Register, Initiative RAID Log, Handover Readiness Criteria, TMO Org Chart.' },
      { heading: 'Recommended Next Steps', content: 'Complete TMO Charter signatures by end of Week 2. Begin discovery assessment in Week 3. Schedule first Transformation Board meeting for Week 4. Identify and onboard internal TMO nominees by Week 2.' }
    ]
  }

  if (fileType === 'ppt') return {
    filename: 'Consulting-Deck', title: `${projectName} Programme Update`,
    slides: [
      { title: `${projectName} Programme Update`, bullets: ['TASAMA × Client · Confidential', '26-Week Transformation Engagement', new Date().toLocaleDateString()] },
      { title: 'Engagement Overview', bullets: ['Build and operationalise the TMO', 'Govern 17 transformation initiatives', 'Hand over to internal team at Week 26', 'Frameworks: Three Horizons + OM Canvas + MSP/Agile'] },
      { title: 'Four Transformation Pillars', bullets: ['Data — governance, quality, analytics', 'People — capability, culture, change', 'Technology — digital, systems, architecture', 'Process — efficiency, standards, compliance'] },
      { title: '26-Week Roadmap', bullets: ['Mobilise (Wk 1-2): Charter and alignment', 'Discover (Wk 3-4): AS-IS assessment', 'Design (Wk 5-10): TOM and governance', 'Operate (Wk 11-24): Live governance and KPIs', 'Transfer (Wk 25-26): Handover and exit'] },
      { title: 'Week 1 Status', bullets: ['TMO Charter: In Progress — signature pending', 'Stakeholder map: In Progress', 'SAFE nominees identified: Pending', 'All 13 deliverables recovered and filed'] }
    ]
  }

  return { filename: 'document', title: 'Document', sheets: [], sections: [{ heading: 'Content', content: request }], slides: [] }
}

app.listen(PORT, () => console.log(`Consulting OS Backend running on port ${PORT}`))
