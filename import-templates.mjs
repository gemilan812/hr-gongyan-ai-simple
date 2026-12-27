import { posix } from 'node:path'
import { SaxesParser } from 'saxes'
import yauzl from 'yauzl'
import readExcelFile from 'read-excel-file/node'
import { canvases, metadataLabels, templateCode, cellId, defaultCell, speechTab, speechHeadings } from './src/schema.ts'
import { axes, matrices, matrixDiagram, matrixDiagramStart, matrixId, matrixInitial, wordMatrixDiagram, wordMatrixValue } from './src/matrices.ts'

const wordNS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main'
const spreadsheetNS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
const maxUnpacked = 12 * 1024 * 1024
export const maxUpload = 3 * 1024 * 1024

export class Problem extends Error {
  constructor(status, message) {
    super(message)
    this.status = status
  }
}

function xmlParser() {
  const parser = new SaxesParser({ xmlns: true })
  parser.on('doctype', () => { throw Error('Unexpected document type') })
  return parser
}

const attribute = (tag, name) => tag.attributes[name]?.value

function scanXML(xml, open, close) {
  const parser = xmlParser()
  parser.on('opentag', open)
  if (close) parser.on('closetag', close)
  parser.write(xml).close()
}

function workbookCells(xml, reference) {
  const styled = []
  scanXML(xml, tag => {
    if (tag.uri !== spreadsheetNS || tag.local !== 'c') return
    const cell = /^([A-Z]+)(\d+)$/.exec(attribute(tag, 'r') || '')
    const column = [...(cell?.[1] || '')].reduce((n, letter) => n * 26 + letter.charCodeAt(0) - 64, 0)
    if (!cell || column > (reference ? 160 : 26) || Number(cell[2]) > (reference ? 8000 : 400)) {
      throw new Problem(400, reference ? 'Excel 使用区域过大，请拆分工作表或补录摘录。' : 'Excel 有内容超出了模板填报区域。请复制到对应模板的单元格后上传。')
    }
    const type = attribute(tag, 't')
    const style = attribute(tag, 's')
    if (style && (!type || type === 'n')) styled.push([Number(cell[2]) - 1, column - 1, Number(style)])
  })
  return styled
}

function preservePercentages(sheets, packageData) {
  const { styles, names, relations, cells } = packageData
  if (!styles || !names || !relations) return
  const percentFormats = new Set([9, 10])
  const formats = []
  let inFormats = false
  scanXML(styles, tag => {
    if (tag.local === 'numFmt' && attribute(tag, 'formatCode')?.replace(/"[^"]*"|\\./g, '').includes('%')) {
      percentFormats.add(Number(attribute(tag, 'numFmtId')))
    }
    if (tag.local === 'cellXfs') inFormats = true
    if (tag.local === 'xf' && inFormats) formats.push(Number(attribute(tag, 'numFmtId')))
  }, tag => { if (tag.local === 'cellXfs') inFormats = false })
  const paths = new Map()
  scanXML(relations, tag => {
    if (tag.local !== 'Relationship' || attribute(tag, 'TargetMode') === 'External') return
    const target = attribute(tag, 'Target')
    if (target) paths.set(attribute(tag, 'Id'), target.startsWith('/') ? target.slice(1) : posix.join('xl', target))
  })
  scanXML(names, tag => {
    if (tag.local !== 'sheet') return
    const id = Object.values(tag.attributes).find(attr => attr.local === 'id')?.value
    const grid = sheets.get(attribute(tag, 'name'))
    for (const [r, c, style] of cells.get(paths.get(id)) || []) {
      const value = grid?.[r]?.[c]
      if (percentFormats.has(formats[style]) && typeof value === 'string' && value && Number.isFinite(Number(value))) {
        grid[r][c] = Number((Number(value) * 100).toPrecision(15)) + '%'
      }
    }
  })
}

const spreadsheetParts = new Map([
  ['xl/styles.xml', 'styles'],
  ['xl/workbook.xml', 'names'],
  ['xl/_rels/workbook.xml.rels', 'relations'],
])

function inspectPackage(buffer, format, reference = false) {
  return new Promise((resolve, reject) => {
    yauzl.fromBuffer(buffer, { lazyEntries: true }, (error, zip) => {
      if (error) return reject(error)
      let size = 0
      const packageData = { word: '', styles: '', names: '', relations: '', cells: new Map(), slides: [] }
      const names = new Set()
      function fail(error) {
        zip.close()
        reject(error)
      }
      zip.on('error', fail)
      zip.on('end', () => resolve(packageData))
      zip.on('entry', entry => {
        size += entry.uncompressedSize
        const path = entry.fileName
        if (names.has(path) || names.size > (reference ? 1800 : 250) || size > (reference ? 80 * 1024 * 1024 : maxUnpacked)) return fail(Error('Package limits'))
        names.add(path)
        const document = format === 'docx' && path === 'word/document.xml'
        const sheet = format === 'xlsx' && /^xl\/worksheets\/[^/]+\.xml$/i.test(path)
        const slide = format === 'pptx' && /^ppt\/slides\/slide(\d+)\.xml$/.exec(path)
        const part = format === 'xlsx' && spreadsheetParts.get(path)
        if (!document && !sheet && !slide && !part) return zip.readEntry()
        zip.openReadStream(entry, (error, stream) => {
          if (error) return fail(error)
          const chunks = []
          stream.on('error', fail)
          stream.on('data', chunk => chunks.push(chunk))
          stream.on('end', () => {
            try {
              const xml = Buffer.concat(chunks).toString('utf8')
              if (sheet) packageData.cells.set(path, workbookCells(xml, reference))
              else if (slide) packageData.slides.push({ order: Number(slide[1]), xml })
              else packageData[part || 'word'] = xml
              zip.readEntry()
            } catch (error) {
              fail(error)
            }
          })
        })
      })
      zip.readEntry()
    })
  })
}

async function workbookRows(buffer, parts, preserveText = false) {
  const sheets = new Map((await readExcelFile(buffer, { parseNumber: value => value, trim: !preserveText })).map(({ sheet, data }) => [sheet, data]))
  preservePercentages(sheets, parts)
  return sheets
}

function paragraphs(xml, namespace) {
  let sentence = null
  let inText = false
  const result = []
  const parser = xmlParser()
  parser.on('opentag', tag => {
    if (tag.uri !== namespace) return
    if (tag.local === 'p') sentence = []
    if (tag.local === 't') inText = Boolean(sentence)
    if (sentence && ['tab', 'br', 'cr'].includes(tag.local)) sentence.push(' ')
  })
  parser.on('text', value => { if (inText && sentence) sentence.push(value) })
  parser.on('closetag', tag => {
    if (tag.uri !== namespace) return
    if (tag.local === 't') inText = false
    if (tag.local === 'p' && sentence) {
      const line = sentence.join('').trim()
      if (line) result.push(line)
      sentence = null
    }
  })
  parser.write(xml).close()
  return result
}

export async function readOfficeReference(buffer, format) {
  const parts = await inspectPackage(buffer, format, true)
  if (format === 'docx') {
    if (!parts.word) throw Error('Missing Word document')
    return paragraphs(parts.word, wordNS).map((text, i) => ({ location: '第 ' + (i + 1) + ' 段', text }))
  }
  if (format === 'pptx') {
    if (!parts.slides.length) throw Error('Missing slides')
    const drawing = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    return parts.slides.sort((a, b) => a.order - b.order).map(slide =>
      ({ location: '幻灯片 ' + slide.order, text: paragraphs(slide.xml, drawing).join('\n') }))
  }
  const sheets = await workbookRows(buffer, parts, true)
  return [...sheets].flatMap(([name, data]) => data.flatMap((row, i) => {
    const contents = row.map((value, col) => {
      const shown = text(value)
      return shown ? excelColumn(col + 1) + '列 ' + shown : ''
    }).filter(Boolean).join(' | ')
    return contents ? [{ location: name + ' · 第 ' + (i + 1) + ' 行', text: contents }] : []
  }))
}

function excelColumn(index) {
  let name = ''
  while (index) {
    index--
    name = String.fromCharCode(65 + index % 26) + name
    index = Math.floor(index / 26)
  }
  return name
}

function wordTables(xml) {
  let table = null
  let row = null
  let cell = null
  let inText = false
  const tables = []
  const parser = xmlParser()
  parser.on('opentag', tag => {
    if (tag.uri !== wordNS) return
    switch (tag.local) {
      case 'tbl':
        if (table) throw new Problem(400, '请保留 Word 模板的表格结构，并在原单元格内填写纯文本。')
        table = []
        break
      case 'tr':
        if (table) row = []
        break
      case 'tc':
        if (row) cell = []
        break
      case 't':
        inText = Boolean(cell)
        break
      case 'tab':
        if (cell) cell.push('\t')
        break
      case 'br':
      case 'cr':
        if (cell) cell.push('\n')
        break
    }
  })
  parser.on('text', value => {
    if (inText && cell) cell.push(value)
  })
  parser.on('closetag', tag => {
    if (tag.uri !== wordNS) return
    switch (tag.local) {
      case 't':
        inText = false
        break
      case 'p':
        if (cell) cell.push('\n')
        break
      case 'tc':
        if (row && cell) row.push(cell.join('').replace(/\n$/, ''))
        cell = null
        break
      case 'tr':
        if (table && row) table.push(row)
        row = null
        break
      case 'tbl':
        if (table) tables.push(table)
        table = null
        break
    }
  })
  parser.write(xml).close()
  return tables
}

function rawText(value) {
  if (value == null) return ''
  if (value instanceof Date) return value.toISOString().slice(0, 10)
  return String(value)
}
const text = value => rawText(value).trim()

function groupIndex(value) {
  const compact = value.replace(/\s+/g, '')
  const n = /^(?:第)?([1-8一二三四五六七八])(?:组)?$/.exec(compact)?.[1]
  return n ? (/\d/.test(n) ? Number(n) - 1 : '一二三四五六七八'.indexOf(n)) : -1
}

function matrixPart(matrix, labels, grid, columns) {
  if (labels?.length !== 3 || axes.some((pair, r) => pair.some((axis, c) => text(labels[r]?.[c * 2]) !== axis.label))) {
    throw new Problem(400, matrix.name + '的坐标表结构已变动。请在模板指定的格内填写。')
  }
  if (!grid?.length || grid.length > 4 || (columns === 2 && (grid.length !== 4 || grid.some(row => row.length !== 2)))) {
    throw new Problem(400, matrix.name + '的象限结构已变动。请保留四个格的位置。')
  }
  const values = {}
  const original = {}
  function capture(key, value, fallback = '') {
    const shown = rawText(value)
    if (shown.length > 2000) throw new Problem(400, matrix.name + '中的一个单元格超过 2,000 字。')
    const id = matrixId(matrix, key)
    original[id] = shown
    if (shown !== fallback && (shown.trim() || fallback)) values[id] = shown
  }
  axes.forEach((pair, r) => pair.forEach((axis, c) => capture(axis.key, labels[r][c * 2 + 1], matrix.axis[axis.key])))
  for (let i = 0; i < 4; i++) {
    const row = Math.floor(i / 2) * 2
    const col = (i % 2) * (columns === 2 ? 1 : 2)
    capture('title' + i, grid[row]?.[col], matrix.titles[i])
    capture('entry' + i, grid[row + 1]?.[col])
  }
  return { canvas: matrix.name, values, original, layouts: {} }
}

function readCrossedMatrix(matrix, rows, word, latest) {
  const raw = {}
  const diagram = latest ? wordMatrixDiagram(matrix) : matrixDiagram
  if (rows.length !== diagram.length && word) throw new Problem(400, matrix.name + '的表格行数与模板不符。')
  diagram.forEach(({ cells }, row) => {
    let index = 0
    for (const cell of cells) {
      const value = rawText(rows[row]?.[index])
      if (cell.marker && value.trim() !== cell.marker) {
        throw new Problem(400, matrix.name + '的坐标轴版式已变动。请保留原有象限和轴线位置。')
      }
      if (cell.key && !cell.key.startsWith('example')) {
        if (value.length > 2000) throw new Problem(400, matrix.name + '中的一个单元格超过 2,000 字。')
        raw[cell.key] = value
      }
      index += word ? 1 : cell.span
    }
  })
  const entries = Object.entries(raw)
  const original = Object.fromEntries(entries.map(([key, value]) => [matrixId(matrix, key), value]))
  const values = Object.fromEntries(entries.flatMap(([key, value]) => {
    const legacy = matrix.id === 'strategy' && key === 'x' ? '实施可行性' :
      matrix.id === 'priority' && key === 'title3' ? '授权／推动别人做' : matrixInitial(matrix, key)
    const initial = latest ? wordMatrixValue(matrix, key) : legacy
    const changed = value !== initial && (key.startsWith('entry') ? Boolean(value.trim()) : true)
    return changed ? [[matrixId(matrix, key), value]] : []
  }))
  return { canvas: matrix.name, values, original, layouts: {} }
}

function readSpeeches(table, singleCanvas) {
  if (!table?.length || speechHeadings.some((name, col) => text(table[0]?.[col]) !== name)) {
    throw new Problem(400, '发言记录表头已变动。请保留关联画布、发言人姓名及发言内容三列。')
  }
  const result = []
  for (const [index, row] of table.slice(1).entries()) {
    if (!row.some(value => text(value))) continue
    const [scope, speaker, content] = [0, 1, 2].map(i => rawText(row[i]))
    const label = '发言记录第 ' + (index + 1) + ' 条'
    if (row.slice(3).some(value => text(value))) throw new Problem(400, label + '超出发言记录的三列。')
    if (!speaker.trim() || !content.trim()) throw new Problem(400, label + '请同时填写发言人姓名和发言内容。')
    if (scope.length > 100 || speaker.length > 100 || content.length > 6000) {
      throw new Problem(400, label + '过长，请将连续发言拆分成多条记录。')
    }
    result.push({ scope: scope || singleCanvas, speaker, content })
  }
  return result
}

function splitInlineSpeeches(value, scope, field, fieldLabel) {
  const speechLine = /^\s*(?:（([^）]*)）|\(([^)]*)\)|发言人[ \t]+([^：:]+))[ \t]*[：:](.*)$/u
  const speechPlaceholder = value => /^(?:（发言内容）|\(发言内容\)|发言内容)$/.test(value.trim())
  const isConclusion = line => /^\s*(?:小组结论|小组共识|研讨成果)[ \t]*[：:]/.test(line)
  const lines = value.split(/\r\n|\n|\r/)
  const remarks = []
  const speeches = []
  let open = null
  let matched = false
  function finish() {
    if (!open) return
    const content = open.lines.join('\n').replace(/\n+$/, '')
    if (content.trim() && !speechPlaceholder(content)) {
      if (!open.speaker || /^发言人[ \t]*\d*$/u.test(open.speaker)) {
        throw new Problem(400, scope + '「' + fieldLabel + '」有发言内容未填写姓名。请将括号内的「发言人」替换成实际姓名。')
      }
      if (open.speaker.length > 100 || content.length > 6000) {
        throw new Problem(400, scope + '「' + fieldLabel + '」的一条发言过长，请拆分记录。')
      }
      speeches.push({ scope, field, fieldLabel, speaker: open.speaker, content })
    }
    open = null
  }
  for (const line of lines) {
    const match = speechLine.exec(line)
    if (match) {
      finish()
      matched = true
      const speaker = (match[1] ?? match[2] ?? match[3]).trim()
      const content = match[4]
      if (speechPlaceholder(content)) continue
      open = { speaker, lines: [content] }
    } else if (isConclusion(line)) {
      finish()
      remarks.push(line)
    } else if (open) {
      open.lines.push(line)
    } else {
      remarks.push(line)
    }
  }
  finish()
  if (matched && /^\s*小组结论[：:]\s*$/.test(remarks.at(-1) || '')) remarks.pop()
  const plain = remarks.join('\n')
  return { value: matched ? (plain.trim() ? plain : '') : value, speeches }
}

export async function parseTemplate(buffer, file, topic, group, { whole = false } = {}) {
  const format = /\.(xlsx|docx)$/i.exec(file)?.[1].toLowerCase()
  if (!format) throw new Problem(400, '请选择 .xlsx 或 .docx 格式的填报模板。')
  let sheets
  let tables
  try {
    const parts = await inspectPackage(buffer, format)
    if (format === 'docx') tables = wordTables(parts.word)
    else {
      sheets = await workbookRows(buffer, parts, true)
    }
  } catch (error) {
    if (error instanceof Problem) throw error
    throw new Problem(400, '文件无法读取。请用 Excel 或 Word 将专用模板另存为 .xlsx 或 .docx 后重试。')
  }
  const cover = tables?.shift()
  const meta = cover?.length === 2 && cover.every(row => row.length === 4)
    ? cover.flatMap(row => [row.slice(0, 2), row.slice(2, 4)])
    : cover || sheets?.get('填报信息')?.slice(2, 6)
  if (!meta || metadataLabels.some((label, i) => text(meta[i]?.[0]) !== label)) {
    throw new Problem(400, '缺少填报信息。请从当前议题下载对应模板后填写。')
  }
  const code = text(meta[0][1])
  const part = code.split('/')[2]
  const latest = code === templateCode(topic, part)
  const cross = latest || code === templateCode(topic, part, 5)
  const inline = cross || code === templateCode(topic, part, 4)
  const withSpeeches = !latest && (inline || code === templateCode(topic, part, 3))
  const withMatrices = cross || withSpeeches || code === templateCode(topic, part, 2)
  if (!['all', '1', '2', '3'].includes(part) ||
      (!withMatrices && code !== templateCode(topic, part, 1)) || text(meta[1][1]) !== topic.name) {
    throw new Problem(400, '文件模板与当前议题不符。请切换至模板所标注的议题。')
  }
  if (whole && part !== 'all') throw new Problem(400, '每组只收一份 Word 或 Excel 整套模板，请在同一个文件中填写三张画布。')
  if (whole && !latest) throw new Problem(400, '请从当前议题下载新版 Word 或 Excel 整套模板后填写。')
  const namedGroup = text(meta[2][1])
  if (namedGroup && groupIndex(namedGroup) !== group) throw new Problem(400, '文件中的研讨小组与当前小组不符。请核对后上传。')
  const built = canvases(topic)
  const selected = part === 'all' ? built : [built[Number(part) - 1]]
  if (tables && tables.length !== selected.reduce((n, canvas) => n + canvas.tables.length, 0) + (withMatrices ? (cross ? 2 : 4) : 0) + (withSpeeches ? 1 : 0)) {
    throw new Problem(400, 'Word 表格数量和模板不一致。请保留原有表格。')
  }
  const expectedSheets = ['填报信息', ...selected.map(canvas => canvas.tab), ...(withMatrices ? matrices.map(matrix => matrix.name) : []), ...(withSpeeches ? [speechTab] : [])]
  if (sheets && (sheets.size !== expectedSheets.length || expectedSheets.some(name => !sheets.has(name)))) {
    throw new Problem(400, 'Excel 工作表与模板不一致。请保留对应画布工作表及其名称。')
  }
  const result = []
  const linkedSpeeches = []
  for (const canvas of selected) {
    const values = {}
    const original = {}
    const layouts = {}
    const inlineSpeeches = []
    const sheet = sheets?.get(canvas.tab)
    const locate = (table, from) => sheet.findIndex((row, index) => index >= from &&
      table.columns.every(column => row.some(value => text(value) === column.label)))
    let headFrom = 2
    for (const [index, table] of canvas.tables.entries()) {
      let actual
      if (tables) {
        actual = tables.shift()
      } else {
        const at = locate(table, headFrom)
        if (at < 0) throw new Problem(400, canvas.tab + '找不到「' + table.columns[0].label + '」表头。请保留原有表头文字。')
        const next = canvas.tables[index + 1]
        const nextAt = next ? locate(next, at + 1) : sheet.length
        const nextLabel = next?.title && sheet.findIndex((row, i) =>
          i > at && i < nextAt && row.some(value => text(value) === next.title))
        const last = Number(nextLabel) > at ? nextLabel : nextAt
        actual = sheet.slice(at, last > at ? last : sheet.length).map(row => [...row])
        while (actual.length > 1 && !actual.at(-1).some(value => text(value))) actual.pop()
        headFrom = at + 1
      }
      const headings = (actual[0] || []).map(text)
      const offsets = table.columns.map(column => headings.indexOf(column.label))
      if (offsets.some((offset, i) => offset < 0 || headings.lastIndexOf(table.columns[i].label) !== offset)) {
        throw new Problem(400, canvas.tab + '缺少原有表头或出现同名表头。请核对模板后上传。')
      }
      const width = Math.max(headings.length, ...actual.map(row => row.length))
      const safe = new Set()
      const indexedCols = []
      for (let position = 0; position < width; position++) {
        const label = headings[position]
        if (!label) {
          if (actual.slice(1).some(row => text(row[position]))) throw new Problem(400, canvas.tab + '有新增列缺少表头，请填写列名。')
          continue
        }
        if (label.length > 60 || safe.has(label)) throw new Problem(400, canvas.tab + '的列名重复或超过 60 字。')
        safe.add(label)
        const common = offsets.indexOf(position)
        indexedCols.push({ position, key: common >= 0 ? String(common + 1) : 'x' + (position + 1), label })
      }
      if (indexedCols.length > 26 || actual.length > 121) throw new Problem(400, '每张表最多支持 120 行和 26 列。')
      const rows = []
      const fixedLabels = new Map(table.rows.filter(row => row[0].fixed).map(row => [row[0].initial, String(row[0].row + 1)]))
      const matchRows = actual.slice(1).map(row => fixedLabels.get(text(row[offsets[0]])))
      const used = new Set(matchRows.filter(Boolean))
      const unused = table.rows.map((_, i) => String(i + 1)).filter(key => !used.has(key))
      const claimed = new Set()
      for (let i = 0; i < Math.max(actual.length - 1, table.rows.length); i++) {
        const row = actual[i + 1] || []
        const fixed = matchRows[i]
        let key = fixed && !claimed.has(fixed) ? fixed : null
        if (!key && (!fixedLabels.size || unused.length && !actual[i + 1])) key = unused.shift()
        if (!key) key = 'x' + (i + 1)
        claimed.add(key)
        rows.push(key)
        for (const col of indexedCols) {
          const raw = rawText(row[col.position])
          const initial = defaultCell(table, key, col.key)
          const id = cellId(table, key, col.key)
          const fieldLabel = initial?.label || '第' + (i + 1) + '行 · ' + col.label
          const extracted = inline && !initial?.fixed ? splitInlineSpeeches(raw, canvas.tab, id, fieldLabel) : null
          const value = extracted?.value ?? raw
          if (extracted?.speeches.length) inlineSpeeches.push(...extracted.speeches)
          if (value.length > 2000) throw new Problem(400, canvas.tab + '的「' + col.label + '」中有单元格超过 2,000 字。')
          if (row[col.position] != null) original[id] = value
          if (value !== initial?.initial && (value.trim() || initial?.fixed && row[col.position] != null)) values[id] = value
        }
      }
      layouts[table.key] = { columns: indexedCols.map(({ position, ...col }) => col), rows }
    }
    if (Object.keys(values).length || inlineSpeeches.length) result.push({ canvas: canvas.tab, values, original, layouts })
    linkedSpeeches.push(...inlineSpeeches)
  }
  if (withMatrices) {
    for (const matrix of matrices) {
      const sheet = sheets?.get(matrix.name)
      const parsed = cross ? readCrossedMatrix(matrix, tables ? tables.shift() : sheet.slice(matrixDiagramStart - 1), Boolean(tables), latest) :
        tables ? matrixPart(matrix, tables.shift(), tables.shift(), 2) : matrixPart(matrix, sheet.slice(2, 5), sheet.slice(6, 10), 4)
      if (Object.keys(parsed.values).length) result.push(parsed)
    }
  }
  const speeches = withSpeeches ? readSpeeches(tables ? tables.shift() : sheets.get(speechTab).slice(3),
    part === 'all' ? '' : selected[0].tab) : []
  if (!result.length && !speeches.length) throw new Problem(400, '模板中没有填报内容。请至少填写画布、研讨矩阵或发言记录。')
  return { format, recorder: text(meta[3]?.[1]).slice(0, 100), parts: result, speeches: [...linkedSpeeches, ...speeches] }
}
