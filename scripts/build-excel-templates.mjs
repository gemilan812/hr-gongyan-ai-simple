import { createRequire } from 'node:module'
import { writeFile } from 'node:fs/promises'
import { join } from 'node:path'
import { pathToFileURL } from 'node:url'
import { matrixDiagramStart } from '../src/matrices.ts'

// Only template authoring requires the workbook runtime. Downloads use static files.
const runtime = createRequire(import.meta.url).resolve('@oai/artifact-tool', {
  paths: [import.meta.dirname, process.execPath],
})
const { Workbook, FileBlob, SpreadsheetFile } = await import(pathToFileURL(runtime).href)
const navy = '#061F58', blue = '#0B559F', ink = '#1D385A'
const band = { fill: navy, color: '#FFFFFF', bold: true, size: 16 }
const hint = { fill: '#F1F6FB' }
const header = { fill: blue, bold: true, color: '#FFFFFF', align: 'center', grid: true }
const section = { fill: '#E5EFF9', bold: true, color: navy, size: 12 }
const rule = { style: 'thin', color: '#527AA5' }

function page(book, name, widths) {
  const sheet = book.worksheets.add(name)
  sheet.showGridLines = false
  widths.forEach((width, i) => { sheet.getRangeByIndexes(0, i, 1, 1).format.columnWidthPx = width })
  function cell(row, col, width, text, opts = {}, height = 1) {
    const range = sheet.getRangeByIndexes(row - 1, col, height, width)
    if (width > 1 || height > 1) range.merge()
    if (text) sheet.getRangeByIndexes(row - 1, col, 1, 1).values = [[text]]
    range.format = {
      fill: opts.fill || '#FFFFFF',
      font: { name: 'Microsoft YaHei', size: opts.size || 11, bold: !!opts.bold, color: opts.color || ink },
      horizontalAlignment: opts.align || 'left', verticalAlignment: opts.vertical || 'center', wrapText: true,
      ...(opts.grid ? { borders: { preset: 'all', style: 'thin', color: '#B9CFE3' } } : {}),
      ...(opts.edges ? { borders: opts.edges } : {}),
    }
    range.setNumberFormat('@')
  }
  const size = (row, pt) => { sheet.getRangeByIndexes(row - 1, 0, 1, 1).format.rowHeight = pt }
  const line = (row, pt, value, style) => { cell(row, 0, widths.length, value, style); size(row, pt) }
  return { cell, size, line, sheet }
}

function cover(book, job) {
  const { cell, size, line } = page(book, '填报信息', [195, 730])
  line(1, 42, job.topic.name + '研讨画布填报模板', band)
  line(2, 32, '适用小组  ' + job.groupText + '。每组只提交一份文件。', hint)
  job.metadataLabels.forEach((label, i) => {
    size(i + 3, 38)
    cell(i + 3, 0, 1, label, header)
    cell(i + 3, 1, 1, [job.code, job.topic.name, job.group || '', job.recorder || ''][i], { fill: i < 2 ? '#E5EFF9' : '#FFFFFF', grid: true })
  })
  line(8, 32, '填报说明', section)
  line(9, 42, '双击单元格编辑。' + job.inlineHint, hint)
  line(10, 36, '画布表格可增行增列，请填写新增列名，保留原有表头。请保留工作表名称和矩阵结构。', hint)
  line(11, 36, '矩阵内容填在各色块的留白处。长段落可在编辑栏中查看和修改，必要时拖动行号下缘加高。', hint)
}

function canvasPage(book, job, canvas) {
  const widest = canvas.tables.at(-1)
  const widths = widest.columns.map(({ width }, col) => Math.max(width * 12, widest.rows[0][col].discussion ? 330 : 150))
  const { cell, size, line, sheet } = page(book, canvas.tab, widths)
  sheet.freezePanes.freezeRows(canvas.tables.length === 1 ? canvas.tables[0].excelHeader : 1)
  line(1, 38, job.topic.name + '   ' + canvas.tab + '   ' + canvas.title, band)
  line(2, 34, canvas.hint, hint)
  if (canvas.lead) line(3, 27, canvas.lead, section)
  if (canvas.questions) line(4, 62, canvas.questions.map((q, i) => (i + 1) + '. ' + q).join('\n'), hint)
  else if (!canvas.lead) line(3, 30, job.inlineHint, hint)
  for (const table of canvas.tables) {
    const head = table.excelHeader
    if (table.title) line(head - 1, 30, table.title, section)
    const span = i => i === table.columns.length - 1 ? widths.length - i : 1
    size(head, 34)
    table.columns.forEach(({ label }, col) => cell(head, col, span(col), label, label === '2030年' ? { ...header, fill: navy } : header))
    table.rows.forEach((row, r) => {
      size(head + r + 1, row.some(field => field.discussion) ? 295 : 55)
      row.forEach((field, col) => {
        const label = field.fixed || /^(指标|必赢之仗|问题)/.test(field.initial)
        cell(head + r + 1, col, span(col), field.initial, {
          grid: true, bold: !!label, vertical: label ? 'center' : 'top',
          fill: field.initial === '主短板' ? '#FFE4A7' : label ? '#E5EFF9' : r % 2 ? '#F3F8FC' : '#FFFFFF',
        })
      })
    })
  }
}

function matrixPage(book, job, matrix) {
  const { line, size, cell } = page(book, matrix.name, [...job.matrixDiagramWidths, 320])
  line(1, 39, matrix.heading || matrix.name, band)
  line(2, 32, matrix.hint, hint)
  const priority = matrix.id === 'priority'
  if (priority) line(3, 32, matrix.guidance[0].title + '  ' + matrix.guidance[0].text, hint)
  matrix.diagram.forEach(({ cells, height }, r) => {
    const row = matrixDiagramStart + r
    const has = type => cells.some(d => d.key?.startsWith(type))
    size(row, has('entry') ? 145 : has('example') ? 43 : has('title') ? 35 : Math.max(height, height < 10 ? 10 : 27))
    let col = 0
    for (const d of cells) {
      const title = d.key?.startsWith('title')
      const axis = d.key === 'x' || d.key === 'y'
      const edges = {}
      if (d.east) edges.right = rule
      if (d.south) edges.bottom = rule
      if (!(priority && r === 5 && col === 6)) {
        cell(row, col, d.span, d.value, {
          fill: d.quadrant == null ? '#FFFFFF' : '#' + matrix.colors[d.quadrant],
          align: title ? 'center' : d.align, bold: title || axis, size: title ? 14 : d.marker ? 10 : 11,
          color: d.marker ? rule.color : ink, vertical: d.atBottom ? 'bottom' : d.key?.startsWith('entry') ? 'top' : 'center', edges,
        }, d.marker === '►' ? 2 : 1)
      }
      col += d.span
    }
  })
  const boxes = priority ? [[3, 7, matrix.guidance[1]]] : matrix.guidance.map((g, i) => [1 + 2*i, 2 + 2*i, g])
  for (const [start, end, card] of boxes) {
    cell(matrixDiagramStart + start, 7, 1, card.title + '\n' + card.text, {
      fill: end === 6 ? '#F3EADA' : '#FAF7F1', color: '#735424', edges: { left: { style: 'medium', color: '#A9803B' } },
    }, end - start + 1)
  }
}

export async function buildExcel(job) {
  const book = Workbook.create()
  cover(book, job)
  for (const canvas of job.canvases) canvasPage(book, job, canvas)
  for (const matrix of job.matrices) matrixPage(book, job, matrix)
  book.recalculate()
  await (await SpreadsheetFile.exportXlsx(book)).save(job.excel)
  const check = await SpreadsheetFile.importXlsx(await FileBlob.load(job.excel))
  const issues = await check.inspect({ kind: 'match', searchTerm: '#REF!|#DIV/0!|#VALUE!|#NAME\\?|#N/A|#NUM!|#NULL!|#SPILL!|#CALC!', options: { useRegex: true, maxResults: 100 } })
  if (issues.ndjson.match(/#REF!|#DIV\/0!|#VALUE!|#NAME\?|#N\/A|#NUM!|#NULL!|#SPILL!|#CALC!/)) throw Error(issues.ndjson)
  if (check.worksheets.getItem('填报信息').getRange('B3').values[0][0] !== job.code) throw Error(job.excel)
  if (process.env.EXCEL_PREVIEW_DIR) {
    const ranges = ['A1:B10', ...job.canvases.map(c => {
      const t = c.tables.at(-1)
      return 'A1:' + String.fromCharCode(64 + t.columns.length) + (t.excelHeader + t.rows.length)
    }), 'A1:H11', 'A1:H13']
    for (const [i, range] of ranges.entries()) {
      const sheetName = check.worksheets.getItemAt(i).name
      const image = await check.render({ sheetName, range, scale: i >= 4 ? .8 : .55, format: 'png' })
      await writeFile(join(process.env.EXCEL_PREVIEW_DIR, job.topic.id + '-' + i + '.png'), new Uint8Array(await image.arrayBuffer()))
    }
  }
  console.log('已生成并检查', job.excel)
}
