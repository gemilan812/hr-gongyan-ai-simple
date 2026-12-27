import { mkdir } from 'node:fs/promises'
import { spawnSync } from 'node:child_process'
import { fileURLToPath } from 'node:url'
import { canvases, groups, metadataLabels, sourceFileFor, templateCode, topics } from '../src/schema.ts'
import { inlineHint, isDiscussionCell, speakerLines } from '../src/inline-speeches.ts'
import { matrices, matrixDiagramWidths, wordMatrixDiagram, wordMatrixValue } from '../src/matrices.ts'

const folder = new URL('../templates/', import.meta.url)
await mkdir(folder, { recursive: true })

const jobs = topics.map(topic => ({
  topic,
  canvases: canvases(topic).map(canvas => ({
    ...canvas,
    tables: canvas.tables.map(table => ({
      ...table,
      rows: table.rows.map(row => row.map(cell => isDiscussionCell(table.key, cell.col, cell.fixed)
        ? { ...cell, initial: speakerLines, discussion: true } : cell)),
    })),
  })),
  matrices: matrices.map(matrix => ({
    ...matrix,
    diagram: wordMatrixDiagram(matrix).map(row => ({
      ...row,
      cells: row.cells.map(cell => ({ ...cell, value: cell.key ? wordMatrixValue(matrix, cell.key) : cell.marker || '' })),
    })),
  })),
  matrixDiagramWidths,
  inlineHint,
  metadataLabels,
  code: templateCode(topic, 'all'),
  groupText: topic.members.map(index => groups[index]).join('、'),
  excel: fileURLToPath(new URL(sourceFileFor(topic, 'all', 'xlsx'), folder)),
  file: fileURLToPath(new URL(sourceFileFor(topic, 'all', 'docx'), folder)),
}))

const word = spawnSync(process.env.TEMPLATE_PYTHON || 'python3', [fileURLToPath(new URL('./build-word-templates.py', import.meta.url))], {
  input: JSON.stringify(jobs), encoding: 'utf8', stdio: ['pipe', 'inherit', 'inherit'],
})
if (word.error || word.status !== 0) throw word.error || Error('Word 模板生成失败')
console.log('已生成并复核五个议题的 Word 整套模板')

if (!process.argv.includes('--word-only')) {
  const { buildExcel } = await import('./build-excel-templates.mjs')
  for (const job of jobs) await buildExcel(job)
}
