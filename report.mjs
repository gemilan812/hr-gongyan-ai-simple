import PowerPoint from 'pptxgenjs'
import { reportSchema, groups } from './src/schema.ts'
import { revisedParts } from './src/revision.mjs'
import { fileURLToPath } from 'node:url'
import { annualRows, reportText } from './src/annual-targets.ts'

const W = 13.333
const H = 7.5
const fontFace = 'Microsoft YaHei'
const colors = { paper: 'FFFFFF', ink: '162744', blue: '0B559F', navy: '061F58', light: 'E5EFF9', pale: 'F3F8FC', warm: 'FFF3D5', muted: '47618A', white: 'FFFFFF', border: 'A8C7E7' }
const absent = '—'

export async function makePresentation(items) {
  const pptx = new PowerPoint()
  pptx.layout = 'LAYOUT_WIDE'
  pptx.author = '共研 AI'
  pptx.title = items.length === 1 ? items[0].topic.name + '研讨成果' : '华润燃气无锡区域“十五五”战略行动学习研讨成果'
  for (const { topic, group, values, notes, highlights = {}, metrics = [] } of items) {
    const slide = pptx.addSlide()
    slide.background = { color: colors.paper }
    const text = (value, x, y, w, h, opt = {}) => slide.addText(value, {
      x, y, w, h, fontFace, lang: 'zh-CN', fontSize: 12, margin: 0, color: colors.ink, valign: 'mid',
      fit: 'shrink', breakLine: false, ...opt,
    })
    const panel = (x, y, w, h, fill = colors.white, line = colors.border) => slide.addShape(pptx.ShapeType.rect, {
      x, y, w, h, fill: { color: fill }, line: { color: line, width: 0.75 },
    })
    function value({ id }) {
      const current = reportText(values[id]?.trim() || '')
      if (!current) return absent
      if (!Object.hasOwn(highlights, id)) return current
      return revisedParts(reportText(highlights[id]), current).map(part => ({
        text: part.value, options: part.changed ? { highlight: 'FFE577', color: colors.ink } : {},
      }))
    }
    const schema = reportSchema(topic)
    const x = .52
    const width = W - x * 2
    const business = topic.kind === 'business'
    if (business) {
      text(topic.name, x, .16, 1.89, .46, { fontSize: 29, bold: true, color: '26384C' })
      text(topic.result, x + 1.94, .22, 5.6, .39, { fontSize: 21, bold: true, color: 'C57C09' })
      text(groups[group], W - 4.72, .25, 1.25, .3, { align: 'right', bold: true, fontSize: 14, color: colors.blue })
      slide.addImage({ path: fileURLToPath(new URL('./public/workshop.png', import.meta.url)), x: W-3.82, y: -.32, w: 4.14, h: 1.56 })
      // Keep the vision inside the navy band even if the title wraps.
      slide.addShape(pptx.ShapeType.triangle, { x, y: .63, w: width, h: .62, fill: { color: colors.navy }, line: { transparency: 100 } })
      panel(x, 1.245, width, .37, colors.navy, colors.navy)
      text(schema.aim.label, x + width * .26, .965, width * .48, .27, { fontSize: 14, bold: true, color: colors.white, align: 'center' })
      text(value(schema.aim), x + .28, 1.235, width - .56, .31, { fontSize: 13, color: colors.white, align: 'center' })
    } else {
      text(topic.name + '  ' + topic.result, x, .33, width - 2.1, .51, { fontSize: 27, bold: true })
      text(groups[group], W - 2, .44, 1.45, .23, { align: 'right', bold: true, color: colors.muted })
      panel(x, 1.07, width, .81, colors.navy, colors.navy)
      text(schema.aim.label, x + width * .2, 1.16, width * .6, .19, { fontSize: 13, color: colors.white, bold: true, align: 'center' })
      text(value(schema.aim), x + width * .19, 1.39, width * .62, .25, { fontSize: 12, color: colors.white, align: 'center' })
    }
    function row(fields, y, height, headerColor, fill = colors.white) {
      const gap = 0
      const w = (width - gap * (fields.length - 1)) / fields.length
      fields.forEach((field, i) => {
        const bx = x + (w + gap) * i
        panel(bx, y, w, height, fill)
        panel(bx, y, w, .29, headerColor, colors.border)
        text(field.label, bx + .12, y + .045, w - .24, .21, { fontSize: 11, color: colors.white, bold: true, align: 'center' })
        text(value(field), bx + .12, y + .36, w - .24, height - .43, { fontSize: 11, valign: 'top' })
      })
    }
    if (business) {
      const targets = annualRows(schema.years, values, metrics, highlights)
      const tableWidth = width - .32
      const col = tableWidth * .1725
      const size = Math.min(11, Math.max(5, Math.floor(48 / targets.length)))
      const rows = [['核心指标', ...schema.years.map(f => f.label)].map((title, i) => ({
        text: title, options: { bold: true, fill: i === 4 ? '083F83' : colors.blue, color: colors.white,
          align: i ? 'center' : 'left', fontSize: 12 },
      }))]
      targets.forEach(({ label, cells }, i) => {
        const fill = i % 2 ? 'F1F6FB' : colors.white
        rows.push([{ text: label || absent, options: { align: 'left', color: '334F6F', fill } },
          ...cells.map(({ text, before }, j) => ({
            text: !text ? absent : before === undefined ? text : revisedParts(before, text)
              .map(part => ({ text: part.value, options: part.changed ? { highlight: 'FFE577' } : {} })),
            options: { align: 'center', bold: j === 3, color: j === 3 ? colors.blue : colors.ink,
              fill: j === 3 ? 'E4F0FC' : fill },
          }))])
      })
      slide.addTable(rows, {
        objectName: '2027–2030 年度目标', x: x + .16, y: 1.66, w: tableWidth, autoPage: false,
        colW: [tableWidth * .31, ...schema.years.map(() => col)],
        rowH: [.29, ...targets.map(() => 1.05 / targets.length)],
        margin: [0, .12, 0, .12], fontFace, fontSize: size, color: colors.ink,
        align: 'center', valign: 'middle', border: { type: 'solid', pt: .55, color: 'D3E2F1' },
      })
    }
    const y = business ? 3.12 : 2.02
    const h = business ? 2.84 : 3.61
    const gap = .14
    const inset = business ? .16 : 0
    const w = (width - 2 * inset - gap * (schema.cards.length - 1)) / schema.cards.length
    schema.cards.forEach((card, i) => {
      const bx = x + inset + (w + gap) * i
      panel(bx, y, w, h)
      const top = business ? .56 : .36
      panel(bx, y, w, top, colors.blue, colors.blue)
      const name = card.titleField && values[card.titleField.id]?.trim()
      const contents = name ? value(card.titleField) : ''
      const header = Array.isArray(contents) ? [{ text: card.title + '  ' }, ...contents] : card.title + (contents ? '  ' + contents : '')
      if (business && contents) {
        text(card.title, bx + .08, y + .045, w - .16, .18, { fontSize: 10, color: 'D6EBFF', align: 'center' })
        text(contents, bx + .08, y + .23, w - .16, .27, { fontSize: 13.5, bold: true, color: colors.white, align: 'center' })
      } else text(header, bx + .12, y + .052, w - .24, top - .1, { fontSize: 13, bold: true, color: colors.white, align: 'center' })
      const each = (h - top) / card.fields.length
      card.fields.forEach((field, index) => {
        const start = y + top + index * each
        const fill = topic.kind === 'safety' && i === 0 ? colors.warm : business ? [colors.pale, colors.white, colors.light][index] : index % 2 ? colors.pale : colors.white
        panel(bx, start, w, each, fill)
        text(field.label, bx + .12, start + .055, w - .24, .2, { fontSize: 10, bold: true, color: business ? colors.blue : colors.muted })
        text(value(field), bx + .12, start + .28, w - .24, each - .3, { fontSize: 11, valign: 'top' })
      })
    })
    row(schema.footer, business ? 6.07 : 5.78, business ? 1.08 : 1.16, business ? colors.navy : colors.blue, business ? 'F2F7FC' : colors.white)
    if (notes) slide.addNotes(notes)
    panel(0, H - .055, W, .055, colors.blue, colors.blue)
  }
  return pptx.write({ outputType: 'nodebuffer', compression: true })
}
