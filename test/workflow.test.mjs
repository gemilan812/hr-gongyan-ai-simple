import assert from 'node:assert/strict'
import { once } from 'node:events'
import { mkdtemp, readFile, rm } from 'node:fs/promises'
import { tmpdir } from 'node:os'
import { join } from 'node:path'
import { test } from 'node:test'
import { createRequire } from 'node:module'
import { parseTemplate } from '../import-templates.mjs'
import { makeServer } from '../server.mjs'
import { analyze } from '../ai.mjs'
import { reportSchema, topics } from '../src/schema.ts'

const require = createRequire(import.meta.url)
const JSZip = createRequire(require.resolve('pptxgenjs'))('jszip')
const get = file => readFile(new URL('../templates/' + file, import.meta.url))

async function fillWorkbook() {
  const zip = await JSZip.loadAsync(await get('gas-all.xlsx'))
  const first = 'xl/worksheets/sheet2.xml'
  const styles = 'xl/styles.xml'
  const originalStyle = await zip.file(styles).async('string')
  const styleCount = Number(originalStyle.match(/<x:cellXfs count="(\d+)"/)[1])
  zip.file(styles, originalStyle
    .replace(/<x:cellXfs count="\d+"/, '<x:cellXfs count="' + (styleCount + 1) + '"')
    .replace('</x:cellXfs>', '<x:xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" /></x:cellXfs>'))
  const data = (ref, value) => '<x:c r="' + ref + '" t="str"><x:v>' + value + '</x:v></x:c>'
  const xml = (await zip.file(first).async('string'))
    .replace(/<x:c r="B7"[^>]*>[\s\S]*?<\/x:c>/, data('B7', '做实存量和园区拓展'))
    .replace(/<x:c r="C15"[^>]*\/>/, '<x:c r="C15" s="' + styleCount + '" t="n"><x:v>0.95</x:v></x:c>')
    .replace(/(<x:row r="6"[^>]*>.*?)<\/x:row>/, '$1' + data('G6', '跟踪状态') + '</x:row>')
    .replace(/(<x:row r="7"[^>]*>.*?)<\/x:row>/, '$1' + data('G7', '准备核对台账') + '</x:row>')
    .replace(/(<x:row r="10"[^>]*>[\s\S]*?<\/x:row>)/, '$1<x:row r="11">' + data('A11', '补充观察') + data('B11', '关注园区项目节点') + '</x:row>')
  zip.file(first, xml)
  const second = 'xl/worksheets/sheet3.xml'
  zip.file(second, (await zip.file(second).async('string'))
    .replace(/<x:c r="A6"[^>]*>[\s\S]*?<\/x:c>/, data('A6', '跨部门统筹'))
    .replace(/<x:c r="B6"[^>]*>.*?<\/x:c>/, data('B6', '园区项目攻坚')))
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function fillWord() {
  const zip = await JSZip.loadAsync(await get('experience-3.docx'))
  const document = 'word/document.xml'
  const body = await zip.file(document).async('string')
  const tc = value => '<w:tc><w:p><w:r><w:t>' + value + '</w:t></w:r></w:p></w:tc>'
  let tableIndex = 0
  const patched = body.replace(/<w:tbl>.*?<\/w:tbl>/gs, table => {
    if (tableIndex++ !== 1) return table
    let index = 0
    return table.replace(/<w:tr>.*?<\/w:tr>/gs, row =>
      row.replace('</w:tr>', tc(index++ === 0 ? '进度备注' : '') + '</w:tr>'))
      .replace('</w:tbl>', '<w:tr>' + ['统一回访口径', '形成回访记录', '按年度核对', '已讨论'].map(tc).join('') + '</w:tr></w:tbl>')
  })
  zip.file(document, patched)
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function fillWholeWord() {
  const zip = await JSZip.loadAsync(await get('gas-all.docx'))
  const file = 'word/document.xml'
  const tc = value => '<w:tc><w:p><w:r><w:t>' + value + '</w:t></w:r></w:p></w:tc>'
  let tableIndex = -1
  const xml = (await zip.file(file).async('string')).replace(/<w:tbl>.*?<\/w:tbl>/gs, table => {
    tableIndex++
    if (tableIndex === 1) {
      let row = 0
      return table.replace(/<w:tr>.*?<\/w:tr>/gs, body => {
        const index = row++
        if (index === 1) body = body.replace(/<w:p>.*?<\/w:p>/gs, (paragraph, offset) =>
          paragraph.includes('发言人1') && offset > 0 ? '<w:p><w:r><w:t>做实存量和园区拓展</w:t></w:r></w:p>' : paragraph)
        return body.replace('</w:tr>', tc(index === 0 ? '跟踪状态' : index === 1 ? '准备核对台账' : '') + '</w:tr>')
      })
    }
    if (tableIndex === 3) return table.replace('必赢之仗一', '园区项目攻坚')
    return table
  })
  zip.file(file, xml)
  return zip.generateAsync({ type: 'nodebuffer' })
}

async function fillTools(format) {
  const zip = await JSZip.loadAsync(await get('gas-all.' + format))
  if (format === 'xlsx') {
    const write = async (number, cells) => {
      const name = 'xl/worksheets/sheet' + number + '.xml'
      let xml = await zip.file(name).async('string')
      for (const [ref, value] of Object.entries(cells)) {
        const cell = new RegExp('<x:c r="' + ref + '"[^>]*(?:\\s*/>|>.*?</x:c>)', 's')
        assert.match(xml, cell)
        xml = xml.replace(cell, '<x:c r="' + ref + '" t="str"><x:v xml:space="preserve">' + value + '</x:v></x:c>')
      }
      zip.file(name, xml)
    }
    await write(5, { C11: '实施成熟度\n（试点阶段）', B7: ' 试点覆盖 95%\n\n保留原行。 ' })
    await write(6, { B6: '纳入排期', D7: '原定 5 天完成' })
    await write(4, { B6: '（演练发言人甲）：我建议先把流程跑通。' })
  } else {
    const file = 'word/document.xml'
    let tableIndex = -1
    const replaceRow = (table, row, wanted) => {
      let index = -1
      return table.replace(/<w:tr>.*?<\/w:tr>/gs, body => {
        if (++index !== row) return body
        let col = -1
        return body.replace(/<w:tc>.*?<\/w:tc>/gs, cell => {
          const contents = wanted[++col]
          if (contents === undefined) return cell
          return cell.replace(/<w:p>.*?<\/w:p>/s, '<w:p><w:r><w:t xml:space="preserve">' + contents.split('\n').join('</w:t><w:br/><w:t xml:space="preserve">') + '</w:t></w:r></w:p>')
        })
      })
    }
    const xml = (await zip.file(file).async('string')).replace(/<w:tbl>.*?<\/w:tbl>/gs, table => {
      tableIndex++
      if (tableIndex === 5) return replaceRow(replaceRow(table, 7, { 2: '实施成熟度\n（试点阶段）' }), 3,
        { 1: ' 试点覆盖 95%\n\n保留原行。 ' })
      if (tableIndex === 6) return replaceRow(replaceRow(table, 2, { 1: '纳入排期' }), 3, { 2: '原定 5 天完成' })
      if (tableIndex === 4) return replaceRow(table, 1, { 1: '（演练发言人甲）：我建议先把流程跑通。' })
      return table
    })
    zip.file(file, xml)
  }
  return zip.generateAsync({ type: 'nodebuffer' })
}

const longSpeech = '跨部门核对统一口径，保留 95% 指标和原有分母。'.repeat(84)

async function fillInline(format, missingSpeaker = false) {
  const zip = await JSZip.loadAsync(await get('gas-all.' + format))
  const file = format === 'xlsx' ? 'xl/worksheets/sheet2.xml' : 'word/document.xml'
  const xml = await zip.file(file).async('string')
  const lines = missingSpeaker ? ['（发言人9）：姓名缺失的测试记录。'] : [
    '（演练姓名甲）：建议保留原目标 95%。', '(演练姓名乙) :先看台账。', '', '  需使用同一统计周期。',
    '（发言人3）：（发言内容）', ...Array.from({ length: 8 }, (_, i) => '（续录成员' + (i + 3) + '）：' + (i === 7 ? longSpeech : '继续核对。')),
    '小组结论：维持 95%。', '', '口径沿用原表。', '（发言人9）：（发言内容）',
  ]
  if (format === 'xlsx') {
    assert.match(xml, /（发言人9）：（发言内容）/)
    zip.file(file, xml.replace(/<x:c r="B7"[^>]*>[\s\S]*?<\/x:c>/,
      '<x:c r="B7" t="str"><x:v>' + lines.join('&#13;\n') + '</x:v></x:c>'))
  } else {
    let changed = false
    zip.file(file, xml.replace(/<w:tc>[\s\S]*?<\/w:tc>/g, cell => {
      if (changed || !cell.includes('（发言人1）：（发言内容）')) return cell
      assert.match(cell, /（发言人9）：（发言内容）/)
      changed = true
      const paragraph = list => '<w:p><w:r>' + list.map(line =>
        '<w:t xml:space="preserve">' + line + '</w:t>').join('<w:br/>') + '</w:r></w:p>'
      return cell.replace(/<w:p>[\s\S]*?<\/w:p>/, paragraph(lines.slice(0, 2)) + paragraph(lines.slice(2)))
    }))
  }
  return zip.generateAsync({ type: 'nodebuffer' })
}

test('nine-line templates accept additional speakers, CRLF, Word paragraphs, blank lines and long speech', async () => {
  for (const format of ['xlsx', 'docx']) {
    const parsed = await parseTemplate(await fillInline(format), 'inline.' + format, topics[0], 0)
    const conclusion = '小组结论：维持 95%。\n\n口径沿用原表。'
    assert.equal(parsed.parts[0].values['position-1-2'], conclusion)
    assert.equal(parsed.parts[0].original['position-1-2'], conclusion)
    assert.equal(parsed.speeches.length, 10)
    assert.ok(parsed.speeches.every(entry => entry.field === 'position-1-2'))
    assert.deepEqual(parsed.speeches.slice(0, 2).map(entry => [entry.speaker, entry.content]), [
      ['演练姓名甲', '建议保留原目标 95%。'],
      ['演练姓名乙', '先看台账。\n\n  需使用同一统计周期。'],
    ])
    assert.equal(parsed.speeches.at(-1).content, longSpeech)
    await assert.rejects(parseTemplate(await fillInline(format, true), 'inline.' + format, topics[0], 0), /未填写姓名/)
  }
})

test('editable matrix axes, titles and contents and speech are read from both file formats', async () => {
  for (const format of ['xlsx', 'docx']) {
    const parsed = await parseTemplate(await fillTools(format), 'tools.' + format, topics[0], 0)
    const strategy = parsed.parts.find(part => part.canvas === '战略取舍四象限')
    const priority = parsed.parts.find(part => part.canvas === '2×2决策矩阵')
    assert.equal(strategy.values['matrix-strategy-x'], '实施成熟度\n（试点阶段）')
    assert.equal(strategy.original['matrix-strategy-entry0'], ' 试点覆盖 95%\n\n保留原行。 ')
    assert.equal(priority.values['matrix-priority-title0'], '纳入排期')
    assert.equal(priority.values['matrix-priority-entry1'], '原定 5 天完成')
    assert.equal(parsed.speeches.length, 1)
    assert.equal(parsed.speeches[0].content, '我建议先把流程跑通。')
    assert.equal(parsed.speeches[0].field, 'work-1-2')
  }
})

test('all 40 templates validate their topic, format and canvas structure', async () => {
  for (const topic of topics) {
    for (const part of ['all', '1', '2', '3']) {
      for (const ext of ['xlsx', 'docx']) {
        const file = topic.id + '-' + part + '.' + ext
        await assert.rejects(parseTemplate(await get(file), file, topic, topic.members[0]), /没有填报内容/)
      }
    }
  }
})

test('Excel and Word preserve added rows and columns and enforce the selected topic', async () => {
  const excel = await fillWorkbook()
  const word = await fillWord()
  const x = await parseTemplate(excel, '城燃主业.xlsx', topics[0], 0)
  assert.equal(x.parts[0].values['position-1-2'], '做实存量和园区拓展')
  assert.equal(x.parts[0].values['metric-1-3'], '95%')
  assert.equal(x.parts[0].layouts.position.columns[2].label, '跟踪状态')
  assert.equal(x.parts[0].values['position-1-x7'], '准备核对台账')
  assert.equal(x.parts[0].values['position-x5-2'], '关注园区项目节点')
  assert.equal(x.parts[1].values['battle-1-2'], '园区项目攻坚')
  const w = await parseTemplate(word, '画布三.docx', topics[3], 6)
  assert.equal(w.parts[0].layouts.work.rows.length, 4)
  assert.equal(w.parts[0].layouts.work.columns[3].label, '进度备注')
  assert.equal(w.parts[0].values['work-x4-x4'], '已讨论')
  await assert.rejects(parseTemplate(excel, '城燃主业.xlsx', topics[1], 2), /当前议题不符/)
})

test('local storage, structural edits, AI suggestions and submitted PPTs', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'gongyan-workflow-'))
  const server = makeServer({
    directory: dir, key: 'test-key',
    request: async (_url, init) => {
      const messages = JSON.parse(init.body).messages
      const material = JSON.parse(messages[1].content)
      assert.ok(material.canvas.some(cell => cell.value === '已核对台账'))
      return Response.json({ choices: [{ finish_reason: 'stop', message: { content: JSON.stringify({
        summary: '保留存量与园区拓展两条路径',
        remarks: [{ text: '沿用本组的园区节点表述。', refs: ['position-x5-2'] }],
        changes: [
          { area: 'result', id: 'p0action', value: '跟踪园区节点', kind: '整理', refs: ['position-x5-2'], note: '画布补充观察' },
          { area: 'canvas', id: 'position-2-2', value: '优先关注园区', kind: '推断', refs: ['position-x5-2'] },
          { area: 'canvas', id: 'position-1-2', value: '夯实存量业务，拓展园区。', kind: '润色', refs: ['position-1-2'] },
          { area: 'result', id: 'y1', value: '100', kind: '推断', refs: ['不存在'] },
        ],
      }) } }] })
    },
  })
  t.after(async () => { server.close(); await rm(dir, { recursive: true, force: true }) })
  server.listen(0, '127.0.0.1')
  await once(server, 'listening')
  const base = 'http://127.0.0.1:' + server.address().port
  const request = (url, options) => fetch(base + url, options)
  const post = async (path, body) => {
    const response = await request('/api/group/0/' + path, { method: 'POST', body: JSON.stringify(body) })
    return { status: response.status, data: await response.json() }
  }
  const upload = async revision => request('/api/group/0/upload?file=gas.docx&revision=' + revision, {
    method: 'POST', body: await fillWholeWord(),
  })
  let response = await upload(0)
  assert.equal(response.status, 200)
  let group = await response.json()
  assert.equal(group.revision, 1)
  response = await upload(1)
  assert.equal(response.status, 409)
  assert.equal((await response.json()).replacement, true)
  const partial = await request('/api/group/6/upload?file=partial.docx&revision=0', {
    method: 'POST', body: await fillWord(),
  })
  assert.equal(partial.status, 400)
  assert.match((await partial.json()).error, /整套模板/)
  const excel = await request('/api/group/0/upload?file=gas.xlsx&revision=1', { method: 'POST', body: await fillWorkbook() })
  assert.equal(excel.status, 409)
  assert.equal((await excel.json()).replacement, true)
  for (const ext of ['xlsx', 'docx']) {
    const template = await request('/api/template/gas/all/' + ext)
    assert.equal(template.status, 200)
    assert.deepEqual(Buffer.from(await template.arrayBuffer()), await get('gas-all.' + ext))
  }
  const uploaded = await request('/api/group/1/upload?file=gas.xlsx&revision=0', { method: 'POST', body: await fillWorkbook() })
  assert.equal(uploaded.status, 200)
  const imported = await uploaded.json()
  assert.equal(imported.uploads.length, 1)
  assert.equal(imported.canvas['metric-1-3'], '95%')
  const next = structuredClone(group.layouts)
  next.position.columns[2].label = '检查结果'
  next.position.columns.push({ key: 'xnewcol', label: '复核人员' })
  next.position.rows.push('xnewrow')
  next.battle.rows = next.battle.rows.filter(id => id !== '3')
  const saved = await post('save', { revision: 1, layouts: next, canvas: { ...group.canvas,
    'position-1-x3': '已核对台账', 'position-xnewrow-xnewcol': '由小组核对' }, result: {} })
  assert.equal(saved.status, 200, saved.data.error)
  assert.equal(saved.data.inputs['画布一'].original['position-1-x3'], '准备核对台账')
  assert.equal(saved.data.layouts.position.columns[2].label, '检查结果')
  assert.equal(saved.data.canvas['position-xnewrow-xnewcol'], '由小组核对')
  const initial = await post('extract', { revision: saved.data.revision })
  assert.equal(initial.data.result.aim, '做实存量和园区拓展')
  assert.equal(initial.data.result.p0name, '园区项目攻坚')
  const analyzed = await post('analyze', { revision: initial.data.revision })
  assert.equal(analyzed.status, 200)
  assert.equal(analyzed.data.analysis.changes.length, 1)
  assert.equal(analyzed.data.result.p0action, undefined)
  group = (await post('save', { revision: analyzed.data.revision, canvas: analyzed.data.canvas,
    result: { ...analyzed.data.result, p0action: '跟踪园区节点' }, notes: '沿用小组记录，资料口径附备注。', highlights: { p0action: '跟踪园区进度' }, layouts: analyzed.data.layouts })).data
  assert.equal((await post('submit', { revision: group.revision, confirmed: true })).status, 400)
  const submitted = await post('submit', { revision: group.revision, confirmed: true, allowMissing: true })
  assert.equal(submitted.data.submission.values.p0action, '跟踪园区节点')
  const snapshot = JSON.parse(await readFile(join(dir, 'project.json'), 'utf8'))
  assert.equal(snapshot[0].layouts.position.columns.at(-1).label, '复核人员')
  assert.equal(snapshot[0].submission.values.aim, '做实存量和园区拓展')
  const uploadBytes = await fillTools('docx')
  const tools = await request('/api/group/0/upload?file=tools.docx&replace=1&revision=' + submitted.data.revision, {
    method: 'POST', body: uploadBytes,
  })
  assert.equal(tools.status, 200)
  const withTools = await tools.json()
  assert.equal(withTools.uploads.length, 1)
  assert.equal(withTools.uploads[0].file, 'tools.docx')
  assert.equal(withTools.canvas['position-1-2'], undefined)
  assert.equal(withTools.result.aim, submitted.data.result.aim)
  assert.equal(withTools.analysisStale, true)
  assert.equal((await request('/api/group/0/original/' + group.uploads[0].id)).status, 404)
  assert.equal(withTools.speeches[0].speaker, undefined)
  assert.equal(withTools.speeches[0].content, '我建议先把流程跑通。')
  const state = await (await request('/api/state')).json()
  assert.equal(state.groups[0].speeches[0].speaker, undefined)
  const reveal = await request('/api/group/0/speech/' + withTools.speeches[0].id)
  assert.deepEqual(await reveal.json(), { speaker: '演练发言人甲' })
  const source = await request('/api/group/0/original/' + withTools.uploads.at(-1).id)
  assert.deepEqual(Buffer.from(await source.arrayBuffer()), uploadBytes)
  const updated = await post('save', { revision: withTools.revision, layouts: withTools.layouts,
    canvas: { ...withTools.canvas, 'matrix-strategy-x': '资源可用性' }, result: withTools.result })
  assert.equal(updated.data.canvas['matrix-strategy-x'], '资源可用性')
  assert.match(updated.data.inputs['战略取舍四象限'].original['matrix-strategy-entry0'], /^ 试点覆盖 95%/)
  assert.equal(updated.data.inputs['战略取舍四象限'].original['matrix-strategy-x'], '实施成熟度\n（试点阶段）')
  const output = await request('/api/pptx?group=0')
  assert.equal(output.status, 200)
  const deck = await JSZip.loadAsync(await output.arrayBuffer())
  const slide = await deck.file('ppt/slides/slide1.xml').async('string')
  assert.match(slide, /做实存量和园区拓展/)
  assert.match(slide, /节点/)
  assert.doesNotMatch(slide, /FFE577/)
  const marked = await JSZip.loadAsync(await (await request('/api/pptx?group=0&changes=1')).arrayBuffer())
  assert.match(await marked.file('ppt/slides/slide1.xml').async('string'), /FFE577/)
  assert.doesNotMatch(slide, /待核实/)
  assert.match(await deck.file('ppt/notesSlides/notesSlide1.xml').async('string'), /沿用小组记录/)
  assert.equal(deck.file('ppt/slides/slide2.xml'), null)
  assert.equal(reportSchema(topics[0]).cards.length, 4)
})


test('library CRUD, default references, source links, and conservative polishing', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'gongyan-library-'))
  const requests = []
  const server = makeServer({
    directory: dir, key: 'synthetic',
    request: async (_url, init) => {
      const messages = JSON.parse(init.body).messages
      assert.match(messages[0].content, /主记录员当前版本为准/)
      const payload = JSON.parse(messages[1].content)
      requests.push(payload)
      const noteRef = payload.references.find(ref => ref.value.includes('92%'))
      const guide = payload.references.find(ref => ref.value.includes('复核口径说明'))
      const refs = ['position-1-2', ...(noteRef ? [noteRef.id] : [])]
      return Response.json({ choices: [{ finish_reason: 'stop', message: { content: JSON.stringify({
        summary: '聚焦回访复核和台账跟踪。参考口径为92%。',
        remarks: noteRef ? [{ text: '两份材料的回访率表述不同，保留小组模板。', refs, template: '回访率95%', reference: '回访率92%' }] : [],
        changes: [
          { area: 'canvas', id: 'position-1-2', value: '按小组记录核对回访率95%。', refs: [...refs, ...(guide ? [guide.id] : [])], kind: '润色' },
          { area: 'canvas', id: 'position-3-2', value: '复核回访记录。', refs: ['position-1-2'], kind: '补缺' },
          { area: 'result', id: 'aim', value: '回访率98%。', refs, kind: '整理' },
          { area: 'result', id: 'p0action', value: '全面重构流程', refs: noteRef ? [noteRef.id] : [], kind: '整理' },
        ],
      }) } }] })
    },
  })
  t.after(async () => { server.close(); await rm(dir, { recursive: true, force: true }) })
  server.listen(0, '127.0.0.1')
  await once(server, 'listening')
  const base = 'http://127.0.0.1:' + server.address().port
  const call = async (path, method = 'GET', input) => {
    const result = await fetch(base + path, { method, body: Buffer.isBuffer(input) ? input : input === undefined ? undefined : JSON.stringify(input) })
    assert.ok(result.ok, await result.clone().text())
    return result.headers.get('content-type')?.includes('application/json') ? result.json() : result.arrayBuffer()
  }
  const text = Buffer.from('2026年回访率92%。复核口径说明：须以原始台账为准。')
  const reference = await call('/api/library?file=' + encodeURIComponent('回访记录.txt'), 'POST', text)
  const word = await call('/api/library?file=canvas.docx', 'POST', await fillWord())
  const workbook = await call('/api/library?file=gas.xlsx', 'POST', await fillWorkbook())
  assert.ok(word.ready && workbook.ready)
  const hit = await call('/api/library?q=' + encodeURIComponent('复核口径说明'))
  assert.equal(hit[0].id, reference.id)
  assert.equal(hit[0].match.location, '第 1 行')
  const binary = await call('/api/library/' + reference.id + '/file')
  assert.deepEqual(Buffer.from(binary), text)
  const audited = await call('/api/library/' + reference.id, 'PATCH', {
    revision: reference.revision, title: '回访样本', note: '示例资料', topic: 'gas', manual: '口径由台账核实。',
  })
  assert.equal(audited.revision, 2)
  assert.equal((await call('/api/library/' + reference.id)).manualText, '口径由台账核实。')
  const next = await call('/api/group/0/save', 'POST', {
    revision: 0, canvas: { 'position-1-2': '2026年回访率95%，据小组回访记录，请再核对。' }, result: {},
  })
  // A polish must preserve all quantities, including the year, so the fake suggestion is discarded.
  const first = await call('/api/group/0/analyze', 'POST', { revision: next.revision })
  assert.equal(first.analysis.documents.length, 3)
  assert.equal(first.analysis.summary, undefined)
  assert.equal(first.analysis.remarks[0].reference, '回访率92%')
  assert.equal(first.analysis.remarks[0].template, '回访率95%')
  assert.equal(first.analysis.changes.length, 0)
  assert.equal(Object.values(first.analysis.sources).find(source => source.doc === reference.id).title, '回访样本')
  const second = await call('/api/group/0/analyze', 'POST', { revision: first.revision, documents: [], allowFill: true })
  assert.equal(requests[1].references.length, 0)
  assert.equal(second.analysis.remarks.length, 0)
  assert.deepEqual(second.analysis.changes, [])
  const replaced = await call('/api/library/' + reference.id + '/file?revision=2&file=new.txt', 'POST', Buffer.from('补充的原始记录'))
  assert.equal(replaced.revision, 3)
  assert.equal((await call('/api/library/' + reference.id)).manualText, '')
  await call('/api/library/' + reference.id + '?revision=3', 'DELETE')
  assert.equal((await call('/api/library')).length, 2)
})

test('polish may revise neighboring prose while leaving a data sentence verbatim', async () => {
  const group = { canvas: { 'position-1-2': '2026年回访率95%。继续进行跟踪原始台账。' }, result: {} }
  const analysis = await analyze({
    group, topic: topics[0], key: 'test', model: 'model', request: async () => Response.json({ choices: [
      { finish_reason: 'stop', message: { content: JSON.stringify({ summary: '', remarks: [], changes: [
        { area: 'canvas', id: 'position-1-2', value: '2026年回访率95%。继续跟踪原始台账。', refs: ['position-1-2'], kind: '润色' },
      ] }) } },
    ] }),
  })
  assert.equal(analysis.changes[0].before, group.canvas['position-1-2'])
  assert.equal(analysis.changes[0].kind, '润色')
})

test('polish discards changes to amounts, units, and their order', async () => {
  const id = 'position-1-2'
  const before = '计划 90% 和 95%，预计 2.16 亿方。'
  const changes = ['计划 95% 和 90%，预计 2.16 亿方。', '计划 90% 和 95%，预计 2.16 万方。', '计划 90% 和 95%。']
    .map(value => ({ area: 'canvas', id, value, refs: [id], kind: '润色' }))
  const analysis = await analyze({
    group: { canvas: { [id]: before }, result: {} }, topic: topics[0], key: 'test', model: 'model',
    request: async () => Response.json({ choices: [{ finish_reason: 'stop', message: { content: JSON.stringify({ remarks: [], changes }) } }] }),
  })
  assert.deepEqual(analysis.changes, [])
})

test('annual targets follow metric keys, including added rows, reordered and missing figures', async () => {
  const { annualRows, metricNames } = await import('../src/annual-targets.ts')
  const { extractReport } = await import('../ai.mjs')
  const canvas = {
    'metric-1-1': '重点客户（户／年）', 'metric-1-3': '10 户／年', 'metric-1-4': '12 户／年',
    'metric-2-1': '工商业气量（亿方）', 'metric-2-4': '1.87 亿方',
    'metric-x5-1': '按约通气率（按书面承诺）', 'metric-x5-3': '90%', 'metric-x5-4': '92%',
  }
  const layouts = {metric:{rows:['1','2','x5']}}
  const result = extractReport(topics[0],canvas,layouts)
  result.y2 = result.y2.split('\n').reverse().join('\n')
  const names = metricNames(canvas,layouts).map(m=>m.label)
  const rows = annualRows(reportSchema(topics[0]).years,result,names)
  assert.deepEqual(rows.map(r=>r.label),names)
  assert.deepEqual(rows.map(r=>r.cells.map(cell=>cell.text)), [
    ['10 户／年','12 户／年','',''],['','1.87 亿方','',''],['90%','92%','',''],
  ])
})

test('AI fills only empty strategic supports with cited local sentences and saves anonymous evidence', async t => {
  const dir = await mkdtemp(join(tmpdir(), 'gongyan-supports-'))
  const server = makeServer({ directory:dir, key:'test', request: async (_,init) => {
    const input = JSON.parse(JSON.parse(init.body).messages[1].content)
    assert.doesNotMatch(JSON.stringify(input),/演练发言人甲/)
    assert.equal(input.speeches[0].value,'我建议先把流程跑通。')
    assert.ok(input.supportFields.every(f=>f.id !== 's1'))
    return Response.json({ choices: [{finish_reason:'stop', message:{ content:JSON.stringify({
      changes:[], remarks:[], supports:[
        {id:'s0',ref:'position-1-2',quote:'市场与工程部门每周复盘。'},
        {id:'s1',ref:'position-1-2',quote:'市场与工程部门每周复盘。'},
        {id:'s2',ref:'S-1', quote:'我建议先把流程跑通。'},
        {id:'s3',ref:'position-1-2',quote:'安排 100 万元。'},
        {id:'s4',ref:'R1-1',quote:'新建业务平台。'},
      ]})} }] })
  }})
  t.after(async () => { server.close(); await rm(dir,{recursive:true,force:true}) })
  server.listen(0,'127.0.0.1')
  await once(server,'listening')
  const base = 'http://127.0.0.1:' + server.address().port
  const post = async (url, body) => (await fetch(base+'/api/group/0/'+url,{method:'POST',body})).json()
  const g = await post('upload?file=gas.xlsx&revision=0',await fillTools('xlsx'))
  const saved = await post('save', JSON.stringify({revision:g.revision,canvas:{...g.canvas,'position-1-2':'市场与工程部门每周复盘。'},result:{s1:'已人工确认。',y1:'回访率 95%'}}))
  const next = await post('analyze',JSON.stringify({revision:saved.revision}))
  assert.deepEqual(next.result,{s1:'已人工确认。',y1:'回访率 95%',s0:'市场与工程部门每周复盘。',s2:'我建议先把流程跑通。'})
  assert.deepEqual(next.highlights,{s0:'',s2:''})
  assert.equal(next.analysis.sources['S-1'].text,'我建议先把流程跑通。')
  assert.doesNotMatch(JSON.stringify(next),/演练发言人甲/)
  assert.deepEqual(JSON.parse(await readFile(join(dir,'project.json'),'utf8'))[0].result,next.result)
})

test('five explicit support headings can be extracted from three speeches without touching other reports', async () => {
  const group = { canvas: {'work-1-2':'保持原记录。'}, result:{}, speeches:[
    {content:'组织保障由各部门协同。人才保障由专员跟进。'},
    {content:'机制保障是记录调整原因。资源保障使用现有系统。'},
    {content:'数字化保障每月导出回访记录。'},
  ]}
  for (const topic of topics) {
    const response=await analyze({ group,topic,key:'test',model:'model',request:async()=>Response.json({
      choices:[{finish_reason:'stop',message:{content:'{"changes":[],"remarks":[],"supports":[]}'}}],
    })})
    assert.deepEqual(response.supports.map(x=>x.value),topic.kind==='business' ?
      ['由各部门协同。','由专员跟进。','记录调整原因。','使用现有系统。','每月导出回访记录。'] : [])
  }
})

test('separate starts record initialization and preserve saves and snapshots without logging credentials', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'gongyan-runs-'))
  const open = async () => {
    const server = makeServer({ directory, key: 'credential-placeholder-for-test' })
    server.listen(0, '127.0.0.1')
    await once(server, 'listening')
    return { server, base: 'http://127.0.0.1:' + server.address().port }
  }
  const running = []
  t.after(async () => {
    for (const server of running) {
      if (server.listening) await new Promise(resolve => server.close(resolve))
    }
    await rm(directory, { recursive: true, force: true })
  })
  const first = await open()
  running.push(first.server)
  const get = async (base, path = '/api/runs') => (await fetch(base + path)).json()
  const initial = await get(first.base)
  assert.deepEqual(initial.events.map(entry => entry.event), ['start', 'initialize', 'ready'])
  assert.equal(initial.events[1].existing, false)
  assert.equal(JSON.parse(await readFile(join(directory, 'project.json'), 'utf8')).length, 8)
  const save = await fetch(first.base + '/api/group/0/save', {
    method: 'POST',
    body: JSON.stringify({ revision: 0, canvas: {}, result: { aim: '本次人工编辑' } }),
  })
  assert.equal(save.status, 200)
  const snapResponse = await fetch(first.base + '/api/runs/snapshot', { method: 'POST' })
  assert.equal(snapResponse.status, 201)
  const snap = await snapResponse.json()
  assert.equal(snap.recorded, true)
  const checkpoint = await readFile(join(directory, 'runs', initial.current, snap.file), 'utf8')
  assert.equal(JSON.parse(checkpoint).groups[0].result.aim, '本次人工编辑')
  assert.doesNotMatch(checkpoint, /credential-placeholder-for-test/)
  await new Promise(resolve => first.server.close(resolve))

  const second = await open()
  running.push(second.server)
  const restarted = await get(second.base)
  assert.notEqual(restarted.current, initial.current)
  assert.equal(restarted.events[1].existing, true)
  assert.equal((await get(second.base, '/api/state')).groups[0].result.aim, '本次人工编辑')
  const history = await get(second.base, '/api/runs?run=' + initial.current)
  assert.deepEqual(history.events.map(entry => entry.event), ['start', 'initialize', 'ready', 'save', 'snapshot', 'stop'])
  assert.equal(history.events[3].revision, 1)
  assert.doesNotMatch(JSON.stringify(history), /credential-placeholder-for-test|本次人工编辑/)
  assert.equal((await fetch(second.base + '/api/runs?run=../project.json')).status, 404)
})

test('initialize and restore separate workspaces with recent history, original files and library', async t => {
  const directory = await mkdtemp(join(tmpdir(), 'gongyan-project-records-'))
  const servers = []
  const open = async () => {
    const server = makeServer({ directory })
    servers.push(server)
    server.listen(0, '127.0.0.1')
    await once(server, 'listening')
    return { server, base: 'http://127.0.0.1:' + server.address().port }
  }
  t.after(async () => {
    for (const server of servers) if (server.listening) await new Promise(resolve => server.close(resolve))
    await rm(directory, { recursive: true, force: true })
  })
  let { server, base } = await open()
  const get = async path => (await fetch(base + path)).json()
  const post = (path, token, body) => fetch(base + path, { method: 'POST', headers: { 'X-Workspace-Token': token }, body })
  const state = await get('/api/state')
  const initialToken = state.workspaceToken
  const bytes = await fillWholeWord()
  const upload = await post('/api/group/0/upload?revision=0&file=gas.docx', initialToken, bytes)
  assert.equal(upload.status, 200)
  const original = (await upload.json()).uploads[0].id
  const doc = await post('/api/library?file=proof.txt', initialToken, '本组参考资料')
  assert.equal(doc.status, 201)
  const reference = (await doc.json()).id

  const created = await post('/api/workspaces/initialize', initialToken, JSON.stringify({ name: '第二场研讨' }))
  assert.equal(created.status, 201)
  const clean = await created.json()
  assert.equal(clean.workspace.name, '第二场研讨')
  assert.match(clean.workspace.path, /^data\/runs\/projects\//)
  assert.equal(clean.groups[0].uploads.length, 0)
  assert.equal(clean.library.length, 0)
  assert.equal((await fetch(base + '/api/group/0/original/' + original)).status, 404)
  const oldTab = await post('/api/group/0/save', initialToken, JSON.stringify({ revision: 0, canvas: {}, result: { aim: '不能串档' } }))
  assert.equal(oldTab.status, 409)
  const newTab = await post('/api/group/0/save', clean.workspaceToken, JSON.stringify({ revision: 0, canvas: {}, result: { aim: '新一场内容' } }))
  assert.equal(newTab.status, 200)

  const invalid = await post('/api/workspaces/restore', clean.workspaceToken, JSON.stringify({ id: '../' }))
  assert.equal(invalid.status, 404)
  const restored = await post('/api/workspaces/restore', clean.workspaceToken, JSON.stringify({ id: state.workspace.id }))
  assert.equal(restored.status, 200)
  const reopened = await restored.json()
  assert.equal(reopened.groups[0].uploads[0].id, original)
  assert.equal(reopened.library[0].id, reference)
  assert.deepEqual(Buffer.from(await (await fetch(base + '/api/group/0/original/' + original)).arrayBuffer()), bytes)
  assert.equal(await (await fetch(base + '/api/library/' + reference + '/file')).text(), '本组参考资料')
  assert.deepEqual((await get('/api/workspaces')).recent, [state.workspace.id, clean.workspace.id])
  assert.equal((await post('/api/group/0/save', initialToken, JSON.stringify({ revision: 1, canvas: {}, result: {} }))).status, 409)

  const again = await (await post('/api/workspaces/restore', reopened.workspaceToken, JSON.stringify({ id: clean.workspace.id }))).json()
  assert.equal(again.groups[0].result.aim, '新一场内容')
  await new Promise(resolve => server.close(resolve))
  ;({ server, base } = await open())
  assert.equal((await get('/api/state')).workspace.id, clean.workspace.id)
  assert.deepEqual((await get('/api/workspaces')).recent, [clean.workspace.id, state.workspace.id])
})
