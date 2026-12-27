import { createRoot } from 'react-dom/client'
import { useEffect, useRef, useState } from 'react'
import { ArrowDownToLine, ArrowLeft, ArrowRight, BookOpen, Check, ClipboardList, FileText, FolderOpen, LayoutGrid, ListChecks, LoaderCircle, Plus, Presentation, Save, Search, Sparkles, Table2, Trash2, UploadCloud, X } from 'lucide-react'
import {
  canvases, canvasCells, cellId, cellText, coreReady, defaultCell, defaultLayout, groups, hasValues, missing,
  reportFields, reportSchema, speechTab, topicFor, topics,
  type Change, type Group, type Speech, type Layouts, type Table, type TableLayout, type Topic, type Values,
} from './schema.ts'
import { date, json, request, RequestError, setWorkspaceToken, workspaceLink } from './api.ts'
import { AutoTextarea, Dialog, Highlight, StatusNotice, type Notice } from './ui.tsx'
import { RunRecords } from './RunRecords.tsx'
import { WorkspaceRecords, type Workspace } from './WorkspaceRecords.tsx'
import { Library, referenceURL, type LibraryDoc } from './Library.tsx'
import { isDiscussionCell } from './inline-speeches.ts'
import { matrices, matrixFields } from './matrices.ts'
import { annualRows, metricNames, reportText } from './annual-targets.ts'
import { MatrixEditor, SpeechDetail, SpeechList, SpeechRecords } from './WorkshopTools.tsx'
import './style.css'

type State = { groups: Group[]; configured: boolean; model: string; library: LibraryDoc[]; workspace: Workspace; workspaceToken: string }
type Destination = number | 'summary' | 'library'
type Stage = 'materials' | 'analysis' | 'review'
const stages = [
  { id: 'materials', icon: FolderOpen, label: '材料导入' },
  { id: 'analysis', icon: Sparkles, label: 'AI 分析与编辑' },
  { id: 'review', icon: ListChecks, label: '成果审核' },
] as const
const reportStatus = (item: Group) => item.changedSinceSubmit ? '有更新待审核' : item.submission ? '已提交' :
  hasValues(item.result) ? '成果草稿' : (hasValues(item.canvas) || item.speeches?.length) ? '已收材料' : '待收集'
const statusClass = (item: Group) => item.changedSinceSubmit ? 'pending' : item.submission ? 'confirmed' : hasValues(item.canvas) || hasValues(item.result) || item.speeches?.length ? 'received' : ''
const templateLink = (topic: Topic, format: 'docx' | 'xlsx') => '/api/template/' + topic.id + '/all/' + format

function Sidebar({ state, active, select, locked }: { state: State; active: Destination; select: (g: Destination) => void; locked: boolean }) {
  const submitted = state.groups.filter(group => group.submission).length
  return <aside className="sidebar">
    <div className="brand">
      <div className="brand-icon"><LayoutGrid size={21}/></div>
      <div><strong>共研 AI</strong><small>主记录员工作台</small></div>
    </div>
    <nav aria-label="研讨议题" className="sidebar-nav">
      <h2>研讨议题</h2>
      {topics.map(topic => {
        const current = typeof active === 'number' && topic.members.includes(active)
        const ready = topic.members.filter(group => state.groups[group].submission).length
        return <button key={topic.id} className={'nav-item' + (current ? ' active' : '')} aria-current={current ? 'page' : undefined} onClick={() => select(current ? active : topic.members[0])} disabled={locked}>
          <span className="nav-icon"><FileText size={16}/></span><span>{topic.name}</span><small>{ready}/{topic.members.length}</small>
        </button>
      })}
      <div className="nav-divider"/>
      <button className={'nav-item' + (active === 'library' ? ' active' : '')} onClick={() => select('library')} disabled={locked}
        aria-current={active === 'library' ? 'page' : undefined}>
        <span className="nav-icon"><BookOpen size={17}/></span><span>资料库</span>{state.library.length > 0 && <small>{state.library.length}</small>}
      </button>
      <button className={'nav-item' + (active === 'summary' ? ' active' : '')} onClick={() => select('summary')} disabled={locked}>
        <span className="nav-icon"><ClipboardList size={17}/></span><span>提交汇总</span>
      </button>
    </nav>
    <div className="side-progress">
      <div><span>成果已提交</span><b>{submitted} / 8 组</b></div>
      <progress value={submitted} max={8} aria-label="小组成果提交进度"/>
    </div>
  </aside>
}

function TemplateCard({ topic }: { topic: Topic }) {
  return <aside className="panel template-card">
    <div className="card-title"><div className="tile"><Table2 size={19}/></div><div><h2>分记录员模板</h2><p>PPT 第 {topic.pages[0]}–{topic.pages[2]} 页</p></div></div>
    <div className="template-all">
      <a className="button word" href={templateLink(topic, 'docx')}><FileText size={16}/> 下载 Word 整套模板</a>
      <a className="button excel" href={templateLink(topic, 'xlsx')}><Table2 size={16}/> 下载 Excel 整套模板</a>
    </div>
    <p className="template-help">一份文件包含三张画布和两张矩阵。发言填写在对应研讨格内。</p>
  </aside>
}

function Grid({ table, layout, values, prior, fieldSpeeches, openSpeech, viewOnly, query, onValue, onLayout }: {
  table: Table; layout: TableLayout; values: Values; prior?: Values; viewOnly: boolean; query: string
  fieldSpeeches: Map<string, Speech[]>; openSpeech: (speech: Speech) => void
  onValue: (id: string, value: string) => void; onLayout: (next: TableLayout) => void
}) {
  const [structure, setStructure] = useState(false)
  const [newColumn, setNewColumn] = useState(false)
  const [name, setName] = useState('')
  const [error, setError] = useState('')
  const current = query.trim().toLowerCase()
  const shown = layout.rows.filter(row => !current || layout.columns.some(col =>
    col.label.toLowerCase().includes(current) || cellText(table, row, col.key, values).toLowerCase().includes(current) ||
    fieldSpeeches.get(cellId(table, row, col.key))?.some(speech => speech.content.toLowerCase().includes(current))))
  const random = () => 'x' + crypto.randomUUID().replaceAll('-', '')
  const addColumn = () => {
    const label = name.trim()
    if (!label || layout.columns.some(col => col.label === label)) {
      setError('请填写唯一的列名。')
      return
    }
    onLayout({ ...layout, columns: [...layout.columns, { key: random(), label }] })
    setName('')
    setNewColumn(false)
    setError('')
  }
  function rename(col: { key: string; label: string }) {
    const value = window.prompt('修改列名', col.label)?.trim()
    if (value === undefined || value === col.label) return
    if (!value || value.length > 60 || layout.columns.some(item => item.label === value)) {
      setError('请使用唯一的列名，最多 60 字。')
      return
    }
    setError('')
    onLayout({ ...layout, columns: layout.columns.map(item => item.key === col.key ? { ...item, label: value } : item) })
  }
  return <div className="grid-section">
    <div className="grid-heading">
      <h3>{table.title || '填报表格'} <small>{layout.rows.length} 行 · {layout.columns.length} 列</small></h3>
      {!viewOnly && <button className={'button compact ' + (structure ? 'selected' : '')} onClick={() => { setStructure(!structure); setError('') }} aria-pressed={structure}><Table2 size={15}/>{structure ? '完成行列编辑' : '编辑行列'}</button>}
    </div>
    {structure && !viewOnly && <div className="grid-actions">
      <button className="button compact" disabled={layout.rows.length >= 120} onClick={() => onLayout({ ...layout, rows: [...layout.rows, random()] })}><Plus size={15}/>新增行</button>
      <button className="button compact" disabled={layout.columns.length >= 26} onClick={() => { setNewColumn(!newColumn); setError('') }}><Plus size={15}/>新增列</button>
      {newColumn && <form className="new-column" onSubmit={e => { e.preventDefault(); addColumn() }}>
        <input aria-label="新增列名称" value={name} onChange={e => setName(e.target.value)} maxLength={60} placeholder="填写新列名称" autoFocus/>
        <button className="button compact primary" type="submit">添加</button>
      </form>}
      {error && <small role="alert" className="grid-error">{error}</small>}
    </div>}
    <div className="table-scroll">
      <table className="canvas-table" data-table={table.key}>
        {layout.columns.length === table.columns.length && layout.columns.every(col => table.columns[Number(col.key) - 1]) && <colgroup>
          {structure && !viewOnly && <col style={{ width: 42 }}/>}
          {layout.columns.map(col => <col key={col.key} style={{ width: table.columns[Number(col.key) - 1].width + '%' }}/>)}</colgroup>}
        <thead><tr>
          {structure && !viewOnly && <th className="row-tools">行</th>}
          {layout.columns.map(col => <th key={col.key} scope="col" className={isDiscussionCell(table.key, Number(col.key) - 1, false) ? 'discussion-column' : undefined}>
            {structure && !viewOnly ? <div className="column-tools">
              <button className="heading-edit" title="修改列名" onClick={() => rename(col)}>{col.label}</button>
              <button className="icon-button" title={'删除列 ' + col.label} aria-label={'删除列 ' + col.label} onClick={() => {
                if (window.confirm('删除「' + col.label + '」列及其中内容？保存前可撤销本次编辑。')) onLayout({ ...layout, columns: layout.columns.filter(item => item.key !== col.key) })
              }}><X size={14}/></button>
            </div> : col.label}
          </th>)}
        </tr></thead>
        <tbody>{shown.map(row => <tr key={row}>
          {structure && !viewOnly && <td className="row-tools">
            <button className="icon-button" title="删除行" aria-label={'删除第' + (layout.rows.indexOf(row) + 1) + '行'} onClick={() => {
              if (window.confirm('删除该行及其中内容？保存前可撤销本次编辑。')) onLayout({ ...layout, rows: layout.rows.filter(item => item !== row) })
            }}><Trash2 size={15}/></button>
          </td>}
          {layout.columns.map(col => {
            const current = cellText(table, row, col.key, values)
            const original = defaultCell(table, row, col.key)
            const id = cellId(table, row, col.key)
            const speeches = fieldSpeeches.get(id)
            const before = prior && cellText(table, row, col.key, prior)
            const changed = !viewOnly && prior && current !== before && !(!current && !original?.fixed && before === original?.initial)
            return <td key={col.key} className={(original?.fixed ? 'fixed-cell' : '') + (table.key === 'gap' && row === '1' && col.key === '1' ? ' primary-gap-cell' : '') + (changed ? ' changed-cell' : '')}>{viewOnly ?
              (current || !speeches?.length ? <div className="read-cell">{current || '—'}</div> : null) :
              <AutoTextarea rows={2} aria-label={'第' + (layout.rows.indexOf(row) + 1) + '行 ' + col.label} value={current} placeholder={speeches?.length ? '填写小组结论或整理稿' : original?.initial || '填写内容'} maxLength={2000} onChange={e => onValue(id, e.target.value)}/>}
              {!!speeches?.length && <SpeechList speeches={speeches} open={openSpeech} inline/>}
            </td>
          })}
        </tr>)}</tbody>
      </table>
      {!shown.length && <p className="empty-inline">{query ? '没有匹配的行' : '暂无行，可通过「编辑行列」新增。'}</p>}
      {!layout.columns.length && shown.length > 0 && <p className="empty-inline">暂无列，可通过「编辑行列」新增。</p>}
    </div>
  </div>
}

function ReportForm({ topic, values, highlights, change }: {
  topic: Topic; values: Values; highlights: Values; change: (id: string, value: string) => void;
}) {
  const schema = reportSchema(topic)
  const render = (field: ReturnType<typeof reportFields>[number]) => <label key={field.id} className="report-input">
    <span>{field.label}{(values[field.id]?.length || 0) > field.limit && <small>建议精简至约 {field.limit} 字</small>}</span>
    <AutoTextarea rows={2} className={Object.hasOwn(highlights, field.id) ? 'changed-input' : undefined} value={values[field.id] || ''} maxLength={2000} onChange={e => change(field.id, e.target.value)} placeholder={field.hint}/>
  </label>
  return <>
    {render(schema.aim)}
    {!!schema.years.length && <div className="report-group"><h3>2027–2030 年度目标</h3><div className="edit-cols">{schema.years.map(render)}</div></div>}
    {schema.cards.map(card => <div className="report-group" key={card.title}>
      <h3>{card.title}</h3>{card.titleField && render(card.titleField)}<div className="edit-cols">{card.fields.map(render)}</div>
    </div>)}
    <div className="report-group">
      <h3>{topic.kind === 'business' ? '战略保障' : '年度行动'}</h3>
      <div className="edit-cols">{schema.footer.map(render)}</div>
    </div>
  </>
}

function ReportPreview({ topic, group, values, highlights, metrics }: {
  topic: Topic; group: number; values: Values; highlights: Values; metrics: string[]
}) {
  const schema = reportSchema(topic)
  const render = (field: ReturnType<typeof reportFields>[number]) => <div key={field.id}><strong>{field.label}</strong><p className={!values[field.id] ? 'unfilled' : ''}>{values[field.id] ? <Highlight value={reportText(values[field.id])} before={highlights[field.id] === undefined ? undefined : reportText(highlights[field.id])}/> : '—'}</p></div>
  return <article className={'report-preview ' + topic.kind} aria-label="一页汇报预览">
    <header>
      <h2>{topic.name} <span>{topic.result}</span></h2>
      <span className="report-subtitle">{groups[group]}</span>
      {topic.kind === 'business' && <div className="workshop-mark"><img src="/workshop.png" alt="华润燃气"/></div>}
    </header>
    <div className="report-aim">{render(schema.aim)}</div>
    {!!schema.years.length && <table className="report-years" aria-label="2027 至 2030 年度目标">
      <thead><tr><th scope="col">核心指标</th>{schema.years.map(year => <th scope="col" key={year.id}>{year.label}</th>)}</tr></thead>
      <tbody>{annualRows(schema.years, values, metrics, highlights).map(({ label, cells }, index) => <tr key={index}>
        <th scope="row">{label || '—'}</th>
        {cells.map(({ text, before }, col) => <td key={schema.years[col].id}>
          {text ? <Highlight value={text} before={before}/> : '—'}
        </td>)}
      </tr>)}</tbody>
    </table>}
    <div className="preview-grid report-cards">{schema.cards.map(card => <div className="preview-card" key={card.title}>
      <h3>{card.title}{card.titleField && values[card.titleField.id] && <span><Highlight value={values[card.titleField.id]} before={highlights[card.titleField.id]}/></span>}</h3>
      {card.fields.map(render)}
    </div>)}</div>
    <div className="preview-grid report-footer">{schema.footer.map(render)}</div>
  </article>
}

function NoteText({ value }: { value: string }) {
  const lines = value.split('\n')
  return <p>{lines.map((line, index) => {
    const next = lines[index + 1]
    const prior = lines[index - 1]
    const template = '小组模板：'
    const reference = '参考资料：'
    let content = <>{line}</>
    if (line.startsWith(template) && next?.startsWith(reference)) {
      content = <>{template}<Highlight before={next.slice(reference.length)} value={line.slice(template.length)}/></>
    } else if (line.startsWith(reference) && prior?.startsWith(template)) {
      content = <>{reference}<Highlight before={prior.slice(template.length)} value={line.slice(reference.length)}/></>
    }
    return <span key={index}>{content}{index < lines.length - 1 ? '\n' : ''}</span>
  })}</p>
}

function Desk({ topic, group, item, configured, documents, setItem, flags, select }: {
  topic: Topic; group: number; item: Group; configured: boolean; documents: LibraryDoc[]
  setItem: (group: number, item: Group) => void
  flags: (dirty: boolean, locked: boolean) => void
  select: (group: number) => void
}) {
  const [stage, setStage] = useState<Stage>('materials')
  const [activeCanvas, setActiveCanvas] = useState('')
  const [result, setResult] = useState(item.result)
  const [notes, setNotes] = useState(item.notes || '')
  const [highlights, setHighlights] = useState<Values>(item.highlights || {})
  const [excluded, setExcluded] = useState<Set<string>>(new Set())
  const [canvas, setCanvas] = useState(item.canvas)
  const [layouts, setLayouts] = useState(item.layouts)
  const [notice, setNotice] = useState<Notice>()
  const [busy, setBusy] = useState('')
  const [dirty, setDirty] = useState(false)
  const [original, setOriginal] = useState(false)
  const [openSpeech, setOpenSpeech] = useState<Speech>()
  const [search, setSearch] = useState('')
  const [over, setOver] = useState(false)
  const [submitDialog, setSubmitDialog] = useState(false)
  const [showDiff, setShowDiff] = useState(false)
  const [lastSubmitted, setLastSubmitted] = useState(false)
  const fileInput = useRef<HTMLInputElement>(null)

  const current = canvases(topic)
  const done = current.filter(canvas => item.inputs[canvas.tab]).length
  const needsSupports = topic.kind === 'business' && reportSchema(topic).footer.some(field => !result[field.id]?.trim())
  const haveMaterial = hasValues(canvas) || hasValues(result) || (needsSupports && item.speeches.length > 0)
  const unresolved = missing(topic, result)
  const analysis = item.analysis
  const editedSourceIds = new Set([...Object.keys(item.canvas), ...Object.keys(canvas)])
  const currentSources = layouts === item.layouts && [...editedSourceIds].every(id => item.canvas[id] === canvas[id] ||
    analysis?.changes.some(change => change.area === 'canvas' && change.id === id && change.value === canvas[id]))
  const libraryById = new Map(documents.map(doc => [doc.id, doc]))
  const available = documents.filter(doc => doc.ready)
  const selectedDocs = available.filter(doc => !excluded.has(doc.id))
  const referenceChanged = analysis?.documents?.some(doc => doc.used && libraryById.get(doc.id)?.revision !== doc.revision)
  const stale = item.analysisStale || !currentSources || referenceChanged || Boolean(analysis && analysis.policy !== 'wording-only' && analysis.policy !== 'wording-with-supports')
  const changes = analysis?.changes.filter(change => change.kind === '润色') || []
  const remarks = analysis?.remarks || analysis?.issues?.map(text => ({ text, refs: [] as string[], template: '', reference: '' })) || []
  const cellLabels = new Map([
    ...current.flatMap(canvas => canvasCells(canvas, layouts).map(cell => [cell.id, canvas.tab + ' · ' + cell.label] as const)),
    ...matrices.flatMap(matrix => matrixFields(matrix).map(field => [field.id, matrix.name + ' · ' + field.label] as const)),
  ])
  const fieldLabels = new Map(reportFields(topic).map(field => [field.id, field.label]))
  const last = item.submission
  useEffect(() => { flags(dirty, Boolean(busy)) }, [dirty, busy, flags])
  function sync(next: Group) {
    setItem(group, next)
    setCanvas(next.canvas)
    setLayouts(next.layouts)
    setResult(next.result)
    setNotes(next.notes)
    setHighlights(next.highlights)
    setDirty(false)
  }
  function editCanvas(id: string, value: string) {
    setCanvas(old => ({ ...old, [id]: value }))
    setDirty(true)
  }
  function editResult(id: string, value: string, original?: string) {
    const before = Object.hasOwn(highlights, id) ? highlights[id] : original ?? item.result[id]
    setHighlights(old => {
      const next = { ...old }
      if (value.trim() && before !== undefined && value.trim() !== before.trim()) next[id] = before
      else delete next[id]
      return next
    })
    setResult(old => ({ ...old, [id]: value }))
    setDirty(true)
  }
  function editNotes(value: string) {
    setNotes(value)
    setDirty(true)
  }
  function editLayout(table: Table, layout: TableLayout) {
    const permitted = new Set(layout.rows.flatMap(row => layout.columns.map(col => cellId(table, row, col.key))))
    setCanvas(old => Object.fromEntries(Object.entries(old).filter(([id]) => !id.startsWith(table.key + '-') || permitted.has(id))))
    setLayouts(old => ({ ...old, [table.key]: layout }))
    setDirty(true)
  }
  function selectStage(next: Stage) {
    setStage(next)
    setNotice(undefined)
  }
  const endpoint = (action: string) => '/api/group/' + group + '/' + action
  async function save() {
    if (!dirty) return item
    const next = await request<Group>(endpoint('save'), json({ revision: item.revision, canvas, layouts, result, notes, highlights, applied: currentSources }))
    sync(next)
    return next
  }
  async function run(label: string, action: () => Promise<void>) {
    if (busy) return
    setBusy(label)
    setNotice(undefined)
    try { await action() }
    catch (error) { setNotice({ message: error instanceof Error ? error.message : '操作失败，请重试。', error: true }) }
    finally { setBusy('') }
  }
  function upload(files: FileList | File[]) {
    if (files.length > 1) {
      setNotice({ message: '每组只上传一个文件，请选择填好的 Word 或 Excel 整套模板。', error: true })
      return
    }
    const file = files[0]
    if (!file) return
    void run('正在读取模板', async () => {
      const base = await save()
      const send = (replace = false) => request<Group>(endpoint('upload') + '?' + new URLSearchParams({
        file: file.name, revision: String(base.revision), replace: replace ? '1' : '0',
      }), { method: 'POST', body: file })
      let next: Group
      try { next = await send() }
      catch (error) {
        if (!(error instanceof RequestError && error.replacement)) throw error
        if (!window.confirm('用新文件替换本组原件、发言及当前画布内容？')) return
        next = await send(true)
      }
      sync(next)
      const first = [...current.map(canvas => canvas.tab), ...matrices.map(matrix => matrix.name)]
        .find(tab => next.inputs[tab])
      setActiveCanvas(first || speechTab)
      setOriginal(false)
      setSearch('')
      setNotice({ message: '已导入 ' + file.name })
    })
  }
  function action(kind: 'extract' | 'analyze' | 'submit') {
    const names = { extract: '从画布提取', analyze: 'DeepSeek 正在润色', submit: '正在提交' }
    void run(names[kind], async () => {
      const base = await save()
      const next = await request<Group>(endpoint(kind), json({
        revision: base.revision,
        ...(kind === 'analyze' ? { documents: selectedDocs.map(doc => doc.id) } : {}),
        ...(kind === 'submit' ? { confirmed: true, allowMissing: true } : {}),
      }))
      sync(next)
      if (kind === 'submit') { setSubmitDialog(false); setLastSubmitted(true) }
      const count = next.analysis?.supports?.length || 0
      const status = count ? '已自动填入 ' + count + ' 项战略保障，请核对黄色内容和引用依据。' :
        needsSupports ? '润色已完成，未找到可直接填入空白保障项的明确依据。' : '润色已完成，请对照黄色改动和备注。'
      setNotice({ message: kind === 'analyze' ? status :
        kind === 'extract' ? '已将能直接对应的画布内容填入成果空白字段。' : '本组成果已提交，可以下载一页 PPT。' })
    })
  }
  function chooseCanvas(tab: string) {
    setActiveCanvas(tab)
    setOriginal(false)
    setSearch('')
  }
  function accept(change: Change) {
    if (change.area === 'canvas') editCanvas(change.id, change.value)
    else editResult(change.id, change.value, change.before)
  }
  function evidenceLinks(refs: string[]) {
    return refs.length ? <details><summary>查看引用依据</summary><ul>{refs.map(ref => {
      const source = analysis?.sources?.[ref]
      return <li key={ref}>
        {source?.doc && libraryById.has(source.doc) ? <a href={referenceURL(source.doc)}>{source.title}</a> : source?.title}
        {source?.title ? ' · ' : ''}{source?.location || cellLabels.get(ref) || ref}
        {!source?.title && source?.file && <small> · {source.file}</small>}
        {(source?.text || canvas[ref]) && <p>{source?.text || canvas[ref]}</p>}
      </li>
    })}</ul></details> : null
  }
  const showSubmitted = Boolean(lastSubmitted && last)
  const previewNotes = showSubmitted ? last?.notes : notes
  const selectedCanvas = current.find(c => c.tab === activeCanvas)
  const selectedMatrix = matrices.find(matrix => matrix.name === activeCanvas)
  const openEditor = selectedCanvas || selectedMatrix
  const originalURL = (id: string) => workspaceLink('/api/group/' + group + '/original/' + id)
  const uploadRecord = activeCanvas ? item.inputs[activeCanvas] : undefined
  const fieldSpeeches = new Map<string, Speech[]>()
  for (const speech of item.speeches) {
    if (!speech.field || speech.scope !== activeCanvas || speech.upload !== uploadRecord?.id) continue
    const current = fieldSpeeches.get(speech.field)
    if (current) current.push(speech)
    else fieldSpeeches.set(speech.field, [speech])
  }
  return <div className="desk">
    <section className="hero">
      <div>
        <div className="hero-kicker">华润燃气无锡区域 · “十五五”战略行动学习</div>
        <h1>{topic.name}</h1>
        <p>{topic.result} <span className="hero-dot">·</span> PPT 第 {topic.page} 页</p>
        <div className="group-switch" aria-label="选择小组">
          {topic.members.map(member => <button key={member} className={member === group ? 'chosen' : ''} onClick={() => select(member)} disabled={Boolean(busy)} aria-pressed={member === group}>{groups[member]}</button>)}
        </div>
      </div>
      <div className="hero-status"><div className="status-caption">当前小组</div><strong>{groups[group]}</strong>
        <div className={'badge ' + statusClass(item)}><i/>{reportStatus(item)}</div>
      </div>
    </section>
    <div className="stages" aria-label="工作步骤">
      {stages.map(({ id, label, icon: Icon }) => <button key={id} className={id === stage ? 'current' : ''} aria-current={id === stage ? 'step' : undefined} onClick={() => selectStage(id)} disabled={Boolean(busy)}>
        <Icon size={18}/>{label}{id === 'materials' && done ? <small>{done}/3</small> : null}
      </button>)}
    </div>
    <div className="workspace-body">
      {notice && <StatusNotice notice={notice} close={() => setNotice(undefined)}/>}
      {busy && <div className="working" role="status"><LoaderCircle size={17} className="spin"/>{busy}</div>}
      {stage === 'materials' && <>
        <div className="material-top">
          <section className="panel upload-panel">
            <div className="panel-heading"><div><h2>上传研讨画布</h2><p>{groups[group]}只收一份整套模板。如需更正，请整份替换。</p></div></div>
            <input ref={fileInput} type="file" accept=".docx,.xlsx" hidden onChange={e => { if (e.target.files) upload(e.target.files); e.target.value = '' }}/>
            <div className={'dropzone' + (over ? ' dragging' : '')} onDragOver={e => { e.preventDefault(); if (!busy) setOver(true) }}
              onDragLeave={() => setOver(false)} onDrop={e => { e.preventDefault(); setOver(false); if (!busy) upload(e.dataTransfer.files) }}>
              <div className="upload-icon"><UploadCloud size={26}/></div>
              <strong>将填好的模板拖到此处</strong>
              <p>Word .docx 或 Excel .xlsx，最多 3 MB</p>
              <button className="button primary" disabled={Boolean(busy)} onClick={() => fileInput.current?.click()}><Plus size={17}/>{item.uploads.length ? '选择替换文件' : '选择文件'}</button>
            </div>
          </section>
          <TemplateCard topic={topic}/>
        </div>
        <section className="panel canvas-section">
          <div className="panel-heading canvas-heading">
            <div><h2>已收画布 <span className="count">{done} / 3</span></h2><p>打开画布可核对材料、修改内容和增删行列。</p></div>
            <button className="button" onClick={() => selectStage('analysis')} disabled={Boolean(busy)}>前往分析<ArrowRight size={16}/></button>
          </div>
          <div className="canvas-tabs">
            {current.map(c => <button className={'canvas-option ' + (activeCanvas === c.tab ? 'active' : '')} key={c.tab} onClick={() => chooseCanvas(c.tab)} aria-pressed={activeCanvas === c.tab}>
              <Table2 size={18}/><div><b>{c.tab}</b><small>{c.title}</small></div>
              {item.inputs[c.tab] && <span className="mini-check" aria-label="已收"><Check size={13}/></span>}
            </button>)}
          </div>
          <div className="canvas-tabs workshop-tabs">
            {matrices.map(matrix => <button className={'canvas-option ' + (activeCanvas === matrix.name ? 'active' : '')} key={matrix.id}
              onClick={() => chooseCanvas(matrix.name)} aria-pressed={activeCanvas === matrix.name}>
              <LayoutGrid size={18}/><b>{matrix.name}</b>{item.inputs[matrix.name] && <span className="mini-check" aria-label="已收"><Check size={13}/></span>}
            </button>)}
            <button className={'canvas-option ' + (activeCanvas === speechTab ? 'active' : '')}
              onClick={() => chooseCanvas(speechTab)} aria-pressed={activeCanvas === speechTab}>
              <FileText size={18}/><b>{speechTab}</b>{!!item.speeches.length && <span className="count">{item.speeches.length}</span>}
            </button>
          </div>
          {activeCanvas === speechTab && <SpeechRecords speeches={item.speeches} open={setOpenSpeech}/>}
          {openEditor && <fieldset className="canvas-editor" disabled={Boolean(busy)}>
            <legend className="sr-only">画布编辑</legend>
            <div className="editor-toolbar">
              <div><strong>{selectedCanvas?.title || selectedMatrix?.name}</strong><p>{uploadRecord ? [uploadRecord.file, date(uploadRecord.at)].filter(Boolean).join(' · ') : '可在下方手工录入。'}</p></div>
              {selectedCanvas && <label className="search"><Search size={16}/><input value={search} onChange={e => setSearch(e.target.value)} placeholder="查找字段或内容" aria-label="查找画布内容"/></label>}
              {uploadRecord?.id && <a className="button compact" href={originalURL(uploadRecord.id)}><ArrowDownToLine size={15}/>下载上传原件</a>}
              {uploadRecord && <button className={'button compact ' + (original ? 'selected' : '')} onClick={() => setOriginal(!original)} aria-pressed={original}>{original ? '返回编辑' : '查看上传原稿'}</button>}
            </div>
            {selectedMatrix && <MatrixEditor key={selectedMatrix.id} matrix={selectedMatrix}
              original={original} prior={uploadRecord?.original} values={original ? uploadRecord?.original || {} : canvas} edit={editCanvas}/>}
            {selectedCanvas && <h3 className="canvas-title">{topic.name} <span>{selectedCanvas.tab}</span> <em>{selectedCanvas.title}</em></h3>}
            {selectedCanvas?.lead && <p className="canvas-lead">{selectedCanvas.lead}</p>}
            {selectedCanvas?.tab === '画布一' && topic.kind !== 'business' && <p className="canvas-lead">{selectedCanvas.hint}</p>}
            {selectedCanvas?.tables.map(table => <Grid key={selectedCanvas.tab + table.key} table={table}
              layout={(original ? uploadRecord?.layouts?.[table.key] : layouts[table.key]) || defaultLayout(table)}
              values={original ? uploadRecord?.original || {} : canvas} prior={uploadRecord?.original} fieldSpeeches={fieldSpeeches} openSpeech={setOpenSpeech} viewOnly={original} query={search}
              onValue={editCanvas} onLayout={layout => editLayout(table, layout)}/>)}
            {selectedCanvas && (selectedCanvas.tab !== '画布一' || topic.kind === 'business') && <div className="canvas-hint">
              {selectedCanvas.questions && <ol>{selectedCanvas.questions.map(question => <li key={question}>{question}</li>)}</ol>}
              <p>{selectedCanvas.hint}</p>
            </div>}
            {selectedCanvas?.tab === '画布三' && <p className="canvas-output">{topic.kind === 'business' ? topic.name : ''}{topic.result}　P{topic.page}</p>}
          </fieldset>}
          {!!item.uploads.length && <details className="uploaded-originals"><summary>上传原件 <span className="count">{item.uploads.length}</span></summary>
            <ul>{item.uploads.toReversed().map(upload => <li key={upload.id}><a href={originalURL(upload.id)}>{upload.file}</a><small>{date(upload.at)}</small></li>)}</ul>
          </details>}
        </section>
      </>}
      {stage === 'analysis' && <div className="analysis-layout">
        <section className="panel analysis-editor">
          <div className="panel-heading">
            <div><h2>成果草稿</h2><p>按 {topic.result} 的字段核对并编辑。</p></div>
            <button className="button compact" onClick={() => action('extract')} disabled={Boolean(busy) || !hasValues(canvas)}>从画布提取</button>
          </div>
          <fieldset className="report-form" disabled={Boolean(busy)}>
            <legend className="sr-only">成果草稿</legend>
            <ReportForm topic={topic} values={result} highlights={highlights} change={editResult}/>
            <label className="report-input result-notes"><span>成果备注</span>
              <AutoTextarea rows={4} value={notes} maxLength={12000} onChange={e => editNotes(e.target.value)} placeholder="记录资料差异、口径说明或其他补充。提交后写入 PPT 演讲者备注。"/>
            </label>
          </fieldset>
        </section>
        <aside className="panel ai-panel">
          <div className="card-title"><div className="tile"><Sparkles size={20}/></div><div><h2>DeepSeek 润色</h2><p>保留原有数据和结论。{needsSupports && '有依据的战略保障将直接填入空白框，保留已填内容。'}</p></div></div>
          <details className="reference-picker" open={documents.length > 0 || undefined}>
            <summary><BookOpen size={16}/>参考资料 <small>已选 {selectedDocs.length} / {available.length}</small></summary>
            {documents.length ? <>
              <div className="reference-picker-actions">
                <button type="button" className="plain-link" disabled={Boolean(busy)} onClick={() => setExcluded(new Set())}>全选</button>
                <button type="button" className="plain-link" disabled={Boolean(busy)} onClick={() => setExcluded(new Set(available.map(doc => doc.id)))}>清空</button>
              </div>
              <div className="reference-checkboxes">{documents.map(doc => <label key={doc.id}>
                <input type="checkbox" checked={doc.ready && !excluded.has(doc.id)} disabled={!doc.ready || Boolean(busy)} onChange={e => {
                  const next = new Set(excluded)
                  if (e.target.checked) next.delete(doc.id)
                  else next.add(doc.id)
                  setExcluded(next)
                }}/>
                <span>{doc.title}{!doc.ready && <small>可在资料库补录摘录</small>}</span>
              </label>)}</div>
            </> : <p className="template-help">从左侧「资料库」添加参考文件。</p>}
          </details>
          <button className="button primary analyze-button" onClick={() => action('analyze')} disabled={Boolean(busy) || !configured || !haveMaterial}><Sparkles size={17}/>{needsSupports ? '润色并填写战略保障' : analysis ? '重新润色本组材料' : '润色本组材料'}</button>
          <p className="template-help">{!configured ? '配置本地 DeepSeek 密钥后可启用润色。' :
            !haveMaterial ? '先上传或录入本组画布。' : '点击润色会将本组画布、' + (needsSupports ? '匿名发言、' : '') + '当前成果草稿及勾选资料的相关摘录发送给 DeepSeek。'}</p>
          {analysis && <>
            {stale && <div className="warning">请按当前材料重新润色。</div>}
            {!!analysis.supports?.length && <div className="suggestions">
              <h3>战略保障填写依据</h3>
              {analysis.supports.map(({ id, refs, value }) => <div className="suggestion" key={id}>
                <strong>{fieldLabels.get(id)}</strong> · {result[id] === value ? '已填入草稿' : '草稿已修改'}
                {evidenceLinks(refs)}
              </div>)}
            </div>}
            {!!remarks.length && <div className="ai-summary suggestions">
              <div className="panel-heading"><h3>备注</h3><button className="button compact" disabled={Boolean(busy) || stale} onClick={() => {
                const added = remarks.map(remark => {
                  const sources = remark.refs.flatMap(ref => {
                    const source = analysis.sources?.[ref]
                    return source?.doc ? [source.title + ' ' + source.location] : []
                  })
                  return [remark.text, remark.template && '小组模板：' + remark.template,
                    remark.reference && '参考资料：' + remark.reference, sources.length ? '参考出处：' + sources.join('、') : '']
                    .filter(Boolean).join('\n')
                }).filter(remark => !notes.includes(remark)).join('\n\n')
                if (added && notes.length + added.length + 2 <= 12000) editNotes([notes, added].filter(Boolean).join('\n\n'))
                else if (added) setNotice({ message: '成果备注最多 12,000 字，请精简后加入。', error: true })
                else setNotice({ message: '这些备注已在成果备注中。' })
              }}>加入成果备注</button></div>
              {remarks.map((remark, i) => <div className="suggestion" key={i}>
                <p>{remark.text}</p>
                {remark.template && remark.reference && <div className="difference">
                  <div><small>小组模板</small><p><Highlight before={remark.reference} value={remark.template}/></p></div>
                  <div><small>参考资料</small><p><Highlight before={remark.template} value={remark.reference}/></p></div>
                </div>}
                {evidenceLinks(remark.refs)}
              </div>)}
            </div>}
            {!!changes.length && <div className="suggestions">
              <h3>可采用建议 <span className="count">{changes.length}</span></h3>
              {changes.map(change => {
                const label = change.area === 'canvas' ? cellLabels.get(change.id) : fieldLabels.get(change.id)
                const current = (change.area === 'canvas' ? canvas[change.id] : result[change.id]) || ''
                const used = current === change.value
                const superseded = change.before !== undefined && !used && current.trim() !== change.before
                if (!label) return null
                return <div className="suggestion" key={change.area + change.id}>
                  <small>{change.area === 'canvas' ? '研讨画布' : '成果草稿'} · {change.kind === '推断' ? '补缺' : change.kind}</small>
                  <strong>{label}</strong>
                  {change.before && <p className="original-line"><small>原文 </small><Highlight before={change.value} value={change.before}/></p>}
                  <p><Highlight before={change.before} value={change.value}/></p>
                  {change.note && <p className="muted-text">{change.note}</p>}
                  {evidenceLinks(change.refs)}
                  <button className="button compact" disabled={used || stale || superseded || Boolean(busy)} onClick={() => accept(change)}>{used ? '已采用' : superseded ? '字段已修改' : '采用建议'}</button>
                </div>
              })}
            </div>}
            {!changes.length && !remarks.length && !analysis.supports?.length && <p className="empty-inline">本次没有符合依据的改动。</p>}
          </>}
        </aside>
      </div>}
      {stage === 'review' && <>
        <div className="panel review-bar">
          <div><h2>一页成果预览</h2><p>{last ? '已提交 ' + date(last.at) + (item.changedSinceSubmit || dirty ? ' · 当前草稿有更新' : '') : '核对一页成果后提交，可下载可编辑的 PPT。'}</p></div>
          <div className="review-actions">
            {Object.keys(showSubmitted ? last?.highlights || {} : highlights).length > 0 &&
              <button className="button" aria-pressed={showDiff} onClick={() => setShowDiff(!showDiff)}>{showDiff ? '查看汇报版' : '显示黄色改动'}</button>}
            {last && <button className="button" onClick={() => setLastSubmitted(!lastSubmitted)}>{lastSubmitted ? '查看当前草稿' : '查看已提交版'}</button>}
            {last && <a className="button" href={workspaceLink('/api/pptx?group=' + group + (showDiff && showSubmitted ? '&changes=1' : ''))}><ArrowDownToLine size={16}/>{showDiff && showSubmitted ? '下载标注版 PPT' : '下载已提交 PPT'}</a>}
            <button className="button primary" disabled={Boolean(busy) || !coreReady(topic, result) || Boolean(last && !item.changedSinceSubmit && !dirty)} onClick={() => setSubmitDialog(true)}><Check size={17}/>{last ? '提交更新' : '确认并提交'}</button>
          </div>
        </div>
        {!coreReady(topic, result) && <div className="warning">提交前请先填写愿景或目标，以及至少一个核心方向。<button className="plain-link" onClick={() => selectStage('analysis')}>返回编辑 <ArrowRight size={14}/></button></div>}
        <ReportPreview topic={topic} group={group} values={showSubmitted && last ? last.values : result}
          metrics={showSubmitted ? last?.metrics || [] : metricNames(canvas, layouts).map(m => m.label)}
          highlights={!showDiff ? {} : showSubmitted ? last?.highlights || {} : highlights}/>
        {previewNotes && <section className="panel review-notes"><h2>成果备注</h2><NoteText value={previewNotes}/></section>}
      </>}
      {(dirty || stage === 'analysis') && <div className="desk-actions">
        <p>{dirty ? '有未保存的编辑' : item.updatedAt ? '已保存至本机 · ' + date(item.updatedAt) : '更改保存至本机'}</p>
        <div>{dirty && <button className="button" onClick={() => { if (window.confirm('撤销本次尚未保存的编辑？')) sync(item) }} disabled={Boolean(busy)}>撤销本次编辑</button>}
          {stage === 'analysis' && <button className="button" onClick={() => { setLastSubmitted(false); selectStage('review') }} disabled={Boolean(busy)}>预览成果<ArrowRight size={16}/></button>}
          <button className="button primary" disabled={!dirty || Boolean(busy)} onClick={() => void run('正在保存', async () => { await save(); setNotice({ message: '草稿已保存到本机。' }) })}><Save size={16}/>保存草稿</button>
        </div>
      </div>}
    </div>
    {openSpeech && <SpeechDetail key={openSpeech.id} group={group} speech={openSpeech} close={() => setOpenSpeech(undefined)}/>}
    {submitDialog && <Dialog title="审核提交本组成果" close={() => setSubmitDialog(false)}>
      <p>{groups[group]}的当前草稿将保存为已提交版本，可下载一页 PPT。</p>
      {unresolved.length ? <div className="warning">{unresolved.length} 个字段仍为空，导出的 PPT 将保留空位。</div> : null}
      <div className="review-actions"><button className="button" onClick={() => setSubmitDialog(false)}>继续核对</button><button className="button primary" disabled={Boolean(busy)} onClick={() => action('submit')}><Check size={16}/>{unresolved.length ? '保留空白并提交' : '确认提交'}</button></div>
    </Dialog>}
  </div>
}

function Summary({ state, select }: { state: State; select: (group: number) => void }) {
  const count = state.groups.filter(group => group.submission).length
  return <div className="desk">
    <section className="hero summary-hero">
      <div><div className="hero-kicker">华润燃气无锡区域 · “十五五”战略行动学习</div><h1>提交汇总</h1><p>按 PPT 第 17 页汇总八组一页成果。</p></div>
      <div className="hero-status"><div className="status-caption">成果已提交</div><strong>{count} / 8</strong></div>
    </section>
    <section className="panel summary-panel">
      <div className="panel-heading">
        <div><h2>各组提交情况</h2><p>汇总 PPT 按汇报顺序编排，每组一页。</p></div>
        {count > 0 && <a className="button primary" href={workspaceLink('/api/pptx')}><Presentation size={18}/>下载汇总 PPT</a>}
      </div>
      <div className="table-scroll">
        <table className="summary-table">
          <thead><tr><th>研讨小组</th><th>研讨议题</th><th>成果形式</th><th>状态</th><th>最近提交</th><th>操作</th></tr></thead>
          <tbody>{state.groups.map((item, i) => <tr key={i}>
            <td><strong>{groups[i]}</strong></td><td>{topicFor(i).name}</td><td>{topicFor(i).result}</td>
            <td><span className={'badge ' + statusClass(item)}><i/>{reportStatus(item)}</span></td>
            <td>{item.submission ? date(item.submission.at) : '—'}</td>
            <td><div className="summary-actions">
              <button className="plain-link" onClick={() => select(i)}>打开<ArrowRight size={14}/></button>
              {item.submission && <a className="plain-link" href={workspaceLink('/api/pptx?group=' + i)}>PPT<ArrowDownToLine size={14}/></a>}
            </div></td>
          </tr>)}</tbody>
        </table>
      </div>
    </section>
    <button className="button" onClick={() => select(0)}><ArrowLeft size={16}/>返回工作台</button>
  </div>
}

function App() {
  const [state, setState] = useState<State>()
  const [showRuns, setShowRuns] = useState(false)
  const [showWorkspaces, setShowWorkspaces] = useState(false)
  const [loadError, setLoadError] = useState('')
  const [active, setActive] = useState<Destination>(0)
  const guard = useRef({ dirty: false, locked: false })
  const [locked, setLocked] = useState(false)
  const flags = useRef((dirty: boolean, busy: boolean) => {
    guard.current = { dirty, locked: busy }
    setLocked(busy)
  }).current
  function load() {
    setLoadError('')
    request<State>('/api/state').then(data => {
      setWorkspaceToken(data.workspaceToken)
      setState(data)
    }).catch(() => setLoadError('无法读取本机工作区，请检查共研 AI 是否已启动。'))
  }
  useEffect(load, [])
  useEffect(() => {
    const unload = (e: BeforeUnloadEvent) => { if (guard.current.dirty) e.preventDefault() }
    window.addEventListener('beforeunload', unload)
    return () => window.removeEventListener('beforeunload', unload)
  }, [])
  function select(value: Destination) {
    if (value === active || guard.current.locked) return
    if (guard.current.dirty && !window.confirm('当前画布或成果有未保存的编辑，是否离开？')) return
    flags(false, false)
    setActive(value)
  }
  function openWorkspace(next: State) {
    setWorkspaceToken(next.workspaceToken)
    setState(next)
    flags(false, false)
    setActive(0)
    setShowWorkspaces(false)
    window.scrollTo(0, 0)
  }
  if (!state) return <main className="loading">{loadError ? <><p>{loadError}</p><button className="button" onClick={load}>重试</button></> :
    <p><LoaderCircle size={18} className="spin"/>正在打开本机工作台</p>}</main>
  const setItem = (group: number, item: Group) => setState(old => old && ({ ...old, groups: old.groups.with(group, item) }))
  return <div className="shell">
    <Sidebar state={state} active={active} select={select} locked={locked}/>
    <main className="main">
      <header className="topbar"><div><strong>研讨成果工作台</strong><span>主记录员</span></div>
        <div className="top-status"><span className="workspace-name" title={state.workspace.path}><i className="online"/>{state.workspace.name}</span><span><i className={state.configured ? 'online' : ''}/>DeepSeek {state.configured ? '已配置' : '未配置'}</span>
          <button className="button compact" onClick={() => setShowWorkspaces(true)}>最近记录</button>
          <button className="button compact" onClick={() => setShowRuns(true)}>运行记录</button>
        </div>
      </header>
      {active === 'summary' ? <Summary state={state} select={select}/> : active === 'library' ?
        <Library key={state.workspaceToken} documents={state.library} flags={flags} update={library => setState(old => old && ({ ...old, library }))}/> :
        <Desk key={state.workspaceToken + ':' + active} topic={topicFor(active)} group={active} item={state.groups[active]} configured={state.configured}
          documents={state.library} setItem={setItem} flags={flags} select={select}/>}
    </main>
    {showRuns && <RunRecords close={() => setShowRuns(false)} pendingEdits={guard.current.dirty || locked}/>}
    {showWorkspaces && <WorkspaceRecords<State> workspace={state.workspace} pending={guard.current.dirty || locked}
      close={() => setShowWorkspaces(false)} opened={openWorkspace}/>}
  </div>
}

createRoot(document.getElementById('root')!).render(<App/>)
