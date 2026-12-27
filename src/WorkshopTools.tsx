import { useEffect, useState } from 'react'
import { ChevronRight, LoaderCircle } from 'lucide-react'
import { matrixId, positions, type Matrix } from './matrices.ts'
import { request } from './api.ts'
import { AutoTextarea, Dialog } from './ui.tsx'
import { type Speech, type Values } from './schema.ts'

export function MatrixEditor({ matrix, values, prior, original, edit }: {
  matrix: Matrix; values: Values; prior?: Values; original: boolean; edit: (id: string, value: string) => void
}) {
  const value = (key: string, fallback = '') => values[matrixId(matrix, key)] ?? fallback
  const input = (key: string, label: string, fallback = '', multiline = false) => {
    const id = matrixId(matrix, key)
    const current = value(key, fallback)
    const priorText = prior?.[id] ?? fallback
    const legacyExample = key.startsWith('entry') ? matrix.examples?.[Number(key.slice(5))] : undefined
    const changed = prior && current !== (priorText === legacyExample ? '' : priorText)
    if (original) return <span className="matrix-read">{current || '—'}</span>
    const classes = [multiline ? 'matrix-body-input' : 'matrix-label-input', changed ? 'matrix-changed' : ''].filter(Boolean).join(' ')
    const rows = multiline ? 6 : current.includes('\n') ? 2 : 1
    return <AutoTextarea aria-label={label} value={current} maxLength={2000} rows={rows}
      className={classes} onChange={event => edit(id, event.target.value)}/>
  }
  const strategy = matrix.id === 'strategy'
  const guidance = strategy ? matrix.guidance : matrix.guidance?.slice(1)
  return <div className={'matrix-content ' + matrix.id}>
    <h3 className="matrix-heading">{matrix.heading || matrix.name}</h3>
    <p className="canvas-hint">{matrix.hint}</p>
    {!strategy && matrix.guidance?.[0] && <p className="canvas-hint matrix-usage"><strong>{matrix.guidance[0].title}</strong> {matrix.guidance[0].text}</p>}
    <div className="matrix-layout">
      <div className="matrix-diagram"><div className="matrix-plot">
      {!strategy && <><div className="matrix-axis axis-y" aria-hidden="true"/>
      <div className="matrix-axis axis-x" aria-hidden="true"/></>}
      <label className="matrix-axis-entry axis-y-name">
        {input('y', '纵轴名称', matrix.axis.y)}
      </label>
      <label className="matrix-axis-entry axis-y-high">
        {input('yHigh', '纵轴上端', matrix.axis.yHigh)}
      </label>
      <label className="matrix-axis-entry axis-y-low">
        {input('yLow', '纵轴下端', matrix.axis.yLow)}
      </label>
      <label className="matrix-axis-entry axis-x-low">
        {input('xLow', '横轴左端', matrix.axis.xLow)}
      </label>
      <label className="matrix-axis-entry axis-x-high">
        {input('xHigh', '横轴右端', matrix.axis.xHigh)}
      </label>
      <div className="matrix-grid">
        {positions.map((position, i) => <div className="quadrant" key={position} style={{ backgroundColor: '#' + matrix.colors[i] }}>
          <label><span className="sr-only">{position}象限标题</span>{input('title' + i, position + '象限标题', matrix.titles[i])}</label>
          {matrix.examples?.[i] && <p className="quadrant-example">{matrix.examples[i]}</p>}
          <label><span className="sr-only">{position}象限内容</span>{input('entry' + i, position + '象限内容', '', true)}</label>
        </div>)}
      </div>
    </div>
    <label className="matrix-axis-entry axis-x-name">
      {input('x', '横轴名称', matrix.axis.x)}
    </label>
    </div>
    {!!guidance?.length && <aside className="matrix-guidance">{guidance.map(item => <div key={item.title}>
      <h4>{item.title}</h4><p>{item.text}</p>
    </div>)}</aside>}
    </div>
  </div>
}

export function SpeechList({ speeches, open, inline = false }: {
  speeches: Speech[]; open: (speech: Speech) => void; inline?: boolean
}) {
  return <ul className={'speech-list' + (inline ? ' inline-speeches' : '')}>{speeches.map(speech => <li key={speech.id}>
    <button type="button" onClick={() => open(speech)}><span>{speech.content}</span><ChevronRight size={inline ? 14 : 17} aria-hidden="true"/></button>
  </li>)}</ul>
}

export function SpeechDetail({ group, speech, close }: { group: number; speech: Speech; close: () => void }) {
  const [info, setInfo] = useState<{ speaker: string; error?: boolean }>()
  useEffect(() => {
    const controller = new AbortController()
    request<{ speaker: string }>('/api/group/' + group + '/speech/' + speech.id, { signal: controller.signal })
      .then(value => { if (!controller.signal.aborted) setInfo(value) })
      .catch(error => { if (!controller.signal.aborted) setInfo({ speaker: error.message, error: true }) })
    return () => controller.abort()
  }, [speech.id, group])
  return <Dialog title="发言详情" close={close}>
    <p className="speech-detail-text">{speech.content}</p>
    {info ? <div className={info.error ? 'warning' : 'speech-author'} role={info.error ? 'alert' : undefined}>
      {!info.error && <strong>发言人姓名</strong>}<span>{info.speaker}</span>
    </div> : <div className="working" role="status"><LoaderCircle className="spin" size={16}/>正在读取发言人</div>}
  </Dialog>
}

export function SpeechRecords({ speeches, open }: { speeches: Speech[]; open: (speech: Speech) => void }) {
  const [scope, setScope] = useState('')
  const scopes = [...new Set(speeches.map(speech => speech.scope).filter(Boolean))]
  const shown = scope ? speeches.filter(speech => speech.scope === scope) : speeches
  return <div className="speech-records">
    <div className="panel-heading">
      <div><h3>发言内容 <span className="count">{shown.length}</span></h3><p>点击内容查看发言人姓名。</p></div>
      {!!scopes.length && <select aria-label="按关联画布筛选" value={scope} onChange={e => setScope(e.target.value)}>
        <option value="">全部记录</option>{scopes.map(name => <option key={name}>{name}</option>)}
      </select>}
    </div>
    {shown.length ? <SpeechList speeches={shown} open={open}/> : <p className="empty-inline">暂无发言记录。</p>}
  </div>
}
