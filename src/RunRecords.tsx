import { useEffect, useState } from 'react'
import { History, Save } from 'lucide-react'
import { date, request } from './api.ts'
import { Dialog } from './ui.tsx'
import { groups } from './schema.ts'

type Run = { id: string; startedAt: string }
type RecordItem = {
  at: string
  event: string
  existing?: boolean
  group?: number
  revision?: number
  port?: number
  file?: string
}
type Records = { current: string; selected: string; runs: Run[]; events: RecordItem[] }
const runDate = new Intl.DateTimeFormat('zh-CN', {
  year: 'numeric', month: '2-digit', day: '2-digit', hour: '2-digit', minute: '2-digit', second: '2-digit', hour12: false,
})

const labels: Record<string, string> = {
  start: '启动工作台',
  ready: '服务已就绪',
  stop: '服务已停止',
  'service-error': '本机服务失败',
  'startup-error': '启动失败',
  save: '保存草稿',
  upload: '导入小组模板',
  extract: '保存画布提取结果',
  analyze: '保存 AI 分析结果',
  submit: '提交成果',
  'library-upload': '添加参考资料',
  'library-replace': '替换参考资料',
  'library-edit': '编辑参考资料信息',
  'library-delete': '删除参考资料',
  snapshot: '手动保存项目快照',
  'workspace-create': '初始化新项目',
  'workspace-restore': '恢复项目',
}

function label(entry: RecordItem) {
  if (entry.event === 'initialize') return entry.existing ? '载入已有项目' : '初始化空白项目'
  return labels[entry.event] || entry.event
}

export function RunRecords({ close, pendingEdits }: { close: () => void; pendingEdits: boolean }) {
  const [records, setRecords] = useState<Records>()
  const [busy, setBusy] = useState(false)
  const [message, setMessage] = useState('')
  const [error, setError] = useState('')

  async function load(run = '') {
    setBusy(true)
    setError('')
    try {
      setRecords(await request<Records>('/api/runs' + (run ? '?run=' + encodeURIComponent(run) : '')))
    } catch (error) {
      setError(error instanceof Error ? error.message : '读取运行记录失败。')
    } finally {
      setBusy(false)
    }
  }

  useEffect(() => { void load() }, [])

  async function saveSnapshot() {
    setBusy(true)
    setMessage('')
    setError('')
    try {
      const saved = await request<{ file: string; recorded: boolean }>('/api/runs/snapshot', { method: 'POST' })
      setMessage('快照已保存至本次运行目录。' + (saved.recorded ? '' : '运行日志写入失败，快照文件已保存。'))
      await load()
    } catch (error) {
      setError(error instanceof Error ? error.message : '保存项目快照失败。')
    } finally {
      setBusy(false)
    }
  }

  return <Dialog title="运行与保存记录" close={close} wide>
    <div className="run-controls">
      {records && <label>运行时间
        <select value={records.selected} disabled={busy} onChange={e => void load(e.target.value)}>
          {records.runs.map(run => <option key={run.id} value={run.id}>
            {runDate.format(new Date(run.startedAt))}{run.id === records.current ? '（本次运行）' : ''}
          </option>)}
        </select>
      </label>}
      <button className="button compact" disabled={busy} onClick={() => void load(records?.selected)}><History size={16}/>刷新</button>
      <button className="button primary compact" disabled={busy || pendingEdits} onClick={() => void saveSnapshot()}><Save size={16}/>保存项目快照</button>
    </div>
    {pendingEdits && <p className="template-help">当前画布有未保存的编辑，保存草稿后即可创建项目快照。</p>}
    {message && <p role="status">{message}</p>}
    {error && <p className="warning" role="alert">{error}</p>}
    {records && <>
      <p className="template-help">本机目录 <code>{'data/runs/' + records.selected + '/'}</code></p>
      <div className="run-list">
        {[...records.events].reverse().map((entry, index) => <div key={index}>
          <time dateTime={entry.at}>{date(entry.at)}</time>
          <span>{label(entry)}{entry.group === undefined ? '' : ' · ' + groups[entry.group]}
            {entry.revision === undefined ? '' : ' · 版本 ' + entry.revision}
            {entry.port === undefined ? '' : ' · 端口 ' + entry.port}
            {entry.file && <small>{entry.file}</small>}
          </span>
        </div>)}
        {!records.events.length && <p>这次运行暂时没有可读取的记录。</p>}
      </div>
    </>}
  </Dialog>
}
