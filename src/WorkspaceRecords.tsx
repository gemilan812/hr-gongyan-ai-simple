import { useEffect, useState } from 'react'
import { FolderOpen, Plus } from 'lucide-react'
import { json, request } from './api.ts'
import { Dialog } from './ui.tsx'

export type Workspace = { id: string; name: string; path: string; createdAt?: string }
type Catalog = { active: string; recent: string[]; projects: Workspace[] }
const displayDate = new Intl.DateTimeFormat('zh-CN', { dateStyle: 'medium', timeStyle: 'short' })

export function WorkspaceRecords<T>({ workspace, pending, close, opened }: {
  workspace: Workspace; pending: boolean; close: () => void; opened: (state: T) => void
}) {
  const [catalog, setCatalog] = useState<Catalog>()
  const [selected, setSelected] = useState('')
  const [name, setName] = useState('')
  const [busy, setBusy] = useState(false)
  const [error, setError] = useState('')

  useEffect(() => {
    request<Catalog>('/api/workspaces').then(data => {
      setCatalog(data)
      setSelected(data.recent.find(id => id !== data.active && data.projects.some(project => project.id === id)) || data.active)
    }).catch(error => setError(error.message))
  }, [])

  async function open(action: 'initialize' | 'restore') {
    if (pending || busy) return
    setBusy(true)
    setError('')
    try {
      opened(await request<T>('/api/workspaces/' + action, json(action === 'initialize' ? { name } : { id: selected })))
    } catch (error) {
      setError(error instanceof Error ? error.message : '项目未打开，请重试。')
    } finally {
      setBusy(false)
    }
  }

  const recent = (catalog?.recent || []).flatMap(id => catalog?.projects.filter(item => item.id === id) || []).slice(0, 6)
  const other = catalog?.projects.filter(item => !recent.some(project => project.id === item.id)) || []
  const choice = catalog?.projects.find(item => item.id === selected)
  function option(project: Workspace) {
    return <option key={project.id} value={project.id}>
      {project.name}{project.createdAt ? ' · ' + displayDate.format(new Date(project.createdAt)) : ''}
      {project.id === catalog?.active ? '（当前）' : ''}
    </option>
  }

  return <Dialog title="项目记录" close={() => { if (!busy) close() }} wide>
    <p>当前项目 <strong>{workspace.name}</strong></p>
    {pending && <p className="warning">请先完成当前操作并保存草稿，再初始化或恢复项目。</p>}
    {error && <p className="warning" role="alert">{error}</p>}
    {catalog && <section className="workspace-record-section">
      <h3>最近记录</h3>
      <div className="run-controls">
        <label>项目目录
          <select value={selected} disabled={busy} onChange={e => setSelected(e.target.value)}>
            <optgroup label="最近打开">{recent.map(option)}</optgroup>
            {other.length > 0 && <optgroup label="其他项目">{other.map(option)}</optgroup>}
          </select>
        </label>
        <button className="button primary" disabled={busy || pending || !choice || selected === catalog.active}
          onClick={() => void open('restore')}><FolderOpen size={16}/>恢复并展示</button>
      </div>
      {choice && <p className="template-help workspace-record-path"><code>{choice.path}</code></p>}
    </section>}
    <form className="workspace-record-section" onSubmit={e => { e.preventDefault(); void open('initialize') }}>
      <h3>新项目</h3>
      <div className="run-controls">
        <label>项目名称 <input value={name} maxLength={80} disabled={busy || pending} placeholder="可选" onChange={e => setName(e.target.value)}/></label>
        <button className="button" disabled={busy || pending || !catalog}><Plus size={16}/>初始化项目</button>
      </div>
      <p className="template-help">在记录目录创建空白项目，已保存的项目仍可随时打开。</p>
    </form>
  </Dialog>
}
