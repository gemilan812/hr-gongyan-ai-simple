import { useEffect, useRef, useState } from 'react'
import { ArrowDownToLine, BookOpen, FileText, Image, LoaderCircle, Plus, Search, Trash2, UploadCloud } from 'lucide-react'
import { date, json, request, workspaceLink } from './api.ts'
import { AutoTextarea, Dialog, StatusNotice, type Notice } from './ui.tsx'
import { topics } from './schema.ts'

type Excerpt = { location: string; text: string }
export type LibraryDoc = {
  id: string; title: string; name: string; note: string; topic: string; changed: string; revision: number
  mime: string; ext: string; size: number; count: number; warning: string; ready: boolean; preview: boolean; manual: boolean
  match?: Excerpt | null
}
type Details = LibraryDoc & { manualText: string; excerpts: Excerpt[] }
const fileTypes = '.xlsx,.docx,.pdf,.pptx,.png,.jpg,.jpeg,.webp,.heic,.heif,.tiff,.tif,.txt,.md,.csv'
const endpoint = '/api/library'
const documentURL = (id: string) => endpoint + '/' + id
export const referenceURL = (id: string) => workspaceLink(documentURL(id) + '/file')
const size = (amount: number) => amount >= 1048576 ? (amount / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.ceil(amount / 1024)) + ' KB'
const topicName = (id: string) => topics.find(topic => topic.id === id)?.name || '通用资料'

function LibraryEditor({ detail, close, updated }: { detail: Details; close: () => void; updated: (message: string) => Promise<void> }) {
  const [title, setTitle] = useState(detail.title)
  const [topic, setTopic] = useState(detail.topic)
  const [note, setNote] = useState(detail.note)
  const [manual, setManual] = useState(detail.manualText)
  const [notice, setNotice] = useState<Notice>()
  const [busy, setBusy] = useState('')
  const [visible, setVisible] = useState(10)
  const [search, setSearch] = useState('')
  const replacement = useRef<HTMLInputElement>(null)
  const changed = title !== detail.title || topic !== detail.topic || note !== detail.note || manual !== detail.manualText
  const filtered = detail.excerpts.filter(chunk => !search.trim() ||
    (chunk.location + ' ' + chunk.text).toLowerCase().includes(search.trim().toLowerCase()))
  function safeClose() {
    if (!busy && (!changed || window.confirm('退出资料详情并放弃未保存的修改？'))) close()
  }
  async function perform(label: string, operation: () => Promise<unknown>, message: string) {
    if (busy) return
    setBusy(label)
    setNotice(undefined)
    try { await operation(); close(); await updated(message) }
    catch (error) { setNotice({ message: error instanceof Error ? error.message : '操作未完成，请重试。', error: true }) }
    finally { setBusy('') }
  }
  return <Dialog title="资料详情" close={safeClose} wide>
    {notice && <StatusNotice notice={notice} close={() => setNotice(undefined)}/>}
    {busy && <div className="working" role="status"><LoaderCircle className="spin" size={17}/>{busy}</div>}
    <div className="library-file-actions">
      <span><FileText size={16}/>{detail.name} · {size(detail.size)}</span>
      <a className="button compact" href={referenceURL(detail.id)}><ArrowDownToLine size={15}/>下载原文件</a>
      <button className="button compact" disabled={Boolean(busy)} onClick={() => {
        if (window.confirm('替换原文件会重新提取正文，并清空此文件的手工摘录及未保存调整。继续替换？')) replacement.current?.click()
      }}>替换文件</button>
      <input ref={replacement} hidden type="file" accept={fileTypes} onChange={e => {
        const file = e.target.files?.[0]
        e.target.value = ''
        if (file) void perform('正在提取新文件', () => request(documentURL(detail.id) + '/file?' + new URLSearchParams({
          revision: String(detail.revision), file: file.name,
        }), { method: 'POST', body: file }), '资料文件已替换。')
      }}/>
    </div>
    {detail.preview && <img className="reference-image" src={workspaceLink(documentURL(detail.id) + '/preview?rev=' + detail.revision)} alt={detail.title}/>}
    <form className="reference-form" onSubmit={e => {
      e.preventDefault()
      void perform('正在保存资料', () => request(documentURL(detail.id), json({
        revision: detail.revision, title, note, topic, manual,
      }, 'PATCH')), '资料已更新。')
    }}>
      <div className="reference-fields">
        <label>资料名称<input value={title} required maxLength={250} disabled={Boolean(busy)} onChange={e => setTitle(e.target.value)}/></label>
        <label>关联议题<select value={topic} onChange={e => setTopic(e.target.value)} disabled={Boolean(busy)}>
          <option value="">通用资料</option>{topics.map(item => <option key={item.id} value={item.id}>{item.name}</option>)}
        </select></label>
      </div>
      <label>资料说明<AutoTextarea rows={2} value={note} maxLength={1500} disabled={Boolean(busy)} onChange={e => setNote(e.target.value)} placeholder="可记录来源、适用范围或版本"/></label>
      <label>可引用的手工摘录<AutoTextarea rows={3} value={manual} maxLength={12000} disabled={Boolean(busy)} onChange={e => setManual(e.target.value)} placeholder="可补录扫描件、图表或遗漏的关键文字，建议注明页码"/></label>
      <div className="reference-form-footer">
        <button className="button danger compact" type="button" disabled={Boolean(busy)} onClick={() => {
          if (window.confirm('删除「' + detail.title + '」及本机保存的原文件？')) {
            void perform('正在删除资料', () => request(documentURL(detail.id) + '?revision=' + detail.revision, { method: 'DELETE' }), '资料已删除。')
          }
        }}><Trash2 size={15}/>删除资料</button>
        <button className="button primary" type="submit" disabled={!changed || Boolean(busy)}>保存修改</button>
      </div>
    </form>
    <section className="reference-excerpts">
      <div className="panel-heading"><h3>提取正文 <span className="count">{detail.count}</span></h3>
        {!!detail.count && <label className="search"><Search size={16}/><input aria-label="查找资料正文" value={search} placeholder="查找正文" onChange={e => { setSearch(e.target.value); setVisible(10) }}/></label>}
      </div>
      {detail.warning && <p className="warning">{detail.warning}</p>}
      {filtered.slice(0, visible).map((excerpt, i) => <article key={i} className="reference-excerpt">
        <strong>{excerpt.location}</strong><p>{excerpt.text}</p>
      </article>)}
      {visible < filtered.length && <button className="button compact" onClick={() => setVisible(visible + 15)}>查看更多片段</button>}
      {detail.count > 0 && !filtered.length && <p className="empty-inline">没有找到匹配的文字。</p>}
    </section>
  </Dialog>
}

export function Library({ documents, update, flags }: {
  documents: LibraryDoc[]; update: (items: LibraryDoc[]) => void; flags: (dirty: boolean, busy: boolean) => void
}) {
  const [query, setQuery] = useState('')
  const [topic, setTopic] = useState('')
  const [searchResults, setSearchResults] = useState<LibraryDoc[]>([])
  const [notice, setNotice] = useState<Notice>()
  const [busy, setBusy] = useState('')
  useEffect(() => { flags(false, Boolean(busy)) }, [flags, busy])
  const [detail, setDetail] = useState<Details>()
  const [dragging, setDragging] = useState(false)
  const input = useRef<HTMLInputElement>(null)
  const filtered = Boolean(query.trim() || topic)
  useEffect(() => {
    if (!filtered) return
    const signal = new AbortController()
    const options = new URLSearchParams({ q: query.trim(), topic })
    const timer = window.setTimeout(() => {
      request<LibraryDoc[]>(endpoint + '?' + options, { signal: signal.signal }).then(setSearchResults).catch(error => {
        if (!signal.signal.aborted) setNotice({ message: error.message, error: true })
      })
    }, 140)
    return () => { signal.abort(); window.clearTimeout(timer) }
  }, [query, topic, documents, filtered])

  async function refresh(message: string, error = false) {
    update(await request<LibraryDoc[]>(endpoint))
    setNotice({ message, error })
  }
  async function upload(files: FileList | File[]) {
    if (busy || !files.length) return
    let accepted = 0
    const errors: string[] = []
    try {
      for (const [i, file] of Array.from(files).entries()) {
        setBusy('正在处理 ' + (i + 1) + ' / ' + files.length + ' · ' + file.name)
        try {
          await request(endpoint + '?' + new URLSearchParams({ file: file.name }), { method: 'POST', body: file })
          accepted++
        } catch (error) {
          errors.push(file.name + '：' + (error instanceof Error ? error.message : '上传失败。'))
        }
      }
      await refresh([accepted ? '已添加 ' + accepted + ' 份资料。' : '', ...errors].filter(Boolean).join(' '), Boolean(errors.length))
    } catch {
      setNotice({ message: '资料列表刷新失败，请重新打开资料库。', error: true })
    } finally {
      setBusy('')
    }
  }
  const items = filtered ? searchResults : documents
  return <div className="desk library-page">
    <section className="hero summary-hero">
      <div><div className="hero-kicker">研讨成果工作台</div><h1>资料库</h1><p>管理本机参考文件和文字摘录，供各小组润色时引用。</p></div>
      <div className="hero-status"><div className="status-caption">可供 AI 参考</div><strong>{documents.filter(item => item.ready).length} / {documents.length}</strong></div>
    </section>
    {notice && <StatusNotice notice={notice} close={() => setNotice(undefined)}/>}
    <section className="panel library-panel">
      <div className="panel-heading">
        <div className="card-title"><div className="tile"><BookOpen size={20}/></div><div><h2>参考资料</h2><p>Excel、Word、PDF、PPTX、图片或纯文本，单个最多 25 MB。</p></div></div>
        <button className="button primary" disabled={Boolean(busy)} onClick={() => input.current?.click()}><Plus size={17}/>上传资料</button>
        <input ref={input} type="file" multiple hidden accept={fileTypes} onChange={e => { if (e.target.files) void upload(Array.from(e.target.files)); e.target.value = '' }}/>
      </div>
      {busy && <div className="working" role="status"><LoaderCircle className="spin" size={17}/>{busy}</div>}
      <div className={'library-content' + (dragging ? ' dragging' : '')} onDragOver={e => { e.preventDefault(); if (!busy) setDragging(true) }}
        onDragLeave={e => { if (!e.currentTarget.contains(e.relatedTarget as Node)) setDragging(false) }}
        onDrop={e => { e.preventDefault(); setDragging(false); void upload(e.dataTransfer.files) }}>
        <div className="library-toolbar">
          <label className="search"><Search size={16}/><input aria-label="搜索资料" value={query} placeholder="搜索名称、说明或正文" onChange={e => setQuery(e.target.value)}/></label>
          <label className="sr-only" htmlFor="library-topic-filter">按议题筛选</label>
          <select id="library-topic-filter" value={topic} onChange={e => setTopic(e.target.value)}>
            <option value="">全部议题</option>{topics.map(item => <option key={item.id} value={item.id}>{item.name}</option>)}
          </select>
        </div>
        {items.length ? <div className="library-items">{items.map(item => <div className="library-row" key={item.id}>
          <div className="tile">{item.mime.startsWith('image/') ? <Image size={18}/> : <FileText size={18}/>}</div>
          <div className="library-title"><button className="plain-link" onClick={() => request<Details>(documentURL(item.id)).then(setDetail).catch(error =>
            setNotice({ message: error.message, error: true }))}>{item.title}</button>
            <small>{[item.name, topicName(item.topic), size(item.size), date(item.changed)].join(' · ')}</small>
            {item.match && <p>{item.match.location} · {item.match.text}</p>}</div>
          <span className={'badge ' + (item.ready ? 'received' : 'pending')}><i/>{item.ready ? '可引用' : '可补录摘录'}</span>
          <a className="button compact" href={referenceURL(item.id)} aria-label={'下载 ' + item.title}><ArrowDownToLine size={15}/>下载</a>
        </div>)}</div> : <div className="library-empty">
          <UploadCloud size={26}/><strong>{filtered ? '没有找到匹配的资料' : '将参考文件拖到此处，或点击上传资料'}</strong>
        </div>}
      </div>
    </section>
    {detail && <LibraryEditor key={detail.id + detail.revision} detail={detail} close={() => setDetail(undefined)} updated={refresh}/>}
  </div>
}
