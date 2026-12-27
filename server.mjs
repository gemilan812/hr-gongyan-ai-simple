import { createServer } from 'node:http'
import { mkdirSync, readFileSync, writeFileSync, unlinkSync, existsSync, createReadStream } from 'node:fs'
import { resolve, join } from 'node:path'
import { randomUUID } from 'node:crypto'
import { parseEnv } from 'node:util'
import { fileURLToPath } from 'node:url'
import { spawn } from 'node:child_process'
import {
  groups, topics, topicFor, canvases, canvasCells, defaultLayout, reportFields, sourceFileFor, templateName, hasValues, coreReady, missing,
} from './src/schema.ts'
import { Problem, maxUpload, parseTemplate } from './import-templates.mjs'
import { analyze, extractReport } from './ai.mjs'
import { makePresentation } from './report.mjs'
import { metricNames } from './src/annual-targets.ts'
import { matrices, matrixFields } from './src/matrices.ts'
import { createLibrary, libraryFilename, libraryUploadLimit } from './library.mjs'
import { createRunRecords, writeProjectFile } from './run-records.mjs'
import { openWorkspaces } from './workspaces.mjs'

const root = fileURLToPath(new URL('.', import.meta.url))
const mime = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
}
const staticFiles = new Map([
  ['/workshop.png', ['workshop.png', 'image/png']],
  ['/', ['index.html', 'text/html; charset=utf-8']],
  ['/app.js', ['app.js', 'text/javascript; charset=utf-8']],
  ['/app.css', ['app.css', 'text/css; charset=utf-8']],
])
const now = () => new Date().toISOString()
const empty = () => ({
  revision: 0, updatedAt: '', inputs: {}, uploads: [], speeches: [], canvas: {}, layouts: {}, result: {}, notes: '', highlights: {}, analysis: null, analysisStale: false,
  submission: null, changedSinceSubmit: false,
})

function publicGroup(group) {
  return { ...group, speeches: group.speeches.map(({ speaker, ...speech }) => speech) }
}

function storage(directory) {
  const path = join(directory, 'project.json')
  const existing = existsSync(path) || !writeProjectFile(path, groups.map(empty), { create: true })
  let state = JSON.parse(readFileSync(path, 'utf8'))
  if (!Array.isArray(state) || state.length !== groups.length) throw Error('项目数据格式有误，请检查 data/project.json。')
  state = state.map(group => ({ ...empty(), ...group }))
  return {
    existing,
    read: () => state,
    commit(group, expected, patch) {
      const prior = state[group]
      if (expected !== prior.revision) throw new Problem(409, '当前小组已在另一个操作中更新。请刷新后重试。')
      const next = { ...prior, ...patch, revision: prior.revision + 1, updatedAt: now() }
      const all = state.with(group, next)
      try {
        writeProjectFile(path, all)
      } catch {
        throw new Problem(507, '本机项目保存失败，请检查数据目录权限和剩余空间。')
      }
      state = all
      return next
    },
  }
}

async function body(req, limit) {
  if (Number(req.headers['content-length']) > limit) {
    req.resume()
    throw new Problem(413, '文件超过上传限制。单个文件最多 ' + Math.floor(limit / 1024 / 1024) + ' MB。')
  }
  const chunks = []
  let size = 0
  for await (const chunk of req.iterator({ destroyOnReturn: false })) {
    size += chunk.length
    if (size > limit) {
      req.resume()
      throw new Problem(413, '内容超过接收限制。请缩小文件或精简文字。')
    }
    chunks.push(chunk)
  }
  return Buffer.concat(chunks)
}

async function json(req) {
  let value
  try { value = JSON.parse((await body(req, 2 * 1024 * 1024)).toString('utf8')) }
  catch (error) {
    if (error instanceof Problem) throw error
    throw new Problem(400, '请求格式无效。')
  }
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new Problem(400, '请求格式无效。')
  return value
}

function send(res, value, code = 200) {
  res.writeHead(code, { 'Content-Type': 'application/json; charset=utf-8' })
  res.end(JSON.stringify(value))
}

function fileDisposition(name) {
  return "attachment; filename*=UTF-8''" + encodeURIComponent(name).replace(/['()*]/g, char => '%' + char.charCodeAt(0).toString(16))
}
function download(res, contents, type, name) {
  res.writeHead(200, {
    'Content-Type': mime[type],
    'Content-Disposition': fileDisposition(name),
  })
  res.end(contents)
}

function replaceFields(data, allowed, keepEmpty = false, preserveText = false) {
  if (!data || typeof data !== 'object' || Array.isArray(data)) throw new Problem(400, '字段格式无效。')
  const ids = new Map(allowed.map(item => [item.id, item.fallback || '']))
  return Object.fromEntries(Object.entries(data).filter(([id, value]) => {
    if (!ids.has(id) || typeof value !== 'string' || value.length > 2000) throw new Problem(400, '字段无效或超过 2,000 字。')
    return keepEmpty || (preserveText ? value : value.trim()) !== ids.get(id)
  }).map(([id, value]) => [id, preserveText ? value : value.trim()]))
}

function validateLayouts(layouts, tables) {
  if (!layouts || typeof layouts !== 'object' || Array.isArray(layouts)) throw new Problem(400, '画布行列格式无效。')
  const key = /^(?:[1-9]\d{0,2}|x[a-z0-9]{1,40})$/
  const expected = new Map(tables.map(table => [table.key, table]))
  for (const [id, value] of Object.entries(layouts)) {
    if (!expected.has(id) || !Array.isArray(value?.rows) || !Array.isArray(value?.columns) ||
      value.rows.length > 120 || value.columns.length > 26 ||
      value.rows.some(row => typeof row !== 'string' || !key.test(row)) ||
      value.columns.some(col => !col || typeof col.key !== 'string' || !key.test(col.key) ||
        typeof col.label !== 'string' || !col.label.trim() || col.label.trim().length > 60) ||
      new Set(value.rows).size !== value.rows.length ||
      new Set(value.columns.map(col => col.key)).size !== value.columns.length ||
      new Set(value.columns.map(col => col.label.trim())).size !== value.columns.length) {
      throw new Problem(400, '请核对列名及表格结构。每张表支持 120 行、26 列，列名需唯一。')
    }
  }
  return Object.fromEntries([...expected].flatMap(([id, table]) => {
    const layout = layouts[id]
    if (!layout) return []
    const normalized = { columns: layout.columns.map(col => ({ key: col.key, label: col.label.trim() })), rows: layout.rows }
    return JSON.stringify(normalized) === JSON.stringify(defaultLayout(table)) ? [] : [[id, normalized]]
  }))
}

function sameValues(a, b) {
  const keys = Object.keys(a)
  return keys.length === Object.keys(b).length && keys.every(key => a[key] === b[key])
}

export function makeServer({ directory = join(root, 'data'), key = '', model = 'deepseek-flash', request = fetch,
  records = createRunRecords(directory) } = {}) {
  const workspaces = openWorkspaces(directory, folder => ({
    folder, store: storage(folder), library: createLibrary(join(folder, 'library')),
  }))
  const initial = workspaces.current()
  records.note('initialize', { existing: initial.store.existing, groups: groups.length, workspace: initial.info.id })
  const state = ({ store, library, info, token }) => ({
    groups: store.read().map(publicGroup), configured: Boolean(key), model, library: library.list(),
    workspace: info, workspaceToken: token,
  })
  let writes = 0
  const analyzing = new Set()
  const server = createServer(async (req, res) => {
    res.setHeader('Cache-Control', 'no-store')
    res.setHeader('X-Content-Type-Options', 'nosniff')
    res.setHeader('Content-Security-Policy', "default-src 'self'; style-src 'self' 'unsafe-inline'; img-src 'self' data:; frame-ancestors 'none'")
    let writing = false
    try {
      const host = req.headers.host
      if (!/^(?:127\.0\.0\.1|localhost)(?::\d+)?$/.test(host || '')) throw new Problem(403, '请从本机工作台地址访问。')
      if (req.method !== 'GET' && (req.headers['sec-fetch-site'] === 'cross-site' ||
          (req.headers.origin && req.headers.origin !== 'http://' + host))) throw new Problem(403, '请从本机工作台提交。')
      const url = new URL(req.url, 'http://' + host)
      const path = url.pathname
      const active = workspaces.current()
      const workspaceToken = req.headers['x-workspace-token'] || url.searchParams.get('workspaceToken')
      const usesProject = /^\/api\/(?:group\/|library(?:\/|$)|pptx$|runs\/snapshot$|workspaces\/)/.test(path)
      if (usesProject && ((workspaceToken && workspaceToken !== active.token) ||
          (!workspaceToken && req.method !== 'GET' &&
           (active !== initial || active.info.id !== 'default' || path.startsWith('/api/workspaces/'))))) {
        throw new Problem(409, '当前项目已切换。请刷新页面，再操作所选项目。')
      }
      if (req.method === 'GET' && path === '/api/workspaces') return send(res, workspaces.list())
      if (req.method === 'POST' && ['/api/workspaces/initialize', '/api/workspaces/restore'].includes(path)) {
        const input = await json(req)
        if (workspaces.current() !== active) throw new Problem(409, '当前项目已切换，请刷新页面。')
        if (writes) throw new Problem(409, '当前项目正在保存、导入或分析，请等待操作完成。')
        const initializing = path.endsWith('/initialize')
        const name = input.name ?? ''
        if (initializing && (typeof name !== 'string' || name.length > 80)) throw new Problem(400, '项目名称最多 80 字。')
        const next = initializing ? workspaces.initialize(name.trim()) : workspaces.restore(input.id)
        records.note(initializing ? 'workspace-create' : 'workspace-restore', { workspace: next.info.id })
        return send(res, state(next), initializing ? 201 : 200)
      }
      if (usesProject && req.method !== 'GET') {
        writes++
        writing = true
      }
      const { store, library, folder: projectFolder, info } = active
      if (req.method === 'GET' && staticFiles.has(path)) {
        const [file, type] = staticFiles.get(path)
        const data = readFileSync(join(root, 'web', file))
        res.writeHead(200, { 'Content-Type': type })
        return res.end(data)
      }
      if (req.method === 'GET' && path === '/api/state') return send(res, state(active))
      if (req.method === 'GET' && path === '/api/runs') {
        const selected = url.searchParams.get('run') || records.id
        const runs = records.recentRuns()
        if (!runs.some(run => run.id === selected)) throw new Problem(404, '找不到这次运行记录。')
        return send(res, { current: records.id, selected, runs, events: records.events(selected) || [] })
      }
      if (req.method === 'POST' && path === '/api/runs/snapshot') {
        try {
          return send(res, records.snapshot(store.read(), info.id), 201)
        } catch {
          throw new Problem(507, '保存项目快照失败，请检查 data/runs 的权限及剩余空间。')
        }
      }
      if (path === '/api/library') {
        if (req.method === 'GET') {
          return send(res, library.list(url.searchParams.get('q')?.slice(0, 200), url.searchParams.get('topic') || ''))
        }
        if (req.method === 'POST') {
          const name = libraryFilename(url.searchParams.get('file'))
          const result = await library.upload(name, await body(req, libraryUploadLimit))
          records.note('library-upload', { workspace: info.id })
          return send(res, result, 201)
        }
      }
      const reference = /^\/api\/library\/([0-9a-f-]{36})(?:\/(file|preview))?$/.exec(path)
      if (reference) {
        const [, id, suffix] = reference
        if (req.method === 'GET' && !suffix) return send(res, library.detail(id))
        if (req.method === 'GET' && suffix) {
          const item = library.original(id)
          if (suffix === 'preview' && !item.preview) throw new Problem(404, '该格式请下载原文件预览。')
          if (!existsSync(item.path)) throw new Problem(404, '本机原文件缺失，请重新上传。')
          if (suffix === 'file') res.setHeader('Content-Disposition', fileDisposition(item.name))
          res.writeHead(200, { 'Content-Type': item.mime, 'Content-Length': item.size })
          const file = createReadStream(item.path)
          file.once('error', () => res.destroy())
          return file.pipe(res)
        }
        if (req.method === 'POST' && suffix === 'file') {
          const name = libraryFilename(url.searchParams.get('file'))
          const result = await library.upload(name, await body(req, libraryUploadLimit),
            { id, revision: Number(url.searchParams.get('revision')) })
          records.note('library-replace', { workspace: info.id })
          return send(res, result)
        }
        if (req.method === 'PATCH' && !suffix) {
          const result = library.edit(id, await json(req))
          records.note('library-edit', { workspace: info.id })
          return send(res, result)
        }
        if (req.method === 'DELETE' && !suffix) {
          library.remove(id, Number(url.searchParams.get('revision')))
          records.note('library-delete', { workspace: info.id })
          return send(res, { removed: true })
        }
      }
      const template = /^\/api\/template\/([a-z]+)\/all\/(docx|xlsx)$/.exec(path)
      if (req.method === 'GET' && template) {
        const [, id] = template
        const topic = topics.find(topic => topic.id === id)
        if (!topic) throw new Problem(404, '未找到模板。')
        return download(res, readFileSync(join(root, 'templates', sourceFileFor(topic, 'all', template[2]))), template[2], templateName(topic, 'all', template[2]))
      }
      if (req.method === 'GET' && path === '/api/pptx') {
        const selected = url.searchParams.get('group')
        if (selected !== null && !/^[0-7]$/.test(selected)) throw new Problem(400, '小组参数无效。')
        const items = store.read().flatMap((item, group) =>
          item.submission && (selected === null || group === Number(selected))
            ? [{ topic: topicFor(group), group, ...item.submission, highlights: url.searchParams.get('changes') === '1' ? item.submission.highlights : {} }]
            : [])
        if (!items.length) throw new Problem(409, '请先审核提交成果。')
        const label = selected === null ? '研讨成果汇总' : groups[Number(selected)] + '－' + items[0].topic.name + items[0].topic.result
        return download(res, await makePresentation(items), 'pptx', label + '.pptx')
      }
      const speechInfo = /^\/api\/group\/([0-7])\/speech\/([0-9a-f-]{36})$/.exec(path)
      if (req.method === 'GET' && speechInfo) {
        const speech = store.read()[Number(speechInfo[1])].speeches.find(item => item.id === speechInfo[2])
        if (!speech) throw new Problem(404, '找不到这条发言记录。')
        return send(res, { speaker: speech.speaker })
      }
      const originalFile = /^\/api\/group\/([0-7])\/original\/([0-9a-f-]{36})$/.exec(path)
      if (req.method === 'GET' && originalFile) {
        const [, groupId, id] = originalFile
        const entry = store.read()[Number(groupId)].uploads.find(item => item.id === id)
        if (!entry) throw new Problem(404, '上传原件不存在。')
        const file = join(projectFolder, 'uploads', entry.id)
        if (!existsSync(file)) throw new Problem(404, '本机上传原件已缺失。')
        res.writeHead(200, { 'Content-Type': mime[entry.format], 'Content-Disposition': fileDisposition(entry.file) })
        const stream = createReadStream(file)
        stream.once('error', () => res.destroy())
        return stream.pipe(res)
      }
      const action = /^\/api\/group\/([0-7])\/(upload|save|extract|analyze|submit)$/.exec(path)
      if (req.method !== 'POST' || !action) throw new Problem(404, '未找到该功能。')
      const [, groupId, operation] = action
      const group = Number(groupId)
      const topic = topicFor(group)
      const previous = store.read()[group]
      const fields = canvases(topic)
      const commit = (revision, patch) => {
        const next = store.commit(group, revision, patch)
        records.note(operation, { group, revision: next.revision, workspace: info.id })
        return publicGroup(next)
      }
      if (operation === 'upload') {
        const version = url.searchParams.get('revision')
        if (version === null || Number(version) !== previous.revision) throw new Problem(409, '当前小组已更新。请刷新后重试。')
        const file = (url.searchParams.get('file') || '').split(/[\\/]/).at(-1).slice(-250)
        const buffer = await body(req, maxUpload)
        const { format, recorder, parts, speeches } = await parseTemplate(buffer, file, topic, group, { whole: true })
        const hasPriorMaterial = previous.uploads.length || Object.keys(previous.canvas).length || Object.keys(previous.layouts).length
        if (hasPriorMaterial && url.searchParams.get('replace') !== '1') {
          return send(res, { replacement: true, error: '本组已有材料，请确认是否整份替换。' }, 409)
        }
        const next = {}
        const inputs = {}
        const layouts = {}
        const entry = { id: randomUUID(), file, format, recorder, at: now() }
        for (const { canvas, values, original, layouts: importedLayouts } of parts) {
          Object.assign(layouts, importedLayouts)
          Object.assign(next, values)
          inputs[canvas] = { ...entry, original, layouts: importedLayouts }
        }
        const known = new Set()
        const added = speeches.flatMap(speech => {
          const key = JSON.stringify([speech.scope, speech.speaker, speech.content])
          if (!speech.field && known.has(key)) return []
          if (!speech.field) known.add(key)
          return [{ ...speech, id: randomUUID(), upload: entry.id }]
        })
        const folder = join(projectFolder, 'uploads')
        const saved = join(folder, entry.id)
        try {
          mkdirSync(folder, { recursive: true, mode: 0o700 })
          writeFileSync(saved, buffer, { mode: 0o600, flag: 'wx' })
          const committed = commit(Number(version), {
            inputs, uploads: [entry], speeches: added, canvas: next, layouts,
            analysisStale: Boolean(previous.analysis), changedSinceSubmit: Boolean(previous.submission),
          })
          return send(res, committed)
        } catch (error) {
          if (existsSync(saved) && !store.read()[group].uploads.some(item => item.id === entry.id)) unlinkSync(saved)
          if (error instanceof Problem) throw error
          throw new Problem(507, '上传原件保存失败，请检查本机存储空间或权限。')
        }
      }

      const input = await json(req)
      const revision = input.revision
      if (revision !== previous.revision) throw new Problem(409, '当前小组已在其他窗口更新。请刷新后重试。')
      if (operation === 'save') {
        const layouts = validateLayouts(input.layouts ?? previous.layouts, fields.flatMap(canvas => canvas.tables))
        const canvas = replaceFields(input.canvas,
          [...fields.flatMap(field => canvasCells(field, layouts)), ...matrices.flatMap(matrixFields)], false, true)
        const result = replaceFields(input.result, reportFields(topic))
        const rawNotes = input.notes ?? previous.notes
        if (typeof rawNotes !== 'string' || rawNotes.length > 12000) throw new Problem(400, '成果备注最多 12,000 字。')
        const notes = rawNotes.trim()
        const rawHighlights = replaceFields(input.highlights ?? previous.highlights, reportFields(topic), true)
        const highlights = Object.fromEntries(Object.entries(rawHighlights).filter(([id, value]) => result[id] && result[id] !== value))
        const canvasChanged = !sameValues(canvas, previous.canvas) || JSON.stringify(layouts) !== JSON.stringify(previous.layouts)
        if (!canvasChanged && sameValues(result, previous.result) && notes === previous.notes &&
            sameValues(highlights, previous.highlights)) return send(res, publicGroup(previous))
        return send(res, commit(revision, {
          canvas, layouts, result, notes, highlights,
          analysisStale: previous.analysisStale || (Boolean(previous.analysis) && canvasChanged && input.applied !== true),
          changedSinceSubmit: Boolean(previous.submission),
        }))
      }
      if (operation === 'extract') {
        if (!hasValues(previous.canvas)) throw new Problem(400, '请先上传或录入研讨画布。')
        const result = { ...extractReport(topic, previous.canvas, previous.layouts), ...previous.result }
        if (sameValues(result, previous.result)) return send(res, publicGroup(previous))
        return send(res, commit(revision, { result, changedSinceSubmit: Boolean(previous.submission) }))
      }
      if (operation === 'analyze') {
        if (!hasValues(previous.canvas) && !hasValues(previous.result) && !(topic.kind === 'business' && previous.speeches.length)) throw new Problem(400, '请先上传或录入本组研讨材料。')
        if (analyzing.has(group)) throw new Problem(409, '当前小组正在分析，请稍候。')
        analyzing.add(group)
        try {
          const ids = input.documents
          if (ids !== undefined && (!Array.isArray(ids) || ids.some(id => typeof id !== 'string'))) {
            throw new Problem(400, '请选择有效的资料库文件。')
          }
          const documents = library.getReferences(ids)
          const analysis = await analyze({ topic, group: previous, key, model, request, documents })
          const current = new Map(library.list().map(doc => [doc.id, doc.revision]))
          if (analysis.documents.some(doc => doc.used && current.get(doc.id) !== doc.revision)) {
            throw new Problem(409, '分析期间引用资料已更新，请重新润色。')
          }
          const result = { ...previous.result }
          const highlights = { ...previous.highlights }
          for (const { id, value } of analysis.supports) {
            if (result[id]?.trim()) continue
            result[id] = value
            highlights[id] = ''
          }
          return send(res, commit(revision, {
            analysis, analysisStale: false, result, highlights,
            changedSinceSubmit: previous.changedSinceSubmit || Boolean(previous.submission && analysis.supports.length),
          }))
        } finally {
          analyzing.delete(group)
        }
      }
      if (input.confirmed !== true || !coreReady(topic, previous.result) ||
          (missing(topic, previous.result).length && input.allowMissing !== true)) {
        throw new Problem(400, '请核对愿景、至少一个核心方向以及未填写的字段，再确认提交。')
      }
      return send(res, commit(revision, {
        submission: { at: now(), values: previous.result, notes: previous.notes, highlights: previous.highlights,
          metrics: metricNames(previous.canvas, previous.layouts).map(m => m.label), revision: revision + 1 },
        changedSinceSubmit: false,
      }))
    } catch (error) {
      if (!(error instanceof Problem)) console.error(error)
      if (!res.headersSent) send(res, { error: error instanceof Problem ? error.message : '本机服务处理失败，请重试。' }, error instanceof Problem ? error.status : 500)
      else res.end()
    } finally {
      if (writing) writes--
    }
  })
  server.once('listening', () => records.note('ready', { port: server.address().port }))
  server.once('close', () => records.note('stop'))
  server.on('error', error => records.note('service-error', { code: error.code === 'EADDRINUSE' ? 'EADDRINUSE' : 'SERVER_ERROR' }))
  return server
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  let records
  let stage = 'records'
  try {
    records = createRunRecords(join(root, 'data'))
    stage = 'configuration'
    const local = join(root, '.env')
    if (existsSync(local)) process.loadEnvFile(local)
    let key = (process.env.DEEPSEEK_API_KEY || '').trim()
    if (!key && process.env.DEEPSEEK_ENV_FILE) {
      const shared = resolve(root, process.env.DEEPSEEK_ENV_FILE)
      if (existsSync(shared)) key = (parseEnv(readFileSync(shared, 'utf8')).DEEPSEEK_API_KEY || '').trim()
      else console.warn('DeepSeek 配置文件未找到。可继续使用本机画布整理。')
    }
    const port = Number(process.env.PORT || 4320)
    if (!Number.isInteger(port) || port < 1024 || port > 65535) throw Error('PORT 应为 1024 至 65535 的整数')
    stage = 'build'
    if (!existsSync(join(root, 'web', 'app.js'))) await import('./build.mjs')
    stage = 'project'
    const server = makeServer({ records, key, model: process.env.DEEPSEEK_MODEL || 'deepseek-flash' })
    const url = 'http://127.0.0.1:' + port + '/'
    server.once('error', error => {
      console.error(error.code === 'EADDRINUSE' ? '端口 ' + port + ' 已被占用。可打开已有窗口或在 .env 设置 PORT。' : '本机服务启动失败。')
      process.exitCode = 1
    })
    server.listen(port, '127.0.0.1', () => {
      const stop = () => server.close()
      process.once('SIGINT', stop)
      process.once('SIGTERM', stop)
      server.once('close', () => {
        process.off('SIGINT', stop)
        process.off('SIGTERM', stop)
      })
      console.log('共研 AI 主记录员工作台  ' + url)
      console.log('运行记录  data/runs/' + records.id + '/events.jsonl')
      if (process.argv.includes('--open') && process.platform === 'darwin') spawn('/usr/bin/open', [url], { stdio: 'ignore' })
    })
  } catch {
    records?.note('startup-error', { stage })
    console.error({
      records: '无法创建运行记录，请检查 data/runs 的权限及剩余空间。',
      configuration: '无法加载本机配置，请检查 .env、引用文件及 PORT。',
      build: '无法构建工作台，请核对 Node.js 版本并运行 npm run build。',
      project: '无法初始化项目，请检查 data/project.json 和 data/library 的格式与权限。',
    }[stage])
    process.exitCode = 1
  }
}
