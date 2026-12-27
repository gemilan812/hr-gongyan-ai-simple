import { randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readdirSync, readFileSync } from 'node:fs'
import { join } from 'node:path'
import { Problem } from './import-templates.mjs'
import { writeProjectFile } from './run-records.mjs'

const initialId = 'default'
const idPattern = /^[a-z0-9][a-z0-9-]{0,79}$/
const readJson = file => JSON.parse(readFileSync(file, 'utf8'))

export function openWorkspaces(directory, openProject) {
  const root = join(directory, 'runs', 'projects')
  const registry = join(directory, 'runs', 'workspaces.json')
  const initial = { id: initialId, name: '初始工作区', path: 'data/' }
  let history = existsSync(registry) ? readJson(registry) : { active: initialId, recent: [initialId] }
  let selected = open(history.active)

  function describe(id) {
    const folder = join(root, id)
    const info = readJson(join(folder, 'record.json'))
    return { id, name: info.name, createdAt: info.createdAt, path: 'data/runs/projects/' + id + '/' }
  }

  function open(id) {
    if (id === initialId) return { ...openProject(directory), info: initial, token: randomUUID() }
    if (typeof id !== 'string' || !idPattern.test(id) || !existsSync(join(root, id, 'record.json'))) {
      throw new Problem(404, '找不到这个项目记录。请选择列表里的记录。')
    }
    const folder = join(root, id)
    if (!existsSync(join(folder, 'project.json'))) throw new Problem(409, '这个项目的保存文件已缺失，请核对记录目录。')
    return { ...openProject(folder), info: describe(id), token: randomUUID() }
  }

  function activate(next) {
    const id = next.info.id
    const updated = { active: id, recent: [id, ...history.recent.filter(previous => previous !== id)].slice(0, 10) }
    writeProjectFile(registry, updated)
    history = updated
    selected = next
    return selected
  }

  return {
    current: () => selected,
    list() {
      const projects = [initial]
      if (existsSync(root)) {
        for (const entry of readdirSync(root, { withFileTypes: true })) {
          if (!entry.isDirectory() || !idPattern.test(entry.name) || entry.name === initialId) continue
          if (!existsSync(join(root, entry.name, 'project.json')) || !existsSync(join(root, entry.name, 'record.json'))) continue
          projects.push(describe(entry.name))
        }
      }
      projects.sort((a, b) => (b.createdAt || '').localeCompare(a.createdAt || ''))
      return { active: selected.info.id, recent: history.recent, projects }
    },
    restore(id) {
      if (id === selected.info.id) return selected
      return activate(open(id))
    },
    initialize(name) {
      const createdAt = new Date().toISOString()
      const id = createdAt.replace(/[:.]/g, '-').toLowerCase() + '-' + randomUUID()
      const folder = join(root, id)
      mkdirSync(folder, { mode: 0o700, recursive: true })
      const project = openProject(folder)
      // The metadata marks the workspace as selectable after initialization succeeds.
      writeProjectFile(join(folder, 'record.json'), { name: name || '研讨项目', createdAt })
      return activate({ ...project, info: describe(id), token: randomUUID() })
    },
  }
}
