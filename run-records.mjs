import { randomUUID } from 'node:crypto'
import { appendFileSync, existsSync, linkSync, mkdirSync, readdirSync, readFileSync, renameSync, unlinkSync, writeFileSync } from 'node:fs'
import { join } from 'node:path'

const runIdPattern = /^\d{4}-\d{2}-\d{2}T\d{2}-\d{2}-\d{2}-\d{3}Z_[\da-f-]{36}$/

export function writeProjectFile(file, value, { create = false } = {}) {
  const temporary = file + '.' + randomUUID() + '.tmp'
  try {
    writeFileSync(temporary, JSON.stringify(value), { mode: 0o600, flag: 'wx' })
    if (create) linkSync(temporary, file)
    else renameSync(temporary, file)
    return true
  } catch (error) {
    if (create && error.code === 'EEXIST') return false
    throw error
  } finally {
    if (existsSync(temporary)) unlinkSync(temporary)
  }
}

export function createRunRecords(dataDirectory) {
  const startedAt = new Date().toISOString()
  const id = startedAt.replace(/[:.]/g, '-') + '_' + randomUUID()
  const root = join(dataDirectory, 'runs')
  const folder = join(root, id)
  const journal = join(folder, 'events.jsonl')
  mkdirSync(folder, { mode: 0o700, recursive: true })

  function append(event, details) {
    appendFileSync(journal, JSON.stringify({ at: new Date().toISOString(), event, ...details }) + '\n', { mode: 0o600 })
  }
  // Require a writable journal when opening the project.
  append('start', { startedAt, pid: process.pid })

  return {
    id,
    note(event, details) {
      try {
        append(event, details)
        return true
      } catch {
        // The project write has already succeeded. Do not retry or roll it back.
        console.error('本次运行的记录写入失败，请检查 data/runs 的存储空间及权限。')
        return false
      }
    },
    recentRuns() {
      return readdirSync(root, { withFileTypes: true }).filter(entry => entry.isDirectory() && runIdPattern.test(entry.name))
        .map(entry => entry.name).sort().reverse().slice(0, 30)
        .map(id => ({ id, startedAt: id.slice(0, 11) + id.slice(11, 19).replaceAll('-', ':') + '.' + id.slice(20, 24) }))
    },
    events(runId) {
      if (!runIdPattern.test(runId)) return null
      const file = join(root, runId, 'events.jsonl')
      if (!existsSync(file)) return null
      return readFileSync(file, 'utf8').trimEnd().split('\n').slice(-100).flatMap(line => {
        try { return [JSON.parse(line)] }
        catch { return [] }
      })
    },
    snapshot(groups, workspace) {
      const savedAt = new Date().toISOString()
      const file = 'snapshot-' + savedAt.replace(/[:.]/g, '-') + '_' + randomUUID() + '.json'
      writeProjectFile(join(folder, file), { savedAt, workspace, groups })
      return { savedAt, file, recorded: this.note('snapshot', { file, workspace }) }
    },
  }
}
