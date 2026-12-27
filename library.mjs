import { spawn, execFile } from 'node:child_process'
import { randomUUID } from 'node:crypto'
import { existsSync, mkdirSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { stat, rename, rm } from 'node:fs/promises'
import { join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { promisify, TextDecoder } from 'node:util'
import { Problem, readOfficeReference } from './import-templates.mjs'
import { topics } from './src/schema.ts'

export const libraryUploadLimit = 25 * 1024 * 1024
const maxExtracted = 120000
const source = fileURLToPath(new URL('./native/read-reference.m', import.meta.url))
const exec = promisify(execFile)
const mimes = {
  xlsx: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
  docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  pptx: 'application/vnd.openxmlformats-officedocument.presentationml.presentation',
  pdf: 'application/pdf', png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', webp: 'image/webp',
  tiff: 'image/tiff', tif: 'image/tiff', heic: 'image/heic', heif: 'image/heif',
  txt: 'text/plain; charset=utf-8', md: 'text/markdown; charset=utf-8', csv: 'text/csv; charset=utf-8',
}
const office = new Set(['xlsx', 'docx', 'pptx'])
const inline = new Set(['png', 'jpg', 'jpeg', 'webp'])
const normalize = value => String(value).normalize('NFKC').toLocaleLowerCase().trim()
const date = () => new Date().toISOString()

function kindOf(buffer, name) {
  const ext = /\.([a-z0-9]+)$/i.exec(name)?.[1].toLowerCase()
  if (!Object.hasOwn(mimes, ext)) throw new Problem(400, '请选择 Excel .xlsx、Word .docx、PDF、PPTX、图片或纯文本资料。')
  const hex = buffer.toString('hex', 0, 12)
  const ascii = buffer.toString('ascii', 0, 16)
  const mime = mimes[ext]
  const valid = office.has(ext) ? hex.startsWith('504b0304') :
    ext === 'pdf' ? buffer.subarray(0, 1024).includes('%PDF-') :
    ext === 'png' ? hex.startsWith('89504e470d0a1a0a') :
    ext === 'jpg' || ext === 'jpeg' ? hex.startsWith('ffd8ff') :
    ext === 'webp' ? ascii.startsWith('RIFF') && ascii.slice(8, 12) === 'WEBP' :
    ext === 'tif' || ext === 'tiff' ? hex.startsWith('49492a00') || hex.startsWith('4d4d002a') :
    ext === 'heic' || ext === 'heif' ? ascii.slice(4, 8) === 'ftyp' :
    buffer.length > 0
  if (!valid) throw new Problem(400, '文件内容与扩展名不符或文件为空。')
  return { ext, mime, preview: inline.has(ext) }
}

function runExtractor(binary, args, buffer, timeout = 95000) {
  return new Promise((resolve, reject) => {
    const process = spawn(binary, args, { timeout, killSignal: 'SIGKILL', windowsHide: true, stdio: ['pipe', 'pipe', 'ignore'] })
    const chunks = []
    let size = 0
    process.stdout.on('data', chunk => {
      size += chunk.length
      if (size > 3 * 1024 * 1024) process.kill('SIGKILL')
      else chunks.push(chunk)
    })
    process.stdin.on('error', () => {})
    process.once('error', reject)
    process.once('close', code => {
      if (code === 0) resolve(Buffer.concat(chunks).toString('utf8'))
      else reject(Error('Extraction stopped'))
    })
    process.stdin.end(buffer)
  })
}

function nativeReader(directory) {
  let build
  const binary = join(directory, '.reference-reader-' + process.arch)
  async function prepare() {
    const current = await stat(binary).catch(() => null)
    if (current && current.mtimeMs >= (await stat(source)).mtimeMs) return binary
    if (!build) {
      const staging = binary + '-' + randomUUID()
      build = (async () => {
        try {
          mkdirSync(directory, { recursive: true, mode: 0o700 })
          await exec('/usr/bin/clang', [
            '-fobjc-arc', '-O2', source, '-framework', 'Foundation', '-framework', 'Vision',
            '-framework', 'ImageIO', '-framework', 'PDFKit', '-framework', 'CoreGraphics', '-o', staging,
          ], { timeout: 30000 })
          await rename(staging, binary)
          return binary
        } finally {
          await rm(staging, { force: true })
        }
      })().finally(() => { build = undefined })
    }
    return build
  }
  return async (buffer, pdf) => {
    const program = await prepare()
    return JSON.parse(await runExtractor(program, [pdf ? 'pdf' : 'image'], buffer))
  }
}

function decode(buffer) {
  if (buffer[0] === 0xff && buffer[1] === 0xfe) return new TextDecoder('utf-16le', { fatal: true }).decode(buffer)
  if (buffer[0] === 0xfe && buffer[1] === 0xff) return new TextDecoder('utf-16be', { fatal: true }).decode(buffer)
  try { return new TextDecoder('utf-8', { fatal: true }).decode(buffer) }
  catch { return new TextDecoder('gb18030', { fatal: true }).decode(buffer) }
}

function indexParts(parts) {
  const chunks = []
  let chars = 0
  for (const part of parts) {
    const value = part.text.replace(/\r\n?/g, '\n').replace(/[\u0000-\u0008\u000b-\u001f]/g, '').trim()
    if (!value) continue
    const clipped = value.slice(0, maxExtracted - chars)
    for (let start = 0; start < clipped.length; start += 1100) {
      const text = clipped.slice(start, start + 1100)
      const previous = chunks.at(-1)
      if (previous && previous.text.length + text.length < 900) {
        previous.text += '\n[' + part.location + '] ' + text
      } else {
        chunks.push({ location: part.location, text })
      }
    }
    chars += clipped.length
    if (chars >= maxExtracted) break
  }
  return { chunks, capped: chars >= maxExtracted }
}

async function extract(buffer, ext, runNative) {
  let parts
  let warning = ''
  try {
    if (office.has(ext)) {
      parts = await readOfficeReference(buffer, ext)
    } else if (['txt', 'md', 'csv'].includes(ext)) {
      const string = decode(buffer)
      if (string.includes('\u0000')) throw new Problem(400, '文本资料包含无效字符。')
      parts = string.split(/\r?\n/).flatMap((text, i) => text.trim() ? [{ location: '第 ' + (i + 1) + ' 行', text }] : [])
    } else if (process.platform === 'darwin') {
      const extraction = await runNative(buffer, ext === 'pdf')
      parts = extraction.parts
      warning = extraction.warning
    } else if (ext === 'pdf') {
      const text = await runExtractor('pdftotext', ['-layout', '-enc', 'UTF-8', '-', '-'], buffer)
      parts = text.split('\f').map((text, i) => ({ location: '第 ' + (i + 1) + ' 页', text }))
    } else {
      const text = await runExtractor('tesseract', ['stdin', 'stdout', '-l', 'chi_sim+eng'], buffer)
      parts = [{ location: '图片 OCR', text }]
      warning = '请核对图片 OCR 识别文字。'
    }
  } catch (error) {
    return { chunks: [], warning: error instanceof Problem ? error.message :
      '未能自动提取文字。已保存原文件，可在资料详情补录摘录。' }
  }
  const { chunks, capped } = indexParts(parts)
  if (capped) warning = '已提取前 12 万字。其余内容可在原文件核对，或补录所需摘录。'
  return { chunks, warning: warning || (chunks.length ? '' : '没有提取到文字，可在资料详情补录摘录。') }
}

export function libraryFilename(name) {
  const valid = String(name || '').split(/[\\/]/).at(-1).replace(/[\u0000-\u001f\u007f]/g, '').trim().slice(-250)
  if (!valid) throw new Problem(400, '请选择要上传的资料文件。')
  return valid
}

export function createLibrary(directory) {
  const manifest = join(directory, 'index.json')
  const files = join(directory, 'files')
  const runNative = nativeReader(directory)
  let items = existsSync(manifest) ? JSON.parse(readFileSync(manifest, 'utf8')) : []
  if (!Array.isArray(items)) throw Error('资料库目录格式无效，请检查 data/library/index.json。')

  const summary = ({ id, name, title, note, topic, changed, revision, mime, ext, size, chunks, manual, warning, preview }) =>
    ({ id, name, title, note, topic, changed, revision, mime, ext, size, count: chunks.length, manual: Boolean(manual), warning, preview, ready: Boolean(chunks.length || manual) })

  function find(id) {
    const item = items.find(entry => entry.id === id)
    if (!item) throw new Problem(404, '资料不存在或已删除。')
    return item
  }

  function check(id, revision) {
    const item = find(id)
    if (item.revision !== revision) throw new Problem(409, '资料已更新，请重新打开后再编辑。')
    return item
  }

  function commit(updated) {
    const temporary = manifest + '-' + randomUUID()
    try {
      mkdirSync(directory, { recursive: true, mode: 0o700 })
      writeFileSync(temporary, JSON.stringify(updated), { mode: 0o600, flag: 'wx' })
      renameSync(temporary, manifest)
    } catch {
      throw new Problem(507, '资料库保存失败，请检查本机存储空间和权限。')
    } finally {
      rmSync(temporary, { force: true })
    }
    items = updated
  }

  function discard(file) {
    try { rmSync(join(files, file), { force: true }) }
    catch (error) { console.error('资料库文件清理失败', error.code) }
  }

  return {
    list(query = '', selectedTopic = '') {
      const terms = normalize(query).split(/\s+/).filter(Boolean)
      return items.filter(item => !selectedTopic || selectedTopic === item.topic)
        .map(item => {
          if (!terms.length) return summary(item)
          const match = item.chunks.find(chunk => terms.some(term => normalize(chunk.text).includes(term)))
          const source = normalize([item.title, item.name, item.note, item.manual, ...item.chunks.map(chunk => chunk.location + ' ' + chunk.text)].join(' '))
          return terms.every(term => source.includes(term)) ?
            { ...summary(item), match: match ? { location: match.location, text: match.text.slice(0, 165) } : null } : null
        }).filter(Boolean).sort((a, b) => b.changed.localeCompare(a.changed))
    },
    detail(id) {
      const item = find(id)
      return { ...summary(item), manualText: item.manual, excerpts: item.chunks }
    },
    original(id) {
      const item = find(id)
      return { ...summary(item), path: join(files, item.file) }
    },
    getReferences(ids) {
      const use = ids === undefined ? items.filter(item => item.chunks.length || item.manual) :
        [...new Set(ids)].map(id => find(id))
      if (use.some(item => !item.chunks.length && !item.manual)) {
        throw new Problem(409, '勾选的资料没有可引用的文字。请补录摘录或取消勾选。')
      }
      return use
    },
    async upload(name, buffer, replacement) {
      if (replacement) check(replacement.id, replacement.revision)
      const type = kindOf(buffer, name)
      const extraction = await extract(buffer, type.ext, runNative)
      const existing = replacement ? check(replacement.id, replacement.revision) : null
      const id = existing?.id || randomUUID()
      const file = randomUUID()
      const updated = {
        id, revision: (existing?.revision || 0) + 1, file, name,
        title: existing?.title || name.replace(/\.[^.]+$/, '') || name,
        note: existing?.note || '', topic: existing?.topic || '', size: buffer.length,
        manual: '', changed: date(), ...type, ...extraction,
      }
      try {
        mkdirSync(files, { recursive: true, mode: 0o700 })
        writeFileSync(join(files, file), buffer, { mode: 0o600, flag: 'wx' })
        commit(existing ? items.map(item => item.id === id ? updated : item) : [...items, updated])
      } catch (error) {
        discard(file)
        if (error instanceof Problem) throw error
        throw new Problem(507, '写入原文件失败，请检查本机资料库存储空间。')
      }
      if (existing) discard(existing.file)
      return summary(updated)
    },
    edit(id, { revision, title, note, topic, manual }) {
      const item = check(id, revision)
      if (typeof title !== 'string' || !title.trim() || title.trim().length > 250 ||
          typeof note !== 'string' || note.length > 1500 || typeof manual !== 'string' || manual.length > 12000 ||
          (topic !== '' && !topics.some(entry => entry.id === topic))) {
        throw new Problem(400, '资料信息无效，请检查标题、议题和摘录。')
      }
      const next = { ...item, title: title.trim(), note: note.trim(), topic, manual: manual.trim(), revision: item.revision + 1, changed: date() }
      commit(items.map(item => item.id === id ? next : item))
      return summary(next)
    },
    remove(id, revision) {
      const item = check(id, revision)
      commit(items.filter(entry => entry.id !== id))
      discard(item.file)
    },
  }
}
