import type { Field, Layouts, Values } from './schema.ts'

export function metricNames(canvas: Values, layouts: Layouts = {}) {
  return (layouts.metric?.rows || ['1', '2', '3', '4']).map(id => ({
    id, label: (canvas['metric-' + id + '-1'] || '').trim().replace(/\r?\n/g, ' '),
  })).filter(item => item.label)
}

type Cell = { text: string; before?: string }
type AnnualRow = { label: string; cells: Cell[] }

// Use the canvas labels in their original order. A missing value never moves another
// indicator into its row. Unstructured manual lines are kept intact as free text.
export function annualRows(years: Field[], values: Values, labels: string[], highlights: Values = {}): AnnualRow[] {
  const names = [...new Set(labels)]
  const ordered = [...names].sort((a, b) => b.length - a.length)
  function split(text: string) {
    const counts = new Map<string, number>()
    const rows = new Map<string, { label: string; text: string }>()
    for (const line of text.split(/\r?\n/).map(s => s.trim()).filter(Boolean)) {
      const known = ordered.find(name => line.startsWith(name) && /^(\s|[：:]|$)/.test(line.slice(name.length)))
      const fallback = /^(.+?)(?:\s+|(?=[：:]))(?=[：:]*\s*[+\-−≤≥<>约]?\s*[\d０-９])/.exec(line)
      const label = known || fallback?.[1] || ''
      const occurrence = counts.get(label) || 0
      counts.set(label, occurrence + 1)
      rows.set(JSON.stringify([label, occurrence]), { label, text: line.slice(label.length).trim() })
    }
    return rows
  }
  const columns = years.map(({ id }) => ({
    current: split(values[id] || ''),
    before: Object.hasOwn(highlights, id) ? split(highlights[id]) : undefined,
  }))
  const keys = new Map(columns.flatMap(column => [...column.current].map(([key, item]) => [key, item.label] as const)))
  const rank = (label: string) => names.includes(label) ? names.indexOf(label) : names.length
  const rows = [...keys].sort((a, b) => rank(a[1]) - rank(b[1])).map(([key, label]) => ({
    label,
    cells: columns.map(({ current, before }) => ({
      text: current.get(key)?.text || '',
      before: before ? before.get(key)?.text || '' : undefined,
    })),
  }))
  return rows.length ? rows : [{ label: '', cells: years.map(() => ({ text: '', before: undefined })) }]
}

// A recorder's structural tag is useful while editing but redundant under a report heading.
export const reportText = (value: string) => value.replace(/^小组结论[：:][ \t]*(?=\S)/gm, '')
