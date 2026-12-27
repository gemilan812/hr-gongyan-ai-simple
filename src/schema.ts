export const groups = ['第一组', '第二组', '第三组', '第四组', '第五组', '第六组', '第七组', '第八组']
const ordinals = ['一', '二', '三', '四']
const years = ['2027年', '2028年', '2029年', '2030年']
const positioning = ['2030年战略愿景及发展定位', '重点业务及市场布局', '重点做什么', '放弃或减少什么']
const supports = ['组织保障', '人才保障', '机制保障', '资源保障', '数字化保障']
export const canvasTabs = ['画布一', '画布二', '画布三']

export type Topic = { id: string; name: string; members: number[]; pages: number[]; result: string; page: number; kind: 'business' | 'service' | 'safety' }
export const topics: Topic[] = [
  { id: 'gas', name: '城燃主业', members: [0, 1], pages: [2, 3, 4], result: '“十五五”战略屋', page: 18, kind: 'business' },
  { id: 'energy', name: '综合能源', members: [2, 3], pages: [5, 6, 7], result: '“十五五”战略屋', page: 19, kind: 'business' },
  { id: 'services', name: '综合服务', members: [4, 5], pages: [8, 9, 10], result: '“十五五”战略屋', page: 20, kind: 'business' },
  { id: 'experience', name: '优质服务', members: [6], pages: [11, 12, 13], result: '客户体验改善全景图', page: 21, kind: 'service' },
  { id: 'safety', name: '安全管理', members: [7], pages: [14, 15, 16], result: '安全管理攻坚图', page: 22, kind: 'safety' },
]
export const topicFor = (group: number) => topics.find(topic => topic.members.includes(group))!
export const sourceFileFor = (topic: Topic, part: string, format: string) =>
  topic.id + '-' + part + '.' + format
export const templateName = (topic: Topic, part: string, format: string) =>
  topic.name + '－' + (part === 'all' ? '研讨画布填报模板' : canvasTabs[Number(part) - 1] + '填报模板') + '.' + format
export const templateCode = (topic: Topic, part: string, version = 6) => 'GY-' + version + '/' + topic.id + '/' + part
export const speechTab = '发言记录'
export const speechHeadings = ['关联画布／工具', '发言人姓名', '发言内容']
export type Speech = { id: string; scope: string; speaker?: string; content: string; upload: string; field?: string; fieldLabel?: string }
export const metadataLabels = ['模板编号', '研讨议题', '研讨小组', '分记录员']
export type Values = Record<string, string>
type Column = { label: string; width: number }
type Cell = { id: string; fixed: boolean; initial: string; label: string; col: number; row: number }
export type Table = { key: string; title: string; columns: Column[]; rows: Cell[][]; excelHeader: number }
export type Canvas = { title: string; hint: string; lead?: string; questions?: string[]; tab: string; page: number; tables: Table[] }
type TableSpec = { key: string; title?: string; headings: string[]; widths: number[]; entries: number | string[]; defaults?: 'fixed' | 'placeholder'; start?: number }

function makeTable(spec: TableSpec): Table {
  const firstRows = typeof spec.entries === 'number' ? Array<string>(spec.entries).fill('') : spec.entries
  const labeledRows = typeof spec.entries !== 'number'
  return {
    key: spec.key,
    title: spec.title || '',
    excelHeader: spec.start || 5,
    columns: spec.headings.map((label, i) => ({ label, width: spec.widths[i] })),
    rows: firstRows.map((initial, row) => spec.headings.map((heading, col) => ({
      id: spec.key + '-' + (row + 1) + '-' + (col + 1),
      fixed: col === 0 && spec.defaults === 'fixed',
      initial: col === 0 ? initial : '',
      label: (labeledRows ? initial : '第' + (row + 1) + '行') + ' · ' + heading,
      row,
      col,
    }))),
  }
}
const goalTable = (label: string): TableSpec => ({
  key: 'vision', headings: [label], widths: [100], entries: 1,
})
const battleNames = ordinals.map(n => '必赢之仗' + n)
const businessPlans: Record<string, [string, string, string]> = {
  gas: ['先明确2030年目标，再倒推各年度阶段性目标，兼顾经营结果、业务驱动和能力建设等方面。', '建议聚焦3—5场真正决定战略成败的必赢之仗。', '每项重点工作能够对应前一轮确定的必赢之仗。'],
  energy: ['明确发展定位、业务规模、经营质量及年度发展节奏，先定2030年目标，再倒推各年度目标。', '找到制约业务规模化发展的核心突破口。建议聚焦3—5场真正决定战略成败的必赢之仗。', '明确重点项目、市场突破及能力建设任务。'],
  services: ['明确业务规模、客户价值及经营效益目标，先定2030年目标，再倒推各年度目标。', '聚焦产品、渠道、客户运营等关键突破方向。建议聚焦3—5场真正决定战略成败的必赢之仗。', '明确年度重点产品、渠道任务及能力提升举措。'],
}
export function canvases(topic: Topic): Canvas[] {
  let first: [string, string, TableSpec[]]
  let second: [string, string, TableSpec[]]
  let actionHint: string
  let actionCount: number
  if (topic.kind === 'business') {
    const [goalHint, battleHint, workHint] = businessPlans[topic.id]
    first = ['2030年战略目标及阶段性目标分解', goalHint, [
      { key: 'position', title: '① 明确战略定位与战略选择', headings: ['研讨内容', '研讨成果'], widths: [27, 73], entries: positioning, defaults: 'fixed', start: 6 },
      { key: 'metric', title: '② 分解阶段性目标', headings: ['核心指标', '2026年预计完成', ...years], widths: [24, 16, 15, 15, 15, 15], entries: ordinals.map(n => '指标' + n), defaults: 'placeholder', start: 14 },
    ]]
    second = ['关键成功因素与必赢之仗', battleHint, [
      { key: 'battle', headings: ['关键成功因素', '必赢之仗', '2030年取胜标准与贡献', '2027年阶段性成果'], widths: [23, 22, 31, 24], entries: 4 },
    ]]
    actionHint = workHint
    actionCount = 4
  } else if (topic.kind === 'service') {
    first = ['客户体验愿景及高频问题识别', '我们希望客户如何评价无锡华润燃气？', [
      goalTable('客户体验愿景'),
      { key: 'journey', headings: ['客户接触场景', '客户期望', '当前体验痛点', '事实或数据依据', '是否重点改善'], widths: [16, 19, 26, 26, 13], entries: ['咨询报装', '安装通气', '日常用气', '安检维修', '投诉处理', '其他场景'], defaults: 'fixed', start: 9 },
    ]]
    second = ['核心问题根因分析及改善举措', '运用5Why分析法、鱼骨图，逐项追问问题的根本原因。建议重点选择客户感知强烈、发生频率较高、具有系统性改善价值的3—5个核心问题。', [
      { key: 'pain', headings: ['核心问题', '根本原因', '改善举措', '预期改善效果', '成功评价标准'], widths: [20, 22, 24, 17, 17], entries: ['问题一', '问题二', '问题三'], defaults: 'placeholder' },
    ]]
    actionHint = '围绕核心问题及改善举措，明确客户能够实际感知的改善成果。'
    actionCount = 3
  } else {
    first = ['安全管理短板识别', '我们希望达到怎样的本质安全水平？', [
      goalTable('安全管理目标'),
      { key: 'scan', headings: ['分析维度', '短板描述', '事实或数据依据', '影响程度', '优先级'], widths: [18, 27, 29, 14, 12], entries: ['责任与制度', '设备设施', '管网与场站', '用户端安全', '第三方施工', '应急管理', '承包商管理', '培训与文化', '数字化管理', '合规管理'], defaults: 'fixed', start: 9 },
    ]]
    second = ['核心短板及攻坚举措', '围绕核心短板，分析根本原因，明确攻坚举措、预期成果及衡量标准。', [
      { key: 'gap', headings: ['短板类别', '核心短板', '根本原因', '攻坚举措', '预期成果及衡量标准'], widths: [14, 21, 21, 22, 22], entries: ['主短板', '关键短板一', '关键短板二'], defaults: 'fixed' },
    ]]
    actionHint = '围绕1个主短板和2个关键短板，明确年度攻坚任务。'
    actionCount = 3
  }
  const third: [string, string, TableSpec[]] = ['2027年重点工作', actionHint + '关键举措明确具体做什么、如何做。评价指标体现年度成果，能够衡量工作成效。', [
    { key: 'work', headings: ['重点工作', '关键举措', '评价指标'], widths: [29, 44, 27], entries: actionCount },
  ]]
  return [first, second, third].map(([title, hint, specs], i) => {
    const tables = specs.map(makeTable)
    if (topic.kind === 'business' && i === 1) {
      tables[0].rows.forEach((row, j) => {
        row[1].initial = battleNames[j]
        row.forEach(cell => { cell.label = battleNames[j] + ' · ' + tables[0].columns[cell.col].label })
      })
    }
    const questions = topic.kind === 'business' && i === 1 ? [
      '如果这场仗没有打赢，2030年战略目标能否实现？',
      '这场仗是否需要集中资源、跨部门协同或突破现有能力？',
      '如何判断这场仗最终取得了胜利？',
    ] : undefined
    const lead = i === 1 ? topic.kind === 'business' ? '战略目标 → 现状差距 → 关键成功因素 → 候选战役 → 必赢之仗'
      : topic.kind === 'safety' ? '1个主短板 + 2个关键短板' : undefined : undefined
    return { title, hint, lead, questions, tab: canvasTabs[i], page: topic.pages[i], tables }
  })
}

export type TableLayout = { columns: { key: string; label: string }[]; rows: string[] }
export type Layouts = Record<string, TableLayout>

export function defaultLayout(table: Table): TableLayout {
  return {
    columns: table.columns.map((column, i) => ({ key: String(i + 1), label: column.label })),
    rows: table.rows.map((_, i) => String(i + 1)),
  }
}

export const cellId = (table: Table, row: string, col: string) => table.key + '-' + row + '-' + col
export function defaultCell(table: Table, row: string, col: string) {
  return table.rows[Number(row) - 1]?.[Number(col) - 1]
}
export function cellText(table: Table, row: string, col: string, values: Values) {
  const original = defaultCell(table, row, col)
  return values[cellId(table, row, col)] ?? (original?.fixed ? original.initial : '')
}
export function canvasCells(canvas: Canvas, layouts: Layouts = {}) {
  return canvas.tables.flatMap(table => {
    const layout = layouts[table.key] || defaultLayout(table)
    return layout.rows.flatMap((row, i) => layout.columns.map(column => {
      const original = defaultCell(table, row, column.key)
      return {
        id: cellId(table, row, column.key),
        label: original && column.label === table.columns[Number(column.key) - 1]?.label
          ? original.label
          : '第' + (i + 1) + '行 · ' + column.label,
        fallback: original?.fixed ? original.initial : '',
      }
    }))
  })
}

export type Field = { id: string; label: string; limit: number; hint?: string }
type Block = { title: string; fields: Field[]; titleField?: Field }
export type Report = { aim: Field; years: Field[]; cards: Block[]; footer: Field[] }
const field = (id: string, label: string, limit = 100): Field => ({ id, label, limit })
export function reportSchema(topic: Topic): Report {
  if (topic.kind === 'business') {
    return {
      aim: field('aim', positioning[0], 105),
      years: years.map((label, i) => field('y' + (i + 1), label, 125)),
      cards: battleNames.slice(0, 4).map((title, i) => ({
        title,
        titleField: field('p' + i + 'name', '战役名称', 24),
        fields: [
          field('p' + i + 'focus', '核心突破方向', 44),
          field('p' + i + 'action', '关键战略举措', 60),
          field('p' + i + 'win', '2030年取胜标准与贡献', 60),
        ],
      })),
      footer: supports.map((label, i) => ({ ...field('s' + i, label, 42), hint: [
        '组织模式、协同机制', '专业人才、能力建设', '激励机制、管理机制', '资金、项目及渠道资源', '系统、数据、技术能力',
      ][i] })),
    }
  }
  const service = topic.kind === 'service'
  const cardTitles = service ? ['核心痛点一', '核心痛点二', '核心痛点三'] : ['核心攻坚方向', '关键攻坚方向一', '关键攻坚方向二']
  return {
    aim: field('aim', service ? '客户体验愿景' : '安全管理目标', 105),
    years: [],
    cards: cardTitles.map((title, i) => ({
      title,
      titleField: service ? field('p' + i + 'name', '痛点名称', 28) : undefined,
      fields: [
        field('p' + i + 'current', service ? '客户当前感受' : i === 0 ? '最大管理短板' : '关键管理短板', 38),
        field('p' + i + 'cause', service ? '根本原因' : '深层次原因', 48),
        field('p' + i + 'action', service ? '系统改善举措' : i === 0 ? '核心攻坚举措' : '重点改善举措', 62),
        field('p' + i + 'effect', service ? '预期体验变化' : '预期突破成果', 45),
        field('p' + i + 'standard', service ? '成功评价标准' : '成功衡量标准', 45),
      ],
    })),
    footer: [field('work', '2027年重点行动', 180), field('measure', '评价指标', 155)],
  }
}

export function reportFields(topic: Topic): Field[] {
  const { aim, years, cards, footer } = reportSchema(topic)
  return [aim, ...years, ...cards.flatMap(card => [...(card.titleField ? [card.titleField] : []), ...card.fields]), ...footer]
}

export type Change = { area: 'canvas' | 'result'; id: string; value: string; before?: string; refs: string[]; kind: '润色' | '整理' | '补缺' | '推断'; note: string }
export type Remark = { text: string; refs: string[]; template?: string; reference?: string }
export type Analysis = {
  supports?: { id: string; value: string; refs: string[] }[]
  policy?: 'wording-only' | 'wording-with-supports'; remarks?: Remark[]; issues?: string[]; changes: Change[]
  documents?: { id: string; revision: number; title: string; used: boolean }[]
  sources?: Record<string, { location: string; text: string; title: string; file: string; doc?: string }>
}
export type Upload = { id: string; format: 'xlsx' | 'docx'; file: string; at: string; recorder: string }
export type Imported = Omit<Upload, 'id'> & { id?: string; original: Values; layouts: Layouts }
export type Submission = { at: string; values: Values; revision: number; notes?: string; highlights?: Values; metrics?: string[] }
export type Group = {
  revision: number
  updatedAt: string
  inputs: Record<string, Imported>
  uploads: Upload[]
  speeches: Speech[]
  canvas: Values
  layouts: Layouts
  result: Values
  notes: string
  highlights: Values
  analysis: Analysis | null
  analysisStale: boolean
  submission: Submission | null
  changedSinceSubmit: boolean
}
export const hasValues = (values: Values) => Object.values(values).some(v => v.trim())
export const missing = (topic: Topic, values: Values) => reportFields(topic).filter(({ id }) => !values[id]?.trim())
export const coreReady = (topic: Topic, values: Values) => {
  const { aim, cards } = reportSchema(topic)
  return Boolean(values[aim.id]?.trim() && cards.some(card =>
    Boolean((card.titleField && values[card.titleField.id]?.trim()) || values[card.fields[0].id]?.trim())))
}
