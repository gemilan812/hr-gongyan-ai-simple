export const axes = [
  [{ key: 'y', label: '纵轴名称' }, { key: 'x', label: '横轴名称' }],
  [{ key: 'yHigh', label: '纵轴上端' }, { key: 'yLow', label: '纵轴下端' }],
  [{ key: 'xLow', label: '横轴左端' }, { key: 'xHigh', label: '横轴右端' }],
] as const
export const positions = ['左上', '右上', '左下', '右下'] as const
export type Matrix = {
  id: string; name: string; heading?: string; hint: string; guidance?: { title: string; text: string }[]
  axis: Record<typeof axes[number][number]['key'], string>
  titles: string[]
  colors: string[]
  examples?: string[]
}
export const matrices: Matrix[] = [
  {
    id: 'strategy', name: '战略取舍四象限', heading: '战略举措如何形成取舍', hint: '可选参考工具：先考虑安全合规与重大风险，再比较战略价值和可行性',
    axis: { y: '战略价值', yHigh: '高', yLow: '低', x: '实施可行性（低至高）', xLow: '低', xHigh: '高' },
    titles: ['战略培育', '优先突破', '暂缓实施', '快速改善'],
    colors: ['F2E8D2', 'DAEBDD', 'EEEEEE', 'DDE8F2'],
    examples: ['高价值、低可行性\n补齐能力，先试点', '高价值、高可行性\n集中资源，重点推进',
      '低价值、低可行性\n不列入当前重点', '低价值、高可行性\n纳入日常经营改善'],
    guidance: [
      { title: '评价标准', text: '战略契合度、客户价值、经营贡献、创新程度及实施可行性' },
      { title: '优先选择', text: '聚焦2—3项关键举措，记录有分歧或待验证的问题。' },
      { title: '底线要求', text: '不以其他维度的高分抵消安全、合规和重大风险；涉及投资须按权限履行论证决策。' },
    ],
  },
  {
    id: 'priority', name: '2×2决策矩阵', hint: '2X2决策矩阵是一种对不同问题进行优先级排序的方法，通过比较问题的两个属性，将问题放入矩阵不同的位置，能直观地将问题进行分类。',
    axis: { y: '重要性', yHigh: '重要', yLow: '不重要', x: '紧急程度', xLow: '不紧急', xHigh: '紧急' },
    titles: ['规划着做', '马上去做', '尽量不去做', '授权/推动别人做'],
    colors: ['D7E6FB', 'FFE3C9', 'E3E4E7', 'E4F4CB'],
    guidance: [
      { title: '特点与使用时机', text: '一些问题要素出来之后，如果要再继续进行聚焦，作出决策，先对哪个因素采取行动，可以使用2X2矩阵完成对这些要素的综合评估。' },
      { title: '示例', text: '成本高低&质量好坏\n见效快慢&收益大小' },
    ],
  },
]
type AxisKey = keyof Matrix['axis']
type DiagramCell = {
  span: number; key?: AxisKey | string; quadrant?: number; marker?: '▲' | '►'
  east?: boolean; south?: boolean; atBottom?: boolean; align?: 'left' | 'center' | 'right'
}
const c = (span: number, options: Omit<DiagramCell, 'span'> = {}): DiagramCell => ({ span, ...options })
const quadrant = (i: number, key?: string, south = false) => c(2, {
  quadrant: i, key, east: i % 2 === 0, south,
})
export const matrixDiagramStart = 4
export const matrixDiagramWidths = [144, 340, 38, 38, 340, 124, 20]
export const matrixDiagram = [
  { height: 21, cells: [c(2), c(2, { marker: '▲', atBottom: true, align: 'center' }), c(3, { key: 'y' })] },
  { height: 23, cells: [c(3, { east: true }), c(4, { key: 'yHigh' })] },
  { height: 26, cells: [c(1), quadrant(0, 'title0'), quadrant(1, 'title1'), c(2)] },
  { height: 110, cells: [c(1, { key: 'xLow', atBottom: true, align: 'right' }), quadrant(0, 'entry0'), quadrant(1, 'entry1'), c(2, { key: 'xHigh', atBottom: true })] },
  { height: 7, cells: [c(1, { south: true }), quadrant(0, undefined, true), quadrant(1, undefined, true), c(1, { south: true }), c(1, { marker: '►', align: 'left' })] },
  { height: 7, cells: [c(1), quadrant(2), quadrant(3), c(1), c(1)] },
  { height: 26, cells: [c(1), quadrant(2, 'title2'), quadrant(3, 'title3'), c(2)] },
  { height: 110, cells: [c(1), quadrant(2, 'entry2'), quadrant(3, 'entry3'), c(2)] },
  { height: 23, cells: [c(3, { east: true }), c(4, { key: 'yLow' })] },
  { height: 28, cells: [c(1), c(4, { key: 'x', align: 'center' }), c(2)] },
]
export function wordMatrixDiagram(matrix: Matrix) {
  if (matrix.id === 'priority') return matrixDiagram
  return [
    { height: 22, cells: [c(3, { key: 'y' }), c(4)] },
    { height: 24, cells: [c(1, { key: 'yHigh', align: 'right' }), quadrant(0, 'title0'), quadrant(1, 'title1'), c(2)] },
    { height: 22, cells: [c(1), c(2, { quadrant: 0, key: 'example0', align: 'center' }), c(2, { quadrant: 1, key: 'example1', align: 'center' }), c(2)] },
    { height: 76, cells: [c(1), c(2, { quadrant: 0, key: 'entry0' }), c(2, { quadrant: 1, key: 'entry1' }), c(2)] },
    { height: 24, cells: [c(1), c(2, { quadrant: 2, key: 'title2' }), c(2, { quadrant: 3, key: 'title3' }), c(2)] },
    { height: 22, cells: [c(1), c(2, { quadrant: 2, key: 'example2', align: 'center' }), c(2, { quadrant: 3, key: 'example3', align: 'center' }), c(2)] },
    { height: 76, cells: [c(1, { key: 'yLow', atBottom: true, align: 'right' }), c(2, { quadrant: 2, key: 'entry2' }), c(2, { quadrant: 3, key: 'entry3' }), c(2)] },
    { height: 24, cells: [c(1), c(1, { key: 'xLow' }), c(3, { key: 'x', align: 'center' }), c(2, { key: 'xHigh', align: 'right' })] },
  ]
}
export function wordMatrixValue(matrix: Matrix, key: string) {
  if (key.startsWith('example')) return matrix.examples?.[Number(key.slice(7))] || ''
  return key.startsWith('entry') ? '' : matrixInitial(matrix, key)
}
export function matrixInitial(matrix: Matrix, key: string): string {
  if (key.startsWith('title')) return matrix.titles[Number(key.slice(5))]
  if (key.startsWith('entry')) return matrix.examples?.[Number(key.slice(5))] || ''
  return matrix.axis[key as AxisKey] || ''
}

export const matrixId = (matrix: Matrix, key: string) => 'matrix-' + matrix.id + '-' + key
export function matrixFields(matrix: Matrix) {
  return [
    ...axes.flat().map(axis => ({
      id: matrixId(matrix, axis.key), label: axis.label, fallback: matrix.axis[axis.key], entry: false,
    })),
    ...positions.flatMap((position, i) => [
      { id: matrixId(matrix, 'title' + i), label: position + '象限标题', fallback: matrix.titles[i], entry: false },
      { id: matrixId(matrix, 'entry' + i), label: position + '象限内容', fallback: '', entry: true },
    ]),
  ]
}
export const toolNames = matrices.map(matrix => matrix.name)
