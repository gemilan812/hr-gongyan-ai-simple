export const initialSpeakers = 9
export const speakerLines = [...Array.from({ length: initialSpeakers }, (_, i) => '（发言人' + (i + 1) + '）：（发言内容）'), '小组结论：'].join('\n')
export const inlineHint = '把「发言人1」改成姓名，保留姓名两侧的括号。把「（发言内容）」换成原话，未用行可保留。在末行填写小组结论。'

const discussionColumns: Record<string, number> = {
  position: 1, vision: 0, battle: 0, journey: 2, pain: 1, scan: 1, gap: 2, work: 1,
}

export function isDiscussionCell(table: string, column: number, fixed: boolean) {
  return !fixed && discussionColumns[table] === column
}
