import { diffArrays } from 'diff'

const tokens = text => text.match(/\d+(?:[.，,]\d+)*(?:%|％|个百分点|年|天|万元|人)?|[\s\S]/gu) || []

/** @returns {{ value: string, changed: boolean }[]} */
export function revisedParts(before = undefined, value = '') {
  if (before === undefined || before === value) return [{ value, changed: false }]
  const difference = diffArrays(tokens(before), tokens(value), { maxEditLength: 1000 })
  if (!difference) return [{ value, changed: true }]
  return difference.filter(part => !part.removed).map(part => ({
    value: part.value.join(''), changed: Boolean(part.added),
  }))
}
