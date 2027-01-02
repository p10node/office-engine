/**
 * `list.splice(at, count, ...items)`, however many items there are: each of them is an argument of that call, and the
 * stack holds some 60,000 in a worker, fewer than a long text file has lines. (`items` is not `list` itself)
 */
export function spliceIn<T>(list: T[], at: number, count: number, items: readonly T[]): T[] {
  if (items.length < 100) return list.splice(at, count, ...items)
  const behind = list.splice(at)
  const out = behind.splice(0, count)
  for (const part of [items, behind]) for (const x of part) list.push(x)
  return out
}
