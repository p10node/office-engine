/** The operators of a formula on two values. */
import { MAX_JOINED_TEXT } from '../limits'
import type { BinOp } from './parser'
import { ERR, FormulaError, type Value } from './types'
import { compare, settled, toNum, toStr } from './values'

/** `x` to the power of `y`, as `^` and POWER give it: an odd root of a negative number is one ((-8)^(1/3) is -2) (#1684) */
export function power(x: number, y: number): number {
  if (x < 0 && !Number.isInteger(y)) {
    const root = Math.round(1 / y)
    // (1/3 is no third: the root is what y is nearest to)
    if (root % 2 && 1 / root === y) return -Math.pow(-x, y)
  }
  return Math.pow(x, y)
}

/** `last`: the last operation of a formula, where a + or - leaves no noise of the binary digits (see `settled`) */
function arith(op: BinOp, x: number, y: number, last = false): Value {
  let r: number
  switch (op) {
    case '+':
      r = x + y
      if (last) r = settled(x, r)
      break
    case '-':
      r = x - y
      if (last) r = settled(x, r)
      break
    case '*':
      r = x * y
      break
    case '/':
      if (y === 0) return ERR.DIV0
      r = x / y
      break
    default:
      if (x === 0 && y === 0) return ERR.NUM
      if (x === 0 && y < 0) return ERR.DIV0
      r = power(x, y)
  }
  return Number.isFinite(r) ? r : ERR.NUM
}

export function binop(op: BinOp, a: Value, b: Value, last = false): Value {
  if (a instanceof FormulaError) return a
  if (b instanceof FormulaError) return b
  switch (op) {
    case '&': {
      // (the text may be longer than a cell holds while a formula works on it)
      const s = (toStr(a) as string) + (toStr(b) as string)
      return s.length > MAX_JOINED_TEXT ? ERR.VALUE : s
    }
    case '=':
      return compare(a, b) === 0
    case '<>':
      return compare(a, b) !== 0
    case '<':
      return compare(a, b) < 0
    case '>':
      return compare(a, b) > 0
    case '<=':
      return compare(a, b) <= 0
    case '>=':
      return compare(a, b) >= 0
  }
  const x = toNum(a)
  if (x instanceof FormulaError) return x
  const y = toNum(b)
  if (y instanceof FormulaError) return y
  return arith(op, x, y, last)
}
