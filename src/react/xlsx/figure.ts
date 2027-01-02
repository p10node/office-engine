import { formatNumber, type Strings } from '../strings'

/**
 * A sum or an average of cells without a number format, as the status bar writes it: with at least ten significant
 * digits, or six decimals, so far as it has them. Only digits that are right: a double has 15 of them, and a whole
 * number up to 2^53 all its own. What is too small or too large to be written out is in the scientific form of a cell.
 */
export function figureText(s: Strings, v: number): string {
  const a = Math.abs(v)
  const x = a >= 1e15 && a <= Number.MAX_SAFE_INTEGER ? Math.round(v) : Number(v.toPrecision(15))
  if (!Number.isFinite(x) || x === 0) return formatNumber(s, x || 0)
  const [mantissa, exponent] = Math.abs(x).toExponential().split('e')
  const e = Number(exponent)
  const digits = mantissa.replace('.', '').length
  // (0.0000003, but 1.23E-07: what a cell has room for)
  const small = e < -4 && digits - e > 10
  // (past 2^53 the last digits are not known, unless the 15 that are say all)
  if (small || a >= 1e21 || (a > Number.MAX_SAFE_INTEGER && x !== v)) {
    const [m, p] = x.toExponential(Math.min(digits - 1, small ? 9 : 14)).split('e')
    return `${formatNumber(s, Number(m), { maximumFractionDigits: 14 })}E${p[0]}${p.slice(1).padStart(2, '0')}`
  }
  return formatNumber(s, x, { useGrouping: true, maximumFractionDigits: Math.max(6, 9 - e) })
}
