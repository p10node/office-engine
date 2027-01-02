/** Numbers added up without the noise of their binary digits: the figures of the status bar. */

/** what a number is counted in, by its decimals: wholes, cents … up to 12 decimals */
const STEPS = [0, 2, 4, 6, 7, 8, 9, 10, 11, 12].map((places) => ({ unit: 10 ** places, more: 10n ** BigInt(12 - places) }))

/** a sum of doubles that carries along what each addition rounds away (Neumaier's way) */
class Carried {
  sum = 0
  lost = 0
  add(x: number): void {
    const s = this.sum + x
    this.lost += Math.abs(this.sum) >= Math.abs(x) ? this.sum - s + x : x - s + this.sum
    this.sum = s
  }
}

/**
 * The sum of numbers as they are written: 0.1, 0.2 and -0.3 are 0, and 0.0000001 beside a billion is not lost. A number
 * of up to 12 decimals is counted in whole units of its last decimal, which a double holds exactly. What is left (a
 * third, 1E-20) is added as it is; of that the last digits are noise, and a sum no larger than they are is 0.
 */
export class ExactSum {
  private units = STEPS.map(() => new Carried())
  private rest = new Carried()
  /** the size of all that is in `rest`, and of the largest of it */
  private size = 0
  private largest = 0

  /** whether `x` was added: not one that takes the sum past the largest number there is */
  add(x: number): boolean {
    const a = Math.abs(x)
    if (a < 1e21)
      for (let i = 0; i < STEPS.length; i++) {
        const { unit } = STEPS[i]
        const n = i ? Math.round(x * unit) : x
        if (i && Math.abs(n) > Number.MAX_SAFE_INTEGER) break
        if (i ? n / unit === x : Number.isInteger(x)) {
          this.units[i].add(n)
          return true
        }
      }
    if (!Number.isFinite(this.rest.sum + x)) return false
    this.rest.add(x)
    this.size += a
    this.largest = Math.max(this.largest, a)
    return true
  }

  get total(): number {
    let all = 0n
    STEPS.forEach(({ more }, i) => (all += (BigInt(this.units[i].sum) + BigInt(this.units[i].lost)) * more))
    const counted = Number(`${all}e-12`)
    if (!this.size) return counted
    const sum = Number.isFinite(this.rest.sum + this.rest.lost) ? this.rest.sum + this.rest.lost : this.rest.sum
    const total = counted + sum
    // (half of its last binary digit is open in each of them, and a few digits in one that was computed: 1.1-1 in a cell)
    return Math.abs(total) <= this.size * 2 ** -53 + this.largest * 2 ** -49 ? 0 : total
  }
}
