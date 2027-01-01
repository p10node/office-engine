import type { Merge } from '../../core/xlsx/types'

/** Places of a sheet as few blocks: those shown side by side in a row as one, down as far as the rows have the same ones. */
export class PlaceBlocks {
  readonly all: Merge[] = []
  private above = new Map<number, Merge>()
  private row: Merge[] = []
  private open = false

  /** every place shown of a row, from the first column on: whether it is one of them */
  place(r: number, c: number, on: boolean) {
    if (on && this.open) this.row[this.row.length - 1].c1 = c
    else if (on) this.row.push({ r0: r, c0: c, r1: r, c1: c })
    this.open = on
  }

  /** the row is through; the next one given is the one shown under it */
  endRow() {
    const here = new Map<number, Merge>()
    for (const b of this.row) {
      const over = this.above.get(b.c0)
      if (over?.c1 === b.c1) over.r1 = b.r1
      else this.all.push(b)
      here.set(b.c0, over?.c1 === b.c1 ? over : b)
    }
    this.above = here
    this.row = []
    this.open = false
  }
}
