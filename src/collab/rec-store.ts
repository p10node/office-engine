/** Bounded operation record store (seq id + op id lookup) shared by collab workers. */
export class RecStore<T extends { op: string }> {
  private recs = new Map<number, T>()
  private byOp = new Map<string, number>()
  private seq = 0

  constructor(private max: number) {}

  add(rec: T): number {
    const id = ++this.seq
    this.recs.set(id, rec)
    this.byOp.set(rec.op, id)
    if (this.recs.size > this.max) {
      const [old, r] = this.recs.entries().next().value as [number, T]
      this.recs.delete(old)
      if (this.byOp.get(r.op) === old) this.byOp.delete(r.op)
    }
    return id
  }

  forOp(opId: string): T | undefined {
    const id = this.byOp.get(opId)
    return id !== undefined ? this.recs.get(id) : undefined
  }

  take(id: number): T | undefined {
    const r = this.recs.get(id)
    if (!r) return undefined
    this.recs.delete(id)
    if (this.byOp.get(r.op) === id) this.byOp.delete(r.op)
    return r
  }

  clear() {
    this.recs.clear()
    this.byOp.clear()
  }
}
