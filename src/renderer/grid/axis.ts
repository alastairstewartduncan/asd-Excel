// Row or column positions with custom sizes and hidden rows/columns.

export class Axis {
  private idx: number[] = [];
  private prefix: number[] = [0];

  constructor(
    sizes: Map<number, number>,
    hidden: Set<number>,
    public readonly def: number,
    public readonly max: number,
    public readonly scale = 1,
  ) {
    const custom = new Map<number, number>();
    for (const [i, v] of sizes) custom.set(i, v);
    for (const i of hidden) custom.set(i, 0);
    this.idx = [...custom.keys()].sort((a, b) => a - b);
    let acc = 0;
    for (const i of this.idx) {
      acc += (custom.get(i)! - def) * scale;
      this.prefix.push(acc);
    }
    this.sizes = custom;
  }

  private sizes: Map<number, number>;

  /** Size of item i in screen pixels. */
  size(i: number): number {
    const s = this.sizes.get(i);
    return (s ?? this.def) * this.scale;
  }

  /** Start position of item i in screen pixels. */
  pos(i: number): number {
    // Count custom entries before i.
    let lo = 0;
    let hi = this.idx.length;
    while (lo < hi) {
      const mid = (lo + hi) >> 1;
      if (this.idx[mid] < i) lo = mid + 1;
      else hi = mid;
    }
    return i * this.def * this.scale + this.prefix[lo];
  }

  /** The item at a pixel position (clamped). */
  at(px: number): number {
    if (px <= 0) return 0;
    let lo = 0;
    let hi = this.max - 1;
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1;
      if (this.pos(mid) <= px) lo = mid;
      else hi = mid - 1;
    }
    // Skip hidden items.
    while (lo < this.max - 1 && this.size(lo) === 0) lo++;
    return lo;
  }

  isHidden(i: number) {
    return this.sizes.get(i) === 0;
  }
}
