export const ROW_HEADER = 48,
  COLUMN_HEADER = 28,
  DEFAULT_ROW = 28,
  DEFAULT_COLUMN = 112;
export class Axis {
  readonly offsets: Float64Array;
  constructor(
    readonly count: number,
    sizes: Record<number, number>,
    hidden: number[],
    defaultSize: number,
  ) {
    this.offsets = new Float64Array(count + 1);
    this.offsets.fill(defaultSize, 1);
    for (const [index, size] of Object.entries(sizes))
      this.offsets[Number(index) + 1] = size;
    for (const index of hidden) this.offsets[index + 1] = 0;
    for (let i = 1; i <= count; i++) this.offsets[i] += this.offsets[i - 1];
  }
  get total(): number {
    return this.offsets[this.count];
  }
  size(index: number): number {
    return this.offsets[index + 1] - this.offsets[index];
  }
  at(offset: number): number {
    let lo = 0,
      hi = this.count;
    while (lo < hi) {
      const mid = Math.ceil((lo + hi) / 2);
      if (this.offsets[mid] <= offset) lo = mid;
      else hi = mid - 1;
    }
    return Math.min(this.count - 1, lo);
  }
  visibleIndices(start: number, end: number, limit = Infinity): number[] {
    const result: number[] = [];
    for (let i = start; i <= end && result.length < limit; i++)
      if (this.size(i)) result.push(i);
    return result;
  }
  visible(
    scroll: number,
    available: number,
    frozen: number,
  ): { index: number; start: number; size: number; frozen: boolean }[] {
    const cells: {
        index: number;
        start: number;
        size: number;
        frozen: boolean;
      }[] = [],
      boundary = this.offsets[frozen];
    const append = (
      first: number,
      end: number,
      offset: number,
      fixed: boolean,
    ) => {
      for (
        let i = first;
        i < end && this.offsets[i] - offset < available;
        i++
      ) {
        if (!this.size(i)) {
          // Equal offsets represent a run of filtered or hidden cells.
          i = this.at(this.offsets[i]);
          if (i >= end || !this.size(i)) break;
        }
        cells.push({
          index: i,
          start: this.offsets[i] - offset,
          size: this.size(i),
          frozen: fixed,
        });
      }
    };
    append(0, frozen, 0, true);
    append(
      Math.max(frozen, this.at(scroll + boundary)),
      this.count,
      scroll,
      false,
    );
    return cells;
  }
}

export function validateZoom(zoom: number): number {
  if (!Number.isFinite(zoom) || zoom < 0.5 || zoom > 2)
    throw new Error("Zoom must be between 0.5 and 2");
  return zoom;
}
