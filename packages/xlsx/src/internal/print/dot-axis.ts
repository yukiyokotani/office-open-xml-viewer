/** Sizes of the rows or columns of a sheet, as runs of equal size. The cost
 *  follows the rows that the sheet states, not the 1,048,576 that it has. */
export class DotAxis {
  private constructor(
    private readonly starts: readonly number[],
    private readonly sizes: readonly number[],
    /** Offset of the first item of each run from the start of the axis. */
    private readonly offsets: readonly number[],
    private readonly last: number,
  ) {}

  /** @param stated sizes that do not follow the default, by ascending 1-based index */
  static of(
    last: number, defaultSize: number, stated: Iterable<readonly [index: number, size: number]>,
  ): DotAxis {
    const starts: number[] = [];
    const sizes: number[] = [];
    const add = (start: number, size: number): void => {
      if (sizes.at(-1) === size) return;
      starts.push(start);
      sizes.push(size);
    };
    let next = 1;
    for (const [index, size] of stated) {
      if (index < next || index > last) continue;
      if (index > next) add(next, defaultSize);
      add(index, size);
      next = index + 1;
    }
    if (next <= last) add(next, defaultSize);
    return DotAxis.fromRuns(starts, sizes, last);
  }

  private static fromRuns(starts: readonly number[], sizes: readonly number[], last: number): DotAxis {
    const offsets = new Array<number>(starts.length);
    let offset = 0;
    for (let run = 0; run < starts.length; run++) {
      offsets[run] = offset;
      offset += sizes[run] * ((starts[run + 1] ?? last + 1) - starts[run]);
    }
    return new DotAxis(starts, sizes, offsets, last);
  }

  /** The same axis with each size replaced. */
  map(size: (size: number) => number): DotAxis {
    return DotAxis.fromRuns(this.starts, this.sizes.map(size), this.last);
  }

  sizeOf(index: number): number {
    return this.sizes[lastAtMost(this.starts, index)];
  }

  /** Distance from the start of the axis to the start of an item. */
  offsetOf(index: number): number {
    const run = lastAtMost(this.starts, index);
    return this.offsets[run] + (index - this.starts[run]) * this.sizes[run];
  }

  /** The item at an offset; the last one if the offset is past the axis. */
  indexAt(offset: number): number {
    return Math.min(this.last, this.lastEndingBy(offset) + 1);
  }

  /** The last item that ends at or before an offset, with the hidden ones that
   *  follow it; 0 if there is none. */
  lastEndingBy(offset: number): number {
    if (offset < 0) return 0;
    const run = lastAtMost(this.offsets, offset);
    const end = this.starts[run + 1] ?? this.last + 1;
    if (this.sizes[run] === 0) return end - 1;
    const whole = Math.floor((offset - this.offsets[run]) / this.sizes[run]);
    return Math.min(end, this.starts[run] + whole) - 1;
  }
}

/** Position of the last of ascending values that is not above `value`. */
function lastAtMost(values: readonly number[], value: number): number {
  let low = 0;
  let high = values.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (values[middle] <= value) low = middle + 1;
    else high = middle;
  }
  return Math.max(0, low - 1);
}
