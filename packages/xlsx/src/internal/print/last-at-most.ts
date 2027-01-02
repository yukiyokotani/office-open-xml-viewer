/** Position of the last item whose ascending value is not above `value`, or `none`. */
export function lastAtMost<T = number>(
  items: readonly T[], value: number, valueOf: (item: T) => number = Number, none = 0,
): number {
  let low = 0;
  let high = items.length;
  while (low < high) {
    const middle = (low + high) >>> 1;
    if (valueOf(items[middle]) <= value) low = middle + 1;
    else high = middle;
  }
  return low === 0 ? none : low - 1;
}
