// Ingot: Math.min(...list), Math.max(...list) and push(...list) pass every item as an argument, which overflows the call
// stack past about 100,000 items (fewer in a worker). These do the same one item at a time.

/** Math.min(...items, ...more): NaN if any is NaN, Infinity for none, items coerced to numbers as Math.min does. */
export function minOf(items: Iterable<unknown>, ...more: unknown[]): number {
  let m = Infinity;
  for (const list of [items, more]) for (const x of list) {
    const v = Number(x);
    if (Number.isNaN(v)) return NaN;
    if (v < m || (v === 0 && m === 0 && Object.is(v, -0))) m = v;
  }
  return m;
}

/** Math.max(...items, ...more), likewise. */
export function maxOf(items: Iterable<unknown>, ...more: unknown[]): number {
  let m = -Infinity;
  for (const list of [items, more]) for (const x of list) {
    const v = Number(x);
    if (Number.isNaN(v)) return NaN;
    if (v > m || (v === 0 && m === 0 && Object.is(m, -0))) m = v;
  }
  return m;
}

/** list.push(...items). */
export function pushAll<T>(list: T[], items: Iterable<T>): number {
  for (const x of items) list.push(x);
  return list.length;
}

/** Ingot: the most points a series is drawn with, as for a range of cells (a chart's saved values can claim any count). */
export const MAX_POINTS = 100_000;
/** Ingot: the highest idx among points, without spreading them into Math.max (which overflows the stack past ~100k). */
export function lastIdx(pts: { get(k: string): string | undefined }[]): number {
  let max = -1;
  for (const p of pts) { const i = parseInt(p.get("idx") ?? "", 10); if (i > max) max = i; }
  return max;
}
