import { contains, intersects } from "../core/address";
import type { Rect, SheetMeta } from "../core/types";

interface Span {
  start: number;
  end: number;
}

function spans(
  items: { index: number }[],
  count: number,
  before = 0,
  after = 0,
): Span[] {
  const result: Span[] = [];
  for (const { index } of items) {
    const start = Math.max(0, index - before),
      end = Math.min(count - 1, index + after),
      last = result.at(-1);
    if (last && start <= last.end + 1) last.end = end;
    else result.push({ start, end });
  }
  return result;
}

export function coveredBy(ranges: Rect[], target: Rect): boolean {
  return ranges.some(
    (range) =>
      contains(range, target.r1, target.c1) &&
      contains(range, target.r2, target.c2),
  );
}

/** Keep distant frozen panes and gaps in filtered data out of the same read. */
export function viewportRanges(
  sheet: SheetMeta,
  rows: { index: number }[],
  columns: { index: number }[],
  overscan = false,
): Rect[] {
  const rs = spans(rows, sheet.rowCount, overscan ? 16 : 0, overscan ? 24 : 0);
  const cs = spans(
    columns,
    sheet.columnCount,
    overscan ? 2 : 0,
    overscan ? 3 : 0,
  );
  const ranges: Rect[] = [];
  for (const { start: c1, end: c2 } of cs) {
    const step = Math.floor(200000 / (c2 - c1 + 1));
    for (const { start, end } of rs)
      for (let r1 = start; r1 <= end; r1 += step)
        ranges.push({ r1, r2: Math.min(end, r1 + step - 1), c1, c2 });
  }
  for (const merge of sheet.merges)
    if (
      ranges.some((range) => intersects(range, merge)) &&
      !ranges.some((range) => contains(range, merge.r1, merge.c1))
    )
      ranges.push({ r1: merge.r1, r2: merge.r1, c1: merge.c1, c2: merge.c1 });
  return ranges;
}
