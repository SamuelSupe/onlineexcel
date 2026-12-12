import type { WorkbookModel } from "./model";
import type { FilterRule, Rect, Scalar } from "./types";
import { address, columnOf, contains, keyOf, rowOf } from "./address";
import { compare, isArray, isError } from "../formula/values";

export function readableSheet(
  model: WorkbookModel,
  sheetId: string,
  range: Rect,
) {
  const sheet = model.sheet(sheetId);
  model.validateArea(sheet, range);
  if ((range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1) > 200_000)
    throw new Error(
      "Read regions are limited to 200,000 cells; request chunks",
    );
  return sheet;
}

export interface ValueBlock {
  revision: number;
  values: Scalar[];
}

export function readValues(
  model: WorkbookModel,
  sheetId: string,
  range: Rect,
): ValueBlock {
  const sheet = readableSheet(model, sheetId, range);
  // Send row-major values only. Tall blank ranges otherwise clone a separate
  // array per empty row, while the client already knows the rectangle's size.
  const values: Scalar[] = [];
  let index = 0;
  for (let r = range.r1; r <= range.r2; r++)
    for (let c = range.c1; c <= range.c2; c++, index++) {
      const key = keyOf(r, c);
      const value = model.engine.cellValue(sheetId, key, sheet.cells.get(key));
      if (value === null) continue;
      while (values.length < index) values.push(null);
      values.push(value);
    }
  return { values, revision: model.revision };
}

function* computedCells(
  model: WorkbookModel,
  sheetId: string,
): Generator<[number, Scalar]> {
  const sheet = model.sheet(sheetId);
  for (const [key, cell] of sheet.cells) {
    const value = model.engine.cellValue(sheetId, key, cell);
    if (value !== null || cell.formula) yield [key, value];
    if (!cell.formula) continue;
    const result = model.engine.arrayResult(sheetId, key);
    if (!isArray(result)) continue;
    for (let r = 0; r < result.rows; r++)
      for (let c = 0; c < result.columns; c++) {
        const target = keyOf(rowOf(key) + r, columnOf(key) + c);
        if (sheet.cells.has(target)) continue;
        const value = result.get(r, c);
        yield [target, value];
      }
  }
}

export const filterText = (value: Scalar): string =>
  isError(value)
    ? value.error
    : typeof value === "boolean"
      ? value
        ? "TRUE"
        : "FALSE"
      : String(value ?? "");

export function filterPredicate(rule: FilterRule): (value: Scalar) => boolean {
  if (rule.operator === "in") {
    const allowed = new Set(rule.values.map((value) => value.toLowerCase()));
    return (value) => allowed.has(filterText(value).toLowerCase());
  }
  if (rule.operator === "contains") {
    const needle = String(rule.value ?? "").toLowerCase();
    return (value) =>
      !isError(value) &&
      String(value ?? "")
        .toLowerCase()
        .includes(needle);
  }
  return (value) => {
    if (isError(value)) return false;
    const order = compare(value, rule.value);
    switch (rule.operator) {
      case "eq":
        return order === 0;
      case "neq":
        return order !== 0;
      case "gt":
        return order > 0;
      case "lt":
        return order < 0;
      case "gte":
        return order >= 0;
      default:
        return order <= 0;
    }
  };
}

function expandRegion(
  result: Rect,
  hasData: (row: boolean, index: number, min: number, max: number) => boolean,
): Rect {
  let changed = true;
  while (changed) {
    changed = false;
    for (const edge of ["r1", "r2", "c1", "c2"] as const) {
      const row = edge[0] === "r",
        step = edge.endsWith("1") ? -1 : 1;
      while (
        hasData(
          row,
          result[edge] + step,
          row ? result.c1 : result.r1,
          row ? result.c2 : result.r2,
        )
      ) {
        result[edge] += step;
        changed = true;
      }
    }
  }
  return result;
}

export function dataRegion(
  model: WorkbookModel,
  sheetId: string,
  selection: Rect,
): Rect {
  const sheet = model.sheet(sheetId);
  model.validateArea(sheet, selection);
  const populated = (r: number, c: number) => {
    const key = keyOf(r, c),
      cell = sheet.cells.get(key);
    if (cell?.formula || cell?.value != null) return true;
    return (
      !!model.engine.spillOwner(sheetId, key) &&
      (!cell || model.engine.get(sheetId, key) !== null)
    );
  };
  // Occupied corners already fit the used bounds. Probe nearby edges first so a
  // click inside a table does not index unrelated cells on the entire sheet.
  if (
    populated(selection.r1, selection.c1) &&
    populated(selection.r2, selection.c2)
  ) {
    let remaining = Math.max(4096, sheet.cells.size);
    const expanded = expandRegion({ ...selection }, (row, index, min, max) => {
      if (
        index < 0 ||
        index >= (row ? sheet.meta.rowCount : sheet.meta.columnCount)
      )
        return false;
      for (let i = min; i <= max; i++) {
        if (--remaining < 0) return false;
        if (row ? populated(index, i) : populated(i, index)) return true;
      }
      return false;
    });
    if (remaining >= 0) return expanded;
  }
  // Sparse or overhanging selections need used bounds and indexed edge checks.
  const rows = new Map<number, number[]>(),
    columns = new Map<number, number[]>();
  let used: Rect | undefined;
  for (const [key] of computedCells(model, sheetId)) {
    const r = rowOf(key),
      c = columnOf(key);
    if (!used) used = { r1: r, r2: r, c1: c, c2: c };
    else {
      used.r1 = Math.min(used.r1, r);
      used.r2 = Math.max(used.r2, r);
      used.c1 = Math.min(used.c1, c);
      used.c2 = Math.max(used.c2, c);
    }
    if (!rows.has(r)) rows.set(r, []);
    if (!columns.has(c)) columns.set(c, []);
    rows.get(r)!.push(c);
    columns.get(c)!.push(r);
  }
  if (!used) return { ...selection };
  const result = {
    r1: Math.max(used.r1, selection.r1),
    r2: Math.min(used.r2, selection.r2),
    c1: Math.max(used.c1, selection.c1),
    c2: Math.min(used.c2, selection.c2),
  };
  if (result.r1 > result.r2 || result.c1 > result.c2) return { ...selection };
  for (const index of [rows, columns])
    for (const values of index.values()) values.sort((a, b) => a - b);
  return expandRegion(result, (row, index, min, max) => {
    const values = (row ? rows : columns).get(index);
    if (!values) return false;
    let left = 0,
      right = values.length;
    while (left < right) {
      const mid = (left + right) >>> 1;
      if (values[mid] < min) left = mid + 1;
      else right = mid;
    }
    return left < values.length && values[left] <= max;
  });
}

export function findNext(
  model: WorkbookModel,
  sheetId: string,
  search: string,
  after?: number,
  matchCase = false,
  entireCell = false,
): { address: string; value: Scalar } | null {
  if (!search) throw new Error("Search text is empty");
  const needle = matchCase ? search : search.toLowerCase();
  let first: [number, Scalar] | undefined, next: [number, Scalar] | undefined;
  for (const [key, value] of computedCells(model, sheetId)) {
    const content = matchCase
      ? filterText(value)
      : filterText(value).toLowerCase();
    if (entireCell ? content !== needle : !content.includes(needle)) continue;
    if (!first || key < first[0]) first = [key, value];
    if ((after === undefined || key > after) && (!next || key < next[0]))
      next = [key, value];
  }
  const match = next ?? first;
  return match
    ? { address: address(rowOf(match[0]), columnOf(match[0])), value: match[1] }
    : null;
}

export function distinctValues(
  model: WorkbookModel,
  sheetId: string,
  range: Rect,
  column: number,
): { values: string[]; truncated: boolean } {
  const sheet = model.sheet(sheetId);
  model.validateArea(sheet, range);
  if (!Number.isInteger(column) || !contains(range, range.r1, column))
    throw new Error("Filter column outside range");
  const values = new Map<string, string>();
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    const key = keyOf(r, column);
    const value = filterText(
      model.engine.cellValue(sheetId, key, sheet.cells.get(key)),
    );
    values.set(value.toLowerCase(), value);
    if (values.size > 2000) return { values: [], truncated: true };
  }
  return {
    values: [...values.values()].sort((a, b) => a.localeCompare(b)),
    truncated: false,
  };
}

export function navigationTarget(
  model: WorkbookModel,
  sheetId: string,
  row: number,
  column: number,
  direction: "up" | "down" | "left" | "right",
): { row: number; column: number } {
  const sheet = model.sheet(sheetId);
  model.validateArea(sheet, { r1: row, r2: row, c1: column, c2: column });
  if (!["up", "down", "left", "right"].includes(direction))
    throw new Error("Invalid navigation direction");
  const vertical = direction === "up" || direction === "down";
  const step = direction === "up" || direction === "left" ? -1 : 1;
  const count = vertical ? sheet.meta.rowCount : sheet.meta.columnCount;
  const hidden = new Set(
    vertical
      ? [...sheet.meta.hiddenRows, ...(sheet.meta.filteredRows ?? [])]
      : sheet.meta.hiddenColumns,
  );
  const next = (index: number) => {
    let candidate = index + step;
    while (candidate >= 0 && candidate < count && hidden.has(candidate))
      candidate += step;
    return candidate >= 0 && candidate < count ? candidate : index;
  };
  const filled = (index: number) => {
    let r = vertical ? index : row,
      c = vertical ? column : index;
    const merge = sheet.meta.merges.find((range) => contains(range, r, c));
    if (merge) {
      r = merge.r1;
      c = merge.c1;
    }
    const key = keyOf(r, c);
    const cell = sheet.cells.get(key);
    if (cell?.formula) return true;
    const value = model.engine.cellValue(sheetId, key, cell);
    return value !== null && value !== "";
  };
  let current = vertical ? row : column;
  const adjacent = next(current);
  if (adjacent !== current) {
    const contiguous = filled(current) && filled(adjacent);
    current = adjacent;
    while (contiguous || !filled(current)) {
      const candidate = next(current);
      if (candidate === current || (contiguous && !filled(candidate))) break;
      current = candidate;
    }
  }
  return vertical ? { row: current, column } : { row, column: current };
}
