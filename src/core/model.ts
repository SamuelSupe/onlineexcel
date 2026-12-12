import {
  address,
  columnOf,
  contains,
  intersects,
  keyOf,
  MAX_COLUMNS,
  MAX_ROWS,
  rowOf,
  validateRect,
} from "./address";
import type {
  Cell,
  CellStyle,
  ChangeEvent,
  Command,
  Diagnostic,
  NamedRange,
  Rect,
  Region,
  Scalar,
  SheetMeta,
  WorkbookOptions,
  WorkbookSnapshot,
} from "./types";
import {
  validateEntry,
  validateRule,
  conditionalStyle,
  checkProtection,
} from "./rules";
import { filterPredicate, readableSheet } from "./queries";
import { FormulaEngine } from "../formula/engine";

import { isError } from "../formula/values";
import { executeCommand, validName } from "./commands";
import { SnapshotReader } from "./snapshot";
export interface SheetState {
  meta: SheetMeta;
  cells: Map<number, Cell>;
}
interface CellPatch {
  before?: Cell;
  after?: Cell;
  contentChanged: boolean;
}
interface HistoryEntry {
  styleCount: number;
  cells: Map<string, Map<number, CellPatch>>;
  metadata: Map<string, { before: SheetMeta; after?: SheetMeta }>;
  beforeSheets: SheetState[];
  afterSheets: SheetState[];
  beforeNames: Record<string, NamedRange>;
  afterNames: Record<string, NamedRange>;
  rebuild: boolean;
  formulasChanged?: boolean;
}
const copy = <T>(value: T): T => structuredClone(value);

export class WorkbookModel {
  sheets: SheetState[] = [];
  styles: CellStyle[] = [{}];
  names: Record<string, NamedRange> = {};
  dateSystem: 1900 | 1904 = 1900;
  revision = 0;
  diagnostics: Diagnostic[] = [];
  readonly engine: FormulaEngine;
  private styleIds = new Map<string, number>();
  private history: HistoryEntry[] = [];
  private future: HistoryEntry[] = [];
  private active?: HistoryEntry;
  private historyLimit: number;
  private filterUpdates?: Map<string, Set<number>>;
  private snapshotReaders = new Set<SnapshotReader>();
  constructor(options: WorkbookOptions = {}) {
    if (
      options.historyLimit !== undefined &&
      (!Number.isInteger(options.historyLimit) || options.historyLimit < 0)
    )
      throw new Error("Invalid history limit");
    if (
      options.dateSystem !== undefined &&
      ![1900, 1904].includes(options.dateSystem)
    )
      throw new Error("Invalid date system");
    this.historyLimit = options.historyLimit ?? 100;
    this.dateSystem = options.dateSystem ?? 1900;
    this.engine = new FormulaEngine({
      get dateSystem() {
        return model.dateSystem;
      },
      cell: (id, key) =>
        this.sheets.find((s) => s.meta.id === id)?.cells.get(key),
      sheetId: (name) =>
        this.sheets.find(
          (s) => s.meta.name.toUpperCase() === name.toUpperCase(),
        )?.meta.id,
      extent: (id) => {
        const s = this.sheet(id);
        return { rows: s.meta.rowCount, columns: s.meta.columnCount };
      },
      canSpill: (id, range) =>
        !this.sheet(id).meta.merges.some((m) => intersects(m, range)),
      named: (name) => this.names[name.toUpperCase()],
      formulas: () => this.formulas(),
      cells: (id, range) => this.cellsInRange(this.sheet(id), range),
      onInvalidate: (id, key) => {
        const updates = this.filterUpdates?.get(id);
        if (!updates) return;
        const filter = this.sheet(id).meta.filter!,
          row = rowOf(key),
          column = columnOf(key);
        if (
          row > filter.range.r1 &&
          row <= filter.range.r2 &&
          filter.rules.some((rule) => rule.column === column)
        )
          updates.add(row);
      },
    });
    const model = this;
    if (options.snapshot) this.load(options.snapshot);
    else {
      for (const s of options.sheets ?? [{ name: "Sheet1" }])
        this.sheets.push(this.newSheet(s.name, s.rows, s.columns));
      if (!this.sheets.length)
        throw new Error("A workbook requires at least one sheet");
    }
  }
  newSheet(
    name: string,
    rows = 100000,
    columns = 100,
    id: string = crypto.randomUUID(),
  ): SheetState {
    if (
      !validName(name) ||
      this.sheets.some((s) => s.meta.name.toUpperCase() === name.toUpperCase())
    )
      throw new Error("Invalid or duplicate sheet name");
    if (
      !Number.isInteger(rows) ||
      !Number.isInteger(columns) ||
      rows < 1 ||
      rows > MAX_ROWS ||
      columns < 1 ||
      columns > MAX_COLUMNS
    )
      throw new Error("Invalid sheet dimensions");
    return {
      meta: {
        id,
        name,
        rowCount: rows,
        columnCount: columns,
        rowHeights: {},
        columnWidths: {},
        hiddenRows: [],
        hiddenColumns: [],
        frozenRows: 0,
        frozenColumns: 0,
        merges: [],
      },
      cells: new Map(),
    };
  }
  sheet(id: string): SheetState {
    const s = this.sheets.find((s) => s.meta.id === id);
    if (!s) throw new Error(`Sheet not found: ${id}`);
    return s;
  }
  *cellsInRange(sheet: SheetState, range: Rect): Generator<[number, Cell]> {
    const area = (range.r2 - range.r1 + 1) * (range.c2 - range.c1 + 1);
    if (area < sheet.cells.size) {
      for (let r = range.r1; r <= range.r2; r++)
        for (let c = range.c1; c <= range.c2; c++) {
          const key = keyOf(r, c),
            cell = sheet.cells.get(key);
          if (cell) yield [key, cell];
        }
    } else {
      for (const [key, cell] of sheet.cells)
        if (contains(range, rowOf(key), columnOf(key))) yield [key, cell];
    }
  }
  *formulas(): Generator<{ sheetId: string; key: number; formula: string }> {
    for (const s of this.sheets)
      for (const [key, cell] of s.cells)
        if (cell.formula)
          yield { sheetId: s.meta.id, key, formula: cell.formula };
  }
  metadata(): {
    sheets: SheetMeta[];
    revision: number;
    canUndo: boolean;
    canRedo: boolean;
    dateSystem: 1900 | 1904;
    names: Record<string, NamedRange>;
  } {
    return {
      sheets: this.sheets.map((s) => copy(s.meta)),
      revision: this.revision,
      canUndo: this.history.length > 0,
      canRedo: this.future.length > 0,
      dateSystem: this.dateSystem,
      names: copy(this.names),
    };
  }
  touchMeta(sheet: SheetState): void {
    if (!this.active) throw new Error("Mutation outside a transaction");
    if (!this.active.metadata.has(sheet.meta.id))
      this.active.metadata.set(sheet.meta.id, { before: copy(sheet.meta) });
  }
  rebuildAfterTransaction(): void {
    if (this.active) this.active.rebuild = true;
  }
  setCell(sheet: SheetState, key: number, cell?: Cell): void {
    if (!this.active) throw new Error("Mutation outside a transaction");
    if (
      cell &&
      !cell.formula &&
      (cell.value === null || cell.value === undefined) &&
      !cell.style
    )
      cell = undefined;
    const previous = sheet.cells.get(key);
    if (
      previous === cell ||
      (previous &&
        cell &&
        previous.value === cell.value &&
        previous.formula === cell.formula &&
        previous.style === cell.style)
    )
      return;
    for (const reader of this.snapshotReaders)
      reader.beforeWrite(sheet.cells, key);
    let patches = this.active.cells.get(sheet.meta.id);
    if (!patches) {
      patches = new Map();
      this.active.cells.set(sheet.meta.id, patches);
    }
    const formulaChanged = previous?.formula !== cell?.formula;
    if (formulaChanged) this.active.formulasChanged = true;
    const contentChanged =
      formulaChanged || (previous?.value ?? null) !== (cell?.value ?? null);
    const patch = patches.get(key);
    if (patch) {
      // A copy or sort can observe intermediate values even if a later write restores them.
      patch.contentChanged ||= contentChanged;
      patch.after = cell;
    } else {
      patches.set(key, { before: previous, after: cell, contentChanged });
    }
    if (cell) sheet.cells.set(key, cell);
    else sheet.cells.delete(key);
  }
  validateArea(sheet: SheetState, range: Rect): void {
    validateRect(range);
    if (range.r2 >= sheet.meta.rowCount || range.c2 >= sheet.meta.columnCount)
      throw new Error("Range exceeds sheet dimensions");
  }
  ensureWritable(sheet: SheetState, range: Rect): void {
    this.validateArea(sheet, range);
    checkProtection(this, sheet, range);
    for (const spill of this.engine.spillIntersections(sheet.meta.id, range))
      if (!contains(range, spill.r1, spill.c1))
        throw new Error(
          "Cannot edit part of a spilled array; edit its anchor cell",
        );
  }
  styleId(style: CellStyle): number {
    const color = (value: string): string => {
      if (!/^#(?:[0-9a-f]{3}|[0-9a-f]{6})$/i.test(value))
        throw new Error("Style colors must be #RGB or #RRGGBB");
      return value.length === 4
        ? "#" + [...value.slice(1)].map((c) => c + c).join("")
        : value;
    };
    if (style.color) style.color = color(style.color);
    if (style.background) style.background = color(style.background);
    if (style.border)
      style.border = Object.fromEntries(
        Object.entries(style.border).map(([side, value]) => [
          side,
          value === "" ? "" : color(value),
        ]),
      );
    if (
      style.fontSize !== undefined &&
      (!Number.isFinite(style.fontSize) ||
        style.fontSize < 6 ||
        style.fontSize > 200)
    )
      throw new Error("Font size must be between 6 and 200 points");
    const normalized = Object.fromEntries(
      Object.entries(style)
        .filter(([, value]) => value !== undefined)
        .sort(([a], [b]) => a.localeCompare(b)),
    );
    const key = JSON.stringify(normalized),
      existing = this.styleIds.get(key);
    if (existing !== undefined) return existing;
    const id = this.styles.length;
    this.styles.push(normalized);
    this.styleIds.set(key, id);
    return id;
  }
  private begin(): HistoryEntry {
    if (this.active) throw new Error("Nested model transaction");
    return (this.active = {
      styleCount: this.styles.length,
      cells: new Map(),
      metadata: new Map(),
      beforeSheets: [...this.sheets],
      afterSheets: [],
      beforeNames: copy(this.names),
      afterNames: {},
      rebuild: false,
    });
  }
  private calculationChanges(
    entry: HistoryEntry,
  ): { sheetId: string; key: number }[] | undefined {
    if (entry.rebuild) return;
    const changed: { sheetId: string; key: number }[] = [];
    for (const [sheetId, patches] of entry.cells)
      for (const [key, patch] of patches) {
        if (!patch.contentChanged) continue;
        // Large value imports are handled by range instead of queuing every input.
        if (changed.length === 5000) return;
        changed.push({ sheetId, key });
      }
    return changed;
  }
  private recalculate(
    entry: HistoryEntry,
  ): Map<string, Set<number>> | undefined {
    const changed = this.calculationChanges(entry);
    const updates = changed
      ? new Map(
          this.sheets
            .filter((sheet) => !!sheet.meta.filter)
            .map((sheet) => [sheet.meta.id, new Set<number>()]),
        )
      : undefined;
    this.filterUpdates = updates;
    try {
      if (!changed) {
        if (entry.rebuild || entry.formulasChanged) this.engine.rebuild();
        else this.engine.invalidateRanges(this.changedBounds(entry));
      } else {
        this.engine.invalidate(changed);
        if (entry.formulasChanged)
          for (const { sheetId, key } of changed)
            this.engine.updateFormula(
              sheetId,
              key,
              this.sheet(sheetId).cells.get(key)?.formula,
            );
      }
      this.engine.recalculate();
    } finally {
      this.filterUpdates = undefined;
    }
    return updates;
  }
  private calculate(entry: HistoryEntry): void {
    const filterUpdates = this.recalculate(entry);
    for (const [id, patches] of entry.cells) {
      const sheet = this.sheets.find((s) => s.meta.id === id);
      if (!sheet?.meta.validations?.length) continue;
      for (const [key, patch] of patches) {
        if (
          patch.before?.value === patch.after?.value &&
          patch.before?.formula === patch.after?.formula
        )
          continue;
        validateEntry(
          sheet.meta,
          rowOf(key),
          columnOf(key),
          this.engine.get(id, key),
        );
      }
    }
    this.refreshFilters(filterUpdates, entry.metadata);
  }
  private commit(entry: HistoryEntry, calculated = false): ChangeEvent {
    entry.afterSheets = [...this.sheets];
    entry.afterNames = copy(this.names);
    for (const [id, patch] of entry.metadata) {
      const sheet = this.sheets.find((s) => s.meta.id === id);
      if (sheet) patch.after = copy(sheet.meta);
    }
    if (!calculated) this.calculate(entry);
    this.active = undefined;
    this.history.push(entry);
    if (this.history.length > this.historyLimit) this.history.shift();
    this.future = [];
    this.revision++;
    return this.change(entry, "edit");
  }
  execute(commands: Command[]): ChangeEvent {
    const entry = this.begin();
    try {
      for (const command of commands) this.command(command);
      return this.commit(entry);
    } catch (e) {
      this.restore(entry, false);
      this.styles.length = entry.styleCount;
      this.styleIds.clear();
      this.styles.forEach((style, index) =>
        this.styleIds.set(JSON.stringify(style), index),
      );
      this.active = undefined;
      throw e;
    }
  }
  async executeAsync(
    commands: Command[],
    checkpoint: (progress: number) => Promise<void>,
    validate?: () => void,
  ): Promise<ChangeEvent> {
    const entry = this.begin();
    try {
      let lastCheckpoint = performance.now();
      let pendingCommands = 0;
      const yieldIfNeeded = async (progress: number, force = false) => {
        if (
          force ||
          ++pendingCommands >= 256 ||
          performance.now() - lastCheckpoint >= 8
        ) {
          await checkpoint(progress);
          pendingCommands = 0;
          lastCheckpoint = performance.now();
        }
      };
      for (let index = 0; index < commands.length; index++) {
        const command = commands[index];
        if (
          command.type === "setValues" &&
          command.values.length * (command.range.c2 - command.range.c1 + 1) >
            20000
        ) {
          const rows = command.range.r2 - command.range.r1 + 1,
            cols = command.range.c2 - command.range.c1 + 1;
          if (
            command.values.length !== rows ||
            command.values.some((row) => row.length !== cols)
          )
            throw new Error("Values must match range dimensions");
          // Spill ownership is checked against the whole public write, not each checkpoint chunk.
          this.ensureWritable(this.sheet(command.sheetId), command.range);
          const chunkRows = Math.max(
            1,
            Math.min(2000, Math.floor(20000 / cols)),
          );
          for (let offset = 0; offset < rows; offset += chunkRows) {
            const values = command.values.slice(offset, offset + chunkRows);
            this.command(
              {
                ...command,
                values,
                range: {
                  ...command.range,
                  r1: command.range.r1 + offset,
                  r2: command.range.r1 + offset + values.length - 1,
                },
              },
              true,
            );
            await yieldIfNeeded(
              (index + Math.min(rows, offset + chunkRows) / rows) /
                commands.length,
              true,
            );
          }
        } else {
          this.command(command);
          await yieldIfNeeded((index + 1) / commands.length);
        }
      }
      await yieldIfNeeded(1, true);
      this.calculate(entry);
      validate?.();
      await checkpoint(1);
      return this.commit(entry, true);
    } catch (e) {
      this.restore(entry, false);
      this.styles.length = entry.styleCount;
      this.styleIds.clear();
      this.styles.forEach((style, index) =>
        this.styleIds.set(JSON.stringify(style), index),
      );
      this.active = undefined;
      throw e;
    }
  }
  private changedBounds(entry: HistoryEntry): Map<string, Rect> {
    const changes = new Map<string, Rect>();
    for (const [id, patches] of entry.cells) {
      let r1 = Infinity,
        c1 = Infinity,
        r2 = 0,
        c2 = 0;
      for (const key of patches.keys()) {
        const r = rowOf(key),
          c = columnOf(key);
        r1 = Math.min(r1, r);
        c1 = Math.min(c1, c);
        r2 = Math.max(r2, r);
        c2 = Math.max(c2, c);
      }
      if (patches.size) changes.set(id, { r1, c1, r2, c2 });
    }
    return changes;
  }
  private change(
    entry: HistoryEntry,
    source: ChangeEvent["source"],
  ): ChangeEvent {
    const changes: Map<string, Rect | undefined> = this.changedBounds(entry);
    for (const id of entry.metadata.keys()) changes.set(id, undefined);
    return {
      revision: this.revision,
      changes: [...changes].map(([sheetId, range]) => ({ sheetId, range })),
      source,
    };
  }
  private restore(entry: HistoryEntry, forward: boolean): void {
    this.sheets = [...(forward ? entry.afterSheets : entry.beforeSheets)];
    this.names = copy(forward ? entry.afterNames : entry.beforeNames);
    for (const [id, patch] of entry.metadata) {
      const s = this.sheets.find((s) => s.meta.id === id),
        meta = forward ? patch.after : patch.before;
      if (s && meta) s.meta = copy(meta);
    }
    for (const [id, patches] of entry.cells) {
      const s = this.sheets.find((s) => s.meta.id === id);
      if (!s) continue;
      for (const [key, patch] of patches) {
        const cell = forward ? patch.after : patch.before;
        for (const reader of this.snapshotReaders)
          reader.beforeWrite(s.cells, key);
        if (cell) s.cells.set(key, cell);
        else s.cells.delete(key);
      }
    }
    const filterUpdates = this.recalculate(entry);
    this.refreshFilters(filterUpdates, entry.metadata);
  }
  undo(): ChangeEvent | null {
    const entry = this.history.pop();
    if (!entry) return null;
    this.restore(entry, false);
    this.future.push(entry);
    this.revision++;
    return this.change(entry, "undo");
  }
  redo(): ChangeEvent | null {
    const entry = this.future.pop();
    if (!entry) return null;
    this.restore(entry, true);
    this.history.push(entry);
    this.revision++;
    return this.change(entry, "redo");
  }
  private command(command: Command, writableChecked = false): void {
    // These commands read calculated values and must see earlier writes in this transaction.
    if (
      (this.active?.cells.size || this.active?.rebuild) &&
      (command.type === "sort" ||
        command.type === "copy" ||
        command.type === "fill")
    ) {
      this.calculate(this.active);
    }
    executeCommand(this, command, writableChecked);
  }
  refreshFilters(
    updates?: Map<string, Set<number>>,
    metadata?: ReadonlyMap<string, unknown>,
  ): void {
    for (const sheet of this.sheets) {
      const filter = sheet.meta.filter;
      if (!filter) {
        delete sheet.meta.filteredRows;
        continue;
      }
      const changedRows = !metadata?.has(sheet.meta.id)
        ? updates?.get(sheet.meta.id)
        : undefined;
      if (changedRows && !changedRows.size) continue;
      if (!filter.rules.length) {
        sheet.meta.filteredRows = [];
        continue;
      }
      const tests = filter.rules.map((rule) => ({
        column: rule.column,
        test: filterPredicate(rule),
      }));
      const matches = (row: number) => {
        for (const { column, test } of tests) {
          const key = keyOf(row, column);
          if (
            !test(
              this.engine.cellValue(sheet.meta.id, key, sheet.cells.get(key)),
            )
          )
            return false;
        }
        return true;
      };
      if (changedRows?.size === 1) {
        // filteredRows is sorted. Most edits leave the row on the same side of the filter.
        const [row] = changedRows;
        const hidden = (sheet.meta.filteredRows ??= []);
        let lo = 0,
          hi = hidden.length;
        while (lo < hi) {
          const mid = (lo + hi) >>> 1;
          if (hidden[mid] < row) lo = mid + 1;
          else hi = mid;
        }
        if (matches(row)) {
          if (hidden[lo] === row) hidden.splice(lo, 1);
        } else if (hidden[lo] !== row) hidden.splice(lo, 0, row);
      } else if (changedRows) {
        // Merge the changed rows into the sorted result without re-sorting the whole sheet.
        const previous = sheet.meta.filteredRows ?? [];
        const hidden: number[] = [];
        let i = 0;
        for (const row of [...changedRows].sort((a, b) => a - b)) {
          while (i < previous.length && previous[i] < row)
            hidden.push(previous[i++]);
          if (previous[i] === row) i++;
          if (!matches(row)) hidden.push(row);
        }
        while (i < previous.length) hidden.push(previous[i++]);
        sheet.meta.filteredRows = hidden;
      } else {
        const hidden: number[] = [];
        for (let r = filter.range.r1 + 1; r <= filter.range.r2; r++)
          if (!matches(r)) hidden.push(r);
        sheet.meta.filteredRows = hidden;
      }
    }
  }
  region(sheetId: string, range: Rect): Region {
    const sheet = readableSheet(this, sheetId, range);
    const cells: Region["cells"] = [];
    for (let r = range.r1; r <= range.r2; r++)
      for (let c = range.c1; c <= range.c2; c++) {
        const key = keyOf(r, c),
          cell = sheet.cells.get(key),
          value = this.engine.cellValue(sheetId, key, cell);
        if (cell || value !== null) {
          const style = this.styles[cell?.style ?? 0] ?? {};
          cells.push({
            row: r,
            column: c,
            value,
            formula: cell?.formula,
            style,
            displayStyle: sheet.meta.conditionalFormats?.length
              ? conditionalStyle(sheet.meta, r, c, value, style)
              : undefined,
            spill: this.engine.spillOwner(sheetId, key),
          });
        }
      }
    return { range, cells, revision: this.revision };
  }
  find(
    sheetId: string,
    search: string,
    matchCase = false,
  ): { address: string; value: Scalar }[] {
    const sheet = this.sheet(sheetId),
      results: { address: string; value: Scalar }[] = [];
    for (const [key] of sheet.cells) {
      const value = this.engine.get(sheetId, key),
        content = isError(value) ? value.error : String(value ?? "");
      if (
        (matchCase ? content : content.toLowerCase()).includes(
          matchCase ? search : search.toLowerCase(),
        )
      )
        results.push({ address: address(rowOf(key), columnOf(key)), value });
      if (results.length >= 1000) break;
    }
    return results;
  }
  openSnapshot(): SnapshotReader & { dispose(): void } {
    const reader = new SnapshotReader(this);
    this.snapshotReaders.add(reader);
    return Object.assign(reader, {
      dispose: () => {
        this.snapshotReaders.delete(reader);
      },
    });
  }
  snapshot(): WorkbookSnapshot {
    return {
      version: 1,
      sheets: this.sheets.map((s) => ({
        ...copy(s.meta),
        cells: Array.from(s.cells, ([key, cell]) => [key, { ...cell }]),
      })),
      styles: copy(this.styles),
      names: copy(this.names),
      dateSystem: this.dateSystem,
      diagnostics: copy(this.diagnostics),
    };
  }
  load(snapshot: WorkbookSnapshot): void {
    if (
      snapshot.version !== 1 ||
      !Array.isArray(snapshot.sheets) ||
      !snapshot.sheets.length ||
      ![1900, 1904].includes(snapshot.dateSystem)
    )
      throw new Error("Unsupported workbook snapshot");
    const sheets: SheetState[] = [],
      ids = new Set<string>(),
      names = new Set<string>();
    for (const input of snapshot.sheets) {
      if (
        !validName(input.name) ||
        ids.has(input.id) ||
        names.has(input.name.toUpperCase())
      )
        throw new Error("Invalid snapshot sheets");
      ids.add(input.id);
      names.add(input.name.toUpperCase());
      validateRect({
        r1: 0,
        c1: 0,
        r2: input.rowCount - 1,
        c2: input.columnCount - 1,
      });
      const { cells, ...meta } = input;
      const validIndex = (index: number, limit: number) =>
        Number.isInteger(index) && index >= 0 && index < limit;
      if (
        !validIndex(meta.frozenRows, meta.rowCount) ||
        !validIndex(meta.frozenColumns, meta.columnCount) ||
        meta.hiddenRows.some((r) => !validIndex(r, meta.rowCount)) ||
        meta.hiddenColumns.some((c) => !validIndex(c, meta.columnCount))
      )
        throw new Error("Invalid snapshot dimensions");
      for (const [sizes, limit] of [
        [meta.rowHeights, meta.rowCount],
        [meta.columnWidths, meta.columnCount],
      ] as const) {
        if (
          Object.entries(sizes).some(
            ([index, size]) =>
              !validIndex(Number(index), limit) ||
              !Number.isFinite(size) ||
              size < 0 ||
              size > 4096,
          )
        )
          throw new Error("Invalid snapshot sizes");
      }
      const data = new Map<number, Cell>();
      for (const [key, cell] of cells) {
        if (
          !Number.isSafeInteger(key) ||
          key < 0 ||
          rowOf(key) >= meta.rowCount ||
          columnOf(key) >= meta.columnCount ||
          (cell.formula !== undefined &&
            (typeof cell.formula !== "string" || !cell.formula.startsWith("=")))
        )
          throw new Error("Invalid snapshot cell");
        if (
          cell.style !== undefined &&
          (!Number.isInteger(cell.style) ||
            cell.style < 0 ||
            cell.style >= snapshot.styles.length)
        )
          throw new Error("Invalid style reference");
        if (
          cell.value !== undefined &&
          cell.value !== null &&
          !["string", "boolean"].includes(typeof cell.value) &&
          !(typeof cell.value === "number" && Number.isFinite(cell.value)) &&
          !(
            typeof cell.value === "object" &&
            typeof cell.value.error === "string"
          )
        )
          throw new Error("Invalid snapshot value");
        data.set(key, { ...cell });
      }
      for (const rule of meta.validations ?? []) {
        validateRule(rule);
        this.validateArea({ meta, cells: data }, rule.range);
      }
      for (const rule of meta.conditionalFormats ?? [])
        this.validateArea({ meta, cells: data }, rule.range);
      for (const merge of meta.merges) {
        validateRect(merge);
        if (merge.r2 >= meta.rowCount || merge.c2 >= meta.columnCount)
          throw new Error("Invalid snapshot merge");
      }
      if (meta.filter) {
        validateRect(meta.filter.range);
        if (
          meta.filter.range.r2 >= meta.rowCount ||
          meta.filter.range.c2 >= meta.columnCount
        )
          throw new Error("Invalid snapshot filter");
      }
      sheets.push({ meta: copy(meta), cells: data });
    }
    if (sheets.every((s) => s.meta.hidden))
      throw new Error("Cannot hide the last visible sheet");
    this.sheets = sheets;
    this.styles = copy(snapshot.styles.length ? snapshot.styles : [{}]);
    this.names = copy(snapshot.names ?? {});
    this.dateSystem = snapshot.dateSystem;
    this.diagnostics = copy(snapshot.diagnostics ?? []);
    this.styleIds.clear();
    this.styles.forEach((s, i) => this.styleIds.set(JSON.stringify(s), i));
    this.history = [];
    this.future = [];
    this.engine.rebuild();
    this.engine.recalculate();
    this.refreshFilters();
    this.revision++;
  }
  getDiagnostics(): Diagnostic[] {
    const diagnostics = [...this.diagnostics, ...this.engine.diagnostics()];
    for (const sheet of this.sheets)
      for (const rule of sheet.meta.validations ?? [])
        if (
          rule.type === "list" &&
          (rule.values!.join(",").length > 255 ||
            rule.values!.some((v) => v.includes(",")))
        )
          diagnostics.push({
            code: "XLSX_VALIDATION_LIST",
            severity: "warning",
            lossy: true,
            sheetId: sheet.meta.id,
            message:
              "XLSX inline validation lists are limited to 255 characters and cannot contain comma-bearing items. JSON retains the full list.",
          });
    return diagnostics;
  }
}
