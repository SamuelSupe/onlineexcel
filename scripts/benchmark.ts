import { performance } from "node:perf_hooks";
import { writeFile, mkdir } from "node:fs/promises";
import { WorkbookModel } from "../src/core/model";
import { keyOf, parseRange } from "../src/core/address";
import { writeModelXlsx } from "../src/io/xlsx-write";
import { readXlsx } from "../src/io/xlsx-read";
import { createBenchmarkSnapshot } from "../demo/workbooks";
const rowCount = Number(process.env.BENCH_ROWS ?? 100000);
const snapshot = createBenchmarkSnapshot(rowCount, {
  id: "bench",
  name: "Benchmark",
});
const { cells } = snapshot.sheets[0];
const started = performance.now();
const model = new WorkbookModel({ snapshot, historyLimit: 5 });
const loadMs = performance.now() - started;
const edits: number[] = [];
for (let i = 0; i < 50; i++) {
  const start = performance.now();
  model.execute([
    {
      type: "setValues",
      sheetId: "bench",
      range: parseRange(`B${i + 1}`),
      values: [[i]],
    },
  ]);
  edits.push(performance.now() - start);
}
edits.sort((a, b) => a - b);
const undoTimes: number[] = [],
  redoTimes: number[] = [];
for (let i = 0; i < 5; i++) {
  const started = performance.now();
  model.undo();
  undoTimes.push(performance.now() - started);
}
for (let i = 0; i < 5; i++) {
  const started = performance.now();
  model.redo();
  redoTimes.push(performance.now() - started);
}
console.log(
  JSON.stringify({
    stage: "load-edit",
    rows: rowCount,
    populatedCells: cells.length,
    formulaCells: rowCount / 2,
    loadMs,
    editP95Ms: edits[Math.floor(edits.length * 0.95)],
    memory: process.memoryUsage(),
  }),
);
let start = performance.now();
model.engine.rebuild();
const dependencyRebuildMs = performance.now() - start;
start = performance.now();
model.engine.recalculate();
const fullRecalculateMs = performance.now() - start;
start = performance.now();
model.execute([
  {
    type: "sort",
    sheetId: "bench",
    range: { r1: 0, c1: 0, r2: rowCount - 1, c2: 9 },
    keys: [{ column: 1, direction: "desc" }],
  },
]);
const sortMs = performance.now() - start;
start = performance.now();
const exported = await writeModelXlsx(model);
const exportMs = performance.now() - start;
start = performance.now();
const imported = await readXlsx(exported.data);
const importMs = performance.now() - start;
start = performance.now();
const importedModel = new WorkbookModel({
  snapshot: imported.snapshot,
  historyLimit: 0,
});
const importCalculateMs = performance.now() - start;
if (importedModel.sheets[0].cells.size !== cells.length)
  throw new Error("Imported cell count differs");
for (let r = 0; r < rowCount; r += Math.max(1, Math.floor(rowCount / 100))) {
  const key = keyOf(r, 9);
  const expected = model.engine.get("bench", key);
  const actual = importedModel.engine.get(importedModel.sheets[0].meta.id, key);
  if (JSON.stringify(actual) !== JSON.stringify(expected))
    throw new Error("Imported value differs");
  if (model.sheets[0].cells.get(key)?.formula) {
    let sum = 0;
    for (let c = 1; c < 9; c++)
      sum += Number(model.engine.get("bench", keyOf(r, c)));
    if (expected !== sum)
      throw new Error("Sorted formula differs from row values");
  }
}
const result = {
  timestamp: new Date().toISOString(),
  environment: {
    node: process.version,
    platform: process.platform,
    arch: process.arch,
  },
  rows: rowCount,
  columns: 100,
  populatedCells: cells.length,
  formulaCells: rowCount / 2,
  loadMs,
  editP50Ms: edits[Math.floor(edits.length * 0.5)],
  editP95Ms: edits[Math.floor(edits.length * 0.95)],
  undoP95Ms: Math.max(...undoTimes),
  redoP95Ms: Math.max(...redoTimes),
  dependencyRebuildMs,
  fullRecalculateMs,
  sortMs,
  exportMs,
  importMs,
  importCalculateMs,
  xlsxBytes: exported.data.length,
  importedCells: imported.snapshot.sheets[0].cells.length,
  peakRssMiB: process.resourceUsage().maxRSS / 1024,
  memory: process.memoryUsage(),
};
await mkdir(".cache", { recursive: true });
await writeFile(".cache/benchmark.json", JSON.stringify(result, null, 2));
console.log(JSON.stringify(result, null, 2));
