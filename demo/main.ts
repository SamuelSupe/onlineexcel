import {
  createWorkbook,
  createPersistence,
  createIndexedDBStorage,
  mountEditor,
  listFunctions,
  supportedLocales,
  type Locale,
} from "../src/index";
import { createBenchmarkSnapshot, seedDemoWorkbook } from "./workbooks";
import "./style.css";
import { icon } from "../src/editor/icons";

const parameters = new URLSearchParams(location.search);
const benchmarkMode = parameters.get("benchmark") === "1";
const app = document.querySelector<HTMLDivElement>("#app")!;
app.innerHTML = `<header class="app-header"><div class="identity"><div class="logo">O<span>▦</span></div><div><h1>${benchmarkMode ? "百万单元格基准" : "销售运营工作簿"} <span>${benchmarkMode ? "临时数据" : "本地文件"}</span></h1><p>OnlineExcel <b>/</b> ${benchmarkMode ? "100,000 行 × 100 列 · 50,000 个公式" : "2026 年度业务分析"}</p></div></div><div class="header-right"><a href="/examples/react/">React 示例</a><a href="/examples/vue/">Vue 示例</a><a id="benchmark" target="_blank" rel="noopener"><span>${benchmarkMode ? "示例工作簿" : "大表基准"}</span></a><div class="avatar">OE</div></div></header><main id="editor"><p role="status">${benchmarkMode ? "正在生成并载入基准数据…" : "正在载入工作簿…"}</p></main><footer class="app-footer"><span><i></i> ${benchmarkMode ? "基准数据不自动保存 · 原工作簿和草稿保留在原标签页" : "草稿自动保存到本机 · 可嵌入任何 Web 应用"}</span><span id="function-count"></span></footer>`;
for (const link of app.querySelectorAll(".header-right a:not(#benchmark)"))
  link.prepend(icon("code"));
const benchmarkLink = app.querySelector<HTMLAnchorElement>("#benchmark")!;
benchmarkLink.prepend(icon("benchmark"));
const destination = new URL(location.href);
if (benchmarkMode) destination.searchParams.delete("benchmark");
else destination.searchParams.set("benchmark", "1");
benchmarkLink.href = destination.href;
benchmarkLink.title = "在独立标签页打开，不影响当前工作簿和草稿";

async function start() {
  // Paint the loading message before generating the million-cell fixture.
  await new Promise<void>((resolve) => requestAnimationFrame(() => resolve()));
  const startTime = performance.now();
  const workbook = await createWorkbook({
    workerUrl: new URL("../src/runtime/worker.ts", import.meta.url),
    ...(benchmarkMode
      ? { snapshot: createBenchmarkSnapshot() }
      : {
          sheets: [
            { name: "销售明细" },
            { name: "分析看板" },
            { name: "使用说明" },
          ],
        }),
  });
  try {
    const sheetIds = benchmarkMode
      ? { benchmark: "benchmark" }
      : await seedDemoWorkbook(workbook);
    const requestedLocale = parameters.get("locale");
    const locale: Locale = supportedLocales.includes(requestedLocale as Locale)
      ? (requestedLocale as Locale)
      : "zh-CN";
    // A benchmark never attaches to the demo's storage key, even while recovery is pending.
    const persistence = benchmarkMode
      ? undefined
      : createPersistence(workbook, {
          key: "onlineexcel-demo",
          storage: createIndexedDBStorage(),
        });
    const host = document.querySelector<HTMLElement>("#editor")!;
    host.replaceChildren();
    const editor = mountEditor(host, { workbook, locale, persistence });
    try {
      await editor.ready;
    } catch (error) {
      editor.destroy();
      persistence?.dispose();
      throw error;
    }
    document.querySelector("#function-count")!.textContent =
      `${listFunctions().length} 个公式函数 · ${benchmarkMode ? `载入 ${(performance.now() - startTime).toFixed(0)} ms` : "Worker 计算引擎"}`;
    // Exposed only by the demonstration page for integration experiments and repeatable browser QA.
    Object.assign(window, {
      onlineExcelDemo: { workbook, editor, persistence, sheetIds },
    });
  } catch (error) {
    await workbook.dispose();
    throw error;
  }
}
void start().catch(() => {
  const host = document.querySelector<HTMLElement>("#editor")!;
  host.innerHTML =
    '<p role="alert">工作簿载入失败，请刷新后重试。已保存的草稿不会被替换。</p><button type="button">重新载入</button>';
  const retry = host.querySelector("button")!;
  retry.prepend(icon("redo"));
  retry.onclick = () => location.reload();
});
