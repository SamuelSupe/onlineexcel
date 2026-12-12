import type { CellStyle, RegionCell } from "../core/types";

export const DEFAULT_FONT_SIZE = 10;
export const DEFAULT_TEXT_COLOR = "#293b32";

export function cellAlignment(cell: RegionCell) {
  return (
    (cell.displayStyle ?? cell.style).align ??
    (typeof cell.value === "number"
      ? "right"
      : typeof cell.value === "boolean"
        ? "center"
        : "left")
  );
}

export function applyCellFont(ctx: CanvasRenderingContext2D, style: CellStyle) {
  const size = ((style.fontSize ?? DEFAULT_FONT_SIZE) * 4) / 3;
  ctx.font = `${style.italic ? "italic " : ""}${style.bold ? "600 " : ""}${size}px ${style.fontFamily ?? "Arial, sans-serif"}`;
  return size;
}

export function cellLines(
  ctx: CanvasRenderingContext2D,
  text: string,
  wrapWidth?: number,
) {
  const paragraphs = text.split("\n");
  if (wrapWidth === undefined) return paragraphs;
  const lines: string[] = [];
  for (const paragraph of paragraphs) {
    let line = "";
    for (const char of paragraph) {
      if (line && ctx.measureText(line + char).width > wrapWidth) {
        lines.push(line);
        line = "";
      }
      line += char;
    }
    lines.push(line);
  }
  return lines;
}
