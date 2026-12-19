import { buildChart } from "../src/core/chart";
import { textWidth } from "../src/core/scene";
import type { ChartConfig } from "../src/core/types";

/** Build a chart at 480x300 unless the config says otherwise and return its nodes. */
export const build = (cfg: Record<string, unknown>): any[] =>
  buildChart({ width: 480, height: 300, ...cfg } as unknown as ChartConfig).nodes as any[];

/** The text nodes whose name matches `re` and that actually print something. */
export const texts = (ns: any[], re: RegExp): any[] =>
  ns.filter((n) => n.kind === "text" && re.test(n.name ?? "") && n.text?.trim());

/** The rectangle a text node's ink covers, from its alignment and font. */
export const ink = (t: any) => {
  const w = textWidth(t.text, t.fontSize, t.bold);
  const x = t.align === "right" ? t.x + t.w - w : t.align === "center" ? t.x + (t.w - w) / 2 : t.x;
  const base =
    t.valign === "top"
      ? t.y + t.fontSize
      : t.valign === "bottom"
        ? t.y + t.h - t.fontSize * 0.25
        : t.y + t.h / 2 + t.fontSize * 0.36;
  return { x0: x, x1: x + w, y0: base - t.fontSize * 0.8, y1: base + t.fontSize * 0.21 };
};

/** Every pair of the given texts whose ink overlaps by more than half a point each way. */
export const overlaps = (ts: any[]): string[] => {
  const bad: string[] = [];
  for (let i = 0; i < ts.length; i++)
    for (let j = i + 1; j < ts.length; j++) {
      const a = ink(ts[i]);
      const b = ink(ts[j]);
      if (Math.min(a.x1, b.x1) - Math.max(a.x0, b.x0) > 0.5 && Math.min(a.y1, b.y1) - Math.max(a.y0, b.y0) > 0.5)
        bad.push(`${ts[i].name} x ${ts[j].name}`);
    }
  return bad;
};
