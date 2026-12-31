/**
 * think-cell's non-chart elements: harvey balls, checkboxes, process flows,
 * and a simple table — all as scenes for the same renderers as charts.
 */
import { chevronDepth, flattenPieces, type Scene, type SceneNode } from "./scene";
import {
  contrastInk,
  ellipsize,
  extraLinesHeight,
  finiteNodes,
  lineCount,
  maxLineCount,
  MIN_LABEL_FS,
  textWidth,
} from "./scene";
import { contrastRatio, flatOver, layoutBackground, lerpColor, rgbToHex, toRgb } from "./color";
import { DEFAULT_STYLE, PALETTE, resolveStyle } from "./style";
import type { ChartStyle } from "./types";
import { maxOf, pushAll } from "./agg";
import { authoredStyle } from "./authored-style";
import { CURRENCY_ABBREVIATION_PATTERN, ISO_CURRENCY_PATTERN } from "./currency-codes";
import { labelText, oneLine } from "./authored-text";
import { GROUP_GAP, latinNumerals } from "./native-digits";

const S = DEFAULT_STYLE;

/** The smallest a table cell is drawn at before its text is ellipsized instead. */
const MIN_TABLE_FS = 6;

/**
 * Shortens `text` with an ellipsis until it fits `maxW`. Neither PowerPoint renderer wraps or clips a text box, so a label
 * wider than its shape is drawn over its neighbours: this is the last resort once the font is at its floor.
 */
export function clipToWidth(text: string, fs: number, maxW: number, bold = false): string {
  // Coerced: the value may be a number (a KPI value, a year in a table cell), and `(2024).length` is undefined, so the walk
  // would never run.
  const t = String(text ?? "");
  // A font shrunk so the widest text fills the room exactly is measured a hair over it (`ellipsize` allows for that).
  if (textWidth(t, fs, bold) <= maxW + 1e-6) return t;
  // The shared walk (`ellipsize` in scene.ts), which does not cut a surrogate pair in half.
  return ellipsize(t, fs, bold, maxW);
}

/**
 * An arrowhead node's (x, y) is its TIP, and its body extends 1.8*size back along `angle`. This turns the glyph's intended
 * visual centre into that tip.
 */
function arrowheadTip(cx: number, cy: number, angle: number, size: number): { x: number; y: number } {
  const rad = (angle * Math.PI) / 180;
  return { x: cx + Math.cos(rad) * size * 0.9, y: cy + Math.sin(rad) * size * 0.9 };
}

/** The two colours of a Harvey ball: its full part and ring in the ink of the text beside it, on a disc that ink reads on. */
// The disc is picked for the ink's own colour, and the ink is then made solid as it is seen on that disc: a see-through
// ink drawn on it would take its colour, and an empty ball would read as a full one.
const ballInk = (text: string, canvas: string) => {
  const disc = contrastInk(rgbToHex(toRgb(text)), canvas);
  return { full: flatOver(text, disc), disc };
};

/** Harvey ball: fraction filled clockwise from 12 o'clock (0..1), in the text colour of the charts beside it (`chartStyle`). */
export function buildHarveyBall(fraction: number, size = 24, chartStyle?: Partial<ChartStyle>): Scene {
  const style = resolveStyle(authoredStyle(chartStyle));
  const { full, disc } = ballInk(style.text, style.background);
  const f = Math.max(0, Math.min(1, fraction || 0));
  const r = size / 2 - 1.5;
  const cx = size / 2;
  const cy = size / 2;
  const nodes: SceneNode[] = [
    { kind: "ellipse", cx, cy, rx: r, ry: r, fill: disc, stroke: full, strokeWidth: 1.25, name: "harvey-ring" },
  ];
  if (f >= 1) {
    nodes.push({ kind: "ellipse", cx, cy, rx: r - 1.5, ry: r - 1.5, fill: full, name: "harvey-fill" });
  } else if (f > 0) {
    nodes.push({
      kind: "wedge",
      cx,
      cy,
      r: r - 1.5,
      innerR: 0,
      startAngle: 0,
      endAngle: f * 360,
      fill: full,
      name: "harvey-fill",
    });
  }
  // A text alternative: `sceneToSvg` marks every scene `role="img"`, and an unnamed one fails axe-core's role-img-alt.
  // A ball neither empty nor full is not described as one.
  const percent = f > 0 && f < 1 ? Math.min(99, Math.max(1, Math.round(f * 100))) : f * 100;
  return { width: size, height: size, desc: `Harvey ball, ${percent}% filled.`, nodes: finiteNodes(nodes) };
}

export type CheckState = "yes" | "no" | "partial";

/** Checkbox / status mark: ✓ (good), ✗ (critical), − (neutral). */
export function buildCheckbox(state: CheckState, size = 20): Scene {
  const colors: Record<CheckState, string> = { yes: "#0ca30c", no: "#d03b3b", partial: "#898781" };
  const glyph: Record<CheckState, string> = { yes: "✓", no: "✗", partial: "–" };
  // A state that is not a state must not reach `Object.prototype` (`"__proto__"`, `"constructor"`); it falls back to the
  // neutral `partial` mark rather than throwing.
  const known: CheckState = Object.prototype.hasOwnProperty.call(glyph, state) ? state : "partial";
  // Named from the resolved state, so the text alternative matches what was drawn.
  const said: Record<CheckState, string> = { yes: "yes", no: "no", partial: "partial" };
  return {
    width: size,
    height: size,
    desc: `Checkbox, ${said[known]}.`,
    nodes: [
      {
        kind: "rect",
        x: 0.5,
        y: 0.5,
        w: size - 1,
        h: size - 1,
        fill: "#ffffff",
        stroke: colors[known],
        strokeWidth: 1.5,
        name: "check-box",
      },
      {
        kind: "text",
        x: 0,
        y: 0,
        w: size,
        h: size,
        text: glyph[known],
        fontSize: size * 0.62,
        bold: true,
        color: colors[known],
        align: "center",
        valign: "middle",
        name: "check-glyph",
      },
    ],
  };
}

/**
 * The most steps a process flow holds, so a year in months fits: in the pane's 480 pt row 12 chevrons leave each label about
 * 32 pt. Steps past the cap are not drawn.
 */
export const PROCESS_FLOW_MAX_STEPS = 12;

/** The slanted gap between two steps, in points along the row. */
const FLOW_GAP = 2;

/** Process flow: a row of chevrons with the active step highlighted. `background` is the slide's colour where it is known. */
export function buildProcessFlow(
  steps: string[],
  highlight = -1,
  width = 480,
  height = 40,
  background?: string,
): Scene {
  const canvas = layoutBackground(background);
  // The grey of the other steps, seen on a light grey slide, and darker on a slide of about that grey.
  let rest = "#c3c2b7";
  for (let t = 0.1; t < 1 && contrastRatio(rest, canvas) < 1.25; t += 0.1) rest = lerpColor("#c3c2b7", "#000000", t);
  // Public API: a non-array `steps` gives an empty flow, not a crash.
  const list: string[] = Array.isArray(steps) ? steps.slice(0, PROCESS_FLOW_MAX_STEPS).map(labelText) : [];
  const n = Math.max(1, list.length);
  // Each step stands with its notch around the point of the one before. Steps narrower than they are high have a point of half their width.
  const wide = (width + (height / 2 - FLOW_GAP) * (n - 1)) / n;
  const stepW = wide >= height ? wide : (2 * Math.max(0, width - FLOW_GAP * (n - 1))) / (n + 1);
  const depth = chevronDepth(stepW, height);
  const pitch = stepW - depth + FLOW_GAP;
  /** The line height of a label, and what the notch and the slanted sides leave it at that height. */
  const tall = (s: string, f: number) => f * 1.25 + extraLinesHeight(lineCount(s), f);
  /** The first has no notch. */
  const notch = (i: number) => (i ? depth : 0);
  const roomFor = (s: string, f: number, i: number) => stepW - notch(i) - depth * Math.min(1, tall(s, f) / height) - 1;
  // Shrink the labels to fit their own chevron.
  let fontSize = Math.min(11, height * 0.3);
  const overflows = (f: number) =>
    list.some((s, i) => textWidth(s, f, i === highlight) > roomFor(s, f, i) || tall(s, f) > height);
  while (fontSize > 6 && overflows(fontSize)) fontSize -= 0.5;
  const nodes: SceneNode[] = [];
  list.forEach((label, i) => {
    const x = i * pitch;
    const labelW = Math.max(0, roomFor(label, fontSize, i));
    const active = i === highlight;
    const fill = active ? PALETTE[0] : rest;
    nodes.push(
      { kind: "chevron", x, y: 0, w: stepW, h: height, fill, flatLeft: i === 0, name: `step-${i}` },
      {
        kind: "text",
        x: x + notch(i),
        y: 0,
        w: labelW,
        h: height,
        text: clipToWidth(label, fontSize, labelW, active),
        fontSize,
        bold: active,
        color: contrastInk(fill, canvas),
        align: "center",
        valign: "middle",
        name: `step-label-${i}`,
      },
    );
  });
  // Described from `list`, the sanitised steps; the highlight is named only if that step exists.
  const flowDesc = list.length
    ? `Process flow: ${list.filter((s) => s.trim()).join(", ")}.` +
      list
        .filter((s, i) => i === highlight && s.trim())
        .map((s) => ` ${s} highlighted.`)
        .join("")
    : "Process flow with no steps.";
  return { width, height, desc: flowDesc, nodes: finiteNodes(nodes) };
}

export interface KpiTileOptions {
  /** Small muted caption above the number, e.g. "Revenue". */
  label?: string;
  /** The big number, preformatted ("€4.2m", "87 NPS"). */
  value: string;
  /** Delta line, e.g. "+12% vs LY". A leading +/− picks the arrow. */
  delta?: string;
  /** Arrow direction override; default inferred from the delta's sign. */
  direction?: "up" | "down" | "flat";
  /** Whether up is the good direction (colors the delta). Default true. */
  goodIsUp?: boolean;
}

/** A currency as it stands before a number: "€", "US$", "DKK", "kr.", with the space after it. */
const MONEY = String.raw`(?:(?:[A-Z]{0,3}\p{Sc}|[A-Z]{3}|${CURRENCY_ABBREVIATION_PATTERN})\s?)?`;
/** The same before a bracket or after a dash, where three capitals must be a currency's: "LTM (12 months)" and "2019 - YTD" are no fall. */
const BRACKET_MONEY = String.raw`(?:(?:[A-Z]{0,3}\p{Sc}|${ISO_CURRENCY_PATTERN}|${CURRENCY_ABBREVIATION_PATTERN})\s?)?`;
const DASH = String.raw`[-−\u2010-\u2015﹣－]`;
const MINUS = String.raw`${DASH}\s{0,3}`;
/** A sign set right against a short name of a currency no list holds, and a space before its number: "-Cg. 3", "-F CFA 3". */
const UNLISTED = String.raw`\p{Lu}\p{L}{0,3}\.?(?:\s\p{Lu}{2,4})?\s{1,3}[.,]?\d`;
/** A minus or a dash and then its number: "-3", "– 3", "-US$ 3m", "DKK -3m". "(3)" and "£(3)" are an accountant's -3. */
const FALL = new RegExp(
  `^(?:${DASH}${UNLISTED}|${MONEY}${MINUS}${MONEY}[.,]?\\d|${BRACKET_MONEY}\\s{0,3}\\((?:${MINUS})?${MONEY}[.,]?\\d[^()]*\\))`,
  "u",
);
const RISE = new RegExp(`^(?:[+＋]${UNLISTED}|${MONEY}[+＋]\\s{0,3}${MONEY}[.,]?\\d)`, "u");

/** The arrows and triangles a change is marked with. */
const UP_MARKS = "▲▴△▵↑⬆⇧↗";
const DOWN_MARKS = "▼▾▽▿↓⬇⇩↘";
const DOWN = new RegExp(`^[${DOWN_MARKS}]`);
const UP = new RegExp(`^[${UP_MARKS}]`);
/** The mark (with the sign that makes it a picture), which the drawn arrow stands for. */
const LEADING_MARK = new RegExp(`^\\s*[${UP_MARKS}${DOWN_MARKS}]\\ufe0f?\\s*`);
/** An accountant's minus after the number: "3-", "1.234,5 -", "3- DKK". The datasheet reads the one without a space so too. After a decimal mark it is a price's ("12.-"). */
const TRAILING_MINUS = new RegExp(
  `^${MONEY}[.,]?\\d(?:(?:[\\d.,]|${GROUP_GAP}(?=\\d{3})){0,30}\\d)?\\s?%?${DASH}\\s?%?${BRACKET_MONEY}$`,
  "u",
);

/** Which way a change goes, by the mark it starts with. A sign with no number after it ("- n/a", "— Q3 vs Q2", "+ TBD") is no change. */
function directionOf(delta: string): "up" | "down" | "flat" {
  const text = latinNumerals(delta).trim();
  // "+0,0 % vs 2025" is no change, whatever its sign: the first number is the change.
  const first = /\d[\d.,:]*/.exec(text);
  if (first && !/[1-9]/.test(first[0])) return "flat";
  if (DOWN.test(text) || FALL.test(text) || TRAILING_MINUS.test(text)) return "down";
  return UP.test(text) || RISE.test(text) ? "up" : "flat";
}

/** The smallest a KPI tile's words are drawn: a smaller text defeats the tile. */
const KPI_VALUE_FLOOR = 11;

/** The largest bold size from `from` down to `floor` at which `text` fits `room`. */
function boldFit(text: string, room: number, from: number, floor: number, step: number): number {
  let fs = from;
  while (fs > floor && textWidth(text, fs, true) > room) fs = Math.max(floor, fs - step);
  return fs;
}

/**
 * The size the big text fits the tile at. Words are cut at the floor, a number never: it goes on down to the smallest size a label
 * has. A sentence that ends in a year is words: a word of four letters stands before its first digit.
 */
function kpiValueSize(value: string, room: number, height: number): number {
  const fs = boldFit(value, room, Math.min(26, height * 0.34), KPI_VALUE_FLOOR, 1);
  const digits = (text: string) => text.replace(/\P{Nd}/gu, "");
  const isWords = /^\P{Nd}*\p{L}{4}/u.test(value) || digits(clipToWidth(value, fs, room, true)) === digits(value);
  return isWords ? fs : boldFit(value, room, fs, MIN_LABEL_FS, 0.5);
}

/** KPI / number tile: big number, delta arrow and caption. The delta takes its good/bad colour from the direction and `goodIsUp`. */
export function buildKpiTile(opts: KpiTileOptions, width = 160, height = 90): Scene {
  // One line each: the tile has a row for each text. Coerced: `delta` arrives as JSON and may be a number.
  const label = oneLine(opts.label);
  const value = oneLine(opts.value);
  const delta = oneLine(opts.delta) || undefined;
  const dir = opts.direction ?? (delta ? directionOf(delta) : undefined);
  const goodIsUp = opts.goodIsUp ?? true;
  const deltaColor = dir === "flat" || dir == null ? S.mutedText : (dir === "up") === goodIsUp ? "#0ca30c" : "#d03b3b";

  const pad = 10;
  const labelFs = 10;
  const room = width - pad * 2;
  const valueFs = kpiValueSize(value, room, height);

  const nodes: SceneNode[] = [
    {
      kind: "rect",
      x: 0.5,
      y: 0.5,
      w: width - 1,
      h: height - 1,
      fill: "#ffffff",
      stroke: "#e1e0d9",
      strokeWidth: 1,
      name: "kpi-box",
    },
  ];
  let y = pad;
  if (label) {
    nodes.push({
      kind: "text",
      x: pad,
      y,
      w: width - pad * 2,
      h: labelFs * 1.3,
      text: clipToWidth(label, labelFs, width - pad * 2),
      fontSize: labelFs,
      color: S.mutedText,
      align: "left",
      valign: "top",
      name: "kpi-label",
    });
    y += labelFs * 1.5;
  }
  nodes.push({
    kind: "text",
    x: pad,
    y,
    w: width - pad * 2,
    h: valueFs * 1.25,
    // Ellipsized, since neither renderer clips a text box.
    text: clipToWidth(value, valueFs, room, true),
    fontSize: valueFs,
    bold: true,
    color: S.text,
    align: "left",
    valign: "top",
    name: "kpi-value",
  });
  if (delta) {
    const dy = height - pad - labelFs * 0.75;
    let dx = pad;
    if (dir && dir !== "flat") {
      const size = labelFs * 0.45;
      const angle = dir === "up" ? -90 : 90;
      // dy is the delta text's centre line; centre the glyph on it too.
      const tip = arrowheadTip(dx + size, dy, angle, size);
      nodes.push({
        kind: "arrowhead",
        x: tip.x,
        y: tip.y,
        angle,
        size,
        fill: deltaColor,
        name: "kpi-arrow",
      });
      dx += size * 2 + 4;
    }
    // Strip a leading arrow glyph — the arrowhead node already shows it.
    const text = delta.replace(LEADING_MARK, "");
    const deltaFs = boldFit(text, width - dx - pad, labelFs, 8, 0.5);
    nodes.push({
      kind: "text",
      x: dx,
      y: dy - labelFs * 0.75,
      w: width - dx - pad,
      h: labelFs * 1.5,
      text: clipToWidth(text, deltaFs, width - dx - pad, true),
      fontSize: deltaFs,
      bold: true,
      color: deltaColor,
      align: "left",
      valign: "middle",
      name: "kpi-delta",
    });
  }
  // Described from the coerced locals, so a numeric `delta` reads as drawn. The value carries its own units, so it is read as is.
  const kpiDesc = [
    label ? `${label}:` : "KPI:",
    value,
    delta ? `${delta}${dir && dir !== "flat" ? ` (${dir})` : ""}` : "",
  ]
    .filter(Boolean)
    .join(" ");
  return { width, height, desc: `${kpiDesc}.`, nodes: finiteNodes(nodes) };
}

export interface TableOptions {
  /**
   * "rules" (default): horizontal rules only (top, under the header, bottom), never side borders or lines between data rows.
   * "grid": a full grid with accent header and zebra rows.
   */
  style?: "rules" | "grid";
  /** Treat the last row as a totals row: bold, with a rule above and below. */
  totalRow?: boolean;
  /** A small separator gap after every N body rows (default 5; 0 disables). */
  groupRows?: number;
  /** The height the rows are to fit, in points: the font shrinks for it as it does for the width, to the same floor. */
  maxHeight?: number;
  /** The colours of the charts beside it: a "rules" table takes its `text` and `mutedText`, so that it is read on a dark slide. */
  chartStyle?: Partial<ChartStyle>;
}

/** Semantic colors for in-cell effects. */
const GOOD = "#0ca30c";
const BAD = "#d03b3b";

/**
 * In-cell effects, conditional-formatting style: leading tokens turn into
 * mini harvey balls, trend arrows, or semantic font colors.
 *   "[hb:0.75] Progress"  → ◕ Progress
 *   "[up] +14%" / "[down] -3%" / "[flat] 0%"
 *   "[good] on track" / "[bad] at risk"
 */
export function parseCell(raw: string): {
  text: string;
  harvey?: number;
  trend?: "up" | "down" | "flat";
  color?: string;
} {
  // Coerced: `cells` arrives as JSON, and a numeric cell (a year) has no `.match`.
  const text0 = labelText(raw);
  let text = text0;
  const out: ReturnType<typeof parseCell> = { text: text0 };
  let m: RegExpMatchArray | null;
  while ((m = text.match(/^\s*\[(hb:([\d.]+%?)|up|down|flat|good|bad)\]\s*/i))) {
    const tok = m[1].toLowerCase();
    if (tok.startsWith("hb:")) {
      const v = parseFloat(m[2]);
      // A bare "." parses to NaN; clamping NaN leaks it into the harvey fraction
      // (an empty ring with reserved space). Ignore a non-finite value instead.
      if (Number.isFinite(v)) out.harvey = Math.max(0, Math.min(1, m[2].includes("%") ? v / 100 : v));
    } else if (tok === "up" || tok === "down" || tok === "flat") out.trend = tok;
    else out.color = tok === "good" ? GOOD : BAD;
    text = text.slice(m[0].length);
  }
  out.text = text;
  return out;
}

/** Mini harvey ball + trend arrow glyph nodes for a cell, left of the text. */
function cellEffectNodes(
  cell: ReturnType<typeof parseCell>,
  x: number,
  cy: number,
  fs: number,
  ri: number,
  c: number,
  ink: ChartStyle,
): SceneNode[] {
  const nodes: SceneNode[] = [];
  let gx = x;
  if (cell.harvey != null) {
    const r = fs * 0.5;
    const { full, disc } = ballInk(ink.text, ink.background);
    nodes.push({
      kind: "ellipse",
      cx: gx + r,
      cy,
      rx: r,
      ry: r,
      fill: disc,
      stroke: full,
      strokeWidth: 1,
      name: `cell-hb-ring-${ri}-${c}`,
    });
    if (cell.harvey >= 1)
      nodes.push({ kind: "ellipse", cx: gx + r, cy, rx: r - 1, ry: r - 1, fill: full, name: `cell-hb-${ri}-${c}` });
    else if (cell.harvey > 0)
      nodes.push({
        kind: "wedge",
        cx: gx + r,
        cy,
        r: r - 1,
        innerR: 0,
        startAngle: 0,
        endAngle: cell.harvey * 360,
        fill: full,
        name: `cell-hb-${ri}-${c}`,
      });
    gx += r * 2 + 3;
  }
  if (cell.trend) {
    const size = fs * 0.42;
    const angle = cell.trend === "up" ? -90 : cell.trend === "down" ? 90 : 0;
    const fill = cell.trend === "up" ? GOOD : cell.trend === "down" ? BAD : ink.mutedText;
    // Centred on the text line and in its reserved slot, like the harvey ball above.
    const tip = arrowheadTip(gx + size, cy, angle, size);
    nodes.push({ kind: "arrowhead", x: tip.x, y: tip.y, angle, size, fill, name: `cell-trend-${ri}-${c}` });
  }
  return nodes;
}

/** What `textWidth`, which gives every letter one width, is short of on the signs of a number ("+14%"); a point is narrower than that. */
const signsWider = (text: string, fs: number): number => {
  const signs = (of: RegExp) => (text.match(of) ?? []).length;
  return fs * (0.28 * signs(/%/g) + 0.14 * signs(/[+−]/g) - 0.3 * signs(/[.,]/g));
};

/** The width reserved for a cell's effect glyphs before its text, whose own left edge they stand at. */
const effectW = (cell: ReturnType<typeof parseCell>, fs: number) => {
  const glyphs = (cell.harvey != null ? fs + 3 : 0) + (cell.trend ? fs * 0.84 + 3 : 0);
  return glyphs && Math.max(glyphs, glyphs + signsWider(cell.text, fs));
};

/** A cell's effect glyphs and its text. Every column but the first is right-aligned, so its glyph is placed at the text's own left edge. */
function cellContentNodes(
  cell: ReturnType<typeof parseCell>,
  { x, y, w, h }: { x: number; y: number; w: number; h: number },
  { fs, bold, color, ink }: { fs: number; bold: boolean; color: string; ink: ChartStyle },
  ri: number,
  c: number,
): SceneNode[] {
  const ew = effectW(cell, fs);
  const alignRight = c !== 0;
  const gx = alignRight ? Math.max(x + 5, x + w - 5 - textWidth(cell.text, fs, bold) - ew) : x + 5;
  return [
    ...cellEffectNodes(cell, gx, y + h / 2, fs, ri, c, ink),
    {
      kind: "text",
      x: x + 5 + ew,
      y,
      w: w - 10 - ew,
      h,
      text: clipToWidth(cell.text, fs, w - 10 - ew, bold),
      fontSize: fs,
      bold,
      color: cell.color ?? color,
      align: alignRight ? "right" : "left",
      valign: "middle",
      name: `cell-text-${ri}-${c}`,
    },
  ];
}

/**
 * Table element. The default "rules" style has rules at the top, under the header and at the bottom, a separator gap every
 * `groupRows` rows and an optional bold totals row. Cells accept in-cell effect tokens (see parseCell).
 */
export function buildTableScene(cellsIn: string[][], width = 480, opts: TableOptions = {}): Scene {
  const styleMode = opts.style ?? "rules";
  const groupEvery = opts.groupRows ?? 5;
  // A row is as untrusted as a cell: a null or bare-string row reads as an empty row.
  const cells = (Array.isArray(cellsIn) ? cellsIn : []).map((r) => (Array.isArray(r) ? r : []));
  const rows = cells.length;
  // No rows: the closing rule would sit at y = -0.5, above a zero-height scene. It still gets a `desc`, since `sceneToSvg`
  // marks every scene `role="img"`.
  if (rows === 0) return { width, height: 0, desc: "Empty table.", nodes: [] };
  const cols = Math.max(1, maxOf(cells.map((r) => r.length)));
  const parsed = cells.map((row) => row.map((c) => parseCell(c)));
  const colWidths = (f: number) =>
    Array.from({ length: cols }, (_, c) =>
      Math.max(f * 3, maxOf(parsed.map((r) => textWidth(r[c]?.text ?? "", f) + effectW(r[c] ?? { text: "" }, f) + 12))),
    );
  /**
   * The font every cell is drawn at, shrunk until the row fits. Column widths are proportional to the longest content and
   * then scaled to the table's width, and they are computed FROM the font, so a smaller font narrows the text without
   * narrowing its column. The fit asks at the weight each cell is drawn at (the header and total rows are bold). Floored at
   * MIN_TABLE_FS and then ellipsized: shrink while that buys readable text, clip the rest.
   */
  const fits = (f: number): boolean => {
    const ws = colWidths(f);
    const sc = width / (ws.reduce((a, b) => a + b, 0) || 1);
    return parsed.every((row, ri) =>
      row.every((cell, c) => {
        const bold = ri === 0 || (!!opts.totalRow && ri === rows - 1);
        return textWidth(cell.text, f, bold) + effectW(cell, f) <= ws[c] * sc - 10;
      }),
    );
  };
  const total = !!opts.totalRow;
  // The height in rows: the separator gaps are parts of one, so the whole of it follows the font.
  const gaps =
    styleMode === "rules"
      ? (groupEvery > 0 ? Math.max(0, Math.ceil((rows - (total ? 2 : 1)) / groupEvery) - 1) : 0) + (total ? 0.5 : 0)
      : 0;
  const lines = parsed.map((row) => maxLineCount(row.map((cell) => cell.text)));
  const moreLines = lines.reduce((sum, n) => sum + n - 1, 0);
  const tooTall = (f: number) =>
    (rows + 0.4 * gaps) * f * 2.1 + extraLinesHeight(moreLines + 1, f) > (opts.maxHeight ?? Infinity) + 0.01;
  let fs = 10;
  while (fs > MIN_TABLE_FS && (tooTall(fs) || !fits(fs))) fs -= 0.5;
  const gapH = fs * 2.1 * 0.4;
  // Column widths proportional to their longest content (incl. effect glyphs).
  const widths = colWidths(fs);
  const totalW = widths.reduce((a, b) => a + b, 0) || 1;
  const scale = width / totalW;
  const rules = styleMode === "rules";
  // A "grid" table has light cells of its own.
  const ink = rules ? resolveStyle(authoredStyle(opts.chartStyle)) : S;
  const rule = (y: number, weight: number, name: string): SceneNode => ({
    kind: "line",
    x1: 0,
    y1: y,
    x2: width,
    y2: y,
    stroke: ink.text,
    strokeWidth: weight,
    name,
  });

  const nodes: SceneNode[] = [];
  let y = 0;
  cells.forEach((row, ri) => {
    const header = ri === 0;
    const total = !!opts.totalRow && ri === rows - 1;
    // Separator gap after every N body rows (rules style).
    if (rules && groupEvery > 0 && ri > 1 && !total && (ri - 1) % groupEvery === 0) y += gapH;
    if (rules && total) {
      y += gapH * 0.5;
      nodes.push(rule(y, 0.75, "rule-total"));
    }
    // A cell of several lines makes its row that much higher.
    const rowH = fs * 2.1 + extraLinesHeight(lines[ri], fs);
    const fill = header ? PALETTE[0] : ri % 2 === 0 ? "#f4f3f0" : "#ffffff";
    let x = 0;
    for (let c = 0; c < cols; c++) {
      const w = widths[c] * scale;
      const cell = parsed[ri][c] ?? { text: "" };
      if (!rules)
        nodes.push({
          kind: "rect",
          x,
          y,
          w,
          h: rowH,
          fill,
          stroke: "#e1e0d9",
          strokeWidth: 0.75,
          name: `cell-${ri}-${c}`,
        });
      const color = !rules && header ? contrastInk(fill, ink.background) : ink.text;
      pushAll(nodes, cellContentNodes(cell, { x, y, w, h: rowH }, { fs, bold: header || total, color, ink }, ri, c));
      x += w;
    }
    y += rowH;
    if (rules && header) nodes.push(rule(y, 0.75, "rule-header"));
  });
  if (rules) {
    nodes.unshift(rule(0.5, 1.25, "rule-top"));
    nodes.push(rule(y - 0.5, 1.25, "rule-bottom"));
  }
  // `cols` is the widest row, which is what a ragged paste is drawn to; reusing it keeps the description equal to the grid.
  const tableDesc = `Table, ${rows} row${rows === 1 ? "" : "s"} by ${cols} column${cols === 1 ? "" : "s"}.`;
  flattenPieces(nodes, ink.background);
  return { width, height: y, desc: tableDesc, nodes: finiteNodes(nodes) };
}
