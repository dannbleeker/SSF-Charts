import type { ChartConfig, ChartStyle, Decorations } from "../types";
import { finiteNumber } from "../authored-number";
import { contrastInk, extraLinesHeight, maxLineCount, maxLineInk, textWidth, type SceneNode } from "../scene";
import { clipToWidth } from "../elements";
import {
  chartWideFormat,
  formatDay,
  formatDayRange,
  shortYear,
  formatNumber,
  monthStarts,
  niceTicks,
  tickStepFloor,
  resolveFormat,
  resolveAxisFormat,
  weekStarts,
  isoWeekday,
} from "../format";
import { seriesColor } from "../style";
import type { LayoutResult } from "./column";
import { bandFontSize, fitPlot, footnoteH, titleHeight, titleNode, MIN_LABEL_FS, onCanvas } from "./frame";
import { contrastRatio, flatOver, lerpColor, zoneFill } from "../color";
import { maxOf, minOf, pushAll } from "../agg";

/** A plot rectangle in points — the shape `fitPlot` returns. */
interface PlotBox {
  x: number;
  y: number;
  w: number;
  h: number;
}

/** The row each bracket stands in: ranges that overlap take rows of their own, the first free one from the top. */
function bracketLanes(brackets: readonly { from: number; to: number }[]): number[] {
  const lanes: { from: number; to: number }[][] = [];
  return brackets.map((b) => {
    let lane = lanes.findIndex((held) => held.every((o) => !(b.from < o.to && o.from < b.to)));
    if (lane < 0) lane = lanes.push([]) - 1;
    lanes[lane].push(b);
    return lane;
  });
}

/** The room a bracket's name has: its own span, and past it half the way to whatever stands next in its row. */
function bracketRoom(
  brackets: readonly { from: number; to: number }[],
  lanes: readonly number[],
  i: number,
  toX: (v: number) => number,
  width: number,
): number {
  const b = brackets[i];
  const [x1, x2] = [toX(b.from), toX(b.to)];
  let left = 0;
  let right = width;
  brackets.forEach((o, k) => {
    if (k === i || lanes[k] !== lanes[i]) return;
    if (o.to <= b.from) left = Math.max(left, (toX(o.to) + x1) / 2);
    else right = Math.min(right, (toX(o.from) + x2) / 2);
  });
  const mid = (x1 + x2) / 2;
  return Math.max(x2 - x1, 2 * Math.min(mid - left, right - mid));
}

/** How far beyond one line the tallest bracket name stands: every lane is that much taller. */
const bracketMore = (brackets: readonly { label: string }[], fs: number) =>
  extraLinesHeight(maxLineCount(brackets.map((b) => b.label)), fs);

/**
 * Bracket annotations above the timeline header. `spanLabel` is passed in so the brackets and the row loop write a
 * date the same way. A label is fitted to `bracketRoom`: shrunk, then a name is cut and a pair of dates left out. A
 * bracket whose row the chart is too low for is not drawn.
 */
function bracketNodes(
  brackets: readonly { label: string; from: number; to: number }[],
  { lanes, shownLanes }: { lanes: readonly number[]; shownLanes: number },
  toX: (v: number) => number,
  { titleH, width, height }: { titleH: number; width: number; height: number },
  style: ChartStyle,
  spanLabel: (s: number, e: number) => string,
): SceneNode[] {
  const out: SceneNode[] = [];
  const fs = style.fontSize;
  const more = bracketMore(brackets, fs);
  brackets.forEach((b, i) => {
    if (lanes[i] >= shownLanes) return;
    const x1 = toX(b.from);
    const x2 = toX(b.to);
    // A name with a line break takes its lines over its own bracket, in a lane that much taller.
    const y = titleH + fs * 1.5 + more + lanes[i] * (fs * 1.9 + more);
    if (y + 3.5 > height) return;
    const text = b.label || spanLabel(b.from, b.to);
    const room = bracketRoom(brackets, lanes, i, toX, width);
    let labelFs = fs * 0.9;
    while (labelFs > MIN_LABEL_FS && textWidth(text, labelFs, true) > room)
      labelFs = Math.max(MIN_LABEL_FS, labelFs - 0.5);
    const fits = textWidth(text, labelFs, true) <= room;
    out.push(
      { kind: "line", x1, y1: y, x2, y2: y, stroke: style.text, strokeWidth: 1, name: `bracket-${i}` },
      { kind: "line", x1, y1: y, x2: x1, y2: y + 3.5, stroke: style.text, strokeWidth: 1, name: `bracket-tick-a-${i}` },
      { kind: "line", x1: x2, y1: y, x2, y2: y + 3.5, stroke: style.text, strokeWidth: 1, name: `bracket-tick-b-${i}` },
    );
    if (fits || b.label)
      out.push({
        kind: "text",
        x: (x1 + x2 - room) / 2,
        y: y - fs * 1.35 - more,
        w: room,
        h: fs * 1.3 + more,
        text: fits ? text : clipToWidth(text, labelFs, room, true),
        fontSize: labelFs,
        bold: true,
        color: style.text,
        align: "center",
        valign: "middle",
        name: `bracket-label-${i}`,
      });
  });
  return out;
}

/**
 * Holiday shading (any granularity). Gated on `workdays` at the call site: under a working-day scale a holiday has
 * no width left to shade.
 */
function holidayNodes(
  holidays: readonly number[],
  toX: (v: number) => number,
  plot: PlotBox,
  style: ChartStyle,
): SceneNode[] {
  const out: SceneNode[] = [];
  for (const h of holidays) {
    const x1 = Math.max(plot.x, toX(h));
    const x2 = Math.min(plot.x + plot.w, toX(h + 1));
    if (x2 > x1) {
      out.push({
        kind: "rect",
        x: x1,
        y: plot.y,
        w: x2 - x1,
        h: plot.h,
        fill: zoneFill(style.background, "#efe7e7"),
        name: `holiday-${h}`,
      });
    }
  }
  return out;
}

/**
 * Weekend shading in week granularity. Gated on `!workdays` at the call site rather than left to the `x2 > x1`
 * guard: under a custom workweek (say Sun–Thu) Saturday has width again and the block would shade a working Sunday.
 */
function weekendNodes(
  span: { lo: number; hi: number },
  toX: (v: number) => number,
  plot: PlotBox,
  style: ChartStyle,
): SceneNode[] {
  const out: SceneNode[] = [];
  for (let d = Math.floor(span.lo) - 7; d <= span.hi + 7; d++) {
    if (isoWeekday(d) === 6) {
      const x1 = Math.max(plot.x, toX(d));
      const x2 = Math.min(plot.x + plot.w, toX(d + 2));
      if (x2 > x1) {
        out.push({
          kind: "rect",
          x: x1,
          y: plot.y,
          w: x2 - x1,
          h: plot.h,
          fill: zoneFill(style.background, "#f4f3f0"),
          name: `weekend-${d}`,
        });
      }
    }
  }
  return out;
}

/**
 * A "% Complete" row as the share of each bar it fills, 0..1, null where blank.
 *
 * The unit is decided per row, not per cell: a row is in percent when any value passes 1, else in fractions. The
 * datasheet strips a trailing "%" without dividing, so a row typed wholly within 0..1 reads as fractions
 * (the documented reading, docs/MANUAL.md, Gantt).
 */
function progressShares(values: (number | null)[]): (number | null)[] {
  const percent = values.some((v) => v != null && v > 1);
  return values.map((v) => (v == null ? null : Math.max(0, Math.min(1, percent ? v / 100 : v))));
}

/** A calendar-less bracket annotation: its label and the two values it spans. */
interface Bracket {
  label: string;
  from: number;
  to: number;
}

/** A numeric gutter column beside the task labels: heading, one cell per task, width. */
interface GutterColumn {
  label: string;
  cells: string[];
  /** The widest figure for each point of font, a section row's being bold. */
  widest: number;
  w: number;
}

/** Everything the datasheet says about the plan, read once so the drawing passes share one reading. */
interface GanttRows {
  starts: (number | null)[];
  ends: (number | null)[];
  milestones: (number | null)[];
  /** "After" row: 1-based predecessor index → dependency arrow. */
  after: (number | null)[];
  /** "Today" row: a single date/number → today line. */
  today: number | undefined;
  /** "Holiday(s)" row: dates shaded like weekends. */
  holidays: number[];
  /** Progress as the share of each bar it fills (see `progressShares`). */
  completes: (number | null)[];
  baseStarts: (number | null)[];
  baseEnds: (number | null)[];
  brackets: Bracket[];
  columns: GutterColumn[];
  /** The "Activity | Owner | Remark" category convention; ">" prefix indents. */
  acts: string[];
  indents: number[];
  owners: string[];
  remarks: string[];
  hasOwners: boolean;
  hasRemarks: boolean;
  /** A row with no bar data at all is a section header. */
  isHeader: boolean[];
}

/** Reads the Start/End/Milestone/... rows and the "Activity | Owner | Remark" categories. */
function readGanttRows(cfg: ChartConfig, fs: number): GanttRows {
  const { data } = cfg;
  const find = (re: RegExp) => data.series.find((s) => re.test(s.name.trim()));
  const typedStarts = find(/^start$/i)?.values ?? [];
  const typedEnds = find(/^end$/i)?.values ?? [];
  // An end-before-start pair is read in the order its two dates run, for the bar, the arrows and the critical path alike.
  const slipped = (c: number) => typedStarts[c] != null && typedEnds[c] != null && typedEnds[c]! < typedStarts[c]!;
  const starts = typedStarts.map((v, c) => (slipped(c) ? typedEnds[c] : v));
  const ends = typedEnds.map((v, c) => (slipped(c) ? typedStarts[c] : v));
  const milestones = find(/^milestone$/i)?.values ?? [];
  const after = find(/^(after|dep(endency)?)$/i)?.values ?? [];
  const today = (find(/^today$/i)?.values ?? []).find((v): v is number => v != null);
  const holidays = (find(/^holidays?$/i)?.values ?? []).filter((v): v is number => v != null);
  // Progress (0-100 or 0-1, one unit per row) and plan-vs-actual baseline rows.
  const completes = progressShares(find(/^%?\s*complete$/i)?.values ?? []);
  const baseStarts = find(/^baseline\s*start$/i)?.values ?? [];
  const baseEnds = find(/^baseline\s*end$/i)?.values ?? [];
  /** "Bracket <label>" rows: the min and max of the non-null values span an annotation. */
  const brackets = data.series
    .filter((s) => /^bracket\b/i.test(s.name.trim()))
    .map((s) => {
      const vals = s.values.filter((v): v is number => v != null);
      // A bracket needs two endpoints; fewer is dropped, and the guard keeps an empty row from reaching ±Infinity.
      const ok = vals.length >= 2;
      return {
        label: s.name.replace(/^bracket\s*:?\s*/i, "").trim(),
        from: ok ? minOf(vals) : 0,
        to: ok ? maxOf(vals) : 0,
        ok,
      };
    })
    .filter((b) => b.ok);
  // A task that is planned and not started has only its baseline, and is a task.
  const isHeader = data.categories.map(
    (_, c) =>
      starts[c] == null && ends[c] == null && milestones[c] == null && (baseStarts[c] == null || baseEnds[c] == null),
  );
  // "Column <label>" rows: a numeric gutter column beside the task labels. Each resolves its own format, since the
  // chart-wide one is resolved over epoch-day ticks. suffix/forceSign are deliberately not picked up: units belong in the label.
  const columns = data.series
    .filter((s) => /^column\b/i.test(s.name.trim()))
    .map((s) => {
      const nums = s.values.filter((v): v is number => v != null);
      const fmt = resolveFormat(nums, chartWideFormat(cfg.numberFormat));
      const label = s.name
        .trim()
        .replace(/^column\s*:?\s*/i, "")
        .trim();
      const cells = s.values.map((v) => (v == null ? "" : formatNumber(v, fmt)));
      const widest = maxOf(
        isHeader.map((header, c) => textWidth(cells[c] ?? "", 1, header)),
        0,
      );
      const w = Math.min(cfg.width * 0.12, Math.max(textWidth(label, fs * 0.9, true), widest * fs) + 10);
      return { label, cells, widest, w };
    });

  const parts = data.categories.map((c) => c.split("|").map((p) => p.trim()));
  const owners = parts.map((p) => p[1] ?? "");
  const remarks = parts.map((p) => p[2] ?? "");
  return {
    starts,
    ends,
    milestones,
    after,
    today,
    holidays,
    completes,
    baseStarts,
    baseEnds,
    brackets,
    columns,
    acts: parts.map((p) => p[0].replace(/^>+\s*/, "")),
    indents: parts.map((p) => (p[0].startsWith(">") ? 1 : 0)),
    owners,
    remarks,
    hasOwners: owners.some(Boolean),
    hasRemarks: remarks.some(Boolean),
    isHeader,
  };
}

/** The index of the activity row `c` waits on ("After" row, 1-based), or -1 when it names no usable row: a header has no date to wait for. */
function predecessorOf({ after, isHeader }: GanttRows): (c: number) => number {
  return (c) => {
    const pred = after[c];
    if (pred == null) return -1;
    const p = Math.round(pred) - 1;
    return p !== c && isHeader[p] === false ? p : -1;
  };
}

/**
 * Critical path: over the "After" edges, the chain that ends last (of two that end together, the greater cumulative
 * duration). Its activities are flagged and the arrows between them follow. Empty when nothing has a predecessor.
 */
function criticalActivities(rows: GanttRows, predOf: (c: number) => number): Set<number> {
  const { starts, ends, milestones, isHeader } = rows;
  const critical = new Set<number>();
  if (!rows.after.some((v) => v != null)) return critical;
  const dur = (c: number) => (starts[c] != null && ends[c] != null ? Math.max(0, ends[c]! - starts[c]!) : 0);
  // Longest cumulative duration ending at each activity (memoized; cycle-safe).
  const cum: number[] = isHeader.map(() => -1);
  const seen = new Set<number>();
  const longest = (c: number): number => {
    if (cum[c] >= 0) return cum[c];
    if (seen.has(c)) return dur(c); // break any accidental cycle
    seen.add(c);
    const p = predOf(c);
    const v = dur(c) + (p >= 0 ? longest(p) : 0);
    seen.delete(c);
    return (cum[c] = v);
  };
  let end = -1;
  let last = -Infinity;
  isHeader.forEach((header, c) => {
    if (header || predOf(c) < 0) return;
    const at = Math.max(ends[c] ?? -Infinity, milestones[c] ?? -Infinity, starts[c] ?? -Infinity);
    if (end < 0 || at > last || (at === last && longest(c) > longest(end))) {
      last = at;
      end = c;
    }
  });
  for (let c = end; c >= 0; c = predOf(c)) {
    if (critical.has(c)) break;
    critical.add(c);
  }
  return critical;
}

/** The widths of the text gutters and the numeric columns that survived the width budget. */
interface Gutters {
  catW: number;
  ownerW: number;
  remarkW: number;
  fitted: GutterColumn[];
  colsW: number;
}

/** The one size a column's figures are drawn at: `fs`, or what puts the widest inside it, section rows being bold. */
function columnFont(col: GutterColumn, fs: number): number {
  const widest = col.widest * fs;
  return widest > col.w - 6 ? (fs * (col.w - 6)) / widest : fs;
}

/**
 * The gutters either side of the timeline, sized from their longest strings and
 * then squeezed into a budget that leaves the timeline its share.
 */
function ganttGutters(cfg: ChartConfig, rows: GanttRows, fs: number): Gutters {
  const { acts, indents, owners, remarks } = rows;
  // The task-name gutter is reserved for the longest name at its own indent, as each row is drawn into `catW - 6 - indent * 10`.
  const catW0 = Math.min(
    cfg.width * 0.32,
    Math.max(0, maxOf(acts.map((c, i) => textWidth(c, fs, rows.isHeader[i]) + indents[i] * 10))) + 10,
  );
  const ownerW0 = rows.hasOwners ? Math.max(0, maxOf(owners.map((o) => textWidth(o, fs)))) + 12 : 0;
  const remarkW0 = rows.hasRemarks ? Math.max(0, maxOf(remarks.map((o) => textWidth(o, fs * 0.9)))) + 12 : 0;
  // Nothing else caps what the gutters take together (a "Column" row is capped, their count is not), and a negative
  // `plot.w` inverts toX. Keep a fifth of the width for the timeline: drop whole gutter columns once they no longer
  // fit, then shrink the text gutters if the labels alone still overflow.
  const gutterBudget = Math.max(0, cfg.width * 0.8 - 6);
  let room = Math.max(0, gutterBudget - catW0 - ownerW0 - remarkW0);
  const fitted = rows.columns.filter((c) => {
    // A figure too wide for the capped column at any readable size: it is never cut, so the column goes.
    if (c.w > room || columnFont(c, fs) < MIN_LABEL_FS) return false;
    room -= c.w;
    return true;
  });
  const textGutters = catW0 + ownerW0 + remarkW0;
  const gutterScale = textGutters > gutterBudget ? gutterBudget / textGutters : 1;
  return {
    catW: catW0 * gutterScale,
    ownerW: ownerW0 * gutterScale,
    remarkW: remarkW0 * gutterScale,
    fitted,
    colsW: fitted.reduce((a, c) => a + c.w, 0),
  };
}

/** Where everything sits on the page: the fitted plot, the row pitch, the bar and the fitted font sizes. */
interface GanttGeometry extends Gutters {
  titleH: number;
  plot: PlotBox;
  /** The header strip above the plot and the font its labels are drawn at. */
  headBand: number;
  headFs: number;
  slotH: number;
  /** The font of the three row texts, and of the in-bar label and the remark. 0 = no room for one. */
  rowFs: number;
  smallRowFs: number;
  /** Where the columns right of the timeline start: past the half of a milestone that hangs over its end. */
  textX: number;
  barH: number;
  /** The row each bracket stands in, and how many rows are drawn. */
  lanes: number[];
  shownLanes: number;
}

/** Fits the plot between the title/brackets/header above and the today strip/footnote below, then derives the row geometry from it. */
function ganttGeometry(cfg: ChartConfig, style: ChartStyle, decor: Decorations, rows: GanttRows): GanttGeometry {
  const fs = style.fontSize;
  const titleH = titleHeight(cfg, style);
  // The rows of brackets take at most a third of the height, and always one: more would grow the plot back through them.
  const lanes = bracketLanes(rows.brackets);
  const lane = fs * 1.9 + bracketMore(rows.brackets, fs);
  const shownLanes = lanes.length ? Math.min(maxOf(lanes) + 1, Math.max(1, Math.floor(cfg.height / 3 / lane))) : 0;
  const bracketH = shownLanes * lane;
  const headerH = fs * 1.6;
  const gutters = ganttGutters(cfg, rows, fs);
  const { catW, ownerW, remarkW, colsW } = gutters;
  const bottomH = (rows.today != null ? fs * 1.6 : 6) + footnoteH(cfg, style, decor);
  // Fitted before the row geometry is derived: `slotH` and `barH` read plotH, and a negative one would hang the bars above the plot.
  const plotBox = fitPlot(cfg, {
    x: 0,
    y: titleH + bracketH + headerH,
    w: cfg.width,
    h: cfg.height - titleH - bracketH - headerH - bottomH,
  });
  const plotH = plotBox.h;
  // The header strip is measured against the title, not a flat `fs * 1.6`: `fitPlot` can leave the plot's top inside
  // the title's band. A band that cannot carry a readable label draws none.
  const headBand = Math.max(0, Math.min(headerH, plotBox.y - titleH));
  const headFs = bandFontSize(fs * 0.9, headBand, 1.2);
  // Derived here because the right margin depends on it (see `msR`); it reads only `plotH` and the row count.
  const slotH = plotH / Math.max(1, cfg.data.categories.length);
  // The three row texts (activity, owner, remark) are centred on their row in a box `fs * 1.5` tall, so they are
  // bound by the row and shrunk together, so one row reads at one size. Zero means the row cannot carry a name: it
  // is dropped and the bar still shows the span.
  // A name with line breaks takes that many lines of its row.
  const rowFs = bandFontSize(fs, slotH, 0.5 + maxLineInk([...rows.acts, ...rows.owners, ...rows.remarks]));
  /** The in-bar span label and the remark are drawn at 0.9 of the row font, so they floor later; zero means no room. */
  const smallRowFs = rowFs * 0.9 >= MIN_LABEL_FS ? rowFs * 0.9 : 0;
  const barH = Math.min(slotH * 0.55, fs * 1.4);
  // A milestone is a circle centred on its date, so half of it sits right of the last position the timeline reaches.
  // Unlike a label it cannot be nudged, so the timeline ends far enough from the edge for the whole marker. Reserved
  // only when the data has a milestone.
  const msR = rows.milestones.some((v) => v != null) ? barH * 0.45 : 0;
  const plot = fitPlot(cfg, {
    x: catW + colsW,
    y: plotBox.y,
    // Math.max: at a tiny width even zero gutters overrun the right margin, and a negative width would invert the timeline.
    w: Math.max(0, cfg.width - catW - colsW - ownerW - remarkW - 6 - msR),
    h: plotH,
  });
  const textX = plot.x + plot.w + msR;
  return { ...gutters, titleH, plot, headBand, headFs, slotH, rowFs, smallRowFs, barH, textX, lanes, shownLanes };
}

/** The timeline's extent, its calendar granularity and the ticks that follow from it. */
interface TimelineSpan {
  dates: boolean;
  /** The data's own extent. */
  lo: number;
  hi: number;
  weeks: boolean;
  quarters: boolean;
  years: boolean;
  ticks: number[];
  /** The axis domain: the ticks, widened to the data on a calendar. */
  t0: number;
  t1: number;
}

function timelineSpan(cfg: ChartConfig, rows: GanttRows): TimelineSpan {
  const content = [
    ...rows.starts,
    ...rows.ends,
    ...rows.milestones,
    // A slipped plan has its baseline outside the actual span, so the ghost bars count in the extent.
    ...rows.baseStarts,
    ...rows.baseEnds,
    ...(rows.today != null ? [rows.today] : []),
    ...rows.brackets.flatMap((b) => [b.from, b.to]),
  ].filter((v): v is number => v != null);
  // Holidays are shading behind the plan: a year of them beside a short plan must not stretch the axis.
  const all = content.length ? content : rows.holidays.filter((v): v is number => v != null);
  const lo = minOf(all.length ? all : [0]);
  const hi = maxOf(all.length ? all : [1]);
  // Numbers no calendar holds (a timestamp in nanoseconds, say) are drawn as numbers. Past 2^53 a walk from day to day also never ends.
  const dates = !!cfg.data.dates && Math.max(-lo, hi) <= 1e8;
  // Calendar granularity by span: weeks → months → quarters → years. The years tier keeps a long plan's axis bounded;
  // `monthStarts` takes the step directly, so its walk is the walk the ticks need.
  const weeks = dates && hi - lo <= 130;
  const quarters = dates && hi - lo > 550;
  // ~6 years, the point at which quarters pass two dozen ticks.
  const years = dates && hi - lo > 2200;
  const ticks = dates
    ? weeks
      ? weekStarts(lo - 7, hi + 7)
      : monthStarts(lo - 31, hi + 31, years ? 12 * Math.ceil((hi - lo) / 73000) : quarters ? 3 : 1)
    : niceTicks(lo, hi, 6, tickStepFloor(cfg.numberFormat));
  const t0 = dates ? Math.min(lo, ticks[0] ?? lo) : ticks[0];
  const t1 = dates ? Math.max(hi, ticks[ticks.length - 1] ?? hi) : ticks[ticks.length - 1];
  return { dates, lo, hi, weeks, quarters, years, ticks, t0, t1 };
}

/**
 * Width for a span that collapses to nothing: a weekend-only task on a working-day scale, or a single-day activity
 * (Start === End) on any scale.
 */
const HAIRLINE = 1.5;

/** The value → x map and the minimum width a span keeps on it. */
interface TimeScale {
  toX: (v: number) => number;
  /** Nonzero only on a working-day scale, the one scale that can collapse a span covering real days. */
  minW: number;
  workdays: boolean;
}

/**
 * Working-day timeline: non-working days get zero width, so a bar's length reads as the working days it contains.
 * Every x in this file goes through toX. Calendar only: "working day" means nothing on a numeric timeline.
 */
function timeScale(cfg: ChartConfig, span: TimelineSpan, holidays: number[], plot: PlotBox): TimeScale {
  const { dates, t0, t1 } = span;
  const wdCfg = cfg.gantt?.workdays;
  // Only the numbers that name a weekday: with none of them (`["Mon"]`, `[0]`) no day would count, and every bar was a hairline.
  const named = Array.isArray(wdCfg)
    ? wdCfg.map((n) => Math.round(finiteNumber(n) ?? NaN)).filter((n) => n >= 1 && n <= 7)
    : [];
  const workSet = new Set(wdCfg === true ? [1, 2, 3, 4, 5] : named);
  // ~55 years. A mistyped date must not allocate a giant array.
  const SPAN_CAP = 20000;
  const workdays = dates && workSet.size > 0 && t1 - t0 <= SPAN_CAP;
  const offDays = new Set(holidays.map((h) => Math.round(h)));
  const pre: number[] = [];
  if (workdays) {
    let n = 0;
    for (let d = Math.floor(t0); d <= Math.ceil(t1); d++) {
      // Working days strictly before d, so a span's width is the working days it contains: Mon→Fri stays 4 units, Mon→Mon becomes 5, not 7.
      pre.push(n);
      if (workSet.has(isoWeekday(d)) && !offDays.has(d)) n++;
    }
  }
  // The last prefix entry is the working-day count of [t0, t1), so toX(t1) lands exactly on the right edge, as the linear branch does.
  const workTotal = pre.length ? pre[pre.length - 1] : 0;
  const workIndex = (v: number) => pre[Math.max(0, Math.min(pre.length - 1, Math.round(v) - Math.floor(t0)))];
  const toX = (v: number) =>
    workdays
      ? plot.x + (workIndex(v) / Math.max(1, workTotal)) * plot.w
      : plot.x + ((v - t0) / (t1 - t0 || 1)) * plot.w;
  return { toX, minW: workdays ? HAIRLINE : 0, workdays };
}

/** How a tick and a span are written: calendar tiers on a calendar, the axis number format otherwise. */
function timelineLabels(cfg: ChartConfig, span: TimelineSpan) {
  const { dates, years, quarters, weeks, ticks } = span;
  const auto = resolveAxisFormat(ticks, cfg.numberFormat);
  // Plain years (2024 to 2027) are no quantities: "2,024" names none.
  const yearly = !dates && ticks.every((t) => t >= 1800 && t <= 2200);
  const fmt = yearly ? { ...auto, grouping: false } : auto;
  // `before` is the tick whose name stands to the left of this one: a month says its year where that changes.
  const tickLabel = (t: number, before?: number) => {
    if (!dates) return formatNumber(t, fmt);
    const d = new Date(t * 86400000);
    // A yearly tick is a year, not "Q1" of one; four digits, since two do not say which century.
    if (years) return String(d.getUTCFullYear());
    if (quarters) return `Q${Math.floor(d.getUTCMonth() / 3) + 1} ${shortYear(d.getUTCFullYear())}`;
    if (weeks) return formatDay(t);
    return formatDay(t, before === undefined || new Date(before * 86400000).getUTCFullYear() !== d.getUTCFullYear());
  };
  // `formatDayRange`, not two `formatDay`s: a span's ends are two specific days, and `formatDay`'s month-start
  // shorthand belongs to the tick strip. A span's own ends need not land on a tick step: 2.5 to 7.5 on an axis of whole numbers is not "3–8".
  const spanLabel = (s: number, e: number) => {
    if (dates) return formatDayRange(s, e);
    const own = [0, 1].find((d) => [s, e].every((v) => Math.abs(v * 10 ** d - Math.round(v * 10 ** d)) < 1e-6)) ?? 2;
    const set = typeof cfg.numberFormat?.decimals === "number";
    const decimals = set || typeof fmt.decimals !== "number" ? fmt.decimals : Math.max(fmt.decimals, own);
    return [s, e].map((v) => formatNumber(v, { ...fmt, decimals })).join(s < 0 || e < 0 ? " – " : "–");
  };
  return { tickLabel, spanLabel };
}

/** Timeline header on top + vertical gridlines (think-cell's calendar strip). */
function timelineHeaderNodes(
  span: TimelineSpan,
  toX: (v: number) => number,
  tickLabel: (t: number, before?: number) => string,
  geo: GanttGeometry,
  style: ChartStyle,
  width: number,
): SceneNode[] {
  const { plot, headBand, headFs } = geo;
  const fs = style.fontSize;
  const nodes: SceneNode[] = [];
  // The ink of the last column head ends 6pt inside its gutter (`gutterColumnNodes`); the first label keeps 8pt past that.
  const headsRight =
    headFs > 0 && geo.fitted.length ? geo.catW + geo.fitted.reduce((w, col) => w + col.w, 0) - 6 + 8 : -Infinity;
  // Where each label lands: centred on its tick, the first kept past the column heads and the last on the chart.
  // Spacing is judged here, on the nudged position, because the nudge itself closes or opens gaps.
  const labelsAt = (step: number) =>
    span.ticks.map((t, i) => {
      const text = tickLabel(t, span.ticks[i - step]);
      const half = textWidth(text, headFs) / 2;
      const at = Math.min(Math.max(toX(t), half, headsRight + half), Math.max(half, width - half - 2));
      return { text, half, at };
    });
  // One regular step for the whole strip (every tick, every second, every third ...): the smallest at which no two
  // drawn names touch. A greedy keep-or-skip would drop a lone short month.
  const clear = (labels: ReturnType<typeof labelsAt>, step: number) => {
    for (let i = 0; i + step < labels.length; i += step) {
      const a = labels[i];
      const b = labels[i + step];
      if (b.at - a.at < Math.max(fs * 2.6, a.half + b.half + 2)) return false;
    }
    return true;
  };
  let step = 1;
  let labels = labelsAt(step);
  while (step < labels.length && !clear(labels, step)) labels = labelsAt(++step);
  span.ticks.forEach((t, i) => {
    const x = toX(t);
    nodes.push({
      kind: "line",
      x1: x,
      y1: plot.y,
      x2: x,
      y2: plot.y + plot.h,
      stroke: style.gridline,
      strokeWidth: 0.75,
      name: "gridline",
    });
    if (headFs > 0 && i % step === 0)
      nodes.push({
        kind: "text",
        x: labels[i].at - 24,
        y: plot.y - headBand,
        w: 48,
        h: headBand,
        text: labels[i].text,
        fontSize: headFs,
        color: style.mutedText,
        align: "center",
        valign: "middle",
        name: "timeline",
      });
  });
  return nodes;
}

/** What the row-drawing passes share: the datasheet, the page geometry, the time scale and the chart's own style. */
interface RowEnv {
  rows: GanttRows;
  geo: GanttGeometry;
  scale: TimeScale;
  spanLabel: (s: number, e: number) => string;
  critical: Set<number>;
  style: ChartStyle;
  decor: Decorations;
  width: number;
}

/** The light band behind a section header row. */
function sectionBandNodes({ geo, style, width }: RowEnv, c: number, cy: number): SceneNode[] {
  const { slotH } = geo;
  // The band is the slot less a point of air either side; under two points it is not drawn, and a header is still one by its bold name.
  return slotH > 2
    ? [
        {
          kind: "rect",
          x: 0,
          y: cy - slotH / 2 + 1,
          w: width,
          h: slotH - 2,
          fill: zoneFill(style.background, "#f0efec"),
          name: `section-${c}`,
        },
      ]
    : [];
}

/** A section header row: bold label, no bar — and optionally the auto-summary bar over its children. */
function sectionRowNodes(env: RowEnv, c: number, cy: number): SceneNode[] {
  const { rows, geo, scale, style, decor, width } = env;
  const { barH, rowFs } = geo;
  const { starts, ends, milestones, isHeader } = rows;
  const nodes: SceneNode[] = [];
  // Auto-summary bar: span of the child activities' starts, ends and milestones
  // (the rows below this header up to the next header), with end caps.
  let s = Infinity;
  let e = -Infinity;
  if (decor.summaryBars) {
    for (let k = c + 1; k < isHeader.length && !isHeader[k]; k++) {
      for (const v of [starts[k], ends[k], milestones[k]]) {
        if (v != null) {
          s = Math.min(s, v);
          e = Math.max(e, v);
        }
      }
    }
  }
  const bar = e > s;
  // The name ends before the summary bar and before the row's first figure (`gutterColumnNodes`).
  let nameEnd = bar ? scale.toX(s) : Infinity;
  let colX = geo.catW;
  for (const col of geo.fitted) {
    if (col.cells[c]) {
      const colFs = columnFont(col, rowFs);
      nameEnd = Math.min(nameEnd, colX + col.w - 6 - textWidth(col.cells[c], colFs, true));
      break;
    }
    colX += col.w;
  }
  if (rowFs > 0)
    nodes.push({
      kind: "text",
      x: 0,
      y: cy - rowFs * 0.75,
      w: width,
      h: rowFs * 1.5,
      text: nameEnd < Infinity ? clipToWidth(rows.acts[c], rowFs, nameEnd - 4, true) : rows.acts[c],
      fontSize: rowFs,
      bold: true,
      color: style.text,
      align: "left",
      valign: "middle",
      name: `category-${c}`,
    });
  if (bar) {
    const x1 = scale.toX(s);
    const x2 = scale.toX(e);
    const sbH = barH * 0.4;
    nodes.push(
      {
        kind: "rect",
        x: x1,
        y: cy - sbH / 2,
        w: Math.max(x2 - x1, scale.minW),
        h: sbH,
        fill: style.text,
        name: `summary-${c}`,
      },
      {
        kind: "line",
        x1,
        y1: cy - sbH / 2,
        x2: x1,
        y2: cy + sbH * 1.4,
        stroke: style.text,
        strokeWidth: 1.25,
        name: `summary-cap-a-${c}`,
      },
      {
        kind: "line",
        x1: x2,
        y1: cy - sbH / 2,
        x2,
        y2: cy + sbH * 1.4,
        stroke: style.text,
        strokeWidth: 1.25,
        name: `summary-cap-b-${c}`,
      },
    );
  }
  return nodes;
}

/** The task name, then the responsible and remark columns right of the timeline. */
function taskLabelNodes(env: RowEnv, c: number, cy: number): SceneNode[] {
  const { rows, geo, style } = env;
  const { textX, rowFs, smallRowFs, catW, ownerW, remarkW } = geo;
  const nodes: SceneNode[] = [];
  if (rowFs > 0) {
    // Clipped to its box: `catW` is capped and scaled down, so a long task name is routinely wider than the gutter
    // and would run across the plot.
    const catBoxW = catW - 6 - rows.indents[c] * 10;
    nodes.push({
      kind: "text",
      x: rows.indents[c] * 10,
      y: cy - rowFs * 0.75,
      w: catBoxW,
      h: rowFs * 1.5,
      text: clipToWidth(rows.acts[c], rowFs, catBoxW),
      fontSize: rowFs,
      color: style.text,
      align: "left",
      valign: "middle",
      name: `category-${c}`,
    });
  }
  // Responsible + remark columns right of the timeline. A row that cannot carry its name cannot carry these either.
  if (rows.hasOwners && rows.owners[c] && rowFs > 0) {
    nodes.push({
      kind: "text",
      x: textX + 6,
      y: cy - rowFs * 0.75,
      w: ownerW - 6,
      h: rowFs * 1.5,
      // Clipped like the task name: `ownerW` is scaled down with the other gutters, so its box is routinely narrower than the name.
      text: clipToWidth(rows.owners[c], rowFs, ownerW - 6),
      fontSize: rowFs,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: `owner-${c}`,
    });
  }
  if (rows.hasRemarks && rows.remarks[c] && smallRowFs > 0) {
    nodes.push({
      kind: "text",
      x: textX + ownerW + 4,
      y: cy - rowFs * 0.7,
      w: remarkW - 4,
      h: rowFs * 1.4,
      text: clipToWidth(rows.remarks[c], smallRowFs, remarkW - 4),
      fontSize: smallRowFs,
      color: style.mutedText,
      align: "left",
      valign: "middle",
      name: `remark-${c}`,
    });
  }
  return nodes;
}

/** The ink of a bar's label: the bar's own, the done part's where it stands on that alone, else the one that reads on both. */
function labelInk(bar: string, done: string, doneTo: number, x: number, w: number, canvas: string): string {
  if (x >= doneTo) return contrastInk(bar, canvas);
  if (x + w <= doneTo) return contrastInk(done, canvas);
  const worst = (ink: string) => minOf([bar, done].map((fill) => contrastRatio(ink, flatOver(fill, canvas))));
  const [a, b] = [contrastInk(bar, canvas), contrastInk(done, canvas)];
  return worst(b) > worst(a) ? b : a;
}

/** A task's marks on the timeline: the baseline ghost, the bar with its progress fill and span label, and the milestone. */
function taskMarkNodes(env: RowEnv, c: number, cy: number): SceneNode[] {
  const { rows, geo, scale, spanLabel, critical, style, decor } = env;
  const { barH, rowFs, smallRowFs } = geo;
  const { toX, minW } = scale;
  const nodes: SceneNode[] = [];
  const s = rows.starts[c];
  const e = rows.ends[c];
  // Baseline ghost bar (the original plan), thin, beneath the actual bar. Read in the order the two dates run; a
  // one-day plan is a hairline, as a one-day task is.
  const bs0 = rows.baseStarts[c];
  const be0 = rows.baseEnds[c];
  const bs = bs0 != null && be0 != null ? Math.min(bs0, be0) : bs0;
  const be = bs0 != null && be0 != null ? Math.max(bs0, be0) : be0;
  if (bs != null && be != null) {
    nodes.push({
      kind: "rect",
      x: toX(bs),
      y: cy + barH * 0.55,
      w: Math.max(toX(be) - toX(bs), be === bs ? HAIRLINE : minW),
      h: barH * 0.4,
      // A background tint: unchanged on white, a faint lift off a dark canvas.
      fill: zoneFill(style.background, "#cfcdc5"),
      name: `gantt-baseline-${c}`,
    });
  }
  if (s != null && e != null && e >= s) {
    const isCrit = critical.has(c);
    const barFill = seriesColor(style, 0);
    const bx = toX(s);
    // A task entirely on non-working days, or a one-day activity, has no span and would vanish: keep a hairline so the row still shows it.
    const bw = Math.max(toX(e) - bx, e === s ? HAIRLINE : minW);
    nodes.push({
      kind: "rect",
      x: bx,
      y: cy - barH / 2,
      w: bw,
      h: barH,
      fill: barFill,
      name: `bar-${c}`,
      ...(isCrit ? { stroke: style.negative, strokeWidth: 1.75 } : {}),
    });
    // Percent-complete fill: the bar's own colour blended toward the text ink, so it darkens on a light canvas and brightens on a dark one.
    const pct = rows.completes[c];
    const doneFill = lerpColor(flatOver(barFill, style.background), style.text, 0.35);
    if (pct != null && pct > 0) {
      nodes.push({
        kind: "rect",
        x: bx,
        y: cy - barH / 2,
        w: bw * pct,
        h: barH,
        fill: doneFill,
        name: `progress-${c}`,
      });
    }
    if (decor.segmentLabels) {
      const label = spanLabel(s, e);
      // The part of the bar its milestone leaves free: the longer side of the circle where it stands on the bar.
      const at = rows.milestones[c];
      const dot = at == null ? null : { from: toX(at) - barH * 0.45, to: toX(at) + barH * 0.45 };
      const onBar = dot && dot.to > bx && dot.from < bx + bw;
      const left = onBar ? Math.max(0, dot.from - bx) : bw;
      const right = onBar ? Math.max(0, bx + bw - dot.to) : 0;
      const free = left >= right ? { x: bx, w: left } : { x: bx + bw - right, w: right };
      const labelW = textWidth(label, smallRowFs);
      if (free.w >= textWidth(label, style.fontSize * 0.9) + 4 && smallRowFs > 0) {
        nodes.push({
          kind: "text",
          x: free.x,
          y: cy - rowFs * 0.7,
          w: free.w,
          h: rowFs * 1.4,
          text: label,
          fontSize: smallRowFs,
          color: labelInk(
            barFill,
            doneFill,
            bx + bw * (pct ?? 0),
            free.x + (free.w - labelW) / 2,
            labelW,
            style.background,
          ),
          align: "center",
          valign: "middle",
          name: `bar-label-${c}`,
        });
      }
    }
  }
  const m = rows.milestones[c];
  if (m != null) {
    const r = barH * 0.45;
    nodes.push({
      kind: "ellipse",
      // Held on the chart where the gutters leave the timeline no width at all.
      cx: Math.max(r, Math.min(toX(m), env.width - r)),
      cy,
      rx: r,
      ry: r,
      fill: style.text,
      name: `milestone-${c}`,
    });
  }
  return nodes;
}

/** A task row: its labels, the faint separator above it, then its marks. */
function taskRowNodes(env: RowEnv, c: number, cy: number): SceneNode[] {
  const { plot, slotH } = env.geo;
  const nodes = taskLabelNodes(env, c, cy);
  if (c > 0) {
    nodes.push({
      kind: "line",
      x1: plot.x,
      y1: cy - slotH / 2,
      x2: plot.x + plot.w,
      y2: cy - slotH / 2,
      stroke: env.style.gridline,
      strokeWidth: 0.5,
      name: `row-${c}`,
    });
  }
  pushAll(nodes, taskMarkNodes(env, c, cy));
  return nodes;
}

/**
 * Gutter columns, in their own pass after the row loop: the full-width section band is drawn earlier, behind the
 * rows, so it cannot paint over these cells. A header row shows whatever value it carries; nothing is auto-summed.
 */
function gutterColumnNodes(env: RowEnv): SceneNode[] {
  const { rows, geo, style } = env;
  const { plot, slotH, rowFs, headBand, headFs, catW, fitted } = geo;
  const nodes: SceneNode[] = [];
  fitted.forEach((col, i) => {
    let cx = catW;
    for (let k = 0; k < i; k++) cx += fitted[k].w;
    // The heading stays over its own column: shrunk, then cut.
    let labelFs = headFs;
    const labelW = textWidth(col.label, headFs, true);
    if (labelW > col.w - 6) labelFs = Math.max(Math.min(headFs, MIN_LABEL_FS), (headFs * (col.w - 6)) / labelW);
    if (headFs > 0)
      nodes.push({
        kind: "text",
        x: cx,
        y: plot.y - headBand,
        w: col.w - 6,
        h: headBand,
        text: clipToWidth(col.label, labelFs, col.w - 6, true),
        fontSize: labelFs,
        bold: true,
        color: style.mutedText,
        align: "right",
        valign: "middle",
        name: `col-head-${i}`,
      });
    const colFs = columnFont(col, rowFs);
    rows.isHeader.forEach((header, c) => {
      // No room for a name is no room for the figure beside it: see the owner column.
      if (!col.cells[c] || rowFs <= 0 || colFs < MIN_LABEL_FS) return;
      const cy = plot.y + slotH * (c + 0.5);
      nodes.push({
        kind: "text",
        x: cx,
        y: cy - colFs * 0.75,
        w: col.w - 6,
        h: colFs * 1.5,
        text: col.cells[c],
        fontSize: colFs,
        color: header ? style.text : style.mutedText,
        bold: header,
        align: "right",
        valign: "middle",
        name: `col-${i}-${c}`,
      });
    });
  });
  return nodes;
}

/**
 * Dependency arrows ("After" row): elbow from the predecessor's end down to the successor's start. Where the predecessor ends
 * after a bar starts, the way there would run back through that bar and its dates, so it runs in the gap beside the bar and
 * points at the bar's edge.
 */
function dependencyNodes(env: RowEnv, predOf: (c: number) => number): SceneNode[] {
  const { rows, geo, scale, critical, style } = env;
  const { plot, slotH, barH } = geo;
  const nodes: SceneNode[] = [];
  rows.isHeader.forEach((_, c) => {
    const p = predOf(c);
    if (p < 0) return;
    // A gate row carries only a Milestone and is a natural thing to depend on, so a missing End falls back to it (likewise for the successor).
    const predEnd = rows.ends[p] ?? rows.milestones[p] ?? rows.starts[p];
    const succStart = rows.starts[c] ?? rows.milestones[c];
    if (predEnd == null || succStart == null) return;
    const x1 = scale.toX(predEnd);
    const yPred = plot.y + slotH * (p + 0.5);
    const ySucc = plot.y + slotH * (c + 0.5);
    const x2 = scale.toX(succStart);
    // Edges on the critical path are drawn thicker and red.
    const critEdge = critical.has(c) && critical.has(p);
    const dcolor = critEdge ? style.negative : style.mutedText;
    const dw = critEdge ? 1.75 : 1;
    const size = critEdge ? 4.2 : 3.5;
    if (x1 > x2 && rows.starts[c] != null && rows.ends[c] != null) {
      const side = c > p ? -1 : 1;
      const edge = ySucc + (side * barH) / 2;
      const run = edge + side * Math.min(size * 2, (slotH - barH) / 2);
      const at = Math.min(x2 + size, x1);
      nodes.push(
        { kind: "line", x1, y1: yPred, x2: x1, y2: run, stroke: dcolor, strokeWidth: dw, name: `dep-v-${c}` },
        { kind: "line", x1, y1: run, x2: at, y2: run, stroke: dcolor, strokeWidth: dw, name: `dep-h-${c}` },
        {
          kind: "arrowhead",
          x: at,
          y: edge + side,
          angle: -90 * side,
          size,
          fill: dcolor,
          name: `dep-head-${c}`,
        },
      );
      return;
    }
    nodes.push(
      { kind: "line", x1, y1: yPred, x2: x1, y2: ySucc, stroke: dcolor, strokeWidth: dw, name: `dep-v-${c}` },
      { kind: "line", x1, y1: ySucc, x2: x2 - 2, y2: ySucc, stroke: dcolor, strokeWidth: dw, name: `dep-h-${c}` },
      {
        kind: "arrowhead",
        x: x2 - 1,
        y: ySucc,
        angle: x2 >= x1 ? 0 : 180,
        size,
        fill: dcolor,
        name: `dep-head-${c}`,
      },
    );
  });
  return nodes;
}

/** The today line and its label, when "today" falls on the timeline. */
function todayNodes(
  today: number | undefined,
  span: TimelineSpan,
  toX: (v: number) => number,
  plot: PlotBox,
  style: ChartStyle,
  canvasW: number,
): SceneNode[] {
  if (today == null || today < span.t0 || today > span.t1) return [];
  const fs = style.fontSize;
  const x = toX(today);
  return [
    {
      kind: "line",
      x1: x,
      y1: plot.y,
      x2: x,
      y2: plot.y + plot.h,
      stroke: style.negative,
      strokeWidth: 1.25,
      dash: [3, 2],
      name: "today-line",
    },
    {
      kind: "text",
      x: onCanvas(x, textWidth("Today", fs * 0.85) / 2, canvasW) - 24,
      y: plot.y + plot.h + 1,
      w: 48,
      h: fs * 1.3,
      text: "Today",
      fontSize: fs * 0.85,
      color: style.negative,
      align: "center",
      valign: "top",
      name: "today-label",
    },
  ];
}

/**
 * Gantt / timeline: categories are activities; rows named Start and End give each activity's span on a numeric or
 * calendar timeline, and a row named Milestone adds a circle marker (`readGanttRows` lists the other rows).
 */
export function layoutGantt(cfg: ChartConfig, style: ChartStyle, decor: Decorations): LayoutResult {
  const { data } = cfg;
  const fs = style.fontSize;
  const rows = readGanttRows(cfg, fs);
  const predOf = predecessorOf(rows);
  const critical = decor.criticalPath ? criticalActivities(rows, predOf) : new Set<number>();

  const geo = ganttGeometry(cfg, style, decor, rows);
  const { plot, slotH, barH } = geo;
  const span = timelineSpan(cfg, rows);
  const scale = timeScale(cfg, span, rows.holidays, plot);
  const { tickLabel, spanLabel } = timelineLabels(cfg, span);
  const env: RowEnv = { rows, geo, scale, spanLabel, critical, style, decor, width: cfg.width };

  const nodes: SceneNode[] = [];
  const titleN = titleNode(cfg, style);
  if (titleN) nodes.push(titleN);
  // PUSH ORDER IS PAINT ORDER: brackets above the header, both shadings behind everything the plot draws.
  const bracketBox = { titleH: geo.titleH, width: cfg.width, height: cfg.height };
  pushAll(nodes, bracketNodes(rows.brackets, geo, scale.toX, bracketBox, style, spanLabel));
  if (!scale.workdays) pushAll(nodes, holidayNodes(rows.holidays, scale.toX, plot, style));
  if (span.weeks && !scale.workdays) pushAll(nodes, weekendNodes(span, scale.toX, plot, style));
  // Pushed one by one throughout: a spread of a data-sized array overflows the call stack.
  for (const n of timelineHeaderNodes(span, scale.toX, tickLabel, geo, style, cfg.width)) nodes.push(n);

  rows.isHeader.forEach((header, c) => {
    if (header) pushAll(nodes, sectionBandNodes(env, c, plot.y + slotH * (c + 0.5)));
  });
  // The today line and the dependency lines go behind the bars (over them they strike the dates); arrowheads are drawn last, on top of a milestone.
  pushAll(nodes, todayNodes(rows.today, span, scale.toX, plot, style, cfg.width));
  const dependencies = dependencyNodes(env, predOf);
  for (const n of dependencies) if (n.kind === "line") nodes.push(n);

  const columnTop: number[] = [];
  data.categories.forEach((_, c) => {
    const cy = plot.y + slotH * (c + 0.5);
    columnTop.push(cy - barH / 2);
    for (const n of rows.isHeader[c] ? sectionRowNodes(env, c, cy) : taskRowNodes(env, c, cy)) nodes.push(n);
  });
  for (const n of gutterColumnNodes(env)) nodes.push(n);
  for (const n of dependencies) if (n.kind !== "line") nodes.push(n);
  return {
    nodes,
    anchors: {
      categoryX: data.categories.map((_, c) => plot.y + slotH * (c + 0.5)),
      categoryWidth: data.categories.map(() => barH),
      columnTop,
      columnValue: data.categories.map((_, c) => rows.ends[c] ?? 0),
      baselineY: plot.x,
      plot,
    },
  };
}
