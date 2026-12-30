import type { NumberFormat } from "./types";
import { maxOf } from "./agg";
import { nameBeside } from "./scene";
import { finiteNumber } from "./authored-number";

const DEFAULT_FORMAT: NumberFormat = { decimals: "auto" };

/** Safari 15 and Chrome 100 throw past 20 (`Intl.NumberFormat`), and no number a chart holds has more digits than that. */
const MAX_DECIMALS = 20;

/** A decimals count every supported browser accepts: an authored -1 or 500 would throw and abort the whole render. */
const safeDecimals = (d: number): number =>
  Number.isFinite(d) ? Math.min(MAX_DECIMALS, Math.max(0, Math.trunc(d))) : 0;

/**
 * Intl.NumberFormat instances are expensive to build but reusable, and a chart formats hundreds of labels from a
 * handful of (locale, decimals, style, grouping) tuples, so they are cached by that tuple (`toLocaleString` builds a
 * fresh one per call). `useGrouping` is passed ONLY when off: its default is locale-dependent (es-ES and pl-PL do not
 * group four-digit numbers), so spelling out `true` would change what those print.
 *
 * BOUNDED: the locale in the key is whatever a stored config says, so the map holds at most `MAX_NUMBER_FORMATTERS`,
 * least recently used out first. A key past `MAX_FORMATTER_KEY` characters (a long but valid tag with extensions)
 * goes in a second, much smaller cache rather than being dropped, which would build a formatter per label; both
 * caches stay bounded however the keys are chosen.
 */
const MAX_NUMBER_FORMATTERS = 64;
const MAX_FORMATTER_KEY = 128;
const MAX_LONG_FORMATTERS = 8;
const NUMBER_FORMATTERS = new Map<string, Intl.NumberFormat>();
const LONG_FORMATTERS = new Map<string, Intl.NumberFormat>();
/** The longest locale read; Intl spends seconds over a valid tag of a million characters. */
export const MAX_LOCALE_CHARS = 256;

/** Put `nf` in `cache` as its most recent entry, the oldest going out when it is past `cap`. */
function remember(cache: Map<string, Intl.NumberFormat>, cap: number, key: string, nf: Intl.NumberFormat): void {
  cache.delete(key);
  if (cache.size >= cap) cache.delete(cache.keys().next().value as string);
  cache.set(key, nf);
}
function numberFormatter(locale: string, decimals: number, style?: "percent", grouping = true): Intl.NumberFormat {
  const tag = localeTag(locale);
  const key = `${tag} ${decimals} ${style ?? ""} ${grouping ? "" : "ungrouped"}`;
  const long = key.length > MAX_FORMATTER_KEY;
  const cache = long ? LONG_FORMATTERS : NUMBER_FORMATTERS;
  let nf = cache.get(key);
  if (nf) {
    // Most recently used goes last in a Map's order, so the first key is always the one to drop.
    remember(cache, Infinity, key, nf);
  } else {
    const opts: Intl.NumberFormatOptions = {
      style,
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      ...(grouping ? {} : { useGrouping: false }),
    };
    // A malformed BCP-47 tag throws a RangeError: fall back to en-US rather than let one bad locale abort the render.
    try {
      nf = new Intl.NumberFormat(tag, opts);
    } catch {
      nf = new Intl.NumberFormat("en-US", opts);
    }
    remember(cache, long ? MAX_LONG_FORMATTERS : MAX_NUMBER_FORMATTERS, key, nf);
  }
  return nf;
}

/**
 * A locale as the BCP-47 tag Intl wants: the POSIX spelling `de_DE` becomes `de-DE` (Intl rejects the underscore,
 * which would fall into the en-US fallback above). A locale that is not a string, or is longer than
 * `MAX_LOCALE_CHARS`, reads as none (en-US): Intl would walk an object's `length`. Exported so the pane reads typed
 * numbers in the locale the chart prints.
 */
export function localeTag(locale: string): string {
  if (typeof locale !== "string" || locale.length > MAX_LOCALE_CHARS) return "en-US";
  return locale.replace(/_/g, "-");
}

/**
 * The decimal mark `locale` prints ("." or "," ...), read from the same formatter the labels use, so `de_DE` is read
 * as `de-DE`, an invalid tag answers a dot, and a name Intl has no data for follows this computer's own locale, as
 * the labels do.
 */
export function decimalMarkOf(locale?: string): string {
  const part = numberFormatter(locale ?? "en-US", 1)
    .formatToParts(1.5)
    .find((q) => q.type === "decimal");
  return part?.value ?? ".";
}

/**
 * Would `nf` print `v` exactly as it prints zero? Asked of the formatter itself, not of `toFixed`, which rounds the
 * binary value (5e-7 gives "0.000000" where Intl prints "0.000001"). Comparing the two outputs is also locale-proof.
 */
function printsAsZero(nf: Intl.NumberFormat, v: number): boolean {
  return nf.format(Math.abs(v)) === nf.format(0);
}

/** Format a value the way think-cell's default label format does: compact, thousands-separated. */
export function formatNumber(v: number, fmt: Partial<NumberFormat> = {}): string {
  // A non-finite value would print "NaN"/"Infinity" as chart text: suppress the label.
  if (!Number.isFinite(v)) return "";
  const f = { ...DEFAULT_FORMAT, ...fmt };
  const abs = Math.abs(v);
  // A whole number takes no fractional digits: "3", not "3.0".
  let decimals = f.decimals === "auto" ? (isWhole(abs) ? 0 : abs < 1 ? 2 : abs < 10 ? 1 : 0) : safeDecimals(f.decimals);
  if (f.ownUnderTen && abs < 10 && !isWhole(abs)) decimals = Math.max(decimals, autoDecimals(abs));
  // `!== false`, not truthiness: a config is JSON, and only the documented `false` takes the separator off.
  const nf = numberFormatter(f.locale ?? "en-US", decimals, undefined, f.grouping !== false);
  // A small negative that rounds toward zero would print "-0": normalise the VALUE, not the string (Intl's sign glyph,
  // direction marks and digits vary by locale). Only a value under 1 can print as zero; from 1 up the two extra formats
  // are skipped (each is a 300-digit string past 1e21).
  if (abs < 1 && printsAsZero(nf, v)) v = 0;
  let s = nf.format(v);
  if (f.forceSign && v > 0) s = "+" + s;
  if (f.suffix) s += f.suffix;
  return s;
}

/**
 * The halves of a number format that belong to the WHOLE chart, for a row or key that is its own metric (a Gantt
 * `Column` cell, a scatter's Color legend, a bubble's Size key): `decimals`, `locale` and `grouping`, which are the
 * chart's number system. `suffix` and `forceSign` are left behind on purpose: a unit and a sign belong to the axis
 * that declared them.
 */
export function chartWideFormat(format?: Partial<NumberFormat> | null): Partial<NumberFormat> {
  return { decimals: format?.decimals, locale: format?.locale, grouping: format?.grouping };
}

/**
 * Resolve "auto" decimals once per chart from the data's magnitude, so all labels in one chart share the same
 * precision.
 */
export function resolveFormat(values: number[], format?: Partial<NumberFormat> | null): NumberFormat {
  // A default parameter only fires for `undefined`; `numberFormat: null` is ordinary JSON. Coerced here, not at each
  // call site.
  const fmt = asFormat(format);
  if (fmt.decimals != null && fmt.decimals !== "auto") {
    return { ...DEFAULT_FORMAT, ...fmt, decimals: fmt.decimals };
  }
  // `autoFrom` is the whole chart's magnitude where this call sees only one panel of it.
  const { autoFrom, autoWhole, ...own } = fmt;
  const seen = values.filter((v) => Number.isFinite(v)).map(Math.abs);
  if (typeof autoFrom === "number" && Number.isFinite(autoFrom)) seen.push(Math.abs(autoFrom));
  const maxAbs = maxOf(seen, 0);
  // Below 1, keep widening until the largest value shows two significant digits, capped at `MAX_AUTO_DECIMALS`: a
  // long label beats a false zero under an axis that names the value (`resolveAxisFormat` widens on the tick step).
  // Values that are all whole (or none) have no fraction to show: "3", not "3.0".
  // A number worked out from them (the median of 2 and 3) may have one, and keeps it.
  if (autoWhole !== false && seen.every(isWhole)) return { ...DEFAULT_FORMAT, ...own, decimals: 0, ownUnderTen: true };
  return { ...DEFAULT_FORMAT, ...own, decimals: autoDecimals(maxAbs) };
}

/** A whole number, or one the sum of fractions left a hair beside it (0.7 + 0.3 + 2). */
export const isWhole = (v: number): boolean => Math.abs(v - Math.round(v)) <= Math.abs(v) * 1e-12;

/** The decimals that show `maxAbs` with two digits where it is under 1, one under 10 and none from there on. */
function autoDecimals(maxAbs: number): number {
  let decimals = maxAbs >= 10 || maxAbs === 0 ? 0 : maxAbs >= 1 ? 1 : 2;
  if (maxAbs > 0 && maxAbs < 1) {
    while (decimals < MAX_AUTO_DECIMALS && maxAbs * Math.pow(10, decimals) < 10) decimals++;
  }
  return decimals;
}

/**
 * The format of a chart's value labels: `resolveFormat`, except that on a logarithmic axis (values of very different
 * sizes) one under 10 is not rounded to the precision of the largest: 0.001 beside 300 would read "0".
 */
export function valueLabelFormat(
  values: number[],
  format: Partial<NumberFormat> | null | undefined,
  log: boolean,
): NumberFormat {
  const fmt = resolveFormat(values, format);
  return log && tickStepFloor(format) == null ? { ...fmt, ownUnderTen: true } : fmt;
}

/** The most decimals "auto" will widen to for values under 1. */
const MAX_AUTO_DECIMALS = 12;

/** Whatever arrived where a number format belongs, as something spreadable. */
function asFormat(fmt: Partial<NumberFormat> | null | undefined): Partial<NumberFormat> {
  return fmt && typeof fmt === "object" ? fmt : {};
}

/**
 * The decimals count the AUTHOR wrote, or undefined when the chart is on "auto". `resolveFormat` cannot tell those
 * apart (it always returns a number), so anything that must obey an explicit setting without inventing one asks here.
 */
export function authoredDecimals(fmt?: Partial<NumberFormat> | null): number | undefined {
  const d = asFormat(fmt).decimals;
  return typeof d === "number" ? safeDecimals(d) : undefined;
}

/**
 * Same, for an AXIS's tick labels: the finer of the magnitude precision and the precision the tick STEP needs, so no
 * two ticks share a label (an axis over 7.444–7.471 has ticks 0.01 apart, but its magnitude buys one decimal). Data
 * labels keep the plain magnitude rule: they are read one at a time, not against each other.
 */
export function resolveAxisFormat(ticks: number[], format?: Partial<NumberFormat> | null): NumberFormat {
  // Whole ticks need no decimal, whatever the values are (`autoWhole` speaks of those).
  const { autoWhole: _, ...fmt } = asFormat(format);
  const resolved = resolveFormat(ticks, fmt);
  // An explicit `decimals` is the author's call — never widen it.
  if (fmt.decimals != null && fmt.decimals !== "auto") return resolved;
  const sorted = ticks.filter((t) => Number.isFinite(t)).sort((a, b) => a - b);
  let step = Infinity;
  for (let i = 1; i < sorted.length; i++) {
    const gap = sorted[i] - sorted[i - 1];
    if (gap > 0) step = Math.min(step, gap);
  }
  if (!Number.isFinite(step)) return resolved;
  // The fewest decimals that render EVERY tick exactly, judged against the STEP (tol = step/1000): not from
  // log10(step), which assumes 1/2/5×10^k steps (a hand-built 0/.25/.5/.75/1 axis is not), and not by a fixed
  // epsilon, which ran to the ceiling on a small-magnitude axis or spent seventeen decimals on a non-terminating tick
  // list.
  const tol = step * 1e-3;
  let stepDecimals = 0;
  while (stepDecimals < 20 && !sorted.every((t) => Math.abs(t - Number(t.toFixed(stepDecimals))) < tol)) {
    stepDecimals++;
  }
  const decimals = typeof resolved.decimals === "number" ? resolved.decimals : 0;
  return { ...resolved, decimals: Math.max(decimals, stepDecimals) };
}

/**
 * The label function for a value axis's tick strip: the one place a value-axis tick becomes text, shared by the
 * vertical and horizontal (bar) chrome. A share axis is labelled in percent through `formatPercent`, which has no
 * suffix to append (so a 100% axis is not "25 m%") and writes the sign as the locale does, like every segment label
 * beside the axis.
 */
export function axisTickLabel(
  ticks: number[],
  percent: boolean | undefined,
  fmt: Partial<NumberFormat> = {},
): (t: number) => string {
  const axisFmt = resolveAxisFormat(percent ? ticks.map((t) => t * 100) : ticks, fmt);
  const decimals = typeof axisFmt.decimals === "number" ? axisFmt.decimals : 0;
  return (t: number) =>
    percent ? formatPercent(t, decimals, axisFmt.forceSign, axisFmt.locale) : formatNumber(t, axisFmt);
}

/**
 * A share (0.358 → "35.8%") in the chart's own locale, so a chart does not print two number systems ("12.000" beside
 * "35.8%"). The cached Intl formatter also groups thousands ("3,550%").
 */
export function formatPercent(v: number, decimals = 0, forceSign = false, locale?: string): string {
  if (!Number.isFinite(v)) return "";
  decimals = safeDecimals(decimals);
  // A small negative that rounds toward zero would print "-0%": normalise the VALUE, as `formatNumber` does.
  const nf = numberFormatter(locale ?? "en-US", decimals, "percent");
  if (printsAsZero(nf, v)) v = 0;
  const s = nf.format(v);
  return forceSign && v > 0 ? "+" + s : s;
}

/**
 * The percent sign as the locale writes it after a number ("%", or " %" in Danish), for a value that is a percentage
 * already.
 */
export function percentSuffix(locale?: string): string {
  // Turkish and Basque write the sign first: a suffix cannot, and says a plain "%".
  return /^\p{Nd}+(\P{Nd}+)$/u.exec(formatPercent(1, 0, false, locale))?.[1] ?? "%";
}

/** Below this share, a whole-percent label would print "0%" for a slice that is drawn. */
const ROUNDS_TO_ZERO_SHARE = 0.005;

/** The most decimals a share label is given to keep a drawn slice from reading zero. */
const MAX_SHARE_DECIMALS = 3;

/**
 * The decimals a share's percent label needs, so a drawn slice does not read 0%, nor 100% beside another one, as far
 * as three decimals go. A positive share under `below` gets one decimal where `decimals` is none, and a share that
 * STILL rounds to zero gets decimals added until a nonzero digit shows ("0.03%"). Any other share keeps what it was
 * given, and a true zero is left alone. The waffle sets `below` to 1% (a share that small gets no cell of its own);
 * the others use the default.
 */
export function shareDecimals(fraction: number, decimals = 0, below = ROUNDS_TO_ZERO_SHARE): number {
  const asked = safeDecimals(decimals);
  if (!(fraction > 0)) return asked;
  let d = fraction < below && asked < 1 ? 1 : asked;
  while (d < MAX_SHARE_DECIMALS && Number((fraction * 100).toFixed(d)) === 0) d++;
  if (fraction < 1)
    for (let more = d; more <= MAX_SHARE_DECIMALS; more++)
      if (Number((fraction * 100).toFixed(more)) < 100) return more;
  return d;
}

/**
 * The decimals a CHANGE needs not to read as none: `decimals`, or as many more (to three) as show a digit of it. Of a percentage, `d` is
 * the percentage (0.4, not 0.004). A change still zero then (0.1 + 0.2 - 0.3) keeps `decimals`.
 */
export function deltaDecimals(d: number, decimals: number | "auto"): number {
  const own = decimals === "auto" ? 0 : decimals;
  // A change is not a part of 100, so what `shareDecimals` does near the whole is not for it.
  const n = shareDecimals(Math.min(Math.abs(d), 50) / 100, own);
  return Number(d.toFixed(n)) === 0 ? own : n;
}

/** More gridlines than any axis can show. A ceiling, not a target. */
const MAX_TICKS = 1000;

/**
 * The finest tick step an AUTHORED decimals count can show: ticks `step` apart print as distinct labels only when
 * `step` is at least one unit of the last printed digit. Undefined on "auto", where `resolveAxisFormat` widens the
 * decimals to fit the step instead. Pass it as `niceTicks`'s `minStep`: an author who fixes the decimals gets the
 * coarser step rather than two gridlines with one name.
 */
export function tickStepFloor(fmt?: Partial<NumberFormat> | null): number | undefined {
  const d = authoredDecimals(fmt);
  return d === undefined ? undefined : Math.pow(10, -d);
}

/**
 * The ticks an axis takes, counted from whichever end the author set, as `valueScale` counts them. A free end rounded
 * from the data's own range (from zero) instead lands far past the data: a floor of 900 under values near 1,000 put
 * the top at 1,400.
 */
export function ticksFromSetEnds(
  set: { min?: number; max?: number } | undefined,
  min: number,
  max: number,
  minStep?: number,
): number[] {
  return niceTicks(set?.min ?? min, set?.max ?? max, 5, minStep);
}

/**
 * The ends of an axis over [min, max] that nobody set: outer ticks, so the highest and lowest values stand between two labels. For
 * a scale several charts share, which is written on each of them; each then chooses its ticks between the ends anew and can take
 * coarser ones (every 50 from 40 to 140), so the ends are the closest pair that is labelled still.
 */
export function niceEnds(min: number, max: number, minStep?: number): { min: number; max: number } {
  const endsOf = (ticks: number[]) => ({ min: ticks[0], max: ticks[ticks.length - 1] });
  const tried = [5, 4, 3, 2, 1].map((count) => endsOf(niceTicks(min, max, count, minStep)));
  const holds = (e: { min: number; max: number }) => {
    const again = endsOf(niceTicks(e.min, e.max, 5, minStep));
    return again.min === e.min && again.max === e.max;
  };
  return tried.find(holds) ?? tried[0];
}

/**
 * "Nice" axis ticks covering [min, max] with roughly `count` steps.
 * Returns the tick values including the padded ends.
 */
export function niceTicks(min: number, max: number, count = 5, minStep?: number): number[] {
  // A non-finite bound or an inverted range would make `Math.log10(span)` NaN and every tick NaN: repair to a usable
  // range.
  if (!Number.isFinite(min) || !Number.isFinite(max)) return [0, 1];
  if (min > max) [min, max] = [max, min];
  if (min === max) {
    if (min === 0) return [0, 1];
    min = Math.min(0, min);
    max = Math.max(0, max);
    if (min === max) max = min + 1;
  }
  const span = max - min;
  const rawStep = span / Math.max(1, count);
  const mag = Math.pow(10, Math.floor(Math.log10(rawStep)));
  const norm = rawStep / mag;
  let step = (norm >= 5 ? 10 : norm >= 2 ? 5 : norm >= 1 ? 2 : 1) * mag;
  // A coarser step than the range asked for, never a finer one: `minStep` is a power of ten, so it is itself a nice
  // step. See `tickStepFloor`.
  if (minStep != null && minStep > 0 && step < minStep * (1 - 1e-9)) step = minStep;
  // Snap the quotient to the nearest integer within float noise: ceil((0.1 + 0.2) / 0.1) is 4 and grew a whole extra
  // tick.
  const snap = (q: number) =>
    Math.abs(q - Math.round(q)) <= 8 * Number.EPSILON * Math.max(1, Math.abs(q)) ? Math.round(q) : q;
  const lo = Math.floor(snap(min / step)) * step;
  const hi = Math.ceil(snap(max / step)) * step;
  // Rounding OUTWARDS can overflow where the raw bound did not (4 × 5e307 is Infinity), and a subnormal span
  // collapses `step` to 0: either makes `(hi - lo) / step` Infinity or NaN and the loop below endless. The entry
  // guard checks only the inputs.
  const span_ = Math.round((hi - lo) / step);
  if (!Number.isFinite(lo) || !Number.isFinite(hi) || !Number.isFinite(span_) || span_ < 0) return [min, max];
  const ticks: number[] = [];
  // Clean FP drift at the STEP's own precision, not a fixed 12 significant digits (a step of 1 around 1e13 needs 14).
  // Steps are always 1/2/5 × 10ᵏ, so this rounds to the tick grid exactly.
  const stepDecimals = Math.min(100, Math.max(0, -Math.floor(Math.log10(step) + 1e-9)));
  // Capped: a huge `count` is a chart nobody can read, and an axis is not the place to find out by running out of
  // memory.
  const last = Math.min(span_, MAX_TICKS);
  for (let i = 0; i <= last; i++) {
    ticks.push(+(lo + i * step).toFixed(stepDecimals));
  }
  return ticks;
}

type LabelPart = "value" | "percent" | "series" | "category";

/** `decorations.labelContent` is a LIST, but a hand-written bare `"value"` is what was meant: a list of one. */
const partList = (parts: LabelPart[] | LabelPart): LabelPart[] =>
  Array.isArray(parts) ? parts : typeof parts === "string" ? [parts] : [];

/**
 * Segment label text from think-cell's label-content dropdown: any ordered
 * combination of value, percent (of column), series and category names.
 */
export function segmentLabel(
  parts: LabelPart[],
  ctx: {
    value: number;
    fraction: number | null;
    series: string;
    category: string;
    fmt: Partial<NumberFormat>;
    /**
     * Decimals for the PERCENT part, when the author named one (see `authoredDecimals`). It cannot be read off
     * `ctx.fmt`, which is a RESOLVED format whose `decimals` always derives from the VALUES' magnitude: a pie of
     * 0-to-10 numbers would start printing "29.0%". An explicit count must also reach the segments, or a chart whose
     * axis reads 100.0% labels three equal segments "33%".
     */
    percentDecimals?: number;
  },
): string {
  return partList(parts)
    .map((p) => {
      switch (p) {
        case "value":
          return formatNumber(ctx.value, ctx.fmt);
        case "percent":
          return ctx.fraction == null
            ? null
            : formatPercent(
                ctx.fraction,
                // Every layout's share label passes here, so a drawn part never reads "0%" whatever the caller passed.
                shareDecimals(Math.abs(ctx.fraction), ctx.percentDecimals ?? 0),
                false,
                ctx.fmt.locale,
              );
        case "series":
          return ctx.series;
        case "category":
          return ctx.category;
      }
    })
    .reduce<string>((said, part) => (said && part ? nameBeside(said, part) : said || part || ""), "");
}

/** The numbers a label of these parts ends with, after its names: what a cut keeps (`TextNode.number`). "" where it ends with a name or is all numbers. */
export function labelNumber(parts: LabelPart[], ctx: Parameters<typeof segmentLabel>[1]): string {
  const list = partList(parts);
  let from = list.length;
  while (from > 0 && (list[from - 1] === "value" || list[from - 1] === "percent")) from--;
  return from > 0 ? segmentLabel(list.slice(from), ctx) : "";
}

const DAY_MS = 86400000;

/** The only words a date token may contain beside a month's name (`monthOf`) — see `parseDateToken`. */
const DATE_WORDS = new Set([
  ..."mon tue tues wed thu thur thurs fri sat sun".split(" "),
  ..."monday tuesday wednesday thursday friday saturday sunday".split(" "),
  // Date-time markers: the ISO separator/zone letters, named zones, and the meridiem.
  ..."t z utc gmt am pm".split(" "),
]);

/**
 * THE DATES THAT NAME A MONTH IN WORDS, read here and not by `Date.parse`, whose rules for anything but ISO are the
 * engine's own (WebKit on the Mac may answer NaN for `Jan 2026`, which would space a time axis evenly there and by
 * time on Windows). So the shapes a person writes are read by this code, for every engine alike:
 *
 *   `Jan 2026`  `Jan 5 2026`  `Jan 5, 2026`  `5 Jan 2026`  `5-Jan-2026`  `2026 Jan 5`  `2026-Jan-05`
 *   `Jan 5` and `5 Jan` (no year: 2001, which V8 assumes and the manual says), a two-digit year last
 *   (`Jan 5 26`, `5-Jan-26`: 00-49 is 20xx, 50-99 is 19xx, V8's pivot), each led by a weekday (`Mon, 5 Jan 2026`),
 *   a month as `monthOf` knows it with an optional point (`March`, `Mar.`), and followed by a time of
 *   day (`14:30`, `2:30 PM`, `14:30:15.250`) and a zone (`UTC`, `GMT`, `Z`, `+0200`, `+02:00`, `UTC+0100`), which is
 *   read and set aside: a category names a day, and the zone never moved it.
 *
 * Anything else that got past the word gate goes on to `Date.parse`. Answers the instant in ms, NaN for a day, hour or
 * minute that is not one, or undefined for a shape that is not listed.
 */
const MONTH_WORD = "(?<mon>[a-z]{3,9})\\.?";
const DAY_WORD = "(?<d>\\d{1,2})";
const WEEKDAY =
  "(?:(?:mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|sun(?:day)?)\\.?,?\\s+)?";
/** The gap between two parts of a date: spaces, a comma, a hyphen or a slash. */
const GAP = "(?:\\s*,\\s*|\\s+|[-/])";
const YEAR4 = "(?<y>[1-9]\\d{3})";
// One group name for both lengths: a name used twice, even in two alternatives, is a SyntaxError before Chrome 125,
// Safari 17 and Node 24 (`no-regex-lookbehind-in-src.test.ts`).
const YEAR4_OR_2 = "(?<y>[1-9]\\d{3}|\\d{2})";
// A time of day, and a zone after it that is read and set aside: the instant is built as UTC, so a zone never moves it.
const WORD_DATE_TIME =
  "(?:(?:,\\s*|\\s+)(?<hh>\\d{1,2}):(?<mi>\\d{2})(?::(?<ss>\\d{2})(?:\\.(?<ms>\\d{1,3}))?)?(?:\\s*(?<ap>[ap]m))?" +
  "(?:\\s*(?:z|utc|gmt)(?:[+-]\\d{1,2}(?::?\\d{2})?)?)?(?:\\s*[+-]\\d{2}:?\\d{2})?|\\s*(?:z|utc|gmt)(?:[+-]\\d{1,2}(?::?\\d{2})?)?)?";
const wordDate = (core: string) => new RegExp("^" + WEEKDAY + core + WORD_DATE_TIME + "$", "i");
const WORD_DATES = [
  // Jan 2026, Jan, 2026
  wordDate(MONTH_WORD + "(?:,?\\s+|[-/])" + YEAR4),
  // Jan 5 2026, Jan 5, 2026, Jan-5-2026, Jan 5 26
  wordDate(MONTH_WORD + GAP + DAY_WORD + GAP + YEAR4_OR_2),
  // 5 Jan 2026, 5-Jan-2026, 5/Jan/2026, 5. Jan 2026, 5 Jan 26
  wordDate(DAY_WORD + "\\.?" + GAP + MONTH_WORD + GAP + YEAR4_OR_2),
  // 2026 Jan 5, 2026-Jan-05, 2026, Jan 5, 2026 Jan
  wordDate(YEAR4 + GAP + MONTH_WORD + "(?:" + GAP + DAY_WORD + ")?"),
  // Jan 5, Jan-5, 5 Jan, 5-Jan: no year
  wordDate(MONTH_WORD + "(?:\\s+|[-/])" + DAY_WORD),
  wordDate(DAY_WORD + "\\.?(?:\\s+|[-/])" + MONTH_WORD),
];
// A month word with a RANGE or a LIST of days is a label ("Jan 8-14"), not a date. The same separator twice
// (`Jan-8-14`) and a two-item `Jan 31, 00` stay dates. A day may carry its point (Danish and German weeks: "1.-7.
// feb").
const D = "\\d{1,2}\\.?";
const DAY_RANGES = [
  new RegExp("^" + WEEKDAY + "([a-z]{3,9})\\.?\\s+" + D + "\\s*[-–]\\s*" + D + "(?![\\d:])", "i"),
  new RegExp("^" + WEEKDAY + D + "\\s*[-–]\\s*" + D + "\\s+([a-z]{3,9})\\.?(?![a-z])", "i"),
  new RegExp("^" + WEEKDAY + "([a-z]{3,9})\\.?\\s+" + D + "\\s*,\\s*(?:" + D + "\\s*,\\s*\\d{1,2}|\\d)(?![\\d:])", "i"),
  // A week over a month's end: "Dec 31-Jan 6", "31 Dec-6 Jan" (both words must be months).
  new RegExp("^" + WEEKDAY + "([a-z]{3,9})\\.?\\s+" + D + "\\s*[-–]\\s*([a-z]{3,9})\\.?\\s+" + D + "(?![\\d:])", "i"),
  new RegExp("^" + WEEKDAY + D + "\\s+([a-z]{3,9})\\.?\\s*[-–]\\s*" + D + "\\s+([a-z]{3,9})\\.?(?![a-z])", "i"),
];
function isDayRangeLabel(t: string): boolean {
  return DAY_RANGES.some((re) => {
    const words = re.exec(t)?.slice(1);
    return !!words?.length && words.every((w) => w != null && monthOf(w) != null);
  });
}

function readWordDate(t: string): number | undefined {
  let g: Record<string, string | undefined> | undefined;
  for (const re of WORD_DATES) {
    const m = re.exec(t);
    if (m) {
      g = m.groups;
      break;
    }
  }
  if (!g) return undefined;
  const month = monthOf(g.mon ?? "");
  if (month == null) return undefined;
  const day = g.d == null ? 1 : Number(g.d);
  const century = (yy: number) => (yy < 50 ? 2000 + yy : 1900 + yy);
  let year = 2001;
  if (g.y != null) year = g.y.length === 4 ? Number(g.y) : century(Number(g.y));
  // A number no month has as a day (`Mar 49`) names no date, with a time beside it or without.
  else if (day > 31 || (day === 0 && g.d?.length === 2)) return NaN;
  let hour = g.hh == null ? 0 : Number(g.hh);
  const minute = g.mi == null ? 0 : Number(g.mi);
  const second = g.ss == null ? 0 : Number(g.ss);
  if (g.ap) {
    const pm = g.ap.toLowerCase() === "pm";
    if (hour > 12 || (hour === 0 && pm)) return undefined;
    hour = (hour % 12) + (pm ? 12 : 0);
  }
  // A day, an hour or a minute the clock does not have is the engine's to answer: V8 rolls some of them over.
  if (day < 1 || day > 31 || minute > 59 || second > 59 || hour > 24 || (hour === 24 && (minute || second)))
    return undefined;
  // `setUTCFullYear`, not `Date.UTC`: a year of 0 to 99 is that year, not 1900 to 1999.
  const at = new Date(0);
  at.setUTCFullYear(year, month, day);
  // Asked before the time is set: a day its month does not have has rolled into the next one (`30 Feb 2026 10:00`).
  if (at.getUTCDate() !== day) return NaN;
  at.setUTCHours(hour, minute, second, g.ms == null ? 0 : Number(g.ms.padEnd(3, "0")));
  return at.getTime();
}

/**
 * Gantt rows whose values are calendar days rather than plain numbers. Lives beside `parseDateToken` because the
 * datasheet (epoch days back to ISO) and `normalizeConfig` (ISO in) need the same answer.
 */
export const GANTT_DATE_ROW = /^(?:start|end|milestone|today|holidays?|baseline\s*(?:start|end))$|^bracket\b/i;
/**
 * The most characters a data cell's text may have and still be read; a longer one is a gap, as any other text that
 * is no number is. A data cell is a number, a date, a percent or a formula (read to `MAX_FORMULA_LENGTH`, 1,000), and
 * every character of it walks through the datasheet reader. Names are held to `nameText` instead.
 */
export const MAX_DATA_CELL_CHARS = 1024;

/**
 * The ONE reader of a series' cells, for the engine and for the scripts that say what it will read. A Gantt's date rows may
 * hold ISO text, which becomes days since 1970; `date` marks a day, and
 * also a text there that is neither a day nor a number, whose value is null. In every other row and kind ("Start" and
 * "End" of a period, "Today") a cell is a number, and so is a day number written as text in a date row. What cannot be read is null.
 */
export function cellReader(
  kind: unknown,
  name: string,
  locale?: string,
): (raw: unknown) => { value: number | null; date: boolean } {
  const reader = locale && locale.length <= MAX_LOCALE_CHARS ? locale : undefined;
  const dates = kind === "gantt" && GANTT_DATE_ROW.test(name.trim());
  return (raw) => {
    // The chart's own locale is the one thing that can settle `03-01-2026`: day-first for a da-DK or de-DE chart,
    // refused for one that says nothing.
    const day = dates && typeof raw === "string" ? parseDateToken(raw, reader) : null;
    const value = day ?? finiteNumber(raw) ?? null;
    return { value, date: day !== null || (dates && value === null && typeof raw === "string") };
  };
}

/**
 * THREE NUMBERS AND A YEAR LAST, in any spelling where day and month trade places between locales (`03/01/2026`,
 * `03-01-2026`, `3-1-26`, `03.01.2026`, `3. 1. 2026`, `03 01 2026`), optionally led by a weekday and followed by a
 * time of day, a meridiem and a zone. The time is matched only so it can be ignored: this parser returns the whole
 * day a cell NAMES. See `readNumericDate`.
 */
const THREE_NUMBER_DATE = new RegExp(
  [
    // A weekday, as DATE_WORDS spells them: this branch answers without the word gate.
    "^(?:(?:mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|sun(?:day)?)\\.?,?\\s+)?",
    // The separator is one character, the same twice; a dot may be followed by a space.
    "(?<a>\\d{1,2})(?<sep>[./-]|\\s) ?(?<b>\\d{1,2})\\k<sep> ?(?<y>\\d{4}|\\d{2})",
    "(?:[T,\\s]\\s*\\d{1,2}:\\d{2}(?::\\d{2}(?:[.,]\\d+)?)?)?(?:\\s*[ap]m)?(?:\\s*(?:z|utc|gmt))?(?:\\s*[+-]\\d{2}(?::?\\d{2})?)?$",
  ].join(""),
  "i",
);

/**
 * The same shape anywhere in a token that `THREE_NUMBER_DATE` did not take whole. "Not after a digit" is spelled
 * `(?:^|\D)`, not as a lookbehind, which Safari 16.3 and older cannot parse; it is only `test`ed, so consuming one
 * character changes no answer.
 */
const EMBEDDED_NUMBER_DATE = /(?:^|\D)\d{1,2}([./-]|\s) ?\d{1,2}\1 ?(?:\d{4}|\d{2})(?!\d)/;

/**
 * Whether `locale` writes the day before the month (da-DK, de-DE, en-GB ...), as ICU answers it for that tag, once. A
 * tag the runtime does not know, or Intl rejects, is not day-first: with no evidence there is no winner. Year-first
 * locales (ja-JP, sv-SE) put the month first of the two and are not day-first either.
 *
 * BOUNDED like `NUMBER_FORMATTERS`: at most `MAX_DAY_FIRST_LOCALES` tags, least recently used out first; a tag past
 * `MAX_FORMATTER_KEY` characters is kept in one slot instead.
 */
const MAX_DAY_FIRST_LOCALES = 64;
const DAY_FIRST_LOCALES = new Map<string, boolean>();
let lastLongDayFirst: { tag: string; dayFirst: boolean } | null = null;
function readsDayFirst(locale: string | undefined): boolean {
  if (typeof locale !== "string" || !locale) return false;
  const tag = localeTag(locale);
  const long = tag.length > MAX_FORMATTER_KEY;
  let dayFirst = long
    ? lastLongDayFirst?.tag === tag
      ? lastLongDayFirst.dayFirst
      : undefined
    : DAY_FIRST_LOCALES.get(tag);
  if (dayFirst !== undefined) {
    if (long) return dayFirst;
    DAY_FIRST_LOCALES.delete(tag);
    DAY_FIRST_LOCALES.set(tag, dayFirst);
  } else {
    dayFirst = false;
    try {
      if (Intl.DateTimeFormat.supportedLocalesOf(tag).length) {
        const order = new Intl.DateTimeFormat(tag, { timeZone: "UTC" })
          .formatToParts(Date.UTC(2026, 10, 25))
          .map((part) => part.type);
        const day = order.indexOf("day");
        const month = order.indexOf("month");
        dayFirst = day >= 0 && month >= 0 && day < month;
      }
    } catch {
      // A malformed tag has no date order: the fallback is the answer that picks no winner.
    }
    if (long) lastLongDayFirst = { tag, dayFirst };
    else {
      if (DAY_FIRST_LOCALES.size >= MAX_DAY_FIRST_LOCALES)
        DAY_FIRST_LOCALES.delete(DAY_FIRST_LOCALES.keys().next().value as string);
      DAY_FIRST_LOCALES.set(tag, dayFirst);
    }
  }
  return dayFirst;
}

/** Epoch day of year-month-day, or null when that day does not EXIST (`Date.UTC` rolls it into the next month). */
function calendarDay(year: number, month: number, day: number): number | null {
  const ms = new Date(0).setUTCFullYear(year, month - 1, day);
  const at = new Date(ms);
  return at.getUTCMonth() === month - 1 && at.getUTCDate() === day ? Math.floor(ms / DAY_MS) : null;
}

/**
 * A `THREE_NUMBER_DATE` token as the one date it can only be, or null. `03/01/2026` is 3 January in Europe and 1
 * March in the US and nothing in a cell says which, so the cell is read only where the data itself picks:
 *
 *   - ONE reading exists -> take it (`15-01-2026` and `01-15-2026` are both 15 January; `31/04/2026` is nothing;
 *     `03/03/2026` is 3 March whichever way round).
 *   - TWO readings exist (both numbers could be a month, and they differ) -> day first when `locale` says its reader
 *     writes the day first, and otherwise REFUSED: a visible gap beats a wrong number.
 *   - A DOT names the day-first reading alone: nobody writes `01.15.2026`.
 *
 * A SHORT YEAR (`03-01-26`) leaves a third reading, year first, that day-first-only tokens cannot rule out, so a short
 * year's day-first reading is taken only on the locale's word. Its pivot is V8's own (00-49 -> 20xx).
 *
 * Confirmed by the owner with the cost stated: a US author who writes `03/01/2026` for 1 March gets an empty cell
 * rather than a chart. `style.locale` and a blanket day-first reading are declined, and a month-first locale does not
 * settle it.
 */
function readNumericDate(m: RegExpExecArray, locale: string | undefined): number | null {
  const { a, sep, b, y } = m.groups as Record<"a" | "sep" | "b" | "y", string>;
  const full = y.length === 4;
  const dotted = sep === ".";
  // A dotted short year is the version-number shape (`1.2.26`) the plain-number guard refuses.
  if (dotted && !full) return null;
  const year = full ? Number(y) : Number(y) < 50 ? 2000 + Number(y) : 1900 + Number(y);
  const dayFirst = calendarDay(year, Number(b), Number(a));
  const monthFirst = dotted ? null : calendarDay(year, Number(a), Number(b));
  if (dayFirst == null || dayFirst === monthFirst) return monthFirst ?? dayFirst;
  // Day-first is all there is to read, or it is one of two and the locale picks it.
  const onlyReading = monthFirst == null && (full || dotted);
  return onlyReading || readsDayFirst(locale) ? dayFirst : null;
}

/**
 * A date spelled in digits alone, with the separators `parseDateToken` reads: a year in full first ("2026-01-15",
 * "2026/01", "2026.01.15", "2026. 01. 15."), or three numbers with the same separator twice (a space allowed after a
 * dot; the last part 2 or 4 digits, and exactly 4 when the separator is a space, so "10 20 30" is no date),
 * optionally with a time of day and a UTC offset ("+02:00", "+0200", "+02"). Anything else made of digits and
 * separators ("1/2", "1:100", "5 12", "45-") is not a date however leniently `Date.parse` reads it.
 */
const NUMERIC_DATE =
  /^(?:\d{4}[-/.]\d{1,2}(?:[-/.]\d{1,2})?|\d{4}\. ?\d{1,2}\. ?\d{1,2}\.?|\d{4} \d{1,2} \d{1,2}|\d{1,2}(?:([-/.]) ?\d{1,2}\1 ?(?:\d{4}|\d{2})|\s\d{1,2}\s\d{4}))(?:[,\s]\s*\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?\s*(?:[+-]\d{2}(?::?\d{2})?)?)?$/;

/**
 * Parse a calendar-date cell ("2026-01-15", "15.01.2026", "Jan 2026", …) into days
 * since the Unix epoch. Returns null for non-dates.
 *
 * `locale` is the READER's — `numberFormat.locale` when a config declares one — and
 * is asked one question only: whether a numeric date that reads two ways round is
 * day-first. See `readNumericDate`.
 */
export function parseDateToken(raw: string, locale?: string): number | null {
  // No date is this long, and the patterns below walk every character of what they are given: one entrance for every caller.
  if (typeof raw === "string" && raw.length > MAX_DATA_CELL_CHARS) return null;
  // Coerced: `raw` is a CELL (pasted block, JSON config, the skill's caller), and a number or null must answer "not a
  // date". A comma before a fraction of a second (a log's "10:30:15,5") reads as the point it stands for.
  const t = String(raw ?? "")
    .trim()
    .replace(/(:\d{2}),(?=\d)/, "$1.");
  if (!t) return null;
  // Year first with dots, as Korean, Hungarian and Japanese Excel write it ("2026.01.15", "2026. 1. 15."), read as
  // the ISO text of the same numbers. Only the forms Excel writes: month and day both two digits, or a space after a
  // point, or the closing point ("2022.3.20" is a version, "2026.01" a number).
  const yearFirst =
    /^(\d{4})\.( ?)(\d{1,2})\.( ?)(\d{1,2})(\.?)(?:[T\s] ?(\d{1,2}:\d{2}(?::\d{2}(?:\.\d+)?)?)\s*([+-]\d{2}(?::?\d{2})?)?)?$/.exec(
      t,
    );
  if (yearFirst) {
    const [, y, sp1, m, sp2, d, point, time, offset] = yearFirst;
    const excelForm = (m.length === 2 && d.length === 2) || sp1 || sp2 || point;
    return excelForm ? parseDateToken(`${y}-${m}-${d}${time ? `T${time}${offset ?? ""}` : ""}`, locale) : null;
  }
  // Without a letter in it, only the spellings of `NUMERIC_DATE`: a line chart of "1:100", "1:200" is not spaced by
  // the years 100 and 200.
  if (!/[a-z]/i.test(t) && !NUMERIC_DATE.test(t)) return null;
  // A weekday followed only by digits and marks ("Mon 1", "Mon 1, 2", "Mon 100") is a label, which `Date.parse`
  // would read as a day of 2001. A weekday with a year-month-day after it is a date still, as is a three-number date (read below).
  if (
    !THREE_NUMBER_DATE.test(t) &&
    /^(?:mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|sun(?:day)?)\.?[\s,\-/][\d\s.,/\-–:]+$/i.test(
      t,
    ) &&
    !/\d{4}[-/.]\d{1,2}[-/.]\d{1,2}/.test(t)
  )
    return null;
  const numeric = THREE_NUMBER_DATE.exec(t);
  if (!numeric && /^[-+]?[\d,.]+$/.test(t)) return null; // plain numbers are not dates
  // A percentage is never a date: `Date.parse("50% UTC")` is a finite garbage instant.
  if (/%/.test(t)) return null;
  // Three numbers round separators are read by `readNumericDate`, never by `Date.parse`, which has one order (month
  // first). The same shape inside a token that is not that shape whole ("03/01/2026 Mon") is refused rather than
  // guessed at.
  if (numeric) return readNumericDate(numeric, locale);
  if (EMBEDDED_NUMBER_DATE.test(t)) return null;
  // Everything below reaches `Date.parse`, which is far more lenient than a date cell should be ("#DIV/0! UTC",
  // "Store 5" and "<0.1" all parse). So two shape rules first: digits and date punctuation only, and every word names
  // a month, a weekday, or a timezone/meridiem marker.
  if (/[^A-Za-z0-9\t ,./:+\-–]/.test(t)) return null;
  const words = t.match(/[A-Za-z]+/g) ?? [];
  if (words.some((w) => monthOf(w) == null && !DATE_WORDS.has(w.toLowerCase()))) return null;
  // Two months or two weekdays name a period ("Jan-Jun 26", "Sat Sun 2026"), of which `Date.parse` keeps one word and reads the year as a day.
  if (words.filter((w) => monthOf(w) != null).length > 1) return null;
  if (words.filter((w) => /^(?:mon|tue|wed|thu|fri|sat|sun)/i.test(w)).length > 1) return null;
  // "Jan 8-14", "1-7 Jan", "Jan 1, 8, 15" are weeks of a month: a label, and not the years 2014, 2007 and 2008 they
  // read as.
  if (isDayRangeLabel(t)) return null;
  // `Jan-24` is Excel's `mmm-yy`, which `Date.parse` would read as a DAY in a default year, so across a year boundary
  // January would sort before December. Only the hyphen/slash forms are claimed here: `Jan 24` with a space is
  // ambiguous with "January 24" and is left to `Date.parse`. Two-digit years pivot at 30, Excel's own rule.
  const mmmYY = /^([A-Za-z]{3,9})[-/](\d{2})$/.exec(t);
  if (mmmYY) {
    const m = monthOf(mmmYY[1]);
    if (m != null) {
      const yy = Number(mmmYY[2]);
      return Math.floor(Date.UTC(yy < 30 ? 2000 + yy : 1900 + yy, m, 1) / DAY_MS);
    }
  }
  /**
   * An ISO token (a bare date, or a date-time with any zone or none), read for the CALENDAR DATE it names rather than
   * handed to `Date.parse`: that reads a bare ISO date as UTC but an offset-less date-TIME as LOCAL, and an explicit
   * offset can land on another day than the one named, so which cells stopped being dates depended on the reader's
   * timezone. The date a cell NAMES is the answer, so the same config renders the same chart on every machine. Month
   * and day may each be ONE digit (`2026-2-3`), which keeps them under the day-existence rule below.
   */
  const iso = /^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?(?:(?:T|[,\s]\s*)[\d:.,]+\s*(?:[Zz]|[+-]\d{2}(?::?\d{2})?)?)?$/.exec(t);
  // A month outside 1..12 is not a date: `Date.UTC` normalises rather than refuses (`2026-13-01` is 2027).
  const month = iso ? Number(iso[2]) : null;
  if (month != null && (month < 1 || month > 12)) return null;
  if (namesNoSuchDay(t)) return null;
  const ms = iso
    ? // `setUTCFullYear`, not `Date.UTC`, which reads a year of 0 to 99 as 1900 to 1999 (`0001-01-01`).
      new Date(0).setUTCFullYear(Number(iso[1]), Number(iso[2]) - 1, iso[3] ? Number(iso[3]) : 1)
    : // Everything else ("Jan 2026", "Mon 5 Jan") needs the UTC anchor against local-timezone drift.
      (readWordDate(t) ?? Date.parse(`${t} UTC`));
  if (!Number.isFinite(ms)) return null;
  // A day that does not EXIST in its month is not a date: `Date.UTC` and `Date.parse` normalise (`Feb 29 2023`
  // becomes 1 March), which on a Gantt row is a task silently starting a month late. A year-first date is asked for
  // its day by its own three numbers, so a time of day beside it changes nothing (`24:00` is the next day's midnight).
  // A month-word date `readWordDate` asks itself; one only `Date.parse` reads is checked where it carries exactly one
  // one-or-two-digit number. The day-month-year forms never reach here (`calendarDay` checks them).
  // A weekday in front of the date ("Sat, 2026-02-28") says nothing about its numbers, and a time of day beside it none
  // about its day. A time that moves the day (24:00, or one with an offset) is left in, and with it the check on a lone
  // number.
  const weekless = t.replace(/^(?:mon|tue|wed|thu|fri|sat|sun)[a-z]*[.,]?\s*(?=\d)/i, "");
  const moved = /:\d\d(?::[\d.]+)?\s*(?:[ap]m\s*)?(?:(?:GMT|UTC)\s*)?[+-]\d/i.test(t);
  const untimed = moved ? weekless : weekless.replace(/\b(?:[01]?\d|2[0-3]):\d\d(?::[\d.]+)?/g, "");
  // A time written with a point ends the text.
  const dated = untimed.replace(/\s(?:[01]?\d|2[0-3])\.[0-5]\d$/, "");
  const yearFirstDay = /^(\d{4})(?:\s*[-/.]\s*|\s+)(\d{1,2})(?:\s*[-/.]\s*|\s+)(\d{1,2})(?!\d)/.exec(dated);
  if (yearFirstDay && calendarDay(Number(yearFirstDay[1]), Number(yearFirstDay[2]), Number(yearFirstDay[3])) == null)
    return null;
  // Only a token that NAMES its month in words can have its single one-or-two-digit number read as a day (`2025-12`
  // is a year-month label). The numbers of one or two digits that stand alone: every run of digits, the long ones
  // left out.
  const lone = /[A-Za-z]/.test(t) && !iso ? (dated.match(/\d+/g) ?? []).filter((run) => run.length <= 2) : [];
  if (lone.length === 1 && new Date(ms).getUTCDate() !== Number(lone[0])) return null;
  // Floor, not round: a time of day at or after 12:00 would round UP to the next calendar day.
  return Math.floor(ms / DAY_MS);
}

/** A day, a month word and a year, in every order, whatever stands between them. */
const YEAR_FIRST =
  /(?:^|\D)(\d{4})[-/. ,]*(?:([a-z]{3,9})\.?[-/. ,]*(\d{1,2})|(\d{1,2})[-/. ,]*([a-z]{3,9}))(?![a-z\d])/gi;
const DAY_MONTH_YEAR = /(?:^|\D)(\d{1,2})[-/. ,]*([a-z]{3,9})\.?[-/. ,]*(\d{4}|\d\d)(?!\d)/gi;
const MONTH_DAY_YEAR = /(?:^|[^a-z])([a-z]{3,9})\.?[-/. ,]*(\d{1,2})[-/. ,]+(\d{4}|\d\d)(?!\d)/gi;

/**
 * The first match of `re` whose word names a month. The `2026 09 UTC` of a time and its zone has the shape of a date
 * and is none, and must not hide the date written beside it.
 */
function monthMatch(re: RegExp, t: string, word: (m: RegExpExecArray) => string): RegExpExecArray | null {
  re.lastIndex = 0;
  for (let m = re.exec(t); m; m = re.exec(t)) {
    if (monthOf(word(m)) != null) return m;
    re.lastIndex = m.index + 1;
  }
  return null;
}

/** The day, month word and year a text names, as written. */
function namedParts(t: string): [day: string, word: string, year: string] | null {
  // A four-digit year in front is the year, whatever follows the day.
  const ymd = monthMatch(YEAR_FIRST, t, (m) => m[2] ?? m[5]);
  if (ymd) return [ymd[3] ?? ymd[4], ymd[2] ?? ymd[5], ymd[1]];
  const dmy = monthMatch(DAY_MONTH_YEAR, t, (m) => m[2]);
  // `99-Mar-12`: a number no month has days for is the year.
  if (dmy) return Number(dmy[1]) > 31 && dmy[3].length === 2 ? [dmy[3], dmy[2], dmy[1]] : [dmy[1], dmy[2], dmy[3]];
  const mdy = monthMatch(MONTH_DAY_YEAR, t, (m) => m[1]);
  return mdy ? [mdy[2], mdy[1], mdy[3]] : null;
}

/**
 * Does a cell that names a month in words name a day that month does not have (`31-Feb-26`, `Sat,31 Apr 2026 1430`)?
 * Asked once, of the three parts alone, so that a weekday, a time or a zone beside them cannot hide the day from it.
 * Clock times come out first: their digits are neither a day nor a year.
 */
function namesNoSuchDay(t: string): boolean {
  const parts = namedParts(t.replace(/(^|\D)\d\d?:\d\d(?::[\d.]+)?/g, "$1 "));
  const month = parts ? monthOf(parts[1]) : undefined;
  if (!parts || month == null) return false;
  const [day, , year] = parts;
  const full = year.length === 4 ? Number(year) : Number(year) + (Number(year) < 50 ? 2000 : 1900);
  return calendarDay(full, month + 1, Number(day)) == null;
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/** Every spelling of a month that is read → month index. */
const MONTH_INDEX = new Map([
  ...MONTHS.map((m, i): [string, number] => [m.toLowerCase(), i]),
  ..."january february march april may june july august september october november december"
    .split(" ")
    .map((m, i): [string, number] => [m, i]),
  // The short name in British and Australian settings.
  ["sept", 8],
]);
/** The month a word names, 0 to 11: its three letters, its whole name or "Sept", never half of one. */
function monthOf(word: string): number | undefined {
  return MONTH_INDEX.get(word.toLowerCase());
}

/** "26" for 2026, and the whole year outside 1900 to 2099: "99" for 1599 or 9999 reads as 1999. */
export const shortYear = (year: number): string => String(year).slice(year >= 1900 && year < 2100 ? 2 : 0);

/** Short label for an epoch-day value: "5 Jan" or "Jan 26" on month starts. */
export function formatDay(days: number, withYear = false): string {
  const d = new Date(days * DAY_MS);
  // A day number JS cannot make a Date of would print as literal text ("NaN undefined"), which `finiteNodes` does not
  // filter (it only catches non-finite NUMBERS). Blank, as `formatNumber` does for a non-finite value.
  if (!Number.isFinite(days) || Number.isNaN(d.getTime())) return "";
  const m = MONTHS[d.getUTCMonth()];
  if (withYear) return `${m} ${shortYear(d.getUTCFullYear())}`;
  return d.getUTCDate() === 1 ? m : `${d.getUTCDate()} ${m}`;
}

/**
 * The two ends of a calendar SPAN, as one label. `formatDay` collapses the first of a month to the bare month name,
 * right for a tick strip but wrong for a span, where the day number IS the information (1 Jan to 1 Apr must not read
 * `Jan–Apr`). The year is added when the two ends fall in different years, since `1 Jan–1 Jan` would name any span of
 * whole years.
 */
export function formatDayRange(from: number, to: number): string {
  const day = (v: number) => {
    const d = new Date(v * DAY_MS);
    if (!Number.isFinite(v) || Number.isNaN(d.getTime())) return "";
    return `${d.getUTCDate()} ${MONTHS[d.getUTCMonth()]}`;
  };
  const year = (v: number) => new Date(v * DAY_MS).getUTCFullYear();
  const crossesYears =
    Number.isFinite(from) &&
    Number.isFinite(to) &&
    !Number.isNaN(new Date(from * DAY_MS).getTime()) &&
    !Number.isNaN(new Date(to * DAY_MS).getTime()) &&
    year(from) !== year(to);
  // Two digits only within 1900 to 1999 or 2000 to 2099: "99" for 9999 or 1599 reads as 1999.
  const century = Math.floor(year(from) / 100);
  const cut = (century === 19 || century === 20) && century === Math.floor(year(to) / 100) ? 2 : 0;
  const yy = (v: number) => ` ${String(year(v)).slice(cut)}`;
  const a = day(from);
  const b = day(to);
  return `${a}${a && crossesYears ? yy(from) : ""}–${b}${b && crossesYears ? yy(to) : ""}`;
}

/** The ISO weekday (Monday 1 to Sunday 7) of an epoch day; day 0 was a Thursday, and days before 1970 are negative. */
export const isoWeekday = (day: number): number => ((((Math.floor(day) + 3) % 7) + 7) % 7) + 1;

/** Epoch-day values (whole days: midnights) of every Monday covering [minDay, maxDay]. */
export function weekStarts(minDay: number, maxDay: number): number[] {
  const first = Math.floor(minDay) + ((8 - isoWeekday(minDay)) % 7);
  const out: number[] = [];
  for (let d = first; d <= maxDay && out.length < 120; d += 7) out.push(d);
  return out;
}

/**
 * Epoch-day values of every `stepMonths`-th month start covering [minDay, maxDay]. Stepping, not filtering a month
 * walk, keeps a long span COVERED: the guard below bounds the WALK, so a filtered long walk stopped part-way and the
 * axis ended before the data. The first tick is aligned DOWN to a multiple of the step within its year (quarters on
 * Jan/Apr/Jul/Oct, years on January); a step of several years lands on multiples of it: 2000, 2010.
 */
export function monthStarts(minDay: number, maxDay: number, stepMonths = 1): number[] {
  const step = Math.max(1, Math.round(stepMonths));
  const start = new Date(minDay * DAY_MS);
  const stepYears = Math.max(1, Math.round(step / 12));
  let y = Math.floor(start.getUTCFullYear() / stepYears) * stepYears;
  let m = Math.floor(start.getUTCMonth() / step) * step;
  const out: number[] = [];
  for (let guard = 0; guard < 240; guard++) {
    // Not `Date.UTC`, which takes the years 0 to 99 for 1900 to 1999.
    const day = new Date(0).setUTCFullYear(y, m, 1) / DAY_MS;
    if (day > maxDay) break;
    if (day >= minDay) out.push(day);
    m += step;
    while (m >= 12) {
      m -= 12;
      y++;
    }
  }
  return out;
}

/** What day each category names, or null. Read with the locale of the chart, which says whether `01/03/2024` is in March or in January. */
export const categoryDays = (categories: readonly string[], locale: string | undefined): (number | null)[] =>
  categories.map((c) => parseDateToken(c, locale));

/**
 * The days of a list of date categories, or null unless every one is a date AND
 * they strictly increase. The one rule for "this category axis is a time axis":
 * the line layout spaces its x positions by it, and the CAGR arrow reads its
 * period count from it, so the two cannot disagree about what is a date axis.
 */
export function forwardDays(categories: readonly string[], locale: string | undefined): number[] | null {
  if (categories.length < 2) return null;
  const days = categoryDays(categories, locale);
  if (!days.every((d): d is number => d != null)) return null;
  for (let c = 1; c < days.length; c++) if ((days[c] as number) <= (days[c - 1] as number)) return null;
  return days as number[];
}

/** The plausible calendar years a bare four-digit category may be read as ("1000", "9999" are not). */
const YEAR_MIN = 1800;
const YEAR_MAX = 2200;

/** `day` (epoch days) moved `n` calendar years on, Feb 29 landing on Feb 28 in a common year. */
function addYears(day: number, n: number): number {
  const d = new Date(day * DAY_MS);
  const y = d.getUTCFullYear() + n;
  const m = d.getUTCMonth();
  const last = new Date(Date.UTC(y, m + 1, 0)).getUTCDate();
  return Date.UTC(y, m, Math.min(d.getUTCDate(), last)) / DAY_MS;
}

/**
 * Whole calendar years from `a` to `b` (epoch days) plus the fraction of the next year that has elapsed, or null when
 * they are less than a year apart. Calendar arithmetic, not days over a mean year: 2019-01-01 to 2020-01-01 is
 * exactly one period.
 */
function calendarYears(a: number, b: number): number | null {
  let whole = 0;
  while (addYears(a, whole + 1) <= b) whole++;
  if (whole < 1) return null;
  const lo = addYears(a, whole);
  const hi = addYears(a, whole + 1);
  return whole + (b - lo) / (hi - lo);
}

/**
 * How many YEARS lie between category `from` and category `to` (from < to), when the categories say so, or null,
 * which means "count the categories". Two readings, both only where the axis is unambiguous:
 *
 * - every category is a plain four-digit CALENDAR year (1800 to 2200; "1000" and "1500" are labels) and they strictly
 *   increase: the difference of the two years, so 2018 -> 2020 -> 2025 is two and then five periods;
 * - `byDate` is set (the caller says the axis is date-spaced) and the categories are dates running forward (see
 *   `forwardDays`) AT LEAST A YEAR APART: the calendar years between them, with the fraction of the last one. Under a
 *   year the rate is not annualised by date at all, and the caller counts the categories between the two ends
 *   instead.
 */
export function yearsBetween(
  categories: readonly string[],
  from: number,
  to: number,
  byDate: boolean,
  locale: string | undefined,
): number | null {
  if (!(from < to) || from < 0 || to >= categories.length) return null;
  const isYear = (c: string) => /^\d{4}$/.test(String(c ?? "").trim());
  if (categories.every(isYear)) {
    const y = categories.map((c) => Number(String(c).trim()));
    const plausible = y.every((v) => v >= YEAR_MIN && v <= YEAR_MAX);
    return plausible && y.every((v, i) => i === 0 || v > y[i - 1]) ? y[to] - y[from] : null;
  }
  if (!byDate) return null;
  const days = forwardDays(categories, locale);
  return days ? calendarYears(days[from] as number, days[to] as number) : null;
}

/**
 * Compound annual growth rate between two values over `periods` steps, or null
 * where there is no rate to state: a non-positive end or period, or a result
 * that is not a finite number.
 */
export function cagr(from: number, to: number, periods: number): number | null {
  if (!(periods > 0) || !(from > 0) || !(to > 0)) return null;
  const rate = Math.pow(to / from, 1 / periods) - 1;
  return Number.isFinite(rate) ? rate : null;
}

/** Are the numbers not all one? Asked of the values: the mean of equal decimals is often not that value, so their deviations do not sum to 0. */
export const varies = (values: number[]): boolean => values.some((v) => v !== values[0]);

/**
 * OLS trend statistics: R² and the two-tailed p-value of the slope (Student's t via the regularized incomplete beta
 * function).
 */
export function trendStats(pts: { x: number; y: number }[]): { r2: number; p: number | null } | null {
  const n = pts.length;
  if (!varies(pts.map((p) => p.x)) || !varies(pts.map((p) => p.y))) return null;
  const mx = pts.reduce((s, p) => s + p.x, 0) / n;
  const my = pts.reduce((s, p) => s + p.y, 0) / n;
  const sxx = pts.reduce((s, p) => s + (p.x - mx) ** 2, 0);
  const syy = pts.reduce((s, p) => s + (p.y - my) ** 2, 0);
  const sxy = pts.reduce((s, p) => s + (p.x - mx) * (p.y - my), 0);
  if (sxx <= 0 || syy <= 0) return null;
  const r2 = (sxy * sxy) / (sxx * syy);
  const df = n - 2;
  if (df < 1) return { r2, p: null };
  if (r2 >= 1) return { r2: 1, p: 0 };
  const t2 = (r2 * df) / (1 - r2);
  // Two-tailed p for Student's t: p = I_{df/(df+t²)}(df/2, 1/2).
  return { r2, p: betaI(df / 2, 0.5, df / (df + t2)) };
}

/**
 * Least-squares polynomial fit of degree `degree` (2–4 for scatter's higher-order
 * trend lines). Solves the normal equations of the Vandermonde system in a
 * centered AND unit-scaled variable u = (x − mx) / sx, and returns an evaluator
 * plus the fit's R² (null where every y is the same: there is nothing to explain) and the degree actually used — clamped to points − 2, so at
 * least one residual degree of freedom remains and the fit never interpolates
 * noise (a degree n−1 fit through n points has a meaningless R² of 1).
 */
export function polyTrend(
  pts: { x: number; y: number }[],
  degree: number,
): { at: (x: number) => number; r2: number | null; degree: number } | null {
  const n = pts.length;
  if (n < 2) return null;
  // A polynomial needs distinct x values, not just points: through as many x values as it has
  // coefficients it goes wherever their means lie. The point count and the distinct-x count both cap the degree.
  const distinctX = new Set(pts.map((p) => p.x)).size;
  const d = Math.max(1, Math.min(Math.floor(degree), n - 2, distinctX - 2));
  const mx = pts.reduce((s, p) => s + p.x, 0) / n;
  const my = pts.reduce((s, p) => s + p.y, 0) / n;
  // Unit-scale the centered abscissa: the power sums scale as span^k, so a SMALL x-span would drive S[2d] below the
  // solver's 1e-12 pivot floor and silently drop the trendline. In u the sums are O(1); `at` divides by the same sx,
  // so the fit is identical.
  const sx = pts.reduce((s, p) => Math.max(s, Math.abs(p.x - mx)), 0) || 1;
  const m = d + 1;
  // Power sums in u = (x − mx) / sx: S[k] = Σ uᵏ (k=0..2d), T[k] = Σ uᵏ·y (k=0..d).
  const S = new Array(2 * d + 1).fill(0);
  const T = new Array(m).fill(0);
  for (const p of pts) {
    const u = (p.x - mx) / sx;
    let up = 1;
    for (let k = 0; k <= 2 * d; k++) {
      S[k] += up;
      if (k < m) T[k] += up * p.y;
      up *= u;
    }
  }
  const A = Array.from({ length: m }, (_, i) => S.slice(i, i + m));
  const c = gaussSolve(A, T.slice());
  if (!c) return null;
  const at = (x: number) => {
    const u = (x - mx) / sx;
    let up = 1;
    let y = 0;
    for (let k = 0; k < m; k++) {
      y += c[k] * up;
      up *= u;
    }
    return y;
  };
  let ssRes = 0;
  let ssTot = 0;
  for (const p of pts) {
    ssRes += (p.y - at(p.x)) ** 2;
    ssTot += (p.y - my) ** 2;
  }
  const r2 = varies(pts.map((p) => p.y)) && ssTot > 0 ? Math.max(0, 1 - ssRes / ssTot) : null;
  return { at, r2, degree: d };
}

/** Gaussian elimination with partial pivoting; null if the matrix is singular. */
function gaussSolve(A: number[][], b: number[]): number[] | null {
  const n = b.length;
  for (let col = 0; col < n; col++) {
    let piv = col;
    for (let r = col + 1; r < n; r++) if (Math.abs(A[r][col]) > Math.abs(A[piv][col])) piv = r;
    if (Math.abs(A[piv][col]) < 1e-12) return null;
    [A[col], A[piv]] = [A[piv], A[col]];
    [b[col], b[piv]] = [b[piv], b[col]];
    for (let r = 0; r < n; r++) {
      if (r === col) continue;
      const f = A[r][col] / A[col][col];
      for (let k = col; k < n; k++) A[r][k] -= f * A[col][k];
      b[r] -= f * b[col];
    }
  }
  return b.map((v, i) => v / A[i][i]);
}

/**
 * Human p-value: "< 0.001", "< 0.01", "< 0.05", or "= 0.31", in the chart's own number system: every digit, thresholds
 * included, goes through the cached Intl formatter, and with no locale it prints as en-US.
 */
export function formatP(p: number, locale?: string): string {
  const nf = (decimals: number) => numberFormatter(locale ?? "en-US", decimals);
  for (const cut of [0.001, 0.01, 0.05]) if (p < cut) return `< ${nf(cut === 0.001 ? 3 : 2).format(cut)}`;
  return `= ${nf(2).format(p)}`;
}

/** Regularized incomplete beta I_x(a, b) via continued fraction (NR-style). */
function betaI(a: number, b: number, x: number): number {
  if (x <= 0) return 0;
  if (x >= 1) return 1;
  const lnBeta = lnGamma(a + b) - lnGamma(a) - lnGamma(b) + a * Math.log(x) + b * Math.log(1 - x);
  const front = Math.exp(lnBeta);
  const symmetric = x >= (a + 1) / (a + b + 2);
  const [aa, bb, xx] = symmetric ? [b, a, 1 - x] : [a, b, x];
  // Lentz's continued fraction.
  let c = 1;
  let d = 1 - ((aa + bb) * xx) / (aa + 1);
  if (Math.abs(d) < 1e-30) d = 1e-30;
  d = 1 / d;
  let f = d;
  for (let m = 1; m <= 200; m++) {
    let num = (m * (bb - m) * xx) / ((aa + 2 * m - 1) * (aa + 2 * m));
    d = 1 + num * d;
    if (Math.abs(d) < 1e-30) d = 1e-30;
    c = 1 + num / c;
    if (Math.abs(c) < 1e-30) c = 1e-30;
    d = 1 / d;
    f *= d * c;
    num = (-(aa + m) * (aa + bb + m) * xx) / ((aa + 2 * m) * (aa + 2 * m + 1));
    d = 1 + num * d;
    if (Math.abs(d) < 1e-30) d = 1e-30;
    c = 1 + num / c;
    if (Math.abs(c) < 1e-30) c = 1e-30;
    d = 1 / d;
    const delta = d * c;
    f *= delta;
    if (Math.abs(delta - 1) < 1e-10) break;
  }
  // `f` is Numerical Recipes' betacf continued fraction, so I_x(a,b) = front·f/a.
  const result = (front * f) / aa;
  return symmetric ? 1 - result : result;
}

/** Lanczos log-gamma. */
function lnGamma(z: number): number {
  const g = [
    676.5203681218851, -1259.1392167224028, 771.32342877765313, -176.61502916214059, 12.507343278686905,
    -0.13857109526572012, 9.9843695780195716e-6, 1.5056327351493116e-7,
  ];
  if (z < 0.5) return Math.log(Math.PI / Math.sin(Math.PI * z)) - lnGamma(1 - z);
  z -= 1;
  let a = 0.99999999999980993;
  for (let i = 0; i < g.length; i++) a += g[i] / (z + i + 1);
  const t = z + g.length - 0.5;
  return 0.5 * Math.log(2 * Math.PI) + (z + 0.5) * Math.log(t) - t + Math.log(a);
}

/**
 * Count `values` into `k` equal bins tiling [lo, hi]. The caller supplies k, derived from the axis's own tick grid (a
 * multiple of the tick-interval count), so every tick is a bin edge: a rule keyed off the sample size would put edges
 * between the ticks, and a marginal histogram is read against the axis beside it. A value on an interior edge counts
 * to the upper bin; hi counts to the last. Values outside [lo, hi] are ignored.
 */
export function histogramBins(values: number[], lo: number, hi: number, k: number): number[] {
  const counts = new Array(Math.max(1, k)).fill(0);
  const span = hi - lo;
  if (!(span > 0)) return counts;
  for (const v of values) {
    if (v < lo || v > hi) continue;
    // The nudge is for an edge value: 1.4 between 0.6 and 1.6 comes out a hair under its own bin.
    const i = Math.min(counts.length - 1, Math.floor(((v - lo) / span) * counts.length + 1e-9));
    counts[i]++;
  }
  return counts;
}
