import type { NumberFormat } from "./types";
import { maxOf } from "./agg";

const DEFAULT_FORMAT: NumberFormat = { decimals: "auto" };

/**
 * Coerce a decimals count into the range `toFixed`/`Intl.NumberFormat` accept
 * (0–100). An authored or hand-edited `numberFormat.decimals` of -1 or 500
 * would otherwise throw a RangeError out of `toFixed`, aborting the whole
 * render — the same class of bad input the locale try/catch already repairs.
 */
const safeDecimals = (d: number): number => (Number.isFinite(d) ? Math.min(100, Math.max(0, Math.trunc(d))) : 0);

/**
 * Intl.NumberFormat instances are expensive to construct but immutable and
 * reusable, and a chart formats hundreds of labels sharing a handful of
 * (locale, decimals, style, grouping) tuples. `Number.prototype.toLocaleString(locale,
 * opts)` is specified to construct a fresh NumberFormat on every call, so caching
 * by that tuple and reusing `.format()` is byte-identical output at a fraction
 * of the cost.
 *
 * `grouping` is part of the key and `useGrouping` is passed ONLY when it is off:
 * the default option is locale-dependent (es-ES and pl-PL do not group four-digit
 * numbers at all), so spelling out `true` would change what those print.
 *
 * BOUNDED. The locale in the key is whatever the config says, verbatim, and a stored config is deck
 * content: 5,000 distinct locales took 1.1 s and the map kept all of them. It now holds at most
 * `MAX_NUMBER_FORMATTERS` entries, least recently used out first (a chart uses a handful, so nothing
 * ordinary is ever evicted), and a key past `MAX_FORMATTER_KEY` characters, which no real BCP-47 tag
 * reaches, goes in a second, much smaller cache (`MAX_LONG_FORMATTERS` entries), and past `MAX_LONG_KEY` only the
 * formatters of the last such tag (at most `MAX_LONG_FORMATTERS` of them) are kept. Not kept at all was the first answer, and it cost a chart whose locale is a long but valid
 * tag (a 193-character one with extensions is) a formatter built per label: 20,000 labels took 6.2 s against
 * 1.1 s. A chart uses a few (decimals, style) pairs of its one locale, which the small cache holds; a stream of
 * different long keys evicts one entry each, so both caches stay bounded however the keys are chosen.
 */
const MAX_NUMBER_FORMATTERS = 64;
const MAX_FORMATTER_KEY = 128;
const MAX_LONG_FORMATTERS = 8;
const MAX_LONG_KEY = 1024;
const NUMBER_FORMATTERS = new Map<string, Intl.NumberFormat>();
const LONG_FORMATTERS = new Map<string, Intl.NumberFormat>();
/** The formatters of the one locale tag past `MAX_LONG_KEY` last asked for, by the rest of the key: a chart asks for the same few thousands of times, and one slot holds one tag however long it is. */
let lastVeryLong: { tag: string; bySuffix: Map<string, Intl.NumberFormat> } | null = null;

/** Put `nf` in `cache` as its most recent entry, the oldest going out when it is past `cap`. */
function remember(cache: Map<string, Intl.NumberFormat>, cap: number, key: string, nf: Intl.NumberFormat): void {
  cache.delete(key);
  if (cache.size >= cap) cache.delete(cache.keys().next().value as string);
  cache.set(key, nf);
}
function numberFormatter(locale: string, decimals: number, style?: "percent", grouping = true): Intl.NumberFormat {
  const tag = localeTag(locale);
  const suffix = `${decimals} ${style ?? ""} ${grouping ? "" : "ungrouped"}`;
  const key = `${tag} ${suffix}`;
  const long = key.length > MAX_FORMATTER_KEY;
  const cache = long ? LONG_FORMATTERS : NUMBER_FORMATTERS;
  const veryLong = key.length > MAX_LONG_KEY;
  let nf = veryLong ? (lastVeryLong?.tag === tag ? lastVeryLong.bySuffix.get(suffix) : undefined) : cache.get(key);
  if (nf) {
    // Most recently used goes last in a Map's order, so the first key is always the one to drop.
    if (!veryLong) remember(cache, Infinity, key, nf);
  } else {
    const opts: Intl.NumberFormatOptions = {
      style,
      minimumFractionDigits: decimals,
      maximumFractionDigits: decimals,
      ...(grouping ? {} : { useGrouping: false }),
    };
    // A malformed BCP-47 tag (an authored config, a hand-edited shape tag)
    // makes the Intl constructor throw a RangeError — fall back to en-US
    // rather than let one bad locale abort the whole render.
    try {
      nf = new Intl.NumberFormat(tag, opts);
    } catch {
      nf = new Intl.NumberFormat("en-US", opts);
    }
    if (!long) remember(NUMBER_FORMATTERS, MAX_NUMBER_FORMATTERS, key, nf);
    else if (!veryLong) remember(LONG_FORMATTERS, MAX_LONG_FORMATTERS, key, nf);
    else {
      if (lastVeryLong?.tag !== tag || lastVeryLong.bySuffix.size >= MAX_LONG_FORMATTERS)
        lastVeryLong = { tag, bySuffix: new Map() };
      lastVeryLong.bySuffix.set(suffix, nf);
    }
  }
  return nf;
}

/**
 * A locale as the BCP-47 tag Intl wants: the POSIX spelling `de_DE` — the form
 * `$LANG`, Java and Python all write, and the one a config produced by hand or by
 * an agent reaches for — is the same locale with an underscore, which Intl
 * rejects with a RangeError. That rejection fell into the en-US fallback above,
 * so a chart that said `de_DE` printed "1,234.6" with nothing to say why.
 *
 * Only a string is rewritten. A locale arrives from JSON and is not always one;
 * whatever else it is goes to the constructor untouched, whose try/catch is the
 * only place that was ever allowed to find that out.
 *
 * Exported because the pane reads typed numbers in the chart's locale too, and it
 * must read the locale the way the chart PRINTS it: `decimalMark` asked Intl about
 * `de_DE` directly, was refused, and fell back to a dot, so a chart that printed
 * 1.234,5 had its Axis scale box read a typed "3.000" as three and "1,500" as
 * fifteen hundred.
 */
export function localeTag(locale: string): string {
  return typeof locale === "string" ? locale.replace(/_/g, "-") : locale;
}

/**
 * The decimal mark `locale` prints ("." or "," ...), read from the same formatter the labels use,
 * so `de_DE` is understood as `de-DE`, an invalid tag answers a dot, and one Intl has no data for ("german") follows this computer's own locale, as the labels do.
 */
export function decimalMarkOf(locale?: string): string {
  const part = numberFormatter(locale ?? "en-US", 1)
    .formatToParts(1.5)
    .find((q) => q.type === "decimal");
  return part?.value ?? ".";
}

/**
 * Would `nf` print `v` exactly as it prints zero? Asked of the formatter
 * itself, not of `toFixed`: `toFixed` rounds the binary value (5e-7 sits a hair
 * under the half-way point and gives "0.000000") while Intl rounds the shortest
 * decimal ("0.000001"), so a `toFixed` guard zeroed values Intl prints as
 * non-zero. Comparing the two outputs is also locale-proof: sign glyph, digits
 * and direction marks cancel out because both sides are rendered by `nf`.
 */
function printsAsZero(nf: Intl.NumberFormat, v: number): boolean {
  return nf.format(Math.abs(v)) === nf.format(0);
}

/** Format a value the way think-cell's default label format does: compact, thousands-separated. */
export function formatNumber(v: number, fmt: Partial<NumberFormat> = {}): string {
  // A non-finite value (a divide-by-zero, an empty average, a stray Infinity in
  // authored data) would otherwise print the literal "NaN"/"Infinity" as chart
  // text — suppress the label instead of drawing a broken one.
  if (!Number.isFinite(v)) return "";
  const f = { ...DEFAULT_FORMAT, ...fmt };
  const abs = Math.abs(v);
  // Exact zero takes no fractional digits — "0", not "0.0". (The old test
  // `abs !== 0 && abs < 1` fell through to the `< 10 → 1 decimal` branch for 0.)
  let decimals = f.decimals === "auto" ? (abs === 0 ? 0 : abs < 1 ? 2 : abs < 10 ? 1 : 0) : safeDecimals(f.decimals);
  if (f.ownBelowOne && abs < 1) decimals = Math.max(decimals, autoDecimals(abs));
  // A small negative that rounds toward zero would print as "-0". Normalise the
  // VALUE, not the formatted string: Intl renders the sign as U+2212 in some
  // locales, prefixes an invisible directional mark in RTL ones, and uses
  // non-Latin digits in others — no pattern match on the output survives all
  // three, and -0 leaked through in every locale that does any of them.
  const nf = numberFormatter(f.locale ?? "en-US", decimals, undefined, f.grouping !== false);
  // Only a value under 1 can print as zero: from 1 up every digit string differs from 0's, so the
  // two extra formats are skipped there (for a value past 1e21 each is a 300-digit string, ~6 us).
  if (abs < 1 && printsAsZero(nf, v)) v = 0;
  // `!== false`, not truthiness: a config is JSON, and only the documented `false`
  // takes the separator off. See `NumberFormat.grouping`.
  let s = nf.format(v);
  if (f.forceSign && v > 0) s = "+" + s;
  if (f.suffix) s += f.suffix;
  return s;
}

/**
 * The halves of a number format that belong to the WHOLE chart, for a row or key
 * that is its own metric: a Gantt `Column` cell, a scatter's Color legend, a
 * bubble's Size key. `suffix` and `forceSign` are left behind on purpose, because
 * a unit and a sign belong to the axis that declared them ("1.0 €m" on a NPS
 * gradient). `decimals`, `locale` and `grouping` are the chart's number system,
 * so a row that picks them out must pick all three. Written once here because the
 * three sites each spelled the pick by hand, and `grouping` reached none of them.
 */
export function chartWideFormat(format?: Partial<NumberFormat> | null): Partial<NumberFormat> {
  return { decimals: format?.decimals, locale: format?.locale, grouping: format?.grouping };
}

/**
 * Resolve "auto" decimals once per chart from the data's magnitude, so all
 * labels in one chart share the same precision (as think-cell does).
 */
export function resolveFormat(values: number[], format?: Partial<NumberFormat> | null): NumberFormat {
  // A default parameter only fires for `undefined`. `numberFormat: null` is
  // ordinary JSON — it is what a serialiser writes for an absent field — and it
  // sailed past the default and threw on `.decimals`. Coerced here rather than
  // at each of the call sites, which is where it would be forgotten.
  const fmt = asFormat(format);
  if (fmt.decimals != null && fmt.decimals !== "auto") {
    return { ...DEFAULT_FORMAT, ...fmt, decimals: fmt.decimals };
  }
  // `autoFrom` is the whole chart's magnitude where this call sees only one panel of it.
  const { autoFrom, ...own } = fmt;
  const seen = values.filter((v) => Number.isFinite(v)).map(Math.abs);
  if (typeof autoFrom === "number" && Number.isFinite(autoFrom)) seen.push(Math.abs(autoFrom));
  const maxAbs = maxOf(seen, 0);
  // Below 1, keep widening until the largest value shows two significant digits.
  //
  // The ladder used to stop at 2 decimals however small the data got, so a chart
  // of rates, yields, defect fractions or probabilities — everything that lives
  // under 1 — printed "0.00" on every label for values that plainly differ. The
  // chart then contradicted itself out loud: `resolveAxisFormat` widens on the
  // TICK STEP, so the same chart's axis read 0.000 / 0.001 / 0.002 beside bars
  // all labelled "0.00".
  //
  // Capped at twelve (a trillionth). The cap was six, which printed a plain 0 for
  // values of 1e-7..1e-9 that the axis (which widens on its tick step) resolved,
  // so a non-zero value read as zero under an axis that named it. A long label
  // beats a false zero; the author can always set `decimals`.
  // Data that is all zero (or empty) has no fraction to show: "0", not "0.00".
  return { ...DEFAULT_FORMAT, ...own, decimals: autoDecimals(maxAbs) };
}

/** The decimals that show `maxAbs` with two digits where it is under 1, one under 10 and none from there on. */
function autoDecimals(maxAbs: number): number {
  let decimals = maxAbs >= 10 || maxAbs === 0 ? 0 : maxAbs >= 1 ? 1 : 2;
  if (maxAbs > 0 && maxAbs < 1) {
    while (decimals < MAX_AUTO_DECIMALS && maxAbs * Math.pow(10, decimals) < 10) decimals++;
  }
  return decimals;
}

/**
 * The format of a chart's value labels: `resolveFormat`, except that on a logarithmic axis, which is there for values of very
 * different sizes, one under 1 is not rounded to the precision of the largest: 0.001 beside 300 read "0" on an axis that said 0.0010.
 */
export function valueLabelFormat(
  values: number[],
  format: Partial<NumberFormat> | null | undefined,
  log: boolean,
): NumberFormat {
  const fmt = resolveFormat(values, format);
  return log && tickStepFloor(format) == null ? { ...fmt, ownBelowOne: true } : fmt;
}

/** The most decimals "auto" will widen to for values under 1. */
const MAX_AUTO_DECIMALS = 12;

/** Whatever arrived where a number format belongs, as something spreadable. */
function asFormat(fmt: Partial<NumberFormat> | null | undefined): Partial<NumberFormat> {
  return fmt && typeof fmt === "object" ? fmt : {};
}

/**
 * The decimals count the AUTHOR wrote, or undefined when the chart is on "auto".
 *
 * `resolveFormat`'s answer cannot tell those two apart — it always returns a
 * number — so anything that must obey an explicit setting without inventing one
 * asks here. `segmentLabel`'s percent part is the case that needed it.
 */
export function authoredDecimals(fmt?: Partial<NumberFormat> | null): number | undefined {
  const d = asFormat(fmt).decimals;
  return typeof d === "number" ? safeDecimals(d) : undefined;
}

/**
 * Same, for an AXIS's tick labels, where magnitude alone is not enough.
 *
 * A tick strip must let the reader tell one tick from the next: an axis over
 * 7.444–7.471 has ticks 0.01 apart, but its magnitude (≥1) buys one decimal, so
 * five gridlines printed ["7.4","7.5","7.5","7.5","7.5"] — two distinct labels,
 * and a top tick named as a value outside the scale. Take the finer of the
 * magnitude precision and the precision the tick STEP needs, so no two ticks
 * share a label and every label names its own tick. Data labels keep the plain
 * magnitude rule: they are read one at a time, not against each other.
 */
export function resolveAxisFormat(ticks: number[], format?: Partial<NumberFormat> | null): NumberFormat {
  const fmt = asFormat(format);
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
  // The fewest decimals that render EVERY tick exactly — the contract above is
  // "every label names its own tick", and only the ticks themselves can settle
  // that. Deriving it from log10(step) assumed the 1/2/5×10^k steps niceTicks
  // emits; a hand-built tick list (the 100% axis's 0/.25/.5/.75/1) breaks that
  // assumption, and 0.25 came back as "0.3" — a label naming no tick on the axis.
  // "Exactly" is only meaningful against the STEP: ticks 1e-7 apart need seven
  // decimals to stay distinct, ticks 1/3 apart need four. A fixed absolute
  // epsilon answered neither — it ran to the ceiling on a small-magnitude axis
  // (which then printed one identical label on every gridline, the exact
  // contract this function exists to keep) and spent seventeen decimals on a
  // non-terminating tick list.
  const tol = step * 1e-3;
  let stepDecimals = 0;
  while (stepDecimals < 20 && !sorted.every((t) => Math.abs(t - Number(t.toFixed(stepDecimals))) < tol)) {
    stepDecimals++;
  }
  const decimals = typeof resolved.decimals === "number" ? resolved.decimals : 0;
  // The fallback axis of data with no value to scale (all zero): whole ticks 0 and 1, which the data's labels print as "0".
  if (stepDecimals === 0 && sorted.length === 2 && sorted[0] === 0 && sorted[1] === 1)
    return { ...resolved, decimals: 0 };
  return { ...resolved, decimals: Math.max(decimals, stepDecimals) };
}

/**
 * The label function for a value axis's tick strip.
 *
 * The one place a value-axis tick becomes text, shared by the vertical chrome
 * and the horizontal (bar) chrome — they had drifted twice over. Only the
 * vertical one used `resolveAxisFormat`, so a narrow horizontal axis printed
 * the duplicate labels that function exists to prevent; and the share branch's
 * suffix fix had to be made in both places.
 *
 * A share axis is labelled in percent: the ticks are fractions and the segments
 * beside them already read "60%", so precision comes from the SCALED ticks and
 * each label still names its own tick. A share is also unitless — `formatNumber`
 * appends `numberFormat.suffix` (the documented way to say "millions"), which
 * labelled a 100% axis "25 m%". Written by `formatPercent`, which has no suffix to
 * append and is what every segment label beside the axis goes through.
 *
 * It used to be `formatNumber(t * 100)` plus a literal "%", so the digits followed
 * the chart's locale and the sign did not: a de-DE chart read "25%" on the axis
 * beside "25 %" on its segments (a no-break space), a tr-TR one "25%" beside "%25",
 * an ar-EG one "٢٥%" beside "٢٥٪؜" — the "two number systems in one chart" that
 * `formatPercent` was given a locale to prevent, left standing on the one label
 * that is read against the others.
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
 * A share (0.358 → "35.8%") in the chart's own locale.
 *
 * Percent labels sit next to `formatNumber` ones — the funnel's conversion rate
 * beside its stage value, the CAGR arrow beside the value axis — so they must
 * share the locale, or one chart prints two number systems ("12.000" beside
 * "35.8%"). Routing through the same cached Intl formatter also grouped the
 * thousands a hand-rolled `toFixed` never did ("3550%" → "3,550%").
 */
export function formatPercent(v: number, decimals = 0, forceSign = false, locale?: string): string {
  if (!Number.isFinite(v)) return "";
  decimals = safeDecimals(decimals);
  // A small negative that rounds toward zero would print as "-0%". Normalise the
  // VALUE, not the formatted string — the same reason formatNumber does: the
  // sign glyph, digits and percent spacing are all locale-dependent, so no
  // pattern match on the output survives every locale.
  const nf = numberFormatter(locale ?? "en-US", decimals, "percent");
  if (printsAsZero(nf, v)) v = 0;
  const s = nf.format(v);
  return forceSign && v > 0 ? "+" + s : s;
}

/** The percent sign as the locale writes it after a number ("%", or " %" in Danish), for a value that is a percentage already. */
export function percentSuffix(locale?: string): string {
  // Turkish and Basque write the sign first: a suffix cannot, and says a plain "%".
  return /^\p{Nd}+(\P{Nd}+)$/u.exec(formatPercent(1, 0, false, locale))?.[1] ?? "%";
}

/**
 * Below this share, a whole-percent label would print "0%" for a slice that is
 * drawn: half a percent rounds to zero.
 */
const ROUNDS_TO_ZERO_SHARE = 0.005;

/** The most decimals a share label is given to keep a drawn slice from reading zero. */
const MAX_SHARE_DECIMALS = 3;

/**
 * The decimals a share's percent label needs, so a drawn slice never reads 0%, nor 100% beside another one.
 *
 * A positive share under `below` gets one decimal where `decimals` is none, and
 * a share that STILL rounds to zero at that precision gets decimals added until
 * a nonzero digit shows ("0.03%", "0.001%"), up to three. Any other share keeps
 * what it was given, and a true zero is left alone. The waffle sets `below` to
 * 1% (a share that small gets no cell of its own); pie, doughnut, gauge and
 * breakout use the default, where the whole-percent label would otherwise print
 * "0%".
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

/** More gridlines than any axis can show. A ceiling, not a target. */
const MAX_TICKS = 1000;

/**
 * The finest tick step an AUTHORED decimals count can show: ticks `step` apart
 * print as distinct labels only when `step` is at least one unit of the last
 * printed digit. Undefined on "auto", where `resolveAxisFormat` widens the
 * decimals to fit the step instead. Pass it as `niceTicks`'s `minStep`.
 *
 * `decimals: 0` on y = 0.5, 1, 1.5, 2.5 gave steps of 0.5 and the labels
 * "1, 1, 2, 2, 3"; a clustered chart of 0.2..1.1 gave "0, 1, 1, 2". An author who
 * fixes the decimals has said how precise the axis reads, so the axis takes
 * the coarser step rather than print two gridlines with one name.
 */
export function tickStepFloor(fmt?: Partial<NumberFormat> | null): number | undefined {
  const d = authoredDecimals(fmt);
  return d === undefined ? undefined : Math.pow(10, -d);
}

/**
 * "Nice" axis ticks covering [min, max] with roughly `count` steps.
 * Returns the tick values including the padded ends.
 */
export function niceTicks(min: number, max: number, count = 5, minStep?: number): number[] {
  // A non-finite bound (from a NaN in the data extent) or an inverted range
  // (a reversed manual scale.min>max) makes `Math.log10(span)` NaN and turns
  // every tick into NaN — invisible geometry for the whole value axis. Repair
  // to a usable range instead of propagating the poison.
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
  // A coarser step than the range asked for, never a finer one: `minStep` is a
  // power of ten, so it is itself a nice step, and every multiple of it prints
  // distinctly at the decimals it came from. See `tickStepFloor`.
  if (minStep != null && minStep > 0 && step < minStep * (1 - 1e-9)) step = minStep;
  // The quotient is snapped to the nearest integer when it is within float noise of
  // one: 0.1 + 0.2 is 0.30000000000000004, and ceil(0.30000000000000004 / 0.1) is 4,
  // so a data max of 0.3 grew a whole extra tick (0..0.4).
  const snap = (q: number) =>
    Math.abs(q - Math.round(q)) <= 8 * Number.EPSILON * Math.max(1, Math.abs(q)) ? Math.round(q) : q;
  const lo = Math.floor(snap(min / step)) * step;
  const hi = Math.ceil(snap(max / step)) * step;
  // Rounding OUTWARDS can overflow where the raw bound did not, and a span
  // small enough to be subnormal collapses `step` to 0. Both end the same way:
  // `(hi - lo) / step` is Infinity or NaN, and the loop below has no end while
  // the array it fills has no limit. `niceTicks(0, 1.7e308)` never returned —
  // it filled memory until the tab died, from a number someone can type.
  //
  // The entry guard checks the INPUTS are finite. These are outputs, and a
  // finite input does not promise a finite bound: ceil(1.7e308 / 5e307) is 4,
  // and 4 x 5e307 is Infinity.
  const span_ = Math.round((hi - lo) / step);
  if (!Number.isFinite(lo) || !Number.isFinite(hi) || !Number.isFinite(span_) || span_ < 0) return [min, max];
  const ticks: number[] = [];
  // Clean the accumulated FP drift at the STEP's own precision, not at a fixed
  // 12 significant digits: a step of 1 around 1e13 needs 14 of them, and
  // `toPrecision(12)` collapsed every tick of such an axis onto one value —
  // gridlines stacked on top of each other and a top tick below the data max.
  // (Steps are always 1/2/5 × 10ᵏ, so this rounds to the tick grid exactly.)
  const stepDecimals = Math.min(100, Math.max(0, -Math.floor(Math.log10(step) + 1e-9)));
  // Guard against FP drift producing an extra/short tick. Capped as well: a
  // caller asking for a huge `count` is asking for a chart nobody can read,
  // and an axis is not the place to find that out by running out of memory.
  const last = Math.min(span_, MAX_TICKS);
  for (let i = 0; i <= last; i++) {
    ticks.push(+(lo + i * step).toFixed(stepDecimals));
  }
  return ticks;
}

/**
 * Segment label text from think-cell's label-content dropdown: any ordered
 * combination of value, percent (of column), series and category names.
 */
export function segmentLabel(
  parts: ("value" | "percent" | "series" | "category")[],
  ctx: {
    value: number;
    fraction: number | null;
    series: string;
    category: string;
    fmt: Partial<NumberFormat>;
    /**
     * Decimals for the PERCENT part, when the author named one.
     *
     * It cannot be read off `ctx.fmt`: that is a RESOLVED format, so its
     * `decimals` is always a number and always derived from the VALUES'
     * magnitude — a pie of 0-to-10 numbers would silently start printing
     * "29.0%" because its values happen to want one decimal. So the caller
     * passes the authored count (see `authoredDecimals`) and nothing else.
     *
     * Why it matters: a 100% chart with `numberFormat.decimals: 1` labelled its
     * axis 0.0% / 25.0% / … / 100.0% — `resolveAxisFormat` honours an explicit
     * count — and its three equal segments "33%", "33%", "33%". The author
     * asked for the precision that makes the parts add up, one of the two
     * places that consume it obeyed, and the chart contradicted itself: 99% of
     * a column drawn full height under an axis that reads 100.0%.
     */
    percentDecimals?: number;
  },
): string {
  // `decorations.labelContent` is a LIST, and a config that wrote a bare
  // `"value"` instead of `["value"]` — an easy thing to write by hand or to
  // generate — threw `parts.map is not a function`. A single part is what was
  // meant, so treat it as a list of one; anything else contributes nothing,
  // which is what an empty list already does.
  const list = Array.isArray(parts) ? parts : typeof parts === "string" ? [parts] : [];
  return list
    .map((p) => {
      switch (p) {
        case "value":
          return formatNumber(ctx.value, ctx.fmt);
        case "percent":
          return ctx.fraction == null
            ? null
            : formatPercent(
                ctx.fraction,
                // The one place every layout's share label passes through: a drawn part never
                // reads "0%" whatever the caller passed (funnel, waterfall, butterfly, mekko,
                // column 100% all forwarded the bare authored count).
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
    .filter(Boolean)
    .join(p2sep(parts));
}

/** Multi-part labels read best on one line for two parts, else spaced. */
function p2sep(parts: string[]): string {
  return parts.length > 1 ? " " : "";
}

const DAY_MS = 86400000;

/** The only words a date token may contain — see `parseDateToken`. */
const DATE_WORDS = new Set([
  ..."jan feb mar apr may jun jul aug sep oct nov dec".split(" "),
  ..."january february march april june july august september october november december".split(" "),
  ..."mon tue tues wed thu thur thurs fri sat sun".split(" "),
  ..."monday tuesday wednesday thursday friday saturday sunday".split(" "),
  // Date-time markers Date.parse understands: the ISO separator/zone letters,
  // named zones, and the meridiem.
  ..."t z utc gmt am pm".split(" "),
]);

/**
 * THE DATES THAT NAME A MONTH IN WORDS, read here and not by `Date.parse`.
 *
 * `Date.parse` reads anything that is not ISO by the engine's own rules, and PowerPoint on the Mac runs WebKit, whose
 * rules are not V8's: it may answer NaN for `Jan 2026`, and the time axis would then space its categories evenly
 * there and by time on Windows. So the shapes a person writes are read by this code, for every engine alike:
 *
 *   `Jan 2026`  `Jan 5 2026`  `Jan 5, 2026`  `5 Jan 2026`  `5-Jan-2026`  `2026 Jan 5`  `2026-Jan-05`
 *   `Jan 5` and `5 Jan` (no year: 2001, which V8 assumes and the manual says), a two-digit year last
 *   (`Jan 5 26`, `5-Jan-26`: 00-49 is 20xx, 50-99 is 19xx, V8's pivot), each led by a weekday (`Mon, 5 Jan 2026`),
 *   a month with its full name or its three letters and an optional point (`March`, `Mar.`), and followed by a time of
 *   day (`14:30`, `2:30 PM`, `14:30:15.250`) and a zone (`UTC`, `GMT`, `Z`, `+0200`, `+02:00`, `UTC+0100`), which is read and
 *   set aside: a category names a day, and the zone never moved it.
 *
 * Anything else that got past the word gate (a time after a two-digit year, `Jan 5 2026 T 10:00`, a day of one word and
 * three digits ...) is not listed, and goes on to `Date.parse` as it did. Answers the instant in ms, NaN for a day, hour
 * or minute that is not one, or undefined for a shape that is not listed.
 */
const MONTH_WORD = "(?<mon>[a-z]{3,9})\\.?";
const DAY_WORD = "(?<d>\\d{1,2})";
const WEEKDAY =
  "(?:(?:mon(?:day)?|tue(?:s(?:day)?)?|wed(?:nesday)?|thu(?:r(?:s(?:day)?)?)?|fri(?:day)?|sat(?:urday)?|sun(?:day)?)\\.?,?\\s+)?";
/** The gap between two parts of a date: spaces, a comma, a hyphen or a slash. */
const GAP = "(?:\\s*,\\s*|\\s+|[-/])";
const YEAR4 = "(?<y>[1-9]\\d{3})";
// One group for both lengths: a name used twice, even in two alternatives, is a SyntaxError before Chrome 125, Safari 17 and Node 24,
// and one here stops the whole pane (`no-regex-lookbehind-in-src.test.ts`).
const YEAR4_OR_2 = "(?<y>[1-9]\\d{3}|\\d{2})";
// A time of day, and a zone after it that is read and set aside: `parseDateToken` hands the engine `${t} UTC`, where a
// zone of its own never moved the instant, and only the clock time is kept.
const WORD_DATE_TIME =
  "(?:(?:,\\s*|\\s+)(?<hh>\\d{1,2}):(?<mi>\\d{2})(?::(?<ss>\\d{2})(?:\\.(?<ms>\\d{1,3}))?)?(?:\\s*(?<ap>[ap]m))?" +
  "(?:\\s*(?:z|utc|gmt))?(?:\\s*[+-]\\d{2}:?\\d{2})?|\\s*(?:z|utc|gmt)(?:[+-]\\d{1,2}(?::?\\d{2})?)?)?";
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
// A month word with a RANGE or a LIST of days. Every reading is a year ("Jan 8-14" is January 2014), so the range gets
// no date. Same separator twice (`Jan-8-14`) and a two-item `Jan 31, 00` stay dates: those are pinned in the fixture.
// A day may carry its point (Danish and German weeks: "1.-7. feb", "29. dec-4. jan"); "1. jan 2026" has no dash and stays a date.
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
    return !!words?.length && words.every((w) => w != null && MONTH_INDEX.has(w.slice(0, 3).toLowerCase()));
  });
}
const FULL_MONTHS = "january february march april may june july august september october november december".split(" ");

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
  const word = (g.mon ?? "").toLowerCase();
  const month = MONTH_INDEX.get(word.slice(0, 3));
  // A word of three letters or the whole name, which the gate has let through as a date word, never half of one.
  if (month == null || (word.length !== 3 && word !== FULL_MONTHS[month])) return undefined;
  let day = g.d == null ? 1 : Number(g.d);
  const century = (yy: number) => (yy < 50 ? 2000 + yy : 1900 + yy);
  let year = 2001;
  if (g.y != null) year = g.y.length === 4 ? Number(g.y) : century(Number(g.y));
  // `Mar 49`: a number that is no day of the month is the year, as V8 reads it, and the day is the 1st.
  else if (day > 31 || (day === 0 && g.d?.length === 2)) {
    year = century(day);
    day = 1;
  }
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
  at.setUTCHours(hour, minute, second, g.ms == null ? 0 : Number(g.ms.padEnd(3, "0")));
  return at.getTime();
}

/**
 * Gantt rows whose values are calendar days rather than plain numbers.
 *
 * Lives here, beside `parseDateToken`, because two callers need the same answer:
 * the datasheet, which renders epoch days back as ISO on the way out, and
 * `normalizeConfig`, which reads ISO in on the way IN. It was only in the
 * datasheet, so a config authored anywhere else — the skill, a hand-written
 * JSON, a POWERCHART_CONFIG tag — lost its dates in silence.
 */
export const GANTT_DATE_ROW = /^(?:start|end|milestone|today|holidays?|baseline\s*(?:start|end))$|^bracket\b/i;

/**
 * THREE NUMBERS AND A YEAR LAST, in any of the spellings where day and month trade
 * places between locales: `03/01/2026`, `03-01-2026`, `3-1-26`, `03.01.2026`,
 * `3. 1. 2026`, `03 01 2026`, each optionally led by a weekday and followed by a
 * time of day, a meridiem and a zone ("Mon 03/01/2026", "03.01.2026 08:00",
 * "01/15/2026 3:00 PM"). The time is matched only so it can be ignored: this
 * parser returns the whole day a cell NAMES, like the ISO branch below.
 *
 * Every one of them reached `Date.parse`, which reads all of them month-first —
 * except the bare dotted form, which was read day-first on its own regex. See
 * `readNumericDate` for what is done with the match.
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
 * `(?:^|\D)` and not a lookbehind, which Safari 16.3 and older cannot parse; it is only ever `test`ed, so consuming
 * the one character in front changes no answer.
 */
const EMBEDDED_NUMBER_DATE = /(?:^|\D)\d{1,2}([./-]|\s) ?\d{1,2}\1 ?(?:\d{4}|\d{2})(?!\d)/;

/**
 * Whether `locale` writes the day before the month (da-DK, de-DE, en-GB, nl-NL …),
 * as ICU answers it for that tag, once. A tag the runtime does not know, or one
 * Intl rejects, is not day-first: with no evidence there is no winner to pick.
 * Year-first locales (ja-JP, sv-SE, hu-HU) put the month first of the two and are
 * not day-first either.
 *
 * BOUNDED like `NUMBER_FORMATTERS`: the tag is whatever the config says, so the map holds at most
 * `MAX_DAY_FIRST_LOCALES` tags, least recently used out first, and a tag past `MAX_FORMATTER_KEY` characters is
 * not kept in it (60 distinct 1 MB locales kept 60 MB). The last such tag is kept in one slot instead: asking
 * again on every call cost a chart of 20,000 ambiguous dates in a 187-character locale 9 s, against 0.1 s.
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
      // A malformed tag has no date order, exactly as `numberFormatter` finds it
      // has no digits: the fallback is the answer that picks no winner.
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
 * A `THREE_NUMBER_DATE` token as the one date it can only be, or null.
 *
 * `03/01/2026` is 3 January in Europe and 1 March in the US and nothing in a cell
 * says which, so the cell is read only where the data itself picks:
 *
 *   - ONE reading exists -> take it. `15-01-2026` and `01-15-2026` are both 15
 *     January (15 is not a month), `31/04/2026` and `04/31/2026` are both nothing
 *     (April has no 31st), and `03/03/2026` is 3 March whichever way round it is read.
 *   - TWO readings exist (both numbers could be a month, and they differ) -> day
 *     first when `locale` says its reader writes the day first (da-DK, de-DE,
 *     en-GB …), and otherwise REFUSED: a visible gap beats a wrong number.
 *   - A DOT names the day-first reading alone. Nobody writes `01.15.2026`, so
 *     `03.01.2026` has one reading and is 3 January in every locale, which is what
 *     the manual has always told an author to write to say which they meant.
 *
 * It used to be only the slash form that was refused. Every other spelling went to
 * `Date.parse` and was read month-first: `03-01-2026` (Danish Excel's default short
 * date) became 1 March, `03.01.2026 08:00` (its timestamp) too, and a Gantt of
 * `03-01, 05-02, 02-03` came back as bars labelled "1 Mar–1 Sep" for tasks of six
 * days. The mirror image was refused: `15/01/2026` has one reading and came back
 * empty, because `Date.parse` only knows the American order and returns NaN for a
 * 15th month.
 *
 * A SHORT YEAR (`03-01-26`) leaves a third reading, year first (`26-01-03`, as the
 * year-first short dates of East Asian workbooks are written), that day-first-only
 * tokens cannot rule out: `15/01/26` is 15 January 2026 or 26 January 2015. So a
 * short year's day-first reading is taken only on the locale's word, never because
 * it is the only month-valid one; month-first and equal-number tokens are read as
 * they always were. Its pivot is V8's own (00-49 -> 20xx), which is what
 * `Date.parse` did with `01/15/26`.
 *
 * CONFIRMED BY THE OWNER (2026-08-12) with the cost stated: a US author who writes
 * `03/01/2026` for 1 March gets an empty cell rather than a chart. A European
 * programme plan of `01/02, 05/02, 10/03` had come back as 2 January, 2 May and 3
 * October — drawn perfectly and two months wrong — and that is what this is for.
 * AMENDED (2026-10-25, the third bug hunt) the same way: the chart's own
 * `numberFormat.locale` may settle a day-first reader, and every spelling follows
 * the one rule. `style.locale` and a blanket day-first reading remain declined —
 * they pick a winner where the data does not. A month-first locale does not settle
 * it either: only a day-first one was offered.
 */
function readNumericDate(m: RegExpExecArray, locale: string | undefined): number | null {
  const { a, sep, b, y } = m.groups as Record<"a" | "sep" | "b" | "y", string>;
  const full = y.length === 4;
  const dotted = sep === ".";
  // The dot's short year is the version-number shape (`1.2.26`) the plain-number
  // guard refuses, with or without a time after it.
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
 * A date spelled in digits alone, with the separators `parseDateToken` reads: a
 * year in full first ("2026-01-15", "2026/01", "2026.01.15", "2026. 01. 15."), or three numbers
 * ("15.01.2026", "01/15/26", "1/1/2026", "15 01 2026", "15. 1. 2026": the same separator twice, a space allowed after a dot; the last part is 2 or 4 digits, and exactly 4 when the separator is a space, so "10 20 30" is no date),
 * and optionally a time of day and a UTC offset after it ("+02:00", "+0200", or "+02" as a database writes it). Anything
 * else made of digits and separators is a fraction, a ratio, a pair or a stray
 * sign — "1/2", "1:100", "5 12", "45-" — and is not a date however leniently
 * `Date.parse` reads it.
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
  // Coerced, like every other text boundary in this engine. `raw` is a CELL —
  // it comes from a pasted block, a JSON config or the skill's caller — and
  // `null`/`undefined` threw `Cannot read properties of null (reading 'trim')`
  // while a number threw `raw.trim is not a function`. A number is the case
  // that matters: this function's whole job is to decide whether a cell is a
  // date, a bare number is explicitly NOT one (see the guard below), and it
  // could not reach that answer without crashing first.
  const t = String(raw ?? "").trim();
  if (!t) return null;
  // Year first with dots, as Korean, Hungarian and Japanese Excel write it ("2026.01.15", "2026. 1. 15.", "2026.01.15 08:00 +02:00"): the ISO
  // text of the same numbers, read like any other ISO date (never `Date.parse` with dots). A date only in the forms Excel writes: month and day
  // both two digits, or a space after a point, or the closing point. "2022.3.20" is a version, and a label; "2026.01" is a number.
  const yearFirst =
    /^(\d{4})\.( ?)(\d{1,2})\.( ?)(\d{1,2})(\.?)(?:[T ] ?(\d{1,2}:\d{2}(?::\d{2}(?:[.,]\d+)?)?)\s*([+-]\d{2}(?::?\d{2})?)?)?$/.exec(
      t,
    );
  if (yearFirst) {
    const [, y, sp1, m, sp2, d, point, time, offset] = yearFirst;
    const excelForm = (m.length === 2 && d.length === 2) || sp1 || sp2 || point;
    return excelForm ? parseDateToken(`${y}-${m}-${d}${time ? `T${time}${offset ?? ""}` : ""}`, locale) : null;
  }
  // Without a letter in it, only the spellings of `NUMERIC_DATE`: a line chart of "1:100", "1:200" is not spaced by the years 100 and 200.
  if (!/[a-z]/i.test(t) && !NUMERIC_DATE.test(t)) return null;
  // A weekday followed only by digits and marks ("Mon 1", "Mon-1", "Mon 1, 2", "Mon 100") is a label, which `Date.parse` would read as a day of
  // 2001. A weekday with a year-month-day after it is a date still ("Mon, 2026-01-15"), as is a three-number date (read below).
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
  // A percentage is never a date. Without this `Date.parse("50% UTC")` yields a
  // finite garbage instant, so a perfectly ordinary "50%" cell became epoch day
  // -7305 AND flipped the whole chart into date mode.
  if (/%/.test(t)) return null;
  // Three numbers round separators are read here, by `readNumericDate`, and never
  // handed to `Date.parse`: it has one order, month first, for every one of them.
  // The same shape inside a token that is not that shape whole ("03/01/2026 Mon")
  // is refused rather than guessed at, for the same reason.
  if (numeric) return readNumericDate(numeric, locale);
  if (EMBEDDED_NUMBER_DATE.test(t)) return null;
  // Everything below reaches `Date.parse`, which is far more lenient than a date
  // cell has any right to be: "#DIV/0! UTC" comes back as 2000-01-01, "Store 5"
  // as 2001-05-01, "<0.1" as 2000-01-01. So an Excel error cell, a shop name or
  // a threshold became epoch day 10957 AND flipped the whole ChartData into date
  // mode. Two shape rules first — a date is spelled with digits and date
  // punctuation only, and every word in it names a month, a weekday, or a
  // timezone/meridiem marker.
  if (/[^A-Za-z0-9\t ,./:+\-–]/.test(t)) return null;
  for (const w of t.match(/[A-Za-z]+/g) ?? []) {
    if (!DATE_WORDS.has(w.toLowerCase())) return null;
  }
  // "Jan 8-14", "1-7 Jan", "Jan 1, 8, 15" are weeks of a month: a label, and not the years 2014, 2007 and 2008 they read as.
  if (isDayRangeLabel(t)) return null;
  // `Jan-24` is Excel's `mmm-yy`, the commonest monthly category label there
  // is — and `Date.parse` reads the 24 as a DAY, in whatever year it defaults
  // to (2001 in V8). Relative spacing survives that inside one year, so it
  // looked fine; across a year boundary it does not. `Oct-23, Nov-23, Dec-23,
  // Jan-24, Feb-24` gave January an epoch day 333 LOWER than December's, and
  // the line chart drew its last two months at the far left of the plot, before
  // October — data silently plotted in the wrong place, which is worse than
  // refusing the label.
  //
  // Only the hyphen/slash forms are claimed here. `Jan 24` with a space is
  // genuinely ambiguous with "January 24" and is left to `Date.parse`; nobody
  // writes a day-of-month as "Jan-24".
  //
  // Two-digit years pivot at 30, which is Excel's own rule for the cells these
  // labels are formatted from.
  const mmmYY = /^([A-Za-z]{3,9})[-/](\d{2})$/.exec(t);
  if (mmmYY) {
    const m = MONTH_INDEX.get(mmmYY[1].slice(0, 3).toLowerCase());
    if (m != null) {
      const yy = Number(mmmYY[2]);
      return Math.floor(Date.UTC(yy < 30 ? 2000 + yy : 1900 + yy, m, 1) / DAY_MS);
    }
  }
  /**
   * An ISO token — a bare date, or a date-time with any zone or none — read for
   * the CALENDAR DATE it names, rather than handed to `Date.parse`.
   *
   * `Date.parse` reads a bare ISO date as UTC and an offset-less ISO date-TIME
   * as LOCAL, which is the one inconsistency this parser was still passing
   * through. So `2026-01-15T20:00` became 2026-01-16T01:00Z for a reader in New
   * York and `2026-01-15T02:00` became 2026-01-14T17:00Z for one in Tokyo — and
   * the day check below then compared the 15 the token NAMES against the 16 or
   * the 14 the instant landed on, decided the day did not exist, and returned
   * null. The cell was not merely shifted: it silently stopped being a date,
   * taking its Gantt row or its category spacing with it, and WHICH cells did
   * that depended on the reader's timezone and the time of day in the cell. A
   * pasted export carrying local timestamps is the ordinary way in.
   *
   * An explicit offset had the same ending by a different route: a legal
   * `2026-01-15T20:00-05:00` is 16 January in UTC, so the day check refused it
   * in every timezone on earth.
   *
   * The date a cell NAMES is the answer to both, and it is the honest one: this
   * function returns whole days, a plan written as "15 Jan, 20:00" means the
   * 15th to whoever wrote it, and the same config has to render the same chart
   * on every machine. The time of day was already discarded by the floor at the
   * end; only the day it was allowed to move was ever in question.
   *
   * The month and the day may each be ONE digit (`2026-2-3`). That spelling was
   * left to `Date.parse`, and so was outside the day-existence rule below, which
   * is how `2026-2-30` became 2 March while `2026-02-30` was refused.
   */
  const iso = /^(\d{4})-(\d{1,2})(?:-(\d{1,2}))?(?:(?:T|[,\s]\s*)[\d:.,]+\s*(?:[Zz]|[+-]\d{2}(?::?\d{2})?)?)?$/.exec(t);
  // A month outside 1..12 is not a date, and `Date.UTC` normalises rather than
  // refuses — so `2026-13-01` becomes 1 January 2027: a year out, silently, on a
  // Gantt row. This is the month's half of the day-existence rule below, which has
  // always refused `Apr 31`; reading the ISO form ourselves would newly let it
  // roll a year (`Date.parse` simply returns NaN for a 13th month). The numeric
  // day-month-year forms check their own month in `calendarDay`.
  const month = iso ? Number(iso[2]) : null;
  if (month != null && (month < 1 || month > 12)) return null;
  const ms = iso
    ? // `setUTCFullYear`, not `Date.UTC`: that reads a year of 0 to 99 as 1900 to 1999, so
      // the four digits `0001-01-01` (which `dataToSheet` writes for epoch day
      // -719162) came back as 1901-01-01. A four-digit year is read as written.
      new Date(0).setUTCFullYear(Number(iso[1]), Number(iso[2]) - 1, iso[3] ? Number(iso[3]) : 1)
    : // Everything else ("Jan 2026", "Mon 5 Jan") still needs the UTC anchor
      // to avoid the same local-timezone drift.
      (readWordDate(t) ?? Date.parse(`${t} UTC`));
  if (!Number.isFinite(ms)) return null;
  // A day that does not EXIST in its month is not a date, and until now it
  // silently became one in the next month.
  //
  // `Date.UTC` and `Date.parse` both normalise rather than refuse, so
  // `Feb 29 2023` — a plausible mistake about a leap year — came back as
  // 1 March 2023, and `Apr 31` as 1 May. On a Gantt row that is a task
  // silently starting a month late, with nothing to say so. The parser was
  // already inconsistent about it: `Jan 32 2024` is refused, because 32 is not
  // a day number at all, while `Apr 31` was accepted and moved.
  //
  // Checked only where the token names a day UNAMBIGUOUSLY — the ISO form, a
  // year-first date, and a month-word form carrying exactly one one-or-two-digit
  // number. Anything looser is left alone rather than guessed at, which is the
  // same rule the shape gates above follow. The day-month-year forms (dotted,
  // slash, hyphen, spaced) never reach here: `calendarDay` checks the day of every
  // reading it offers, so `04/31/2026` and `30.02.2026` are refused there and
  // `31/04/2026` is no reading at all.
  //
  // A year FIRST has no second reading, which is why the slash date was the form
  // this check used to miss (`04/31/2026` became 1 May and `02/29/2023` 1 March,
  // while `Apr 31 2026` and `2026-04-31` were refused) and why a year-first
  // spelling is the form it can still miss: `2026 02 30` and `2026-2-30` rolled
  // into March while `2026/02/30` and `2026-02-30` were refused.
  //
  // Bare dates only for the slash and spaced spellings: a time of day after one
  // changes what the instant is compared against (`24:00` is the NEXT day's
  // midnight), and a month-word date with a time is left alone for the same reason.
  const yearFirstDay = /^\d{4}(?:\/|\s+)\d{1,2}(?:\/|\s+)(\d{1,2})$/.exec(t);
  const asked =
    /^\d{4}-\d{1,2}-(\d{1,2})(?:[T,\s]|$)/.exec(t)?.[1] ??
    yearFirstDay?.[1] ??
    // Only a token that NAMES its month in words can have its single
    // one-or-two-digit number read as a day. Without that condition
    // `2025-12` — a year-month category label, which the line chart spaces
    // proportionally — had its `12` taken for a day, compared against the
    // 1st that `Date.parse` returns for it, and was refused as a date; the
    // chart then fell back to even spacing. Caught by `line.test.ts`, which
    // is why the whole suite runs before anything is believed.
    // The numbers of one or two digits that stand alone: every run of digits, the long ones left out.
    (/[A-Za-z]/.test(t)
      ? ((m) => (m.length === 1 ? m[0] : undefined))((t.match(/\d+/g) ?? []).filter((run) => run.length <= 2))
      : undefined);
  if (asked != null && new Date(ms).getUTCDate() !== Number(asked)) return null;
  // Floor, not round: a token carrying a time of day at/after 12:00 would round UP
  // to the next calendar day. Bare dates are exact midnights, so this is a no-op
  // for them.
  return Math.floor(ms / DAY_MS);
}

const MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov", "Dec"];

/** Three-letter month prefix → month index, for the `mmm-yy` form. */
const MONTH_INDEX = new Map(MONTHS.map((m, i) => [m.toLowerCase(), i]));

/** "26" for 2026, and the whole year outside 1900 to 2099: "99" for 1599 or 9999 reads as 1999. */
export const shortYear = (year: number): string => String(year).slice(year >= 1900 && year < 2100 ? 2 : 0);

/** Short label for an epoch-day value: "5 Jan" or "Jan 26" on month starts. */
export function formatDay(days: number, withYear = false): string {
  const d = new Date(days * DAY_MS);
  // A day number JS cannot make a Date of prints as literal text, and text is
  // not what `finiteNodes` filters — that net catches non-finite NUMBERS, so a
  // string sails through it into all three renderers and into the .pptx the
  // skill hands back. A Gantt whose dates arrived as epoch SECONDS (an ordinary
  // thing for an export or an agent to produce, and `data.dates` is a plain
  // passthrough flag) put "NaN undefined" in 18 of its 21 text nodes.
  //
  // Empty rather than a guess, which is exactly what `formatNumber` does for a
  // non-finite value four hundred lines up: a label that cannot be computed has
  // no right answer, and a blank tick is readable where "NaN undefined" is not.
  if (!Number.isFinite(days) || Number.isNaN(d.getTime())) return "";
  const m = MONTHS[d.getUTCMonth()];
  if (withYear) return `${m} ${shortYear(d.getUTCFullYear())}`;
  return d.getUTCDate() === 1 ? m : `${d.getUTCDate()} ${m}`;
}

/**
 * The two ends of a calendar SPAN, as one label.
 *
 * `formatDay` collapses the first of a month to the bare month name, which is
 * right for the tick strip — a month gridline reads `Mar`, and the day number
 * would be noise on every one of them. It is wrong for a span, where the day
 * number IS the information: a task running 1 Jan to 31 Mar was labelled
 * `Jan–31 Mar`, and one running 1 Jan to 1 Apr — the ordinary shape of a
 * quarterly plan — was labelled `Jan–Apr`, carrying no dates at all. A 30-year
 * roadmap whose phases began and ended on the 1st read `Jan–Jan`.
 *
 * The year is added when the two ends fall in different years, because without
 * it `1 Jan–1 Jan` is the label for any span of whole years.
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

/** Epoch-day values of every Monday covering [minDay, maxDay]. */
export function weekStarts(minDay: number, maxDay: number): number[] {
  // Day 0 (1970-01-01) was a Thursday; Monday ≡ 4 (mod 7).
  const first = minDay + ((4 - (minDay % 7) + 7) % 7);
  const out: number[] = [];
  for (let d = first; d <= maxDay && out.length < 120; d += 7) out.push(d);
  return out;
}

/**
 * Epoch-day values of every `stepMonths`-th month start covering [minDay, maxDay].
 *
 * The step is what keeps a long span COVERED. The caller used to take every
 * month and then filter the result down to quarters, and the guard below bounds
 * the WALK — so on a span longer than the guard the walk stopped part-way and
 * the filter thinned what was left of it. A 40-year Gantt drew its last
 * gridline halfway across the plot and labelled it `Q4 18`, with bars running
 * on past it to 2040 and no time reference under them at all: not a missing
 * tick, an axis that stops and does not say so.
 *
 * Stepping instead of filtering makes the walk cost what the OUTPUT costs, so
 * the same guard covers 20 years of months, 60 of quarters and 240 of years.
 *
 * The first tick is aligned DOWN to a multiple of the step within its year, so
 * quarters land on Jan/Apr/Jul/Oct and years on January whatever month the data
 * happens to start in — which is what the filter it replaces did, and why a
 * quarterly span renders byte-identically. A step of several years lands on multiples of it: 2000, 2010.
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

/**
 * The days of a list of date categories, or null unless every one is a date AND
 * they strictly increase. The one rule for "this category axis is a time axis":
 * the line layout spaces its x positions by it, and the CAGR arrow reads its
 * period count from it, so the two cannot disagree about what is a date axis.
 */
export function forwardDays(categories: readonly string[]): number[] | null {
  if (categories.length < 2) return null;
  const days = categories.map((c) => parseDateToken(c));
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
 * Whole calendar years from `a` to `b` (epoch days) plus the fraction of the next
 * year that has elapsed, or null when they are less than a year apart.
 *
 * Calendar arithmetic, not days over a mean year: 2019-01-01 to 2020-01-01 is
 * exactly one period, where 365 days over 365.2425 made it 0.9993 and printed a
 * doubling as +100.1%.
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
 * How many YEARS lie between category `from` and category `to` (from < to), when
 * the categories say so — or null, which means "count the categories".
 *
 * Two readings, both only where the axis is unambiguous:
 *
 * - every category is a plain four-digit CALENDAR year (1800 to 2200 — "1000",
 *   "1500", "2000" are labels, not years) and they strictly increase: the
 *   difference of the two years, so 2018 -> 2020 -> 2025 is two and then five
 *   periods, not one and one;
 * - `byDate` is set (the caller says the axis is date-spaced) and the categories
 *   are dates running forward (see `forwardDays`) AT LEAST A YEAR APART: the
 *   calendar years between them, with the fraction of the last one. Under a
 *   year the rate is not annualised by date at all — a week's growth taken to
 *   the 52nd power is not a rate anyone reads — and the caller counts the
 *   categories between the two ends instead.
 */
export function yearsBetween(categories: readonly string[], from: number, to: number, byDate: boolean): number | null {
  if (!(from < to) || from < 0 || to >= categories.length) return null;
  const isYear = (c: string) => /^\d{4}$/.test(String(c ?? "").trim());
  if (categories.every(isYear)) {
    const y = categories.map((c) => Number(String(c).trim()));
    const plausible = y.every((v) => v >= YEAR_MIN && v <= YEAR_MAX);
    return plausible && y.every((v, i) => i === 0 || v > y[i - 1]) ? y[to] - y[from] : null;
  }
  if (!byDate) return null;
  const days = forwardDays(categories);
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

/**
 * OLS trend statistics: R² and the two-tailed p-value of the slope
 * (Student's t via the regularized incomplete beta function). Good charts
 * always state fit and significance next to a trend line.
 */
export function trendStats(pts: { x: number; y: number }[]): { r2: number; p: number | null } | null {
  const n = pts.length;
  if (n < 2) return null;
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
 * plus the fit's R² and the degree actually used — clamped to points − 2, so at
 * least one residual degree of freedom remains and the fit never interpolates
 * noise (a degree n−1 fit through n points has a meaningless R² of 1).
 */
export function polyTrend(
  pts: { x: number; y: number }[],
  degree: number,
): { at: (x: number) => number; r2: number; degree: number } | null {
  const n = pts.length;
  if (n < 2) return null;
  // A polynomial needs distinct x values, not just points: ten points on three x values
  // are a singular system. The point count and the distinct-x count both cap the degree.
  const distinctX = new Set(pts.map((p) => p.x)).size;
  const d = Math.max(1, Math.min(Math.floor(degree), n - 2, distinctX - 2));
  const mx = pts.reduce((s, p) => s + p.x, 0) / n;
  const my = pts.reduce((s, p) => s + p.y, 0) / n;
  // Unit-scale the centered abscissa. Centering fixes LARGE-x conditioning, but
  // the power sums S[k] scale as span^k, so a SMALL x-span drives S[2d] below the
  // solver's 1e-12 pivot floor and the whole trendline silently vanished. In u the
  // sums are O(1) regardless of span; `at` divides by the same sx, so the fit is
  // identical, only better conditioned.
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
  const r2 = ssTot > 0 ? Math.max(0, 1 - ssRes / ssTot) : 1;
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
 * Human p-value: "< 0.001", "< 0.01", "< 0.05", or "= 0.31" — in the chart's
 * own number system.
 *
 * It took no locale and used `toFixed`, and its three thresholds were literals,
 * so a scatter chart with `numberFormat.locale: "de-DE"` printed `2,0` on its
 * axes beside `p = 0.12` in its trend caption: the "two number systems in one
 * chart" that `formatPercent` above exists to prevent, and that the percent
 * sweep in `test/format-edge.test.ts` could not see because this caption has no
 * "%" in it. Every digit now goes through the same cached Intl formatter, so the
 * thresholds follow the locale too. The caller passes `numberFormat.locale`; with
 * none it prints exactly what it always did.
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
  // (An earlier `front·(f-1)/a` mixed in a different formulation's offset and made
  // every p-value wrong — e.g. p=0.014 where the true value is 0.205.)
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
 * Count `values` into `k` equal bins tiling [lo, hi]. The caller supplies k
 * rather than a rule, because the only k worth using here is one derived from
 * the axis's own tick grid — see layoutScatter's marginals, where k is a
 * multiple of the tick-interval count so every tick is a bin edge. A rule
 * keyed off the sample size alone (Sturges, Freedman-Diaconis) produces edges
 * that land between the ticks, which is exactly what a marginal histogram
 * must not do: it is read against the axis beside it.
 *
 * A value on an interior edge counts to the upper bin; hi counts to the last.
 * Values outside [lo, hi] are ignored — the caller's domain is the axis, and
 * the axis already covers the data.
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
