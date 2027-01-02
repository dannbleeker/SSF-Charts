#!/usr/bin/env node
/**
 * Batch automation (the .ppttc idea, open): render chart configs from a JSON
 * file to SVGs without PowerPoint.
 *
 *   npm run build:lib
 *   node scripts/render-batch.mjs examples/charts.json out/
 *
 * The JSON file holds one ChartConfig or an array of them (see skill/reference.md for
 * the schema, `../reference.md` in the skill package; `sampleConfig` in the library produces valid examples).
 *
 * build-skill.mjs copies this file into the skill package as
 * scripts/render-svg.mjs, so every user-facing mention of the script name is
 * taken from argv — a usage line naming render-batch.mjs pointed the skill's
 * user at a file that does not exist in the zip.
 */
import { readFileSync, writeFileSync, mkdirSync } from "node:fs";
import { basename, join, resolve } from "node:path";
import {
  buildChart,
  buildAgendaScene,
  AGENDA_MAX_CHAPTERS,
  sceneToSvg,
  DEFAULT_SIZE,
  NodeBudgetExceeded,
  withNodeBudget,
  PREBUILD_ESTIMATE,
  drawsNothing,
  noMarksReason,
  rowsMissing,
  valuesPastCategories,
  dataFault,
  partsCut,
  scaleUnused,
  tilemapGrid,
  tilemapUnmatched,
  CHART_KINDS,
  tooDeep,
  tooLong,
  tooManyParts,
  cellReader,
  finiteNumber,
  isNoText,
  VALUE_ROWS,
} from "../dist-lib/ssf-charts.js";

const [, self] = process.argv;
// Same file after resolving; case-insensitive on Windows, whose file names are.
const sameFile = (a, b) =>
  process.platform === "win32" ? resolve(a).toLowerCase() === resolve(b).toLowerCase() : resolve(a) === resolve(b);
const usage = `usage: node scripts/${basename(self ?? "render-batch.mjs")} <charts.json> [outDir]`;
// One way to read the command line, as the repository's other scripts do (the shipped copy cannot import their helper):
// `--help` anywhere prints the usage and exits 0; an unknown flag, a missing or an extra file prints the problem and the usage and exits 2.
const files = [];
let flagsDone = false;
for (const arg of process.argv.slice(2)) {
  if (!flagsDone && arg === "--") flagsDone = true;
  else if (!flagsDone && (arg === "--help" || arg === "-h")) {
    console.log(
      `${usage}\n\n  charts.json  one ChartConfig, or an array of them\n  outDir       where the .svg previews go (created if missing; default out)`,
    );
    process.exit(0);
  } else if (!flagsDone && arg.startsWith("-")) {
    console.error(`unknown argument: ${plain(arg)} (a file name that starts with a dash goes after \`--\`)\n${usage}`);
    process.exit(2);
  } else files.push(arg);
}
if (files.length > 2) {
  console.error(`unexpected argument: ${plain(files[2])}\n${usage}`);
  process.exit(2);
}
if (!files.length) {
  console.error(`a file is needed\n${usage}`);
  process.exit(2);
}
const [input, outDir = "out"] = files;
const nameProblem = windowsNameProblem(outDir, "folder");
if (nameProblem) {
  console.error(nameProblem);
  process.exit(1);
}
if (sameFile(input, outDir)) {
  console.error(
    `the output folder is the input file (${plain(input)}) — give a folder: node scripts/${basename(self ?? "render-batch.mjs")} charts.json out`,
  );
  process.exit(1);
}

let raw;
try {
  raw = JSON.parse(configText(readFileSync(input)));
} catch (err) {
  console.error(`couldn't read/parse ${plain(input)}: ${plain(err?.message ?? err)}`);
  process.exit(1);
}
// The same guards as render-pptx.mjs, worded alike (this file ships alone as render-svg.mjs, so they are not shared):
// a wrapper like {"charts":[…]} or a primitive is the common LLM mistake, and an empty array wrote no preview and exited 0.
if (raw == null || typeof raw !== "object") {
  console.error(
    "expected a ChartConfig object or an array of them (got " + (raw === null ? "null" : "a " + typeof raw) + ")",
  );
  process.exit(1);
}
if (!Array.isArray(raw) && !("kind" in raw) && !("data" in raw) && !("chapters" in raw)) {
  const wrapped = Object.keys(raw).find((k) => Array.isArray(raw[k]));
  console.error(
    wrapped
      ? `expected a ChartConfig or an array — did you mean the "${plain(short(wrapped))}" array inside this object?`
      : "expected a ChartConfig (with a kind/data) or an array of them",
  );
  process.exit(1);
}
const configs = Array.isArray(raw) ? raw : [raw];
if (configs.length === 0) {
  console.error("no chart configs in that file — nothing to render");
  process.exit(1);
}
try {
  mkdirSync(outDir, { recursive: true });
} catch (err) {
  // An `outDir` that is an existing FILE (EEXIST), or sits under one (ENOTDIR),
  // ended the process in Node's raw stack dump; `render-pptx.mjs` words its own
  // write failure and this is the same step.
  console.error(`Could not create ${plain(outDir)}: ${plain(err?.message ?? err)} — give a folder path, not a file`);
  process.exit(1);
}

/** An agenda is a slide of text, not a chart — see `backgroundFor`. */
const isAgenda = (cfg) => !!cfg && cfg.kind === "agenda";

// BEGIN shared with the other render script: one block, word for word the same in scripts/render-batch.mjs (shipped as
// render-svg.mjs) and skill/scripts/render-pptx.mjs, because render-svg.mjs travels alone. test/skill-scripts-shared-block.test.ts holds them to it.

/** A name out of the caller's file, for a message: its first `max` characters, and a mark that there were more. */
function short(text, max = 40) {
  // By character, so an emoji at the cut is not halved.
  const chars = Array.from(text.slice(0, 2 * max + 2));
  return chars.length > max ? `${chars.slice(0, max).join("")}…` : text;
}

/**
 * Text out of the input, made safe to print on a terminal: JSON.stringify escapes U+0000 to U+001F only, so the rest of the C0/C1
 * controls (U+009B is an 8-bit CSI), the line and paragraph separators, the direction marks and other characters nobody sees are written out as \uXXXX.
 */
function plain(text) {
  return String(text).replace(
    // The controls are the point of the pattern.
    // eslint-disable-next-line no-control-regex
    /[\u0000-\u001f\u007f-\u009f\u2028\u2029\u2800\p{Cs}]|(?!\u200c|\u200d|\ufe0e|\ufe0f)[\p{DI}\p{Cf}]/gu,
    (c) => c.replace(/[^]/g, (u) => "\\u" + u.charCodeAt(0).toString(16).padStart(4, "0")),
  );
}
/**
 * A config file as text, without its byte-order mark: UTF-8, or what Windows PowerShell 5.1 writes, UTF-16 for `>` and
 * the Windows code page for `Set-Content` (read as UTF-8, every æ, ø and é in it became a replacement character).
 */
function configText(bytes) {
  const mark = bytes[0] * 256 + bytes[1];
  const wide = mark === 0xfffe ? "utf-16le" : mark === 0xfeff ? "utf-16be" : null;
  try {
    return new TextDecoder(wide ?? "utf-8", { fatal: true }).decode(bytes);
  } catch {
    return new TextDecoder(wide ?? "windows-1252").decode(bytes);
  }
}

/** A value from the input, quoted as JSON and cut to `max` characters, for a note. */
function quoted(value, max = Infinity) {
  let text;
  try {
    text = JSON.stringify(value);
  } catch {
    return "(a value nested too deep to print)";
  }
  if (!(text?.length > max)) return plain(text);
  // Not cut in the middle of an emoji.
  return `${plain(text.slice(0, max).replace(/[\uD800-\uDBFF]$/, ""))}…`;
}

/**
 * Why Windows cannot make a file (`what` "file") or folder ("folder") of this path, in a sentence that names it, or null. A name
 * with a colon is not refused there: it writes an empty file and puts the data in a hidden stream behind it, and the other
 * forbidden characters come back as a false "the folder does not exist". `platform` is passed in so a test can ask on any system.
 */
function windowsNameProblem(path, what, platform = process.platform) {
  if (platform !== "win32") return null;
  const parts = path
    .replace(/^\\\\[?.]\\/, "")
    .replace(/^[a-zA-Z]:/, "")
    .split(/[\\/]/)
    .filter((part) => part !== "" && part !== "." && part !== "..");
  for (const part of parts) {
    const bad = [...part].find((c) => c.charCodeAt(0) < 32 || '<>:"|?*'.includes(c));
    const reserved = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])$/i.test(part.split(".")[0].trimEnd());
    if (bad === undefined && !reserved) continue;
    const why = reserved
      ? `"${plain(part.split(".")[0])}" is a reserved device name`
      : `"${plain(bad)}" is not allowed in a name`;
    return `Windows cannot make the ${what} "${plain(path)}": in "${plain(part)}", ${why} — ${reserved ? "name it something else" : 'leave out < > : " | ? * and control characters'}`;
  }
  return null;
}

/** Words people write for a kind this engine spells otherwise: the kind, and the option that makes it the right chart. */
const KIND_ALIASES = new Map([
  ["bar", ["clustered"]],
  ["column", ["clustered"]],
  ["columns", ["clustered"]],
  ["donut", ["doughnut"]],
  ["stacked bar", ["stacked", '"horizontal": true']],
  ["stacked column", ["stacked"]],
  ["stacked area", ["area"]],
  ["marimekko", ["mekko"]],
  ["pareto", ["clustered", '"pareto": true']],
  ["histogram", ["clustered"]],
  ["spider", ["radar"]],
  ["candle", ["candlestick"]],
  ["ohlc", ["candlestick"]],
  ["box", ["boxplot"]],
  ["bridge", ["waterfall"]],
  ["timeline", ["gantt"]],
  ["xy", ["scatter"]],
]);

/** The edit distance between two short words. */
function editDistance(a, b) {
  let row = Array.from({ length: b.length + 1 }, (_, j) => j);
  for (let i = 1; i <= a.length; i++) {
    const next = [i];
    for (let j = 1; j <= b.length; j++)
      next[j] = Math.min(row[j] + 1, next[j - 1] + 1, row[j - 1] + (a[i - 1] === b[j - 1] ? 0 : 1));
    row = next;
  }
  return row[b.length];
}

/**
 * The kind (and option, if one is needed) a written word stands for, as the hint's text, or null. "bar chart", "Scatter
 * plot", "stacked-bars" and "pies" are read as "bar", "scatter", "stacked bar" and "pie": a trailing chart, plot or graph
 * and a plural s are dropped.
 */
function kindHint(known, kind) {
  const word = kind
    .trim()
    .toLowerCase()
    .replace(/[-_\s]+/g, " ");
  const bare = word.replace(/ ?(?:chart|plot|graph)s?$/, "");
  const singular = bare.replace(/s$/, "");
  for (const w of [word, bare, singular]) {
    const hit = known.includes(w) ? [w] : KIND_ALIASES.get(w);
    if (hit) return `"${hit[0]}"${hit[1] ? ` with ${hit[1]}` : ""}`;
  }
  if (singular.length > 40) return null;
  const near = known
    .map((k) => [k, editDistance(k, singular)])
    .sort((x, y) => x[1] - y[1])
    .find(([, d]) => d <= 2)?.[0];
  return near ? `"${near}"` : null;
}

/**
 * Why a config's `kind` cannot be drawn as itself, or null when it can. The engine draws a kind it does not know as a
 * stacked column chart, silently, so a typo ("Waterfall", "donut") became a different chart with nothing said. This
 * refuses it, as the pane refuses it ('"x" is not a chart type SSF Charts knows'), naming the nearest kind.
 */
function kindProblem(cfg) {
  // The add-in opens no chart nested deeper or longer, so none is written.
  if (tooManyParts(cfg)) return "made of more parts than any chart is (over 500,000 lists, objects and fields)";
  if (tooDeep(cfg)) return "nested deeper than any chart is";
  if (tooLong(cfg)) return "longer than any chart is (over 32 million characters)";
  if (cfg === null || typeof cfg !== "object" || Array.isArray(cfg))
    return `${quoted(cfg, 40)} is not a chart — each entry is an object such as {"kind": "stacked", "data": {...}}`;
  const known = [...CHART_KINDS.map((k) => k.kind), "agenda"];
  const list = `known kinds: ${known.join(", ")}`;
  const kind = cfg?.kind;
  if (kind === undefined) return `no "kind" — set one of the ${list}`;
  if (typeof kind !== "string") return `"kind" must be text, not ${quoted(kind, 40)} — ${list}`;
  if (known.includes(kind)) return null;
  const hint = kindHint(known, kind);
  return `"${plain(short(kind))}" is not a chart kind${hint ? ` — did you mean ${hint}?` : ""} (${list})`;
}

/** The rows a gantt's bars and milestones take their dates from. */
const GANTT_NEEDS = /^(?:start|end|milestone)$/i;

/**
 * What the engine can read of a chart's value cells, counted as it reads them: a cell is blank when it is `null` (on
 * purpose, and not counted) or when it is no number ("35%", "1,234", "€5", an object).
 */
function valueCells(cfg) {
  const data = cfg?.data;
  const categories = data.categories.slice(0, 4096);
  const locale = typeof cfg.numberFormat?.locale === "string" ? cfg.numberFormat.locale : undefined;
  const series = data.series.slice(0, 256);
  const seen = {
    read: 0,
    blank: 0,
    first: null,
    dates: false,
    series: series.length,
    names: [],
    need: { read: 0, blank: 0, first: null },
    rows: { blank: 0, first: null },
  };
  const quote = (v) => quoted(v, 40);
  // `say` is asked only for the first blank: written for every cell it repeated a long label a million times over.
  const add = (target, ok, say) => {
    if (ok) target.read++;
    else {
      target.blank++;
      target.first ??= say();
    }
  };
  series.forEach((s, si) => {
    const where = `series ${si + 1}`;
    const name = typeof s.name === "string" ? s.name.trim() : "";
    seen.names.push(name);
    const named = (c) => (typeof c === "object" && c !== null ? quote(c) : quote(String(c ?? "")));
    const place = (c) => `${where} (${quote(name)}), category ${c + 1} (${named(categories[c])})`;
    const needed = cfg.kind === "gantt" && GANTT_NEEDS.test(name);
    const read = cellReader(cfg.kind, name, locale);
    for (let c = 0; c < categories.length; c++) {
      const v = s.values[c];
      if (v == null) continue;
      const { value, date } = read(v);
      const ok = value !== null;
      if (date && !ok) seen.dates = true;
      const say = () => `${quote(v)}, ${place(c)}`;
      add(seen, ok, say);
      if (needed) add(seen.need, ok, say);
    }
  });
  countValueRows(data, categories.length, seen.rows);
  return seen;
}

/** The cells of `hundredPercent` and `xExtent` the engine reads as blank, which takes numbers alone; a row that is no list is one. */
function countValueRows(data, n, rows) {
  for (const key of VALUE_ROWS) {
    const row = data[key];
    if (row === undefined || row === null) continue;
    const blank = (v, at) => {
      rows.blank++;
      rows.first ??= `${quoted(v, 40)}, "${key}"${at}`;
    };
    if (!Array.isArray(row)) blank(row, " (not a list)");
    else
      row.slice(0, n).forEach((v, c) => {
        if (v != null && finiteNumber(v) === undefined) blank(v, `, category ${c + 1}`);
      });
  }
}

/** What is wrong with a chart's lists, for a chart the pane could not open either. */
function faultText(data, fault) {
  const is = (v) => (v == null ? "is missing" : `is ${quoted(v, 40)}, not a list`);
  if (fault.part === "categories")
    return `"categories" ${is(data.categories)} — write it as a list of strings such as ["Q1", "Q2"]`;
  if (fault.part === "series")
    return `"series" ${is(data.series)} — "series" must be a list, [{"name": "Sales", "values": [1, 2]}]`;
  const s = data.series[fault.at];
  const where = `series ${fault.at + 1}`;
  if (!s || typeof s !== "object" || Array.isArray(s))
    return `${quoted(s, 40)} (a series must be an object with name and values), ${where}`;
  const name = typeof s.name === "string" ? s.name.trim() : "";
  return `${s.values === undefined ? 'no "values"' : quoted(s.values, 40)} (values must be a list), ${where} (${quoted(name, 40)})`;
}

/**
 * What to say about a chart's value cells: `note` when some were read as blank, `fatal` when the chart was given values and
 * none could be read (or, for a gantt, none of the rows it draws from), so it would be a framed empty chart.
 */
function valueProblem(cfg) {
  const data = cfg?.data;
  // With no `data` object the engine refuses in its own words.
  if (!data || typeof data !== "object" || Array.isArray(data)) return {};
  const fault = dataFault(data);
  if (fault) return { fatal: faultText(data, fault) };
  const seen = valueCells(cfg);
  const HOW = `${seen.dates ? 'dates go in as ISO dates ("2026-01-15"; "1/5/2026" can be read two ways), ' : ""}numbers go in as numbers (35, not "35%"; 1234, not "1,234"), and null is the deliberate blank`;
  const cells = (n) => `${n} value cell${n === 1 ? "" : "s"}`;
  if (cfg.kind === "gantt" && seen.series > 0) {
    const { need } = seen;
    if (noMarksReason(cfg) === "needs-task-rows")
      return {
        fatal: `a gantt needs series named Start and End (or Milestone), and its series are: ${
          seen.names
            .filter(Boolean)
            .slice(0, 5)
            .map((n) => quoted(short(n, 30)))
            .join(", ") || "no series with a name"
        } — see reference.md for the row names`,
      };
    if (need.read === 0 && need.blank > 0)
      return {
        fatal: `none of the dates in the Start, End and Milestone rows could be read (the first is ${need.first}) — write ISO dates ("2026-01-15") or day numbers`,
      };
  }
  if (seen.blank > 0 && seen.read === 0)
    return {
      fatal: `none of the chart's values could be read: ${cells(seen.blank)} read as blank (the first is ${seen.first}); ${HOW}`,
    };
  const blank = seen.blank + seen.rows.blank;
  if (blank > 0)
    return { note: `${cells(blank)} read as blank (the first is ${seen.first ?? seen.rows.first}); ${HOW}` };
  return {};
}

/** Why an agenda's chapters cannot be written, or null: a list of at least one, each text or a number (an object would print "[object Object]"). */
function chapterProblem(chapters) {
  if (chapters === undefined)
    return `the agenda has no "chapters" — add a list such as "chapters": ["Findings", "Next steps"] (check how the key is spelled)`;
  if (!Array.isArray(chapters))
    return `"chapters" is ${quoted(chapters, 40)}, not a list — write it as a list of strings such as ["Findings", "Next steps"]`;
  if (!chapters.length)
    return `the agenda has no chapters: "chapters" is an empty list — write at least one, such as ["Findings"]`;
  for (let i = 0; i < Math.min(chapters.length, AGENDA_MAX_CHAPTERS); i++) {
    const c = chapters[i];
    if (typeof c === "string" || typeof c === "number") continue;
    return `chapter ${i + 1} is ${quoted(c, 40)}, not text — a chapter is a string such as "Findings"`;
  }
  return null;
}
/** Why an agenda's highlight would draw nothing, or null: absent or null is the plain overview, else a whole number from -1 (the same) to the last chapter drawn (0 is the first). */
function highlightProblem(highlight, chapters) {
  if (highlight === undefined || highlight === null) return null;
  const last = Math.min(Array.isArray(chapters) ? chapters.length : 0, AGENDA_MAX_CHAPTERS) - 1;
  if (Number.isInteger(highlight) && highlight >= -1 && highlight <= last) return null;
  return `highlight ${quoted(highlight, 40)} would highlight nothing — use a whole number from -1 (no chapter highlighted) to ${last} (0 is the first chapter)`;
}
/** Which of a chart's text fields are an object or a list, so no text: the engine draws them blank. A note naming them, or null. */
function textProblem(cfg) {
  const bad = (v) => v !== null && typeof v === "object";
  const found = [];
  let several = false;
  if (bad(cfg?.title)) found.push("the title");
  if (bad(cfg?.footnote)) found.push("the footnote");
  if (bad(cfg?.valueAxisTitle)) found.push("the value axis title");
  const count = (list, word) => {
    const n = Array.isArray(list) ? list.filter(bad).length : 0;
    if (n) found.push(`${n} ${word}${n === 1 ? "" : "s"}`);
    if (n > 1) several = true;
  };
  count(cfg?.data?.categories, "category name");
  count(Array.isArray(cfg?.data?.series) ? cfg.data.series.map((x) => x?.name) : [], "series name");
  return found.length
    ? `${found.join(", ")} could not be read as text (an object or a list, such as {"text":"Revenue"}) and ${several || found.length > 1 ? "are" : "is"} drawn blank — write a string`
    : null;
}
/** Why a chart draws no mark, by the engine's own reason. */
const NO_MARKS = {
  "needs-xy-rows": "a scatter or bubble chart needs rows named X and Y",
  "needs-price-rows": "a candlestick chart needs rows named Open, High, Low and Close",
  "needs-task-rows": "a gantt needs series named Start and End, or Milestone",
  "needs-tile-codes":
    'too few of the categories are codes of one map; check them, or set "map" to "us", "eu", "europe" or "world"',
};
/** A row that this kind of chart reads by its name and that is not there: a note, or null. */
function rowProblem(cfg) {
  const missing = noMarksReason(cfg) ? [] : rowsMissing(cfg);
  return missing.length
    ? `no series is named ${missing.join(" or ")}, so what a ${cfg.kind} chart draws from ${missing.length > 1 ? "them" : "it"} is missing`
    : null;
}
/** A series with more values than there are categories to draw them over: a note naming the first, or null. */
function lengthProblem(cfg) {
  const long = valuesPastCategories(cfg.data);
  const of = Array.isArray(cfg.data?.categories) ? cfg.data.categories.length : 0;
  return long.length
    ? `${quoted(short(String(long[0].name), 30))} has ${long[0].given} value${long[0].given === 1 ? "" : "s"} for ${of} categor${of === 1 ? "y" : "ies"}${long.length > 1 ? `, and ${long.length - 1} more series as well` : ""} — the values past the last category are not drawn`
    : null;
}
/** The lists longer than a chart draws: a note naming each and how many of it are left out, or null. */
function cutProblem(cfg) {
  const cut = partsCut(cfg).map((p) => `the first ${p.drawn} of ${p.given} entries of "${p.part}"`);
  return cut.length ? `only ${cut.join(", ")} are drawn — a chart holds no more` : null;
}
/** A set end of the value axis that the chart is drawn without: a note, or null. */
function scaleProblem(cfg) {
  return scaleUnused(cfg)
    ? `"scale" is not used: the chart's values cannot be drawn on ${quoted(cfg.scale, 60)} — set ends that leave room for them, or leave it out`
    : null;
}
/** A tile map's categories that name no tile are left out without a mark: a note naming the first few and how many, or null. */
function tilemapProblem(cfg) {
  let names;
  try {
    names = tilemapUnmatched(cfg);
  } catch {
    return null;
  }
  if (!names.length) return null;
  const shown = names.slice(0, 3).map((n) => quoted(short(n, 24)));
  const more = names.length - shown.length;
  const named = {
    us: "US postal code",
    eu: "ISO country code",
    europe: "ISO country code (UK and EL work)",
    world: "region (NA, LATAM, EU, MEA, SSA, CIS, SA, EA, SEA, OCE)",
  };
  const by = named[tilemapGrid(cfg)];
  return `${names.length} categor${names.length === 1 ? "y matches" : "ies match"} no tile of the map and ${names.length === 1 ? "is" : "are"} not drawn: ${shown.join(", ")}${more > 0 ? `, and ${more} more` : ""} — tiles are named by ${by}`;
}

/** A chart or agenda larger than the slide, at the size that fits it, each side it states by the same share: centred, it would hang over both edges. */
function fitToSlide(cfg, index) {
  const size = (v) => Math.max(0, finiteNumber(v) ?? 0);
  const [w, h] = [size(cfg?.width), size(cfg?.height)];
  // A wide slide's points, 13.333 x 7.5 inches: the deck's, and the size a preview is read at.
  const [slideW, slideH] = [960, 540];
  const by = Math.min(1, slideW / w, slideH / h);
  if (by === 1) return cfg;
  // At least 1: the engine takes a side of 0 for one that is not set.
  const side = (v) => Math.max(1, Math.round(v * by));
  const at = { ...(w ? { width: side(w) } : {}), ...(h ? { height: side(h) } : {}) };
  const unset = isAgenda(cfg) ? { width: slideW, height: slideH } : DEFAULT_SIZE;
  console.error(
    `chart ${index + 1}: note: larger than the slide, which is ${slideW} x ${slideH} pt, so it is drawn at ${at.width ?? unset.width} x ${at.height ?? unset.height}`,
  );
  return { ...cfg, ...at };
}

// END shared with the other render script

/**
 * The canvas a preview is drawn on: the chart's OWN `style.background`, as the
 * pane's preview (`canvasColor`) and the .pptx slide (`render-pptx.mjs`) both
 * paint it, and white when the chart names none.
 *
 * A hard-coded white put a dark-styled chart's near-white ink on a white rect
 * (about 1.1:1) — a blank-looking preview of a deck slide that was fine — and,
 * the other way round, hid that a config naming ONLY a dark `style.background`
 * keeps its default #0b0b0b ink and is unreadable on the slide it paints. This
 * is the QA output `SKILL.md` tells an agent to inspect and to fix the config
 * from, so it has to show what the deck shows. `sceneToSvg` falls back to white
 * itself for a paint it cannot read.
 *
 * An agenda reads the same `style` (text, mutedText, gridline, background, palette) and is painted on its background.
 */
const backgroundFor = (cfg) => cfg?.style?.background ?? "#ffffff";

/**
 * The most ONE preview may draw: 50,000 shapes, about 6 MB of SVG. render-pptx.mjs refuses a chart at once past its own
 * line (131,072, the most the add-in draws); a preview is built in seconds and written whole, so this line
 * is about the file. Unbounded, a 4,096 x 256 stacked chart (a million shapes) took 10 s and wrote 131 MB.
 */
const MAX_PREVIEW_SHAPES = 50_000;

/** The sentence for a chart past `MAX_PREVIEW_SHAPES`, worded as render-pptx.mjs's own (the file ships alone, so it is not shared). */
const previewRefusal = (index, asked) => {
  const n = (v) => v.toLocaleString("en-US");
  const which =
    asked > 1 ? ` (chart ${n(index + 1)} of ${n(asked)}; the other charts in the file are not the problem)` : "";
  return (
    `this one chart is too big for an SVG preview${which}: it would take more than ${n(MAX_PREVIEW_SHAPES)} shapes and a file of tens of megabytes. ` +
    "Use fewer categories or fewer series"
  );
};

/** `buildChart`, refusing a chart past the line without building it where the config alone says so, as render-pptx.mjs does. */
function boundedChart(cfg, index) {
  const config = { ...DEFAULT_SIZE, ...cfg };
  const tooBig = () => new Error(previewRefusal(index, configs.length));
  if (PREBUILD_ESTIMATE(config) > MAX_PREVIEW_SHAPES) throw tooBig();
  let scene;
  try {
    scene = withNodeBudget(MAX_PREVIEW_SHAPES, () => buildChart(config));
  } catch (err) {
    throw err instanceof NodeBudgetExceeded ? tooBig() : err;
  }
  if (scene.nodes.length > MAX_PREVIEW_SHAPES) throw tooBig();
  return scene;
}

// An agenda holds at most AGENDA_MAX_CHAPTERS chapters; the engine drops the rest without a word, so say it here, once per
// list length. A slide whose highlight is one of the dropped chapters would show the list with nothing highlighted: refuse it.
const agendaNoted = new Set();
function agendaScene(cfg) {
  const wrong = chapterProblem(cfg.chapters);
  if (wrong) throw new Error(wrong);
  const chapters = Array.isArray(cfg.chapters) ? cfg.chapters : [];
  // Text that spells a number is that number, as in every setting of a chart.
  const highlight = finiteNumber(cfg.highlight) ?? cfg.highlight;
  const over = chapters.length - AGENDA_MAX_CHAPTERS;
  if (over > 0) {
    if (!agendaNoted.has(chapters.length)) {
      agendaNoted.add(chapters.length);
      console.error(
        `note: an agenda holds at most ${AGENDA_MAX_CHAPTERS} chapters; ${over === 1 ? "the last chapter" : `the last ${over}`} of ${chapters.length} ${over === 1 ? "is" : "are"} left out`,
      );
    }
    if (Number.isInteger(highlight) && highlight >= AGENDA_MAX_CHAPTERS)
      throw new Error(
        `chapter ${highlight + 1} is past the ${AGENDA_MAX_CHAPTERS} an agenda holds, so this slide would highlight nothing — only the first ${AGENDA_MAX_CHAPTERS} chapters get a slide`,
      );
  }
  const lost = highlightProblem(highlight, chapters);
  if (lost) throw new Error(lost);
  return buildAgendaScene(chapters, {
    highlight,
    style: cfg.style,
    // An object, a list or `false` is no text: drawn blank, as a chart's title is (`textProblem` names it), not as "[object Object]".
    title: isNoText(cfg.title) ? "" : cfg.title,
    width: cfg.width,
    height: cfg.height,
  });
}

/** Build the scene for one config: an agenda slide, or a chart. Mirrors render-pptx.mjs's sceneFor. */
function sceneFor(cfg, index) {
  if (isAgenda(cfg)) {
    // { kind:"agenda", chapters:[…], highlight?, title? } — buildChart has no
    // such kind, so routing it there threw and took the whole batch with it.
    const text = textProblem(cfg);
    if (text) console.error(`chart ${index + 1}: note: ${text}`);
    return agendaScene(cfg);
  }
  const problem = kindProblem(cfg);
  if (problem) throw new Error(problem);
  const values = valueProblem(cfg);
  if (values.fatal) throw new Error(values.fatal);
  for (const said of [
    values.note,
    rowProblem(cfg),
    lengthProblem(cfg),
    cutProblem(cfg),
    scaleProblem(cfg),
    textProblem(cfg),
    tilemapProblem(cfg),
  ])
    if (said) console.error(`chart ${index + 1}: note: ${said}`);
  const scene = boundedChart(cfg, index);
  // Refused as render-pptx.mjs refuses it: a frame with no mark is not a preview of the chart.
  if (drawsNothing(scene, cfg))
    throw new Error(`nothing was drawn — ${NO_MARKS[noMarksReason(cfg)] ?? "the chart has no values to draw"}`);
  return scene;
}

/** The longest the title-derived part of a preview's file name gets. */
const SLUG_MAX = 60;

let failed = 0;
configs.forEach((stated, i) => {
  // Drawn at the size the deck draws it: a preview of a chart larger than a slide would not be of the chart built.
  const cfg = fitToSlide(stated, i);
  // Isolate each config, as the pptx renderer does: one bad chart in a batch
  // must not throw away the previews of all the others.
  try {
    const svg = sceneToSvg(sceneFor(cfg, i), { background: backgroundFor(cfg) });
    // `String(...)`, because a NUMERIC title is what someone writes for a year —
    // `svg.ts` and `chart-hostile-input.test.ts` both name it as ordinary rather
    // than exotic. This line called `.replace` on the raw field, and the chart
    // had ALREADY rendered by then: the throw is at the filename, so a perfectly
    // good preview was discarded and the CLI printed an engine message about
    // `.replace` not being a function. This file ships in the skill zip as
    // `render-svg.mjs`, the command SKILL.md tells an agent to run for previews,
    // so an agent titling a chart `2024` got its deck and no preview, with
    // nothing saying why.
    //
    // THE SLUG IS CUT TO `SLUG_MAX` CHARACTERS. A title can be a whole sentence or
    // more, and a name built from all of it ran past what the file system takes
    // (260 for the whole path on Windows, 255 per name elsewhere): the chart was
    // drawn, then the write failed with a bare ENOENT that said nothing of length.
    // Names stay unique because the one-based index in front is part of them.
    // An object, a list or `false` is no title (drawn blank, `textProblem` names it): the name falls back to the kind, not "[object Object]".
    const titled = isNoText(cfg?.title) ? undefined : cfg?.title;
    const slug = (text) =>
      // By character, so none is cut in half.
      Array.from(
        String(text ?? "")
          .replace(/[^\p{L}\p{M}\p{N}_-]+/gu, "-")
          .toLowerCase(),
      )
        .slice(0, SLUG_MAX)
        .join("")
        .replace(/-+$/, "");
    const name = slug(titled) || slug(cfg?.kind) || `chart-${i}`;
    const file = join(outDir, `${String(i + 1).padStart(2, "0")}-${name}.svg`);
    try {
      writeFileSync(file, svg);
    } catch (err) {
      // Name the file: a bare ENOENT or EISDIR does not say which of the batch it was,
      // and `outDir` may be deep enough that the whole path is what is too long.
      throw new Error(`could not write ${file}: ${err?.message ?? err}`, { cause: err });
    }
    console.log(plain(file));
  } catch (err) {
    failed++;
    const why = /^Maximum call stack/.test(err?.message) ? "nested deeper than any chart is" : (err?.message ?? err);
    console.error(`chart ${i + 1}: ${plain(why)}`);
  }
});
if (failed) process.exit(1);
