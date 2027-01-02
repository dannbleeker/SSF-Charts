#!/usr/bin/env node
/**
 * Render SSF Charts configs to a .pptx with NATIVE, editable shapes —
 * the same output philosophy as the live add-in, headless.
 *
 *   node scripts/render-pptx.mjs charts.json out.pptx
 *
 * charts.json holds one ChartConfig or an array (one chart per slide).
 * Requires: `npm install` in the skill's folder (its package.json lists pptxgenjs and jszip).
 */
import { readFileSync, statSync, writeFileSync } from "node:fs";
import { dirname, resolve } from "node:path";
import { fileURLToPath } from "node:url";
// Pure paint + node mapping (split out so it is unit-testable and measurable —
// this CLI runs as a subprocess and can't be). Shipped alongside by build-skill.
import {
  IN,
  MAX_CHART_SHAPES,
  MAX_IMAGE_NODES,
  chartRefusal,
  countXmlNodes,
  deckRefusal,
  hexOr,
  imageRefusal,
  makeAddNode,
  rasterWidth,
  xmlText,
} from "./pptx-paint.mjs";

// pptxgenjs is loaded here, dynamically, and not with a static `import`, for one
// reason: a skill folder nobody has run `npm install` in is the FIRST thing a new
// user hits, and a static import of a missing package dies before any line of
// this file runs — Node prints an ERR_MODULE_NOT_FOUND stack trace that names a
// path inside node_modules and never says what to do. The message below names the
// package and the one command that fixes it, as every other failure here does.
let pptxgen;
try {
  ({ default: pptxgen } = await import("pptxgenjs"));
} catch (err) {
  console.error(
    err?.code === "ERR_MODULE_NOT_FOUND"
      ? "pptxgenjs is not installed — run `npm install` in the skill folder (the one holding package.json), then retry"
      : `pptxgenjs failed to load: ${err?.message ?? err}`,
  );
  process.exit(1);
}

// Engine location: packaged skill layout first, then repo layout.
let engine;
const failures = [];
for (const candidate of ["../lib/ssf-charts.js", "../../dist-lib/ssf-charts.js"]) {
  const href = new URL(candidate, import.meta.url).href;
  try {
    engine = await import(href);
    break;
  } catch (err) {
    // THIS candidate being absent just means "not this layout" — keep looking.
    // Anything else is the engine itself failing, and swallowing it reported a
    // corrupt-but-present lib as missing, telling the user to rebuild a file
    // that is already there (and the packaged skill has no build:lib to run).
    // Node names the missing file by path, not by href — a missing import
    // *inside* the engine names a different one, and that is a real failure.
    const missingSelf =
      err?.code === "ERR_MODULE_NOT_FOUND" &&
      String(err?.message ?? "").includes(fileURLToPath(href));
    if (!missingSelf) failures.push(`${candidate}: ${err?.message ?? err}`);
  }
}
if (!engine) {
  console.error(
    failures.length
      ? `SSF Charts engine failed to load:\n  ${failures.join("\n  ")}`
      : "SSF Charts engine not found — run `npm run build:lib` first",
  );
  process.exit(1);
}
const {
  buildChart,
  buildAgendaScene,
  AGENDA_MAX_CHAPTERS,
  DEFAULT_SIZE,
  arrowheadBox,
  annularSectorPoints,
  symbolPreset,
  dashKind,
  segmentShape,
  sceneToSvg,
  injectGroupsAndTagsToBytes,
  loadZipWriter,
  NodeBudgetExceeded,
  withNodeBudget,
  PREBUILD_ESTIMATE,
  drawsNothing,
  estimateOfficeShapes,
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
  plainParts,
  // NOT checked for below, on purpose: it is a hint for the add-in and no drawing depends on it.
  sceneFingerprint,
} = engine;

// A stale packaged lib (the skill ships no build step) can be missing an export,
// which otherwise blows up mid-render on the first chart that needs it. Fail
// fast with an actionable message instead.
for (const [name, fn] of Object.entries({
  buildChart,
  buildAgendaScene,
  arrowheadBox,
  annularSectorPoints,
  dashKind,
  segmentShape,
  sceneToSvg,
  injectGroupsAndTagsToBytes,
  loadZipWriter,
  withNodeBudget,
  PREBUILD_ESTIMATE,
  drawsNothing,
  estimateOfficeShapes,
  noMarksReason,
  rowsMissing,
  valuesPastCategories,
  dataFault,
  partsCut,
  scaleUnused,
  tilemapGrid,
  tilemapUnmatched,
  tooDeep,
  tooLong,
  tooManyParts,
  cellReader,
  finiteNumber,
  isNoText,
  plainParts,
})) {
  if (typeof fn !== "function") {
    console.error(`SSF Charts engine is missing export "${name}" — rebuild the lib (npm run build:lib)`);
    process.exit(1);
  }
}

if (typeof AGENDA_MAX_CHAPTERS !== "number") {
  console.error('SSF Charts engine is missing export "AGENDA_MAX_CHAPTERS" — rebuild the lib (npm run build:lib)');
  process.exit(1);
}
if (!Array.isArray(CHART_KINDS)) {
  console.error('SSF Charts engine is missing export "CHART_KINDS" — rebuild the lib (npm run build:lib)');
  process.exit(1);
}

/**
 * Rasterise a scene to PNG bytes. Lazy-loaded so a `render:"shapes"`-only run
 * never pays the @resvg/resvg-js require cost (native binding, ~50ms cold).
 * Returns the PNG buffer at 2× the scene's point size so it stays crisp on a
 * widescreen slide without ballooning the file.
 */
let RESVG;
async function rasterScene(scene, background, index) {
  if (!RESVG) {
    try {
      ({ Resvg: RESVG } = await import("@resvg/resvg-js"));
    } catch (err) {
      throw new Error(
        `image render mode needs @resvg/resvg-js installed (npm install @resvg/resvg-js): ${err?.message ?? err}`,
        { cause: err },
      );
    }
  }
  // Past the rasteriser's node limit its own error ("SVG data parsing failed cause nodes limit reached") was the text on
  // the slide: refuse first, in the sentence a too-big native chart gets, before a million shapes are drawn into a string.
  const tooBig = () => new Error(imageRefusal(index, configs.length));
  if (scene.nodes.length > MAX_IMAGE_NODES) throw tooBig();
  const svg = sceneToSvg(scene, background ? { background } : undefined);
  if (countXmlNodes(svg) > MAX_IMAGE_NODES) throw tooBig();
  // 2× oversample: the scene is authored in points (72 dpi native), so a PNG at
  // point-size looks fuzzy on any zoomed slide. 2× = 144 dpi, matching what the
  // pane's PNG download uses via canvas.toDataURL.
  const png = new RESVG(svg, { fitTo: { mode: "width", value: rasterWidth(scene) } }).render().asPng();
  return png;
}

const USAGE = "usage: node scripts/render-pptx.mjs <charts.json> [out.pptx]";
// One way to read the command line, as the repository's other scripts do (the shipped skill cannot import their helper):
// `--help` anywhere prints the usage and exits 0; an unknown flag, a missing or an extra file prints the problem and the usage and exits 2.
const files = [];
let flagsDone = false;
for (const arg of process.argv.slice(2)) {
  if (!flagsDone && arg === "--") flagsDone = true;
  else if (!flagsDone && (arg === "--help" || arg === "-h")) {
    console.log(
      `${USAGE}\n\n` +
        "  charts.json  one ChartConfig, or an array of them (one slide each) — see reference.md\n" +
        "  out.pptx     where to write the deck; its folder must already exist (default ssf-charts.pptx)",
    );
    process.exit(0);
  } else if (!flagsDone && arg.startsWith("-")) {
    console.error(`unknown argument: ${plain(arg)} (a file name that starts with a dash goes after \`--\`)\n${USAGE}`);
    process.exit(2);
  } else files.push(arg);
}
if (files.length > 2) {
  console.error(`unexpected argument: ${plain(files[2])}\n${USAGE}`);
  process.exit(2);
}
if (!files.length) {
  console.error(`a file is needed\n${USAGE}`);
  process.exit(2);
}
const [input, output = "ssf-charts.pptx"] = files;
// An output that is the input overwrote the config. Resolved paths, compared case-insensitively on Windows, whose file names are.
const samePath = (a, b) =>
  process.platform === "win32" ? resolve(a).toLowerCase() === resolve(b).toLowerCase() : resolve(a) === resolve(b);
const nameProblem = windowsNameProblem(output, "file");
if (nameProblem) {
  console.error(nameProblem);
  process.exit(1);
}
if (samePath(input, output)) {
  console.error(`the output is the input file (${plain(input)}), which would overwrite the config — name another file: node scripts/render-pptx.mjs charts.json deck.pptx`);
  process.exit(1);
}
// Two config files by mistake, or a glob: the second was overwritten with a deck.
if (!/\.pptx$/i.test(output) && statSync(output, { throwIfNoEntry: false })?.isFile()) {
  console.error(`the output (${plain(output)}) is a file that exists and is no .pptx, which would be overwritten — name another file: node scripts/render-pptx.mjs charts.json deck.pptx`);
  process.exit(1);
}

let raw;
try {
  raw = JSON.parse(configText(readFileSync(input)));
} catch (err) {
  console.error(`couldn't read/parse ${plain(input)}: ${plain(err?.message ?? err)}`);
  process.exit(1);
}
// Accept one config or an array of them. A wrapper object like {"charts":[…]} or
// a primitive is the common LLM mistake — name it rather than render one blank slide.
if (raw == null || typeof raw !== "object") {
  // `null` is spelled out: `typeof null` is "object", so it read "(got a object)".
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
// An empty array passes the shape guard above and then writes a deck PowerPoint
// REFUSES to open: with no slides, pptxgenjs emits a package whose
// [Content_Types].xml has no Override for the slide master, so the part falls
// back to the `xml` Default and the whole file is invalid — the repo's own
// `validate-ooxml` says "the document cannot be opened". The CLI printed
// "0 slide(s), native shapes" and exited 0. An agent whose data query came back
// empty handed the user an unopenable file having been told it worked, which is
// the same shape as Explode reporting a lost chart as a success.
if (configs.length === 0) {
  console.error("no chart configs in that file — nothing to render (an empty array writes an unopenable .pptx)");
  process.exit(1);
}

const SLIDE = { w: 13.333, h: 7.5 };

// Held in an object so it can be let go of before the deck is read back (see below).
const deck = { pres: new pptxgen() };
deck.pres.defineLayout({ name: "WIDE", width: SLIDE.w, height: SLIDE.h });
deck.pres.layout = "WIDE";
// pptxgenjs stamps its own name as title, subject, author and company; a deck written here is ours.
Object.assign(deck.pres, { title: "SSF Charts", subject: "", author: "SSF Charts", company: "SSF Charts" });

// The engine helpers the node mapping needs, bound once into a pure addNode.
const addNode = makeAddNode({ dashKind, annularSectorPoints, symbolPreset, arrowheadBox, segmentShape });

/**
 * An agenda is a slide of text, not a chart: it has no `data`, takes a `style`,
 * and the add-in inserts it loose and untagged
 * (`insertAgendaSlides`). Every place below that treats a config as a chart asks
 * this first.
 */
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

/** Whether a chart is written as one picture; the option is read as the engine reads it. */
const isPicture = (cfg) => !isAgenda(cfg) && plainParts(cfg)?.render === "image";

/**
 * Build a chart's scene, refusing one that would draw more than `MAX_CHART_SHAPES` shapes without building it where
 * the config alone says so: the engine's estimate for the kind (`PREBUILD_ESTIMATE`, which never runs over what is drawn)
 * past the line, and a build that passes the line on the way is stopped there. A picture is one shape however many the
 * scene holds, so `render: "image"` is held to what the rasteriser reads (`MAX_IMAGE_NODES`). `index` is the chart's place in the file, for the sentence.
 */
function boundedChart(config, index) {
  const image = isPicture(config);
  const most = image ? MAX_IMAGE_NODES : MAX_CHART_SHAPES;
  const tooBig = () => new Error((image ? imageRefusal : chartRefusal)(index, configs.length));
  if (PREBUILD_ESTIMATE(config) > most) throw tooBig();
  let scene;
  try {
    scene = withNodeBudget(most, () => buildChart(config));
  } catch (err) {
    throw err instanceof NodeBudgetExceeded ? tooBig() : err;
  }
  // A layout the budget does not watch still ends here; and the add-in draws a polygon and a wedge as many shapes, and counts those.
  if ((image ? scene.nodes.length : estimateOfficeShapes(scene)) > most) throw tooBig();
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

/** Build the scene for one config: an agenda slide, or a chart. */
function sceneFor(cfg, index) {
  if (isAgenda(cfg)) {
    // { kind:"agenda", chapters:[…], highlight?, title? } → a chapter-list slide
    // (highlight the current chapter, or -1 for an overview). Full-slide size.
    const text = textProblem(cfg);
    if (text) console.error(`chart ${index + 1}: note: ${text}`);
    return agendaScene(cfg);
  }
  const problem = kindProblem(cfg);
  if (problem) throw new Error(problem);
  const values = valueProblem(cfg);
  if (values.fatal) throw new Error(values.fatal);
  for (const said of [values.note, rowProblem(cfg), lengthProblem(cfg), cutProblem(cfg), scaleProblem(cfg), textProblem(cfg), tilemapProblem(cfg)])
    if (said) console.error(`chart ${index + 1}: note: ${said}`);
  const scene = boundedChart({ ...DEFAULT_SIZE, ...cfg }, index);
  // A chart with no values (an all-zero pie, a funnel with no stages) draws no mark, only its title and frame: say so, as the pane
  // does ("Nothing was drawn"), rather than write a slide of chrome with no tag that reports success.
  if (drawsNothing(scene, cfg)) throw new Error(`nothing was drawn — ${NO_MARKS[noMarksReason(cfg)] ?? "the chart has no values to draw"}`);
  return scene;
}

/** Text for one line of a slide or an attribute: every line break a space (xmlText deletes VT and FF, which would glue the words), then made safe for XML. */
const oneLine = (s) => xmlText(String(s ?? "").replace(/\r\n|[\n\r\v\f\u0085\u2028\u2029]/g, " "));

const whyFailed = (err) =>
  /^Maximum call stack/.test(err?.message) ? "nested deeper than any chart is" : (err?.message ?? err);

/**
 * A visible error slide so a bad config in a batch surfaces instead of vanishing.
 *
 * Takes the slide rather than adding one. The failing config may have already
 * had a slide added for it before it threw — see the catch below — and adding
 * a second here put the deck one slide ahead of `dressing`, which is indexed
 * strictly by position. From that point on every chart's POWERCHART_CONFIG
 * landed on the NEXT chart's slide: the error slide carried the following
 * chart's config, and the last chart in the deck carried none at all. The file
 * opens cleanly and looks right, so nothing surfaces it until someone edits a
 * chart and overwrites it with a different one's data.
 */
function errorSlide(slide, i, err) {
  slide.background = { color: "FFFFFF" };
  // Through the same cleaning as every other text: a control character in the user's own words (a title the message quotes) is no XML.
  const text = oneLine(`Chart ${i + 1} failed: ${whyFailed(err)}`);
  slide.addText(text, {
    x: 0.4,
    y: 0.4,
    w: SLIDE.w - 0.8,
    // About 80 of these characters fill a line: the box grows with the message.
    h: Math.min(SLIDE.h - 0.8, 0.3 + 0.3 * Math.ceil(text.length / 80)),
    fontSize: 18,
    bold: true,
    color: "C0392B",
    fill: { color: "FBEAE8" },
    align: "left",
    valign: "middle",
  });
}

let failed = 0;
let imageSlides = 0;
// What the deck is allowed to hold (see `deckRefusal`: shapes, and a charge for every slide, `i` of them by now), and the refusal that ended the loop, if one did.
let shapesSoFar = 0;
let refusal = null;
// What to hang on each slide after pptxgenjs is done with it — see the
// injectGroupsAndTags call below. One entry per slide, in slide order.
const dressing = [];
for (let i = 0; i < configs.length; i++) {
  const cfg = fitToSlide(configs[i], i);
  // Isolate each config: one bad chart in a 50-slide batch must not throw away
  // the other 49 (the Office.js path isolates per item too). Stamp an error
  // slide and carry on, so partial output always survives.
  // Held outside the try so the catch can tell "threw before a slide existed"
  // from "threw with a slide already added", and reuse it rather than add a
  // second one.
  let slide = null;
  try {
    const scene = sceneFor(cfg, i);
    const agenda = isAgenda(cfg);
    // A picture is one shape however dense the chart; every other chart is the shapes it draws.
    const drawn = isPicture(cfg) ? 1 : scene.nodes.length;
    refusal = deckRefusal(configs.length, i, shapesSoFar, drawn);
    if (refusal) break;
    shapesSoFar += drawn;
    slide = deck.pres.addSlide();
    // The chart's own canvas colour, not a fixed white: a dark-styled config
    // paints its ink for `style.background`, so a white slide under it put white
    // labels on white. Default (no style.background) stays FFFFFF.
    // `hexOr`, not `hex`: an unrecognised paint must fall back to the caller's
    // WHITE, not to `hex`'s black. A typo like `background: "off-white"` — or
    // `"transparent"`, which SSF Charts documents as a paint elsewhere — turned
    // the slide black under the chart's own near-black ink, producing a deck of
    // invisible charts that opens cleanly and validates. The SVG renderer has
    // always fallen back to white here, so the two sinks disagreed. `hexOr` reads
    // a zero-alpha paint (`rgba(0,0,0,0)`, `#0000`, …) the same way.
    const bgHex = hexOr(cfg?.style?.background, "#ffffff");
    slide.background = { color: bgHex };
    // Centre the scene on the slide. Computed once, for both branches below and
    // for the origin tag: the frame origin the pane will anchor an edit to has to
    // be the number the shapes were actually placed from.
    const dx = (SLIDE.w - scene.width * IN) / 2;
    const dy = (SLIDE.h - scene.height * IN) / 2;
    // Never an agenda: it is a handful of text boxes, nowhere near the dense-shape
    // wall, and a picture named "PowerChart" is what the repair paths take for a
    // chart whether or not it carries a tag.
    const asPicture = isPicture(cfg);
    if (asPicture) {
      // Rasterise the whole scene into one picture object. Skips the per-node
      // shape flood — the escape hatch for dense charts (violin, area, sunburst)
      // whose native-shape counts trip the PowerPoint-web dense-shape wall.
      const png = await rasterScene(scene, `#${bgHex}`, i);
      const dataUri = `image/png;base64,${png.toString("base64")}`;
      // Named like every other chart object, which is not cosmetic. The repair
      // paths in `src/render/` find a chart by `name === "PowerChart"` —
      // `retagSlideChart`, `rescueGroupAndTag`, `slideHoldsOnlyChart` — so a
      // picture left with pptxgenjs's default `Image 0` carries its config tag
      // and is still unreachable by every one of them. The Office.js picture
      // path already names its shape this way and says why; the generated deck
      // did not, so the two renderers disagreed on the one string all of that
      // machinery keys on. Found by pointing `verify-deck` at the showcase.
      slide.addImage({
        data: dataUri,
        x: dx,
        y: dy,
        w: scene.width * IN,
        h: scene.height * IN,
        objectName: "PowerChart",
        // A picture is the one object pptxgenjs WILL carry alt text on, and an
        // image-mode chart is a single picture with no group to hang it from —
        // so this is the only route to a text alternative on those slides.
        //
        // Through xmlText, as every other text sink is (the group descr in
        // shapes mode goes through ooxml's xmlAttr). pptxgenjs escapes & < > " '
        // and nothing else, so a category holding U+000B (Shift+Enter in Word
        // and PowerPoint) went into descr raw and the slide part was not
        // well-formed XML: PowerPoint offered to repair the deck.
        // Line breaks first become spaces: xmlText DELETES VT and FF, which
        // glued "North\u000bregion" into "Northregion" (the same set pptx-paint's
        // LINE_BREAK names).
        altText: oneLine(scene.desc),
      });
      imageSlides++;
    } else {
      for (const node of scene.nodes) addNode(slide, node, dx, dy);
    }
    // An agenda is neither grouped nor tagged, as the add-in inserts it
    // (`insertAgendaSlides`: `group: false, tagData: undefined`). It was handed
    // `JSON.stringify(cfg)` like a chart, so the injector wrapped it in a group
    // named PowerChart carrying a POWERCHART_CONFIG tag with no `data` in it —
    // and the pane, which reads a tag without looking at what is in it, offered
    // "Edit selected chart" on the agenda (a TypeError out of `stateFromConfig`)
    // and aborted the deck-wide Same scale on its `valueExtent` for every chart
    // in the deck, naming no slide.
    if (agenda) {
      dressing.push({ group: false });
    } else {
      // The chart's own config, so the add-in can re-open what this produced.
      // `scene.desc` is the chart's text alternative — the same string the SVG
      // renderer puts in `<desc>` and the add-in writes as the shape's alt text.
      // `injectGroupsAndTags` hangs it on the group it creates, which is the one
      // place in a generated deck that can carry one.
      dressing.push({
        configJson: JSON.stringify(cfg),
        // Not an object or a list, which would read "[object Object]" as the shape's name.
        title: (isNoText(cfg?.title) ? undefined : cfg?.title) ?? `Chart ${i + 1}`,
        desc: scene.desc,
        altTitle: scene.title,
        // Where the live renderer would have put the chart's frame, in points —
        // the same `[dx / IN, dy / IN]` the add-in's own deck builder hands the
        // injector (`pptx-deck.ts`), which measures the anchor off the group it
        // makes. This writer passed no origin at all, so every chart it made
        // carried POWERCHART_CONFIG alone and the pane's first edit fell back to
        // the group's own corner — the frame origin PLUS the scene's ink offset
        // (an untitled clustered chart's first ink is 42pt below the frame, a pie
        // 112pt right of it) — and the redraw landed that far from where it was.
        origin: [dx / IN, dy / IN],
        // THE FINGERPRINT OF THE SCENE JUST DRAWN. `tryInPlaceUpdate` refuses a chart
        // without one ("the chart carries no scene fingerprint"), so the first edit
        // of a chart made here was always a full redraw, which stamps one for the
        // edits after it. It is `sceneFingerprint` of the very `scene` whose nodes
        // were added above, as the add-in's own deck builder stamps it
        // (`pptx-deck.ts`). The add-in rebuilds the old scene from the config tag
        // alone, `buildChart(JSON.parse(tag))`, and takes the in-place route only
        // when the two fingerprints agree: they do, because `buildChart` supplies the
        // `DEFAULT_SIZE` that `sceneFor` spreads in. An engine that has since changed
        // does not agree, and gets the redraw it always got.
        //
        // NOT A PICTURE'S. An image-mode chart is one picture the scene does not
        // describe (`tryInPlaceUpdate` refuses an update that draws one), so a
        // fingerprint on it would vouch for shapes that are not on the slide.
        sceneTag: asPicture || typeof sceneFingerprint !== "function" ? undefined : sceneFingerprint(scene),
      });
    }
  } catch (err) {
    // An error slide is a slide too: a file of thousands of failing charts meets the deck's bound as any other does.
    if (!slide) {
      refusal = deckRefusal(configs.length, i, shapesSoFar, 1);
      if (refusal) break;
      shapesSoFar += 1;
    }
    failed++;
    // Exactly one slide per config, whichever half of the try failed.
    errorSlide(slide ?? deck.pres.addSlide(), i, err);
    // Listed one by one up to a point: thousands of identical lines would bury the sentence that ends a run.
    if (failed <= 50) console.error(`chart ${i + 1}: ${plain(whyFailed(err))}`);
    else if (failed === 51) console.error("more charts failed; their error slides name each one");
    // An error slide is not a chart: no group, nothing to re-edit.
    dressing.push({ group: false });
  }
}

// A deck too big for one process is said so in plain words, not left to end in a heap dump. Nothing is written.
if (refusal) {
  console.error(refusal);
  process.exit(1);
}

// Group each chart and give it its POWERCHART_CONFIG tag.
//
// Without this the file is a pile of loose shapes with no identity: it looks
// right and the add-in cannot do a thing with it — no "Edit selected chart",
// no dragging a chart as one object. pptxgenjs can express neither (its only
// `grpSp` output is the mandatory empty boilerplate, and it has no concept of
// a tag part), so the bytes are post-processed by the SAME injector the add-in
// runs on its own generated decks. One implementation, so a chart Claude
// generates and a chart the pane drew are the same kind of object.
//
// BYTES, NOT BASE64, from the write to the file. pptxgenjs and JSZip build a base64 result
// one character at a time into a string, and read one the same way: 80 charts of 40 x 12
// needed a heap of about 350 MB written and dressed as base64, and 300 of them ran out of
// memory at 1 GB with a raw V8 dump. As bytes the same 80 charts need about 90 MB and 300
// need under 300. The deck is the same file either way.
await loadZipWriter(); // before the write: an emoji could be cut in two in a long part
const written = await deck.pres.write({ outputType: "uint8array" });
// The slides pptxgenjs holds (about 0.8 MB a chart of 40 x 12) are in the bytes now, and
// the dressing below needs none of them: let them go before the deck is read back.
deck.pres = null;
const { bytes } = await injectGroupsAndTagsToBytes(written, dressing);
// The one step with no phrasing of its own. Every read-side failure in this
// script is caught and worded for an agent, and this write — which runs last,
// after all the rendering — let an output folder that does not exist, an output
// path that is a folder, and a deck held open in PowerPoint end the process in
// Node's raw uncaught-exception dump (source excerpt, internal frames, errno
// object, Node version) over a deck that had rendered perfectly.
try {
  writeFileSync(output, bytes);
} catch (err) {
  const fix =
    {
      ENOENT: `the folder ${dirname(output)} does not exist — create it, or give a path inside one that does`,
      EISDIR: "that path is a folder — end it in a file name such as deck.pptx",
      EPERM: "the file is read-only or locked — close it in PowerPoint, or write to another path",
      EACCES: "the file is read-only or locked — close it in PowerPoint, or write to another path",
      EBUSY: "the file is open in another program — close it in PowerPoint, or write to another path",
    }[err?.code] ?? String(err?.message ?? err);
  console.error(`couldn't write ${plain(output)}: ${plain(fix)}${err?.code ? ` (${err.code})` : ""}`);
  process.exit(1);
}
// A failed chart is an error slide, neither native shapes nor a picture, so it is in neither count.
const nativeSlides = configs.length - failed - imageSlides;
const modeSummary =
  imageSlides || failed
    ? `: ${nativeSlides} as native shapes${imageSlides ? `, ${imageSlides} as ${imageSlides === 1 ? "a picture" : "pictures"}` : ""}`
    : ", all as native shapes";
console.log(
  `${plain(output)}: ${configs.length} slide${configs.length === 1 ? "" : "s"}${modeSummary}` +
    (failed ? ` (${failed} failed — see error slides)` : ""),
);
if (failed) process.exit(1);
