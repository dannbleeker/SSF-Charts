#!/usr/bin/env node
/**
 * Batch automation (the .ppttc idea, open): render chart configs from a JSON
 * file to SVGs without PowerPoint.
 *
 *   npm run build:lib
 *   node scripts/render-batch.mjs examples/charts.json out/
 *
 * The JSON file holds one ChartConfig or an array of them (see README for
 * the schema; `sampleConfig` in the library produces valid examples).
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
  CHART_KINDS,
} from "../dist-lib/ssf-charts.js";

const [, self, input, outDir = "out"] = process.argv;
// Same file after resolving; case-insensitive on Windows, whose file names are.
const sameFile = (a, b) =>
  process.platform === "win32" ? resolve(a).toLowerCase() === resolve(b).toLowerCase() : resolve(a) === resolve(b);
const usage = `usage: node scripts/${basename(self ?? "render-batch.mjs")} <charts.json> [outDir]`;
// `--help` was taken for the input file ("Could not read --help as JSON: ENOENT"),
// the usage line printing only when argv held nothing at all.
if (input === "--help" || input === "-h") {
  console.log(
    `${usage}\n\n  charts.json  one ChartConfig, or an array of them\n  outDir       where the .svg previews go (created if missing; default out)`,
  );
  process.exit(0);
}
if (!input) {
  console.error(usage);
  process.exit(1);
}
// The word in the output place is taken as the folder name, so `c.json -o out` made a folder called "-o".
if (outDir.startsWith("-")) {
  console.error(
    `"${outDir}" is not a folder name — the folder is the second word, with no flag: node scripts/${basename(self ?? "render-batch.mjs")} charts.json out`,
  );
  process.exit(1);
}
if (sameFile(input, outDir)) {
  console.error(
    `the output folder is the input file (${input}) — give a folder: node scripts/${basename(self ?? "render-batch.mjs")} charts.json out`,
  );
  process.exit(1);
}

let raw;
try {
  // A UTF-8 byte-order mark is stripped first: Windows PowerShell 5.1's
  // `Set-Content -Encoding UTF8` and Notepad's "UTF-8 with BOM" write one,
  // `readFileSync(…, "utf8")` keeps it, and JSON.parse then fails on an
  // invisible U+FEFF that no editor shows. `render-pptx.mjs` reads the same way.
  // Tested by code point: an invisible character spelled out in a regex literal
  // is the same trap in this file.
  const text = readFileSync(input, "utf8");
  raw = JSON.parse(text.charCodeAt(0) === 0xfeff ? text.slice(1) : text);
} catch (err) {
  console.error(`Could not read ${input} as JSON: ${err.message}`);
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
      ? `expected a ChartConfig or an array — did you mean the "${wrapped}" array inside this object?`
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
  console.error(`Could not create ${outDir}: ${err?.message ?? err} — give a folder path, not a file`);
  process.exit(1);
}

/** An agenda is a slide of text, not a chart — see `backgroundFor`. */
const isAgenda = (cfg) => !!cfg && cfg.kind === "agenda";

/** Words people write for a kind this engine spells otherwise. */
const KIND_ALIASES = new Map([
  ["bar", "clustered"],
  ["column", "clustered"],
  ["columns", "clustered"],
  ["donut", "doughnut"],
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
 * Why a config's `kind` cannot be drawn as itself, or null when it can. The engine draws a kind it does not know as a
 * stacked column chart, silently, so a typo ("Waterfall", "donut") became a different chart with nothing said. This
 * refuses it, as the pane refuses it ('"x" is not a chart type SSF Charts knows'), naming the nearest kind.
 * (Shipped in both render scripts, which cannot share a file: render-svg.mjs travels alone.)
 */
function kindProblem(cfg) {
  const known = CHART_KINDS.map((k) => k.kind);
  const list = `known kinds: ${known.join(", ")}, agenda`;
  const kind = cfg?.kind;
  if (kind === undefined) return `no "kind" — set one of the ${list}`;
  if (typeof kind !== "string") return `"kind" must be text, not ${JSON.stringify(kind)?.slice(0, 40)} — ${list}`;
  if (known.includes(kind)) return null;
  const word = kind.trim().toLowerCase();
  const near =
    known.find((k) => k === word) ??
    KIND_ALIASES.get(word) ??
    known
      .map((k) => [k, editDistance(k, word)])
      .sort((x, y) => x[1] - y[1])
      .find(([, d]) => d <= 2)?.[0];
  return `"${kind.slice(0, 40)}" is not a chart kind${near ? ` — did you mean "${near}"?` : ""} (${list})`;
}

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
 * An agenda is drawn on white whatever it is given: `buildAgendaScene` takes no
 * style and inks a fixed palette for a white canvas, and the .pptx paints it so.
 */
const backgroundFor = (cfg) => (isAgenda(cfg) ? "#ffffff" : (cfg?.style?.background ?? "#ffffff"));

/**
 * The most ONE preview may draw: 50,000 shapes, about 6 MB of SVG. render-pptx.mjs refuses a chart at once past its own
 * line (66,000, set by how long the .pptx writer takes); a preview is built in seconds and written whole, so this line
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
  const chapters = Array.isArray(cfg.chapters) ? cfg.chapters : [];
  const over = chapters.length - AGENDA_MAX_CHAPTERS;
  if (over > 0) {
    if (!agendaNoted.has(chapters.length)) {
      agendaNoted.add(chapters.length);
      console.error(
        `note: an agenda holds at most ${AGENDA_MAX_CHAPTERS} chapters; the last ${over} of ${chapters.length} are left out`,
      );
    }
    if (Number.isInteger(cfg.highlight) && cfg.highlight >= AGENDA_MAX_CHAPTERS)
      throw new Error(
        `chapter ${cfg.highlight + 1} is past the ${AGENDA_MAX_CHAPTERS} an agenda holds, so this slide would highlight nothing — only the first ${AGENDA_MAX_CHAPTERS} chapters get a slide`,
      );
  }
  return buildAgendaScene(chapters, {
    highlight: cfg.highlight,
    title: cfg.title,
    width: cfg.width,
    height: cfg.height,
  });
}

/** Build the scene for one config: an agenda slide, or a chart. Mirrors render-pptx.mjs's sceneFor. */
function sceneFor(cfg, index) {
  if (isAgenda(cfg)) {
    // { kind:"agenda", chapters:[…], highlight?, title? } — buildChart has no
    // such kind, so routing it there threw and took the whole batch with it.
    return agendaScene(cfg);
  }
  const problem = kindProblem(cfg);
  if (problem) throw new Error(problem);
  return boundedChart(cfg, index);
}

/** The longest the title-derived part of a preview's file name gets. */
const SLUG_MAX = 60;

let failed = 0;
configs.forEach((cfg, i) => {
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
    const name = String(cfg?.title ?? cfg?.kind ?? `chart-${i}`)
      .replace(/[^\w-]+/g, "-")
      .toLowerCase()
      .slice(0, SLUG_MAX)
      .replace(/-+$/, "");
    const file = join(outDir, `${String(i + 1).padStart(2, "0")}-${name}.svg`);
    try {
      writeFileSync(file, svg);
    } catch (err) {
      // Name the file: a bare ENOENT or EISDIR does not say which of the batch it was,
      // and `outDir` may be deep enough that the whole path is what is too long.
      throw new Error(`could not write ${file}: ${err?.message ?? err}`, { cause: err });
    }
    console.log(file);
  } catch (err) {
    failed++;
    console.error(`chart ${i + 1}: ${err?.message ?? err}`);
  }
});
if (failed) process.exit(1);
