/**
 * The automatic settings sweep: draw thousands of random combinations of chart
 * settings offline and report where the result looks wrong.
 *
 *   node scripts/chart-sweep.mjs --count 50000            sweep, write report.{json,md} to <tmp>/chart-sweep-out
 *   node scripts/chart-sweep.mjs --seed 1234              one case again: its config, findings and SVG
 *   node scripts/chart-sweep.mjs --baseline old.json      list only the shapes the old report did not have
 *   --from N        first seed (default 1)
 *   --out DIR       where to write (default <tmp>/chart-sweep-out)
 *
 * It bundles `src/` itself before running, so it never measures a stale build.
 * Every finding is a reason to look at the picture, not a verdict.
 */
import { listOf, outFolder, readArgs, readInput } from "./cli-args.mjs";
import fs from "node:fs";
import os from "node:os";
import path from "node:path";
import { fileURLToPath, pathToFileURL } from "node:url";
import { Worker, isMainThread, parentPort, workerData } from "node:worker_threads";
import { isMain } from "./is-main.mjs";
import { check, isRoomy, shrink } from "./chart-sweep-checks.mjs";
import { configFor } from "./chart-sweep-gen.mjs";

const HINTS = ["lost-on-grow", "rotated-differs"];
const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..");

/** One bundle of the parts of `src/` the sweep reads, built into `outDir`. */
async function bundle(outDir) {
  const { build } = await import("vite");
  await build({
    configFile: false,
    root: ROOT,
    logLevel: "error",
    build: {
      outDir,
      emptyOutDir: true,
      minify: false,
      lib: { entry: path.join(ROOT, "scripts/chart-sweep-engine.js"), formats: ["es"], fileName: () => "engine.mjs" },
      rollupOptions: { external: ["jszip"], output: { inlineDynamicImports: true } },
    },
  });
  return path.join(outDir, "engine.mjs");
}

/** Sweeps `seeds`, keeping for each signature a count and its most convincing case. */
function sweep(engine, seeds) {
  const found = new Map();
  for (const seed of seeds) {
    const drawn = configFor(seed, engine);
    const seen = new Set();
    for (const f of check(drawn.cfg, engine, drawn)) {
      if (seen.has(f.signature)) continue;
      seen.add(f.signature);
      merge(found, { ...f, count: 1, roomy: isRoomy(drawn.cfg) ? 1 : 0, seed, rank: rankOf(drawn) });
    }
  }
  return [...found.values()];
}

/** Lower is a better example: room to spare first, then fewer options and less data. */
function rankOf({ cfg }) {
  const options = Object.keys(cfg).length + Object.keys(cfg.decorations ?? {}).length;
  const cells = cfg.data.categories.length * cfg.data.series.length;
  return (isRoomy(cfg) ? 0 : cfg.width >= 480 ? 1 : 2) * 1e6 + options * 1000 + cells;
}

function merge(into, f) {
  const known = into.get(f.signature);
  if (!known) return void into.set(f.signature, f);
  const better = f.rank < known.rank || (f.rank === known.rank && f.seed < known.seed) ? f : known;
  into.set(f.signature, { ...better, count: known.count + f.count, roomy: known.roomy + f.roomy });
}

async function parallel(enginePath, seeds) {
  const n = Math.max(1, Math.min(os.availableParallelism(), seeds.length));
  const parts = await Promise.all(
    Array.from(
      { length: n },
      (_, i) =>
        new Promise((resolve, reject) => {
          const w = new Worker(new URL(import.meta.url), {
            workerData: { enginePath, seeds: seeds.filter((_, k) => k % n === i) },
          });
          w.once("message", resolve);
          w.once("error", reject);
          w.once("exit", (code) => code && reject(new Error(`worker exited ${code}`)));
        }),
    ),
  );
  const all = new Map();
  for (const f of parts.flat()) merge(all, f);
  return [...all.values()];
}

function markdown(report) {
  const lines = [
    `# Chart settings sweep`,
    "",
    `${report.count} charts from seed ${report.from}. ${report.findings.length} shapes of finding.`,
    "A shape seen on a roomy chart (640x360 or more, 12pt or less) is listed first. The comparisons of two",
    "drawings (lost-on-grow, rotated-differs) are listed last: they are more often a fair trade.",
    "",
  ];
  for (const f of report.findings)
    lines.push(
      `## ${f.signature}`,
      "",
      `${f.count} chart(s), ${f.roomy} of them roomy. Example seed ${f.seed}: ${f.detail}`,
      "",
      "```json",
      JSON.stringify(f.config),
      "```",
      "",
    );
  return lines.join("\n");
}

const USAGE =
  "usage: node scripts/chart-sweep.mjs [--count n] [--from n] [--seed n] [--out dir] [--baseline report.json]";

/** The shapes an earlier report has seen: the ones it listed and the ones it left out as old. */
function readSeen(file) {
  const report = JSON.parse(fs.readFileSync(file, "utf8"));
  const listed = listOf(report.findings, (f) => typeof f.signature === "string", "findings").map((f) => f.signature);
  return [...listed, ...(Array.isArray(report.seen) ? report.seen : [])];
}

async function main(argv) {
  const { flags } = readArgs(argv, {
    usage: USAGE,
    flags: { "--count": true, "--from": true, "--seed": true, "--out": true, "--baseline": true },
    whole: ["--count", "--from", "--seed"],
    max: 0,
  });
  if (flags["--count"] !== undefined && Number(flags["--count"]) === 0) {
    console.error(`--count needs at least 1\n${USAGE}`);
    process.exit(2);
  }
  const arg = (name, fallback) => flags[`--${name}`] ?? fallback;
  const out = path.resolve(arg("out", path.join(os.tmpdir(), "chart-sweep-out")));
  // Read before the sweep, so that a mistyped path does not cost a long run and its report.
  const baseline = arg("baseline");
  const known = new Set(baseline ? readInput(baseline, readSeen) : []);
  outFolder(out, (folder) => fs.mkdirSync(folder, { recursive: true }));
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), "chart-sweep-"));
  try {
    const enginePath = await bundle(dir);
    const engine = await import(pathToFileURL(enginePath).href);
    const one = arg("seed");
    if (one !== undefined) {
      const drawn = configFor(Number(one), engine);
      const svg = path.join(out, `seed-${one}.svg`);
      fs.writeFileSync(svg, engine.sceneToSvg(engine.buildChart(drawn.cfg)));
      console.log(JSON.stringify(drawn.cfg));
      for (const f of check(drawn.cfg, engine, drawn)) console.log(`${f.signature}\n    ${f.detail}`);
      console.log(svg);
      return;
    }
    const count = Number(arg("count", 20000));
    const from = Number(arg("from", 1));
    const started = Date.now();
    let findings = await parallel(
      enginePath,
      Array.from({ length: count }, (_, i) => from + i),
    );
    // Every shape seen so far, so that the report after next still knows what this one left out.
    const seen = [...new Set([...known, ...findings.map((f) => f.signature)])];
    findings = findings.filter((f) => !known.has(f.signature));
    // Roomy first; then the findings that are a comparison of two drawings, which are more often a fair trade.
    const hint = (f) => (HINTS.includes(f.check) ? 1 : 0);
    findings.sort((a, b) => hint(a) - hint(b) || Math.sign(b.roomy) - Math.sign(a.roomy) || b.count - a.count);
    for (const f of findings) {
      const drawn = configFor(f.seed, engine);
      f.config = shrink(drawn.cfg, f.signature, engine, drawn);
      // Say what is wrong on the config that is printed, not on the bigger one it was cut from.
      f.detail = check(f.config, engine, drawn).find((x) => x.signature === f.signature)?.detail ?? f.detail;
      delete f.rank;
    }
    const report = { from, count, findings, seen };
    fs.writeFileSync(path.join(out, "report.json"), JSON.stringify(report, null, 1));
    fs.writeFileSync(path.join(out, "report.md"), markdown(report));
    console.log(
      `${count} charts in ${Math.round((Date.now() - started) / 1000)}s: ${findings.length} shapes of finding, ` +
        `${findings.filter((f) => f.roomy).length} of them on roomy charts. ${path.join(out, "report.md")}`,
    );
  } finally {
    fs.rmSync(dir, { recursive: true, force: true });
  }
}

if (!isMainThread) {
  const engine = await import(pathToFileURL(workerData.enginePath).href);
  parentPort.postMessage(sweep(engine, workerData.seeds));
} else if (isMain(import.meta.url, process.argv[1])) {
  await main(process.argv.slice(2));
}
