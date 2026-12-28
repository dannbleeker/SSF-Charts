#!/usr/bin/env node
/**
 * Render every sample chart kind to SVG files (docs/gallery-svg by default).
 * Requires `npm run build:lib` first.
 */
import { writeFileSync, mkdirSync } from "node:fs";
import { join } from "node:path";
import { buildChart, sceneToSvg, sampleConfig, CHART_KINDS } from "../dist-lib/ssf-charts.js";
import { oneLine, readArgs } from "./cli-args.mjs";

const { files } = readArgs(process.argv.slice(2), {
  usage: "usage: node scripts/render-gallery.mjs [outDir]",
  max: 1,
});
const outDir = files[0] ?? "docs/gallery-svg";
try {
  mkdirSync(outDir, { recursive: true });
} catch (err) {
  console.error(`could not create ${outDir}: ${oneLine(err.message)}`);
  process.exit(2);
}
for (const { kind } of CHART_KINDS) {
  const svg = sceneToSvg(buildChart(sampleConfig(kind)), { background: "#ffffff" });
  const file = join(outDir, `${kind}.svg`);
  writeFileSync(file, svg);
  console.log(file);
}
