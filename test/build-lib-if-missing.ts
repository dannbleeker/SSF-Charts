import { execFileSync } from "node:child_process";
import { existsSync } from "node:fs";

/** Once a run, before any test file: the render scripts read `dist-lib/`, and no file should depend on another to build it. */
export default function buildLibIfMissing() {
  if (!existsSync("dist-lib/ssf-charts.js"))
    execFileSync(process.execPath, ["node_modules/vite/bin/vite.js", "build", "--config", "vite.config.lib.ts"]);
}
