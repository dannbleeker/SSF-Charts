import { defineConfig } from "vite";
import { resolve } from "node:path";
import { execSync } from "node:child_process";
// @ts-expect-error — a plain .mjs build helper, no types.
import { thirdPartyNotices } from "./scripts/third-party-notices.mjs";

/**
 * A build stamp the pane can show.
 *
 * PowerPoint caches an add-in's pane hard, so "reload and try again" is an act
 * of faith: there is otherwise no way to tell a fixed build from the cached old
 * one, and a whole debugging session can be spent testing code the host never
 * fetched. The stamp makes the running build legible at a glance.
 *
 * Commit + build time, because either alone can mislead: the commit says which
 * code, the time says which deploy of it.
 */
function buildStamp(): string {
  let sha = "nogit";
  try {
    sha = execSync("git rev-parse --short HEAD", { encoding: "utf8", stdio: ["ignore", "pipe", "ignore"] }).trim();
  } catch {
    /* no git (a packaged build): the timestamp still identifies it, and `build:pages` refuses it (scripts/pages-postbuild.mjs) */
  }
  const when = new Date().toISOString().slice(0, 16).replace("T", " ");
  return `${sha} · ${when}Z`;
}

/** The oldest browsers the pane must run on (Chrome 100, Safari 15). */
const BUILD_TARGET = ["chrome100", "safari15"];

// Three entry points:
//  - index.html          → standalone demo gallery (SVG renderer, no PowerPoint needed)
//  - src/taskpane/taskpane.html → the Office.js task pane loaded inside PowerPoint
//  - src/excel/excel.html → the Excel companion pane
export default defineConfig({
  plugins: [thirdPartyNotices()],
  define: {
    __BUILD_STAMP__: JSON.stringify(buildStamp()),
  },
  build: {
    // Vite's default (Safari 16.4) makes the CSS minifier write `(width<=260px)`, which Chrome 100-103 and Safari 15-16.3 drop.
    target: BUILD_TARGET,
    rollupOptions: {
      input: {
        demo: resolve(__dirname, "index.html"),
        taskpane: resolve(__dirname, "src/taskpane/taskpane.html"),
        excel: resolve(__dirname, "src/excel/excel.html"),
      },
    },
  },
  server: {
    port: 3000,
    // Office add-ins must be served over HTTPS in production; for local sideloading
    // use `npx office-addin-dev-certs install` and point `https` at those certs.
  },
});
