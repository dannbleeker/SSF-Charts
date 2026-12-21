import { afterEach, describe, expect, it } from "vitest";
import { appendFileSync, cpSync, mkdtempSync, readdirSync, readFileSync, rmSync, statSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * `rescueGroupAndTag` groups and tags a slide's loose shapes by slide index with no proof they are this chart's, so it
 * is for the harness and the demo deck only (`settle.ts`). It is reachable through `reconcileDeck` /
 * `applyReconcilePlan` (`deck-reconcile.ts`) and `insertDemoDeck` (`demo-deck.ts`), and `powerpoint.ts` re-exports them
 * for ~20 pane modules, so an import-path guard cannot see a pane module that reaches them through the barrel or a
 * dynamic `import()`. This one is by NAME: any source module whose code mentions one of them must be on the list.
 */
const NAMES = /\b(?:reconcileDeck|applyReconcilePlan|insertDemoDeck|rescueGroupAndTag)\b|deck-reconcile|demo-deck/;

/** The harness, self-test and demo modules, and the two files that define what is guarded. */
const ALLOWED = new Set(["deck-reconcile.ts", "demo-deck.ts", "settle.ts", "harness-ui.ts", "selftest.ts"]);

const walk = (dir: string): string[] =>
  readdirSync(dir).flatMap((f) => {
    const p = join(dir, f);
    return statSync(p).isDirectory() ? walk(p) : p.endsWith(".ts") ? [p] : [];
  });

/** Code only: block comments and whole-line comments are dropped; a trailing comment stays (it can only over-report). */
const code = (text: string): string =>
  text
    .replace(/\/\*[\s\S]*?\*\//g, "")
    .split("\n")
    .filter((l) => !l.trim().startsWith("//"))
    .join("\n");

/** The barrel may name them only to re-export them: `export { … } from "…"` and `export type { … } from "…"`. */
const withoutReExports = (text: string): string =>
  text.replace(/export\s+(?:type\s+)?\{[^}]*\}\s*from\s*"[^"]*";/g, "");

/** Every module under `root` that is not allowed and still names a guarded function or module. */
function offenders(root: string): string[] {
  return walk(root)
    .filter((p) => {
      const file = p.split(/[\\/]/).pop()!;
      if (ALLOWED.has(file)) return false;
      const text = code(readFileSync(p, "utf8"));
      return NAMES.test(file === "powerpoint.ts" ? withoutReExports(text) : text);
    })
    .map((p) => p.split(/[\\/]/).slice(-2).join("/"));
}

let temp: string | undefined;
afterEach(() => {
  if (temp) rmSync(temp, { recursive: true, force: true });
  temp = undefined;
});

/** A copy of src with `extra` appended to one pane module, so the guard is shown to bite without touching src. */
function mutated(file: string, extra: string): string {
  temp = mkdtempSync(join(tmpdir(), "harness-only-"));
  cpSync("src", join(temp, "src"), { recursive: true });
  appendFileSync(join(temp, "src", file), `\n${extra}\n`);
  return join(temp, "src");
}

describe("rescueGroupAndTag and the reconcile are harness / demo only", () => {
  it("no user-facing module names them, directly, through the barrel or by dynamic import", () => {
    expect(offenders("src")).toEqual([]);
  });

  it("the barrel is allowed its re-export lines and nothing else", () => {
    const barrel = readFileSync("src/render/powerpoint.ts", "utf8");
    expect(NAMES.test(code(barrel))).toBe(true); // it does re-export them
    expect(NAMES.test(withoutReExports(code(barrel)))).toBe(false);
  });

  it("flags a pane module that calls the reconcile through the barrel", () => {
    const root = mutated(
      "taskpane/update-chart.ts",
      'import { applyReconcilePlan as sneaky } from "../render/powerpoint";\nvoid sneaky;',
    );
    expect(offenders(root)).toEqual(["taskpane/update-chart.ts"]);
  });

  it("flags a pane module that reaches the reconcile by dynamic import", () => {
    const root = mutated("taskpane/update-chart.ts", 'void import("../render/deck-reconcile");');
    expect(offenders(root)).toEqual(["taskpane/update-chart.ts"]);
  });

  it("flags a use added to the barrel itself outside a re-export", () => {
    const root = mutated("render/powerpoint.ts", "void rescueGroupAndTag;");
    expect(offenders(root)).toEqual(["render/powerpoint.ts"]);
  });
});
