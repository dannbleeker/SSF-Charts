import { describe, expect, it } from "vitest";
import { readFileSync } from "fs";
import { dirname, join, normalize } from "path";
import { sourceFiles } from "./helpers/module-source";

/**
 * NO RUNTIME IMPORT CYCLE IN `src/`.
 *
 * WHY THIS HAS TO EXIST, and why it did not before. There is no
 * `eslint-plugin-import` in this repo, so no `import/no-cycle`, and nothing else
 * looks at the shape of the module graph. A cycle does not fail `tsc` — circular
 * imports are legal TypeScript — and it does not fail the suite either, because
 * vitest loads modules in whatever order a test file asks for and usually gets
 * away with it. What it does is hand one of the two modules a binding that is
 * still `undefined` at evaluation time, in whichever order the BUNDLER picks.
 *
 * So the failure surfaces in Vite, in the pane, inside PowerPoint, as a
 * `TypeError: x is not a function` on a line that has not changed — with the
 * whole suite green. This project has a name for that class already: the bug
 * whose local reproduction cannot see it.
 *
 * AND IT FOUND ONE ON ITS FIRST RUN, which is the argument for writing it.
 *
 * Three readings of this graph by hand — two of them deliberate audits — all
 * reported it acyclic. They were answering a different question: whether
 * `src/core` imports the RENDERER, which is the architecture's stated rule and is
 * true. None looked for a cycle WITHIN `src/core`, and there are three, all
 * between `column.ts` and the combo base kinds it dispatches to. They are
 * deliberate, documented at `column.ts:38`, and listed below.
 *
 * The rest of the graph is a DAG: the `taskpane → render` edge is one-way, and
 * inside `src/render/` it is `{host-probe, experiments} → powerpoint → {lazy,
 * office-error-text, office-proxy-read, pptx-deck, ooxml}`.
 *
 * It is written NOW because a refactor that extracts siblings out of
 * `powerpoint.ts` is exactly the operation that creates a new one — pull a helper
 * out, have it reach back for something it used to sit beside, and the edge
 * closes. A guard added after the extraction would be a guard written to pass.
 *
 * ── WHAT IS DELIBERATELY NOT COUNTED ────────────────────────────────────────
 * `import type` and `import { type X }` are erased before anything runs, so a
 * type-only cycle cannot produce an undefined binding. Counting them would make
 * this fire on a shape that is harmless, which is how a guard gets switched off.
 * The same goes for `export type { X } from` and `export { type X } from`.
 * Dynamic `import()` is skipped for the same reason — it resolves after module
 * init, which is the whole point of `src/render/lazy.ts`.
 *
 * ── AND WHAT IS COUNTED THAT LOOKS LIKE IT SHOULD NOT BE ────────────────────
 * `export { a } from "./b"` and `export * from "./b"` are edges. The re-exporting
 * module evaluates `./b` before its own body, exactly as an import would, so a
 * cycle closed through one fails the same way — and the reasoning above for
 * skipping type-only and dynamic edges ("erased", "resolves after init") covers
 * neither. They were not read at all: the pattern matched lines that begin with
 * `import`. That is the blind spot an extraction refactor walks into, because
 * the tidy way to pull a helper out of `powerpoint.ts` is to leave
 * `export { helper } from "./extracted"` behind so callers keep working, and
 * if `extracted.ts` then imports `errorText` back, the cycle was invisible here.
 *
 * ── AND THE BLIND SPOT THAT SKIP CREATES ────────────────────────────────────
 * A dynamic edge is not counted, so it cannot COMPLETE a cycle here either. The
 * moment `app.ts` loads `harness-ui.ts` with `import()`, a static
 * `import { note } from "./app"` written inside `harness-ui.ts` would be a real
 * runtime cycle — the panel is loaded from inside `app.ts`'s own evaluation —
 * and this file would stay green through it.
 *
 * That is why the status strip is `src/taskpane/status.ts`, a third module both
 * of them import, rather than something the panel reaches back into `app.ts`
 * for. Neither `status.ts` nor `harness-ui.ts` may import `./app`; a review, not
 * this guard, is what enforces it.
 */

/** A module's runtime imports, as resolved repo-relative paths. */
export function runtimeImports(file: string, read: (f: string) => string = (f) => readFileSync(f, "utf8")): string[] {
  const src = read(file)
    // Comments first. A commented-out import is not an edge, and half this
    // source is prose — the same reason `module-source.ts` blanks them.
    .replace(/\/\*[\s\S]*?\*\//g, (m) => m.replace(/[^\n]/g, " "))
    .split("\n")
    .map((l) => l.replace(/\/\/.*$/, ""))
    .join("\n");
  const out: string[] = [];
  // `import { type A, type B } from "x"` erases completely too. Only skip when
  // EVERY named binding is type-only — one value binding keeps the edge.
  const allTypes = (clause: string): boolean => {
    const named = clause.match(/\{([\s\S]*)\}/);
    if (!named) return false;
    const parts = named[1]
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    return parts.length > 0 && parts.every((p) => p.startsWith("type "));
  };
  // `import … from "x"` and bare `import "x"`, but not `import type … from "x"`.
  for (const m of src.matchAll(/^\s*import\s+(?!type\s)([\s\S]*?)from\s*["']([^"']+)["']/gm)) {
    const clause = m[1];
    const spec = m[2];
    if (!spec.startsWith(".")) continue;
    if (allTypes(clause)) continue;
    out.push(resolveSpec(file, spec));
  }
  // `export { a } from "x"` and `export * from "x"` / `export * as ns from "x"`
  // evaluate "x" first, exactly as an import does. The clause is matched as
  // `{ … }` or `*` and nothing looser: `export const a = 1;` has no `from`, and a
  // lazy `[\s\S]*?` here would run on to the next `from "…"` in the file and
  // invent an edge.
  for (const m of src.matchAll(
    /^\s*export\s+(type\s+)?(\{[^}]*\}|\*(?:\s+as\s+[\w$]+)?)\s*from\s*["']([^"']+)["']/gm,
  )) {
    if (m[1] || !m[3].startsWith(".") || allTypes(m[2])) continue;
    out.push(resolveSpec(file, m[3]));
  }
  return out;
}

/**
 * The runtime import graph of `files` (repo-relative, forward slashes): each to
 * the other scanned files it imports or re-exports from. An import of a node
 * builtin or of `skill/scripts/pptx-paint.mjs` is a leaf, not an edge.
 *
 * Exported and given its reader so a cycle can be built from synthetic sources
 * and shown to be found, rather than only shown absent from the real tree.
 */
export function importGraph(
  files: string[],
  read: (f: string) => string = (f) => readFileSync(f, "utf8"),
): { graph: Map<string, string[]>; edges: number } {
  const known = new Set(files.map((f) => f.split("\\").join("/")));
  const graph = new Map<string, string[]>();
  let edges = 0;
  for (const f of files) {
    const key = f.split("\\").join("/");
    const to = runtimeImports(key, read).filter((t) => known.has(t));
    graph.set(key, to);
    edges += to.length;
  }
  return { graph, edges };
}

/** `"./lazy"` from `src/render/powerpoint.ts` → `src/render/lazy.ts`. */
export function resolveSpec(fromFile: string, spec: string): string {
  const raw = normalize(join(dirname(fromFile), spec))
    .split("\\")
    .join("/");
  // Extensionless specifiers are the norm here (`moduleResolution: "bundler"`).
  // A specifier that already names a file — `pptx-paint.mjs` — is left alone and
  // simply will not match a `src/` node, which is correct: it is a leaf.
  return /\.(ts|mjs|js|json)$/.test(raw) ? raw : `${raw}.ts`;
}

/**
 * The first cycle in a graph, as the path that closes it, or null.
 *
 * Exported and pure so it can be proven against a synthetic graph. A cycle
 * detector whose only evidence is that the real graph is currently acyclic has
 * not been tested — it is indistinguishable from `return null`.
 */
export function findCycle(graph: Map<string, string[]>): string[] | null {
  const state = new Map<string, "open" | "done">();
  const stack: string[] = [];

  const walk = (node: string): string[] | null => {
    const seen = state.get(node);
    if (seen === "done") return null;
    if (seen === "open") return [...stack.slice(stack.indexOf(node)), node];
    state.set(node, "open");
    stack.push(node);
    for (const next of graph.get(node) ?? []) {
      const found = walk(next);
      if (found) return found;
    }
    stack.pop();
    state.set(node, "done");
    return null;
  };

  // Every node, not just roots: a cycle with no entry point from outside it
  // would be invisible to a roots-only walk.
  for (const node of [...graph.keys()].sort()) {
    const found = walk(node);
    if (found) return found;
  }
  return null;
}

/**
 * Edges that close a cycle and are ACCEPTED, with the reason and where the code
 * already says so.
 *
 * `src/core/layout/column.ts:38` carries the decision: *"Combo base kinds. These
 * modules import back from column (LayoutResult / horizontalChrome), but the
 * calls happen at runtime so the ESM cycle resolves."* That reasoning is sound —
 * every symbol crossing the cycle is a hoisted `function` declaration, and
 * nothing calls across it at module-init time, so neither side can observe an
 * undefined binding.
 *
 * It is recorded here rather than silently tolerated because the reasoning has a
 * FAILURE CONDITION and nothing was watching it: convert any of
 * `horizontalChrome`, `seriesLabelNodes`, `legendRow`, `layoutWaterfall`,
 * `layoutMekko`, `layoutLine` or `detailParents` to a `const` arrow function, or
 * add a top-level call across the boundary, and the cycle stops resolving — in
 * the bundle, not in `tsc` and not here.
 *
 * The other fifteen modules importing `type LayoutResult` from `column` are not
 * listed: a type import is erased before anything runs and cannot be a cycle.
 */
const ACCEPTED_CYCLE_EDGES: ReadonlyArray<readonly [string, string]> = [
  ["src/core/layout/mekko.ts", "src/core/layout/column.ts"],
  // `column.ts` re-exports `layoutCombo`, whose base (`combo-base.ts`) calls `layoutColumns` back;
  // both only at call time, like the others here.
  ["src/core/layout/combo-base.ts", "src/core/layout/column.ts"],
  ["src/core/layout/line.ts", "src/core/layout/column.ts"],
];

describe("the module graph of src/", () => {
  it("has no runtime import cycle beyond the accepted combo-base edges", () => {
    const files = sourceFiles("src", /\.ts$/);
    // THE GUARD ON THE GUARD. A walk that resolves to nothing reports "no
    // cycles" forever, which is the vacuous pass this repo has met in a tag-key
    // loop and a widened sweep.
    expect(files.length, "no source files found — the walk broke and this checks nothing").toBeGreaterThan(40);

    // Only edges that land on another file we actually scanned — see `importGraph`.
    const { graph, edges } = importGraph(files);
    expect(edges, "no internal edges found — the specifier parser broke").toBeGreaterThan(40);

    /**
     * THE ALLOWLIST IS CHECKED BEFORE IT IS APPLIED, because a stale entry is
     * worse than no entry: it silently permits a cycle that came back for a
     * different reason. This repo's standing complaint is a list in one file and
     * a fact in another drifting apart — so each accepted edge must still be a
     * real edge, or this fails and somebody deletes the line.
     */
    for (const [from, to] of ACCEPTED_CYCLE_EDGES) {
      expect(
        graph.get(from) ?? [],
        `${from} no longer imports ${to} — delete this entry from ACCEPTED_CYCLE_EDGES`,
      ).toContain(to);
    }
    for (const [from, to] of ACCEPTED_CYCLE_EDGES) {
      graph.set(
        from,
        (graph.get(from) ?? []).filter((t) => t !== to),
      );
    }

    const cycle = findCycle(graph);
    expect(
      cycle,
      cycle
        ? `import cycle: ${cycle.join(" → ")}\n\n` +
            `One of these modules will see an undefined binding at init, in whatever order the bundler picks. ` +
            `It will not fail here or in tsc — it fails in the pane, inside PowerPoint.`
        : "",
    ).toBeNull();
  });

  it("finds a cycle when there is one, rather than always answering null", () => {
    // Proven against synthetic graphs, because the real one passes.
    expect(
      findCycle(
        new Map([
          ["a", ["b"]],
          ["b", ["c"]],
          ["c", []],
        ]),
      ),
    ).toBeNull();
    expect(
      findCycle(
        new Map([
          ["a", ["b"]],
          ["b", ["a"]],
        ]),
      ),
    ).toEqual(["a", "b", "a"]);
    expect(
      findCycle(
        new Map([
          ["a", ["b"]],
          ["b", ["c"]],
          ["c", ["a"]],
        ]),
      ),
    ).toEqual(["a", "b", "c", "a"]);
    // Self-edge.
    expect(findCycle(new Map([["a", ["a"]]]))).toEqual(["a", "a"]);
    // A cycle nothing outside it points into — invisible to a roots-only walk.
    expect(
      findCycle(
        new Map([
          ["root", []],
          ["x", ["y"]],
          ["y", ["x"]],
        ]),
      ),
    ).not.toBeNull();
    // A diamond is not a cycle, and a detector that says it is would be useless.
    expect(
      findCycle(
        new Map([
          ["a", ["b", "c"]],
          ["b", ["d"]],
          ["c", ["d"]],
          ["d", []],
        ]),
      ),
    ).toBeNull();
  });

  it("reads value imports and skips the ones that are erased before runtime", () => {
    const fake = [
      'import { lazy } from "./lazy";',
      'import type { Scene } from "../core/scene";',
      'import { type PolygonNode, type TextNode } from "../core/scene";',
      'import { trace, type TraceKind } from "../core/trace";',
      'import JSZip from "jszip";',
      '// import { ghost } from "./ghost";',
      'const later = await import("./deferred");',
    ].join("\n");
    const got = runtimeImports("src/render/powerpoint.ts", () => fake);
    // `./lazy` and `../core/trace` are value edges. The type-only pair is erased,
    // `jszip` is not relative, the commented one is not code, and the dynamic
    // import resolves after init.
    expect(got).toEqual(["src/render/lazy.ts", "src/core/trace.ts"]);
  });

  it("reads a re-export as an edge, and skips the ones that are erased or are not re-exports", () => {
    const fake = [
      'export { polar } from "./geometry";',
      'export * from "./everything";',
      'export * as shapes from "./shapes";',
      'export type { Scene } from "../core/scene";',
      'export { type PolygonNode, type TextNode } from "../core/scene";',
      'export { value, type Kind } from "./mixed";',
      'export { thing } from "jszip";',
      '// export { ghost } from "./ghost";',
      "export const local = 1;",
      "export { local as renamed };",
      "export default local;",
      // A later import must not be swallowed into the `export const` above it.
      'import { used } from "./used";',
    ].join("\n");
    const got = runtimeImports("src/core/scene.ts", () => fake);
    // The import comes first only because imports are read before re-exports.
    expect(got).toEqual([
      "src/core/used.ts",
      "src/core/geometry.ts",
      "src/core/everything.ts",
      "src/core/shapes.ts",
      "src/core/mixed.ts",
    ]);
  });

  it("finds a cycle that one side closes through a re-export", () => {
    // THE SHAPE OF AN EXTRACTION REFACTOR, which is what this file is for:
    // `powerpoint.ts` keeps `export { helper } from "./extracted"` so callers are
    // undisturbed, and `extracted.ts` reaches back for `errorText`. The same two
    // modules written with a plain import were always caught.
    const files = ["src/render/powerpoint.ts", "src/render/extracted.ts"];
    const sources = (reexport: string): Record<string, string> => ({
      "src/render/powerpoint.ts": reexport,
      "src/render/extracted.ts": 'import { errorText } from "./powerpoint";',
    });
    const cycleThrough = (reexport: string) => findCycle(importGraph(files, (f) => sources(reexport)[f] ?? "").graph);

    const closed = ["src/render/extracted.ts", "src/render/powerpoint.ts", "src/render/extracted.ts"];
    expect(cycleThrough('export { helper } from "./extracted";')).toEqual(closed);
    expect(cycleThrough('export * from "./extracted";')).toEqual(closed);
    expect(cycleThrough('import { helper } from "./extracted";')).toEqual(closed);
    // …and not for a re-export that is erased, which cannot hand anything an
    // undefined binding.
    expect(cycleThrough('export type { Helper } from "./extracted";')).toBeNull();
  });

  it("resolves a specifier the way the bundler does", () => {
    expect(resolveSpec("src/render/powerpoint.ts", "./lazy")).toBe("src/render/lazy.ts");
    expect(resolveSpec("src/render/powerpoint.ts", "../core/scene")).toBe("src/core/scene.ts");
    // Already has an extension — left alone, so it simply will not match a node.
    expect(resolveSpec("src/render/pptx-deck.ts", "../../skill/scripts/pptx-paint.mjs")).toBe(
      "skill/scripts/pptx-paint.mjs",
    );
  });
});

/**
 * THE HARNESS MUST STAY OUT OF WHAT A USER DOWNLOADS.
 *
 * `app.ts` loads `harness-ui.ts` with `import()` since 2026-09-29, which moved
 * ~13,400 lines — the Testing panel, `selftest.ts`, `host-probe.ts`,
 * `experiments.ts`, `core/demo.ts` and `crashlog.ts` — out of the pane's chunk
 * and into one a user's pane never fetches. Measured: 319,021 bytes to 164,912.
 *
 * ONE STATIC IMPORT ANYWHERE PUTS ALL OF IT BACK. Not partly: a static edge from
 * the product path to any of those six pulls the whole subgraph into the pane
 * chunk, and the only thing that would say so is the built bundle size, which
 * nothing in `npm test` looks at. Tree-shaking does not help — these are modules
 * with side-effectful top-level wiring, and Rollup keeps them.
 *
 * It belongs in THIS file because it is a fact about the import graph, and
 * because this file already reasons about the difference between a static edge
 * and a dynamic one — it deliberately ignores the latter, which is exactly why
 * the boundary it creates needs asserting from the other side.
 */
describe("the test harness is not in the product's static graph", () => {
  /** The six modules the harness chunk is made of. */
  const HARNESS = [
    "src/taskpane/harness-ui.ts",
    "src/taskpane/selftest.ts",
    "src/render/host-probe.ts",
    "src/render/experiments.ts",
    "src/core/demo.ts",
    "src/taskpane/crashlog.ts",
  ];

  it("is reachable from the pane only through a dynamic import", () => {
    // Everything in `src/` EXCEPT the harness itself — the six may of course
    // import each other, and `harness-ui.ts` imports the other five.
    const product = sourceFiles("src").filter((f) => !HARNESS.includes(f.split("\\").join("/")));
    const offenders: string[] = [];
    for (const file of product)
      for (const dep of runtimeImports(file)) if (HARNESS.includes(dep)) offenders.push(`${file} -> ${dep}`);
    expect(
      offenders,
      "a static import puts the whole test harness back into every user's bundle — ~13,400 lines, and " +
        "nothing in `npm test` measures the bundle, so this is the only thing that would say so. " +
        `Offending edges: ${offenders.join(", ")}`,
    ).toEqual([]);
  });

  it("would notice one, which is the half a sweep of nothing cannot prove", () => {
    // NON-VACUITY. The assertion above passes trivially if `runtimeImports` ever
    // stops returning anything, or if `HARNESS` is misspelled — both of which
    // leave it green forever. So the same machinery is pointed at an edge that
    // DOES exist: `harness-ui.ts` genuinely imports all five of the others.
    const fromPanel = runtimeImports("src/taskpane/harness-ui.ts");
    for (const m of HARNESS.filter((h) => h !== "src/taskpane/harness-ui.ts"))
      expect(fromPanel, `${m} is no longer part of the harness chunk — re-check the list above`).toContain(m);
  });
});
