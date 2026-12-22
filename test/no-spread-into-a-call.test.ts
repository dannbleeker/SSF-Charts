import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync } from "node:fs";
import { join } from "node:path";
import ts from "typescript";

/**
 * NOTHING IN `src/` SPREADS AN ARRAY INTO `push`, `Math.max` OR `Math.min`.
 *
 * `f(...arr)` passes one call ARGUMENT per element, and V8 refuses a call past
 * ~1.2x10^5 arguments with `RangeError: Maximum call stack size exceeded`. In a
 * charting engine nearly every array scales with the data (cells, nodes,
 * shapes), so "this one is small" is a claim the next feature quietly breaks:
 * connectors on a stacked chart handed 10^6 nodes to one `push` and `buildChart`
 * threw. It had been fixed for the min/max folds (`maxOf` / `minOf`) and for
 * three `push` sites, one file at a time, each time leaving the siblings.
 *
 * So the rule is a test, and it has no allow-list: use `pushAll(dst, src)`,
 * `maxOf(arr)` or `minOf(arr)` from `src/core/agg.ts` (they cost nothing on a
 * short array). Read from the syntax tree, not the text, so a comment that
 * explains the rule, or a string, cannot trip it and a spread split over
 * several lines cannot hide from it.
 *
 * Not covered, on purpose: array and object literals (`[...a, ...b]`, `{...o}`
 * copy; they pass no arguments) and a spread of a fixed-size tuple into a
 * function (`niceTicks(...domain, 5)`, `onNote(...note)`), whose length is the
 * type's, not the data's.
 */

function sourceFiles(dir = "src"): string[] {
  const out: string[] = [];
  for (const e of readdirSync(dir, { withFileTypes: true })) {
    const p = join(dir, e.name);
    if (e.isDirectory()) out.push(...sourceFiles(p));
    else if (/\.ts$/.test(e.name)) out.push(p);
  }
  return out;
}

/** The calls whose argument list is the problem: a name's last segment, or the whole `Math.x`. */
const FORBIDDEN =
  /^(?:.*\.)?(?:push|unshift|splice|concat)$|^Math\.(?:max|min|hypot)$|^String\.fromCharCode$|^String\.fromCodePoint$/;

/** Every `callee(...spread)` in `text`, as "line: callee(...expr)". */
function spreadCalls(file: string, text: string): string[] {
  const sf = ts.createSourceFile(file, text, ts.ScriptTarget.Latest, true);
  const found: string[] = [];
  const visit = (n: ts.Node): void => {
    if (ts.isCallExpression(n) && FORBIDDEN.test(n.expression.getText().replace(/\?\./g, "."))) {
      for (const a of n.arguments) {
        if (!ts.isSpreadElement(a)) continue;
        const line = sf.getLineAndCharacterOfPosition(a.getStart()).line + 1;
        found.push(
          `${file.replace(/\\/g, "/")}:${line}: ${n.expression.getText()}(${a.getText().replace(/\s+/g, " ").slice(0, 60)})`,
        );
      }
    }
    ts.forEachChild(n, visit);
  };
  visit(sf);
  return found;
}

describe("no spread of an array into a call in src/", () => {
  it("the detector sees every spelling (so a clean src/ means something)", () => {
    const sample = [
      "nodes.push(...a);",
      "nodes.push(\n  ...a,\n  ...b,\n);",
      "sink?.push(...a);",
      "this.items.unshift(...a);",
      "Math.max(0, ...xs);",
      "Math.min(...xs.map((x) => x.y));",
      "String.fromCharCode(...bytes);",
      "xs.splice(1, 0, ...more);",
      "xs.concat(...lists);",
    ].join("\n");
    expect(spreadCalls("sample.ts", sample)).toHaveLength(10);
  });

  it("the detector leaves literals, tuples and comments alone", () => {
    const sample = [
      "// nodes.push(...a); Math.max(...a)",
      "const s = 'Math.max(...a)';",
      "const c = [...a, ...b];",
      "const o = { ...p, ...q };",
      "niceTicks(...domain, 5);",
      "nodes.push(a, b);",
      "Math.max(0, maxOf(xs));",
    ].join("\n");
    expect(spreadCalls("sample.ts", sample)).toEqual([]);
  });

  it("src/ has none: use pushAll / maxOf / minOf from src/core/agg.ts", () => {
    const offenders = sourceFiles().flatMap((f) => spreadCalls(f, readFileSync(f, "utf8")));
    expect(offenders).toEqual([]);
  });
});
