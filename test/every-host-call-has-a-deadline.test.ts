import { readdirSync, readFileSync } from "node:fs";
import ts from "typescript";
import { expect, it } from "vitest";

/**
 * PowerPoint can leave a call unanswered, neither done nor refused, and a wait without an end leaves the pane on "Working…". So every
 * `….sync()` stands inside a call that puts a deadline on it, whatever its context is called and whatever else its function bounds.
 */
const BOUNDS = new Set(["boundedRun", "withTimeout", "withTimeoutOrVerify"]);

/** Where the deadline stands around the call instead. The self-test's probes are not in the product, and end with their run. */
const ELSEWHERE = new Set([
  "host-deadline.ts bareSync",
  "view-settle.ts syncViewMove", // its own callers are looked at below
  "selection-read.ts readSelectedCarriers", // both its callers are a `boundedRun`
  "selection-read.ts lookInUserGroups", // its one caller is a `boundedRun`
  "slide-size.ts readExportedSize", // given up on by its caller a few lines on, and a late answer is still used
]);
const HARNESS = new Set(["experiments.ts", "host-probe.ts"]);

/** The function `sync` stands in, or undefined when a call on the way out bounds it. */
function unboundedIn(node: ts.Node): string | undefined {
  for (let at = node.parent; at; at = at.parent) {
    if (ts.isCallExpression(at) && BOUNDS.has(at.expression.getText())) return undefined;
    if (ts.isFunctionDeclaration(at)) return at.name?.text;
  }
  return "(top level)";
}

it("no part of the renderer waits for PowerPoint without an end", () => {
  const bare: string[] = [];
  for (const f of readdirSync("src/render").filter((name) => name.endsWith(".ts") && !HARNESS.has(name))) {
    const file = ts.createSourceFile(f, readFileSync(`src/render/${f}`, "utf8"), ts.ScriptTarget.ES2020, true);
    const walk = (node: ts.Node): void => {
      if (ts.isCallExpression(node) && /\.sync$|^syncViewMove$/.test(node.expression.getText())) {
        const where = unboundedIn(node);
        if (where && !ELSEWHERE.has(`${f} ${where}`)) bare.push(`${f} ${where}`);
      }
      ts.forEachChild(node, walk);
    };
    walk(file);
  }
  expect(bare).toEqual([]);
});
