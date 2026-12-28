import { readdirSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";

/**
 * PowerPoint can leave a call unanswered, neither done nor refused, and a wait without an end leaves the pane on "Working…". A bare
 * `await context.sync()` stands only in a function that is itself bounded as a whole, or in the two that make the bounded ones.
 */
const BOUNDED = /\b(boundedRun|withTimeout|withTimeoutOrVerify)\(/;
const MAKERS = new Set(["syncViewMove", "bareSync"]);

it("no function of the renderer waits for PowerPoint without an end", () => {
  const bare = readdirSync("src/render")
    .filter((f) => f.endsWith(".ts"))
    .flatMap((f) =>
      readFileSync(`src/render/${f}`, "utf8")
        .split(/^(?=(?:export )?(?:async )?function )/m)
        .filter((part) => /^\s*await \w*[cC]ontext\.sync\(\);/m.test(part) && !BOUNDED.test(part))
        .map((part) => /function (\w+)/.exec(part)?.[1] ?? "")
        .filter((name) => !MAKERS.has(name))
        .map((name) => `${f} ${name}`),
    );
  expect(bare).toEqual([]);
});
