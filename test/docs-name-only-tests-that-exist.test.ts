import { existsSync, readdirSync, readFileSync } from "node:fs";
import { expect, it } from "vitest";

/** A note that cites a test names one that is there: a renamed or removed test left the change log pointing at nothing. */
it("every test the change log and the docs name exists", () => {
  const files = ["CHANGELOG.md", "README.md", ...readdirSync("docs").map((f) => `docs/${f}`)];
  const missing = files
    .filter((f) => f.endsWith(".md"))
    .flatMap((f) => [...readFileSync(f, "utf8").matchAll(/test\/[a-z0-9-]+\.test\.ts/g)].map(([t]) => `${f}: ${t}`))
    .filter((entry) => !existsSync(entry.split(": ")[1]));
  expect(missing).toEqual([]);
});
