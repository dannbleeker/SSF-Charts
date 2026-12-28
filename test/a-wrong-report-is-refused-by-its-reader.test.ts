import { spawnSync } from "node:child_process";
import { mkdtempSync, rmSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { describe, expect, it } from "vitest";

/**
 * Two report readers looked at the container only: a list of something else was "checked" and found clean, and a list with a
 * null in it ended in a stack trace. The items are looked at too, and the script says that it could not read the file.
 */
describe("a file that is not the report a script reads", () => {
  it.each([
    ["office-js-watch.mjs", ["--from"], [null]],
    ["office-js-watch.mjs", ["--from"], [{ kind: "pie", title: "A chart" }]],
    ["mutation-triage.mjs", [], { files: { a: { mutants: [null] } } }],
    ["mutation-triage.mjs", [], { files: { a: null } }],
  ])("%s %j refuses %j with a sentence", (script, args, content) => {
    const dir = mkdtempSync(join(tmpdir(), "ssf-report-"));
    try {
      const file = join(dir, "report.json");
      writeFileSync(file, JSON.stringify(content));
      const run = spawnSync(process.execPath, [join("scripts", script), ...args, file], { encoding: "utf8" });
      expect(run.stderr).toMatch(/^could not read .*: it holds no list of (issues|mutants)\s*$/);
      expect(run.status).toBe(2);
    } finally {
      rmSync(dir, { recursive: true, force: true });
    }
  });
});
