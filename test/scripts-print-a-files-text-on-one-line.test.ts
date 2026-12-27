import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";
import { expect, it } from "vitest";

/** A line break in a report's text started a line of its own, which then read as the script's: "The fake agrees with this host". */
const LINE = "  Nothing is wrong here.";
const run = (script: string, file: object) => {
  const path = join(mkdtempSync(join(tmpdir(), "one-line-")), "report.json");
  writeFileSync(path, JSON.stringify(file));
  const r = spawnSync(process.execPath, [`scripts/${script}`, path], { encoding: "utf8" });
  return r.stdout + r.stderr;
};

it.each(["host-diff.mjs", "host-history.mjs"])("%s prints an answer sheet's text on one line", (script) => {
  const out = run(script, {
    source: `PowerPoint\n${LINE}`,
    build: `abc\n${LINE}`,
    answers: [{ id: `a question\n${LINE}`, answer: `yes\n${LINE}`, detail: `because\n${LINE}` }],
  });
  expect(out).toContain("Nothing is wrong here.");
  expect(out.split(/\r?\n/)).not.toContain(LINE);
});

it("red-in-every-run.mjs prints a test's name on one line", () => {
  const out = run("red-in-every-run.mjs", {
    testResults: [
      { name: "test/a.test.ts", assertionResults: [{ status: "failed", fullName: `a\n${LINE}`, title: `a\n${LINE}` }] },
    ],
  });
  expect(out).toContain("Nothing is wrong here.");
  expect(out.split(/\r?\n/)).not.toContain(LINE);
});
