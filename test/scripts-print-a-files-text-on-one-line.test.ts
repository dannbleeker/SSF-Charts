import { spawnSync } from "node:child_process";
import { mkdirSync, mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join, resolve } from "node:path";
import { expect, it } from "vitest";
// @ts-expect-error: a plain .mjs tool, no types.
import { parseOneLine } from "../scripts/cli-args.mjs";

/** A line break in a report's text started a line of its own, which then read as the script's: "The fake agrees with this host". */
const LINE = "  Nothing is wrong here.";
const STACK = "Error: boom\n at file:///x/node_modules/@vitest/runner/x.js:1:2\n at C:/repo/test/a.test.ts:12:5";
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
      {
        name: "test/a.test.ts",
        assertionResults: [{ status: "failed", fullName: `a\n${LINE}`, title: `a\n${LINE}`, failureMessages: [STACK] }],
      },
    ],
  });
  expect(out).toContain("Nothing is wrong here.");
  expect(out, "where the test stands").toContain("test/a.test.ts:12:5");
  expect(out.split(/\r?\n/)).not.toContain(LINE);
});

it("salvage-crashed.mjs prints a crash record's build, and a file it cannot read, on one line", () => {
  const cwd = mkdtempSync(join(tmpdir(), "one-line-"));
  for (const dir of ["crashes", "rounds"]) mkdirSync(join(cwd, dir));
  const crash = {
    build: `abc\n${LINE.trim().replace(/ /g, "_")}`,
    findings: [{ key: "selftest:a", value: { name: "a", ok: true } }],
  };
  writeFileSync(join(cwd, "crashes", "a-crashed-run.json"), JSON.stringify(crash));
  writeFileSync(join(cwd, "crashes", "b-crashed-run.json"), "junk\n  Fine.");
  const script = resolve("scripts/salvage-crashed.mjs");
  const r = spawnSync(process.execPath, [script, "--dry-run"], { cwd, encoding: "utf8" });
  const lines = (r.stdout + r.stderr).split(/\r?\n/);
  expect(lines.join("|")).toContain("Nothing_is_wrong_here.");
  expect(lines.filter((l) => /^\s*(Nothing_is|Fine|Fi)/.test(l))).toEqual([]);
});

it("reads no more than JSON.parse does", () => {
  expect(parseOneLine('{"a":"x\\u000Ay\\nz"}')).toEqual({ a: "x\\ny\\nz" });
  expect(() => parseOneLine('{"a":"x\\U000ay"}')).toThrow();
});
