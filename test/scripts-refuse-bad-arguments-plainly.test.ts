import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { mkdtempSync, writeFileSync } from "node:fs";
import { tmpdir } from "node:os";
import { join } from "node:path";

/**
 * The repo's command-line tools, on an argument they cannot use: a usage line and exit 2 (never a stack trace, never exit
 * 0, never a quiet fallback), and `--help` is the one way to ask for the usage and succeed.
 */
const run = (script: string, ...args: string[]) =>
  spawnSync(process.execPath, [`scripts/${script}`, ...args], { encoding: "utf8", timeout: 60_000 });
const dir = mkdtempSync(join(tmpdir(), "pc-cli-"));
const file = (name: string, text: string) => {
  const p = join(dir, name);
  writeFileSync(p, text);
  return p;
};

describe("a tool given no files", () => {
  for (const script of ["flaky.mjs", "host-history.mjs", "host-regimes.mjs"]) {
    it(`${script} prints its usage and exits 2, and --help exits 0`, () => {
      const none = run(script);
      expect(none.status).toBe(2);
      expect(none.stderr).toContain(`usage: node scripts/${script}`);
      expect(none.stderr).not.toContain("    at ");
      const help = run(script, "--help");
      expect(help.status).toBe(0);
      expect(help.stdout).toContain(`usage: node scripts/${script}`);
    });
  }

  it("flaky.mjs names a report it cannot read, exit 2", () => {
    const r = run("flaky.mjs", file("a.json", "{}"), join(dir, "missing.json"));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("could not read");
    expect(r.stderr).not.toContain("    at ");
  });
});

describe("mutation-scope.mjs --days", () => {
  for (const days of ["abc", "0", "-5", "1.5", ""]) {
    it(`refuses ${JSON.stringify(days)} instead of reading it as 7`, () => {
      const r = run("mutation-scope.mjs", "--days", days);
      expect(r.status).toBe(2);
      expect(r.stderr).toContain("--days needs a whole number of days");
    });
  }
  it("refuses --days with nothing after it", () => {
    const r = run("mutation-scope.mjs", "--days");
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("--days needs a value");
  });
  it("takes a whole number", () => {
    expect(run("mutation-scope.mjs", "--days", "3").status).toBe(0);
  });
});

describe("validate-ooxml.mjs on a file it cannot read", () => {
  it("says so and exits 2, for a missing file and for one that is no zip", () => {
    for (const path of [join(dir, "missing.pptx"), file("not-a-zip.pptx", "not a zip")]) {
      const r = run("validate-ooxml.mjs", path);
      expect(r.status, path).toBe(2);
      expect(r.stderr).toContain("could not be read");
      expect(r.stderr).not.toContain("schema finding");
    }
  });
});

describe("triage.mjs", () => {
  it("has one usage text, whichever way it is reached", () => {
    const none = run("triage.mjs");
    const bare = run("triage.mjs", file("bare.json", JSON.stringify({ build: "x" })));
    expect(none.status).toBe(2);
    expect(bare.status).toBe(2);
    expect(bare.stderr).toBe(none.stderr);
  });

  it("says there is nothing to compare for a log with no run joined to a deck, exit 2", () => {
    const r = run("triage.mjs", "examples/showcase.pptx", file("norun.json", JSON.stringify({ build: "x" })));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("nothing to compare");
    expect(r.stdout).not.toContain("agree on every");
  });
});
