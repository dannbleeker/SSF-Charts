import { describe, expect, it } from "vitest";
import { spawnSync } from "node:child_process";
import { copyFileSync, existsSync, mkdtempSync, statSync, writeFileSync } from "node:fs";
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

describe("a path that is not what the script needs", () => {
  it.each(["{}", "null", "not json"])("office-js-watch.mjs --from a page holding %s", (text) => {
    const r = run("office-js-watch.mjs", "--from", file("page.json", text));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("could not read");
    expect(r.stderr).not.toContain("    at ");
  });

  it("render-gallery.mjs given a file for its folder", () => {
    const r = run("render-gallery.mjs", file("taken.txt", ""));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("could not create");
    expect(r.stderr).not.toContain("    at ");
  });
});

describe("chart-sweep.mjs", () => {
  it.each([["--count", "abc"], ["--count", "0"], ["--from", "x"], ["--cuont", "3"], ["--seed"], ["extra"]])(
    "refuses %s %s instead of sweeping nothing, or everything",
    (...args) => {
      const r = run("chart-sweep.mjs", ...args);
      expect(r.status).toBe(2);
      expect(r.stderr).toContain("usage: node scripts/chart-sweep.mjs");
      expect(r.stderr).not.toContain("    at ");
    },
  );
  it.each([
    ["--baseline", "no-such-report.json"],
    ["--baseline", "package.json"],
  ])("refuses %s %s before it sweeps", (...args) => {
    const r = run("chart-sweep.mjs", "--count", "2", ...args);
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("could not read");
    expect(r.stderr).not.toContain("    at ");
  });
  it("says it could not write to an --out that is a file", () => {
    const r = run("chart-sweep.mjs", "--count", "2", "--out", "package.json");
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("could not write to");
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
  it("with --json prints JSON and nothing else, the unreadable file included", () => {
    const missing = join(dir, "missing.pptx");
    const r = run("validate-ooxml.mjs", "examples/showcase.pptx", missing, "--json");
    expect(r.status).toBe(2);
    const report = JSON.parse(r.stdout) as { file: string; unreadable?: string }[];
    expect(report.map((f) => f.file)).toEqual(["examples/showcase.pptx", missing]);
    expect(report[1].unreadable).toBeTruthy();
  });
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
    expect(bare.stderr.endsWith(none.stderr)).toBe(true);
    expect(bare.stderr).toContain("nothing to report");
  });

  it("says there is nothing to compare for a log with no run joined to a deck, exit 2", () => {
    const r = run("triage.mjs", "examples/showcase.pptx", file("norun.json", JSON.stringify({ build: "x" })));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("nothing to compare");
    expect(r.stdout).not.toContain("agree on every");
  });
});

describe("triage.mjs on an argument it cannot use", () => {
  it("names a word that is no run log, deck or folder, and still prints the usage when nothing else is left", () => {
    const r = run("triage.mjs", "notes.txt");
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("left out: notes.txt");
    expect(r.stderr).toContain("usage: node scripts/triage.mjs");
  });

  it("reads a deck whose extension is in capitals as a deck", () => {
    const deck = join(dir, "SHOWCASE.PPTX");
    copyFileSync("examples/showcase.pptx", deck);
    const r = run("triage.mjs", deck, file("norun-caps.json", JSON.stringify({ build: "x" })));
    expect(r.status).toBe(2);
    expect(r.stderr).toContain("nothing to compare");
    expect(r.stderr).not.toContain("left out");
  });
});

describe("an input file that is missing, no JSON or not the report the script reads", () => {
  it.each(["host-history", "host-regimes", "test-count", "mutation-triage"])(
    "is exit 2 and a sentence for %s",
    (name) => {
      for (const path of [join(dir, "missing.json"), file("garbage.json", "x"), file("empty.json", "{}")]) {
        const r = run(`${name}.mjs`, path);
        expect(r.status, path).toBe(2);
        expect(r.stderr).toMatch(/could not read|no round's answers/);
        expect(r.stderr).not.toContain("    at ");
      }
    },
  );
});

// @ts-expect-error — a plain .mjs tool, no types.
import { parseArgs } from "../scripts/cli-args.mjs";

describe("cli-args.mjs", () => {
  const DASH_HINT = "(a file name that starts with a dash goes after `--`)";
  const spec = { flags: { "--json": false, "--days": true }, min: 1, max: 2 };
  it("reads files and flags, a value after a space or an equals sign, and `--` as the end of the flags", () => {
    expect(parseArgs(["a", "--days=3", "--json"], spec)).toEqual({
      files: ["a"],
      flags: { "--days": "3", "--json": true },
    });
    expect(parseArgs(["--days", "3", "a", "--", "--json"], spec)).toEqual({
      files: ["a", "--json"],
      flags: { "--days": "3" },
    });
  });
  it("refuses what it does not know instead of letting it through", () => {
    expect(parseArgs(["a", "--day=3"], spec)).toEqual({ problem: `unknown argument: --day=3 ${DASH_HINT}` });
    expect(parseArgs(["a", "-x"], spec)).toEqual({ problem: `unknown argument: -x ${DASH_HINT}` });
    expect(parseArgs(["a", "-"], spec)).toEqual({ problem: `unknown argument: - ${DASH_HINT}` });
    expect(parseArgs(["a", "--", "-"], spec)).toEqual({ files: ["a", "-"], flags: {} });
    expect(parseArgs(["a", "--json=1"], spec)).toEqual({ problem: "--json takes no value" });
    expect(parseArgs(["a", "--days"], spec)).toEqual({ problem: "--days needs a value" });
    expect(parseArgs([], spec)).toEqual({ problem: "a file is needed" });
    expect(parseArgs(["a", "b", "c"], spec)).toEqual({ problem: "unexpected argument: c" });
    expect(parseArgs(["a", "-h"], spec)).toEqual({ help: true });
  });
});

describe("every tool script reads its command line the same way", () => {
  // Every one of these exits on `--help` or an unknown flag before it writes, polls, opens a browser or starts a round.
  const tools = [
    "await-deploy.mjs",
    "build-icons.mjs",
    "build-manifest.mjs",
    "build-showcase.mjs",
    "build-skill.mjs",
    "check-published-install.mjs",
    "cycle.mjs",
    "elements-probe.mjs",
    "experiment.mjs",
    "flaky.mjs",
    "gate.mjs",
    "host-diff.mjs",
    "host-history.mjs",
    "host-regimes.mjs",
    "issue-status.mjs",
    "mac-webkit.mjs",
    "mutation-scope.mjs",
    "mutation-triage.mjs",
    "office-js-watch.mjs",
    "pages-postbuild.mjs",
    "red-in-every-run.mjs",
    "render-gallery.mjs",
    "round.mjs",
    "rounds-gate.mjs",
    "salvage-crashed.mjs",
    "slide-provenance.mjs",
    "store-shots.mjs",
    "test-count.mjs",
    "textbox-cost-probe.mjs",
    "triage.mjs",
    "validate-ooxml.mjs",
    "verify-deck.mjs",
    "visible-charts.mjs",
  ];
  for (const script of tools) {
    it(`${script}: --help and -h print the usage on stdout and exit 0; an unknown flag exits 2 with the usage on stderr`, () => {
      for (const flag of ["--help", "-h"]) {
        const help = run(script, flag);
        expect(help.status, flag).toBe(0);
        expect(help.stdout).toContain(`usage: node scripts/${script}`);
        expect(help.stderr).toBe("");
      }
      const bad = run(script, "--no-such-flag");
      expect(bad.status).toBe(2);
      expect(bad.stderr).toContain("unknown argument: --no-such-flag");
      expect(bad.stderr).toContain(`usage: node scripts/${script}`);
      expect(bad.stderr).not.toContain("    at ");
    });
  }

  it("render-gallery.mjs makes no folder out of --help or a mistyped flag, and a typo of --check rewrites no file", () => {
    for (const flag of ["--help", "--hlep"]) {
      run("render-gallery.mjs", flag);
      expect(existsSync(flag), flag).toBe(false);
    }
    const before = ["manifest-prod.xml", "manifest-harness.xml", "assets/icon-80.png"].map((p) => statSync(p).mtimeMs);
    expect(run("build-manifest.mjs", "--chek").status).toBe(2);
    expect(run("build-icons.mjs", "--chek").status).toBe(2);
    expect(["manifest-prod.xml", "manifest-harness.xml", "assets/icon-80.png"].map((p) => statSync(p).mtimeMs)).toEqual(
      before,
    );
  });

  it("store-shots.mjs makes no folder of --help or a typo, and textbox-cost-probe.mjs takes only a whole number of repeats", () => {
    for (const flag of ["--help", "--hlep"]) {
      run("store-shots.mjs", flag);
      expect(existsSync(flag), flag).toBe(false);
    }
    expect(run("store-shots.mjs", "a", "b").stderr).toContain("unexpected argument: b");
    for (const bad of ["abc", "0", "2.5"]) {
      const r = run("textbox-cost-probe.mjs", bad);
      expect(r.status, bad).toBe(2);
      expect(r.stderr).toContain("repeats must be a whole number of 1 or more");
    }
  });

  it("salvage-crashed.mjs refuses a stray word and --into without a folder before it files anything", () => {
    expect(run("salvage-crashed.mjs", "stray").stderr).toContain("unexpected argument: stray");
    expect(run("salvage-crashed.mjs", "--into").stderr).toContain("--into needs a value");
  });

  it("await-deploy.mjs and cycle.mjs refuse a bad value or a stray word before they ask anyone or start a round", () => {
    for (const bad of ["abc", "0", "-3", "1.5"]) {
      const r = run("await-deploy.mjs", `--timeout-min=${bad}`);
      expect(r.status, bad).toBe(2);
      expect(r.stderr).toContain("--timeout-min needs a whole number of minutes");
    }
    expect(run("await-deploy.mjs", "stray").stderr).toContain("unexpected argument: stray");
    expect(run("cycle.mjs", "--dir").stderr).toContain("--dir needs a value");
    expect(run("round.mjs", "--fresh=1").stderr).toContain("--fresh takes no value");
    expect(run("round.mjs", "--archive").stderr).toContain("--archive needs a value");
  });

  it("mutation-scope.mjs takes --days=N, prints no scope for --help, and names a --since that is no commit", () => {
    expect(run("mutation-scope.mjs", "--days=3").status).toBe(0);
    expect(run("mutation-scope.mjs", "--days=abc").stderr).toContain("--days needs a whole number of days");
    expect(run("mutation-scope.mjs", "--help").stdout).not.toContain("src/core");
    const since = run("mutation-scope.mjs", "--since", "no-such-commit-anywhere");
    expect(since.status).toBe(2);
    expect(since.stderr).toContain(
      '--since needs a commit, a branch or a tag that this repository has, not "no-such-commit-anywhere"',
    );
    expect(since.stderr).not.toContain("    at ");
  });

  it("test-count.mjs, red-in-every-run.mjs and the others with a file to read say so when given none, exit 2", () => {
    for (const script of ["test-count.mjs", "red-in-every-run.mjs", "mutation-triage.mjs", "verify-deck.mjs"]) {
      const r = run(script);
      expect(r.status, script).toBe(2);
      expect(r.stderr).toContain("a file is needed");
    }
  });

  // Only arguments that are refused BEFORE the check goes to the network: this script asks GitHub when it runs.
  it("check-published-install.mjs refuses --repo with no value or no owner/name, before it asks anyone", () => {
    expect(run("check-published-install.mjs", "--repo").stderr).toContain("--repo needs a value");
    for (const repo of ["--repo=", "--repo=nope"]) {
      const r = run("check-published-install.mjs", repo);
      expect(r.status, repo).toBe(2);
      expect(r.stderr).toContain("--repo needs owner/name");
    }
    expect(run("check-published-install.mjs", "extra").stderr).toContain("unexpected argument: extra");
  });
});

// @ts-expect-error — a plain .mjs tool, no types.
import * as roundDriver from "../scripts/round.mjs";

describe("--retry and --dir, read in one place", () => {
  it("parseArgs refuses a value that is no whole number of 0 or more, for a flag listed as whole", () => {
    const spec = { flags: { "--retry": true }, whole: ["--retry"] };
    expect(parseArgs(["--retry=3"], spec)).toEqual({ files: [], flags: { "--retry": "3" } });
    expect(parseArgs(["--retry", "0"], spec)).toEqual({ files: [], flags: { "--retry": "0" } });
    for (const bad of ["x", "2.5", "-1", "", "1e3"])
      expect(parseArgs([`--retry=${bad}`], spec), bad).toEqual({
        problem: `--retry needs a whole number of 0 or more, not "${bad}"`,
      });
  });

  it("round.mjs and cycle.mjs refuse a --retry that is no whole number before anything starts", () => {
    for (const script of ["round.mjs", "cycle.mjs"]) {
      for (const bad of ["x", "2.5", "-1"]) {
        const r = run(script, "--retry", bad);
        expect(r.status, `${script} ${bad}`).toBe(2);
        expect(r.stderr).toContain("--retry needs a whole number of 0 or more");
      }
    }
  });

  it("main reads --dir=X and --retry=N like --dir X, and refuses a bad --retry without an attempt", async () => {
    const parent = mkdtempSync(join(tmpdir(), "pc-round-dir-"));
    const made = join(parent, "session");
    let attempts = 0;
    const deps = {
      run: () => ({ stdout: "", status: 0 }),
      head: "abc1234",
      attempt: async () => {
        attempts++;
        return { code: 0, reason: "checked" };
      },
      write: () => {},
      readSession: () => null,
    };
    expect(await roundDriver.main(["--check", `--dir=${made}`, "--retry=0"], deps)).toBe(0);
    expect(existsSync(made), "the folder given as --dir=X is the session folder").toBe(true);
    expect(attempts).toBe(1);
    expect(await roundDriver.main(["--check", "--retry=2.5"], deps)).toBe(2);
    expect(await roundDriver.main(["--check", "--bogus"], deps)).toBe(2);
    expect(attempts, "a refused command line starts no attempt").toBe(1);
  });
});
