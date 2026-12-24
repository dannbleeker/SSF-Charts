import { describe, expect, it } from "vitest";
// A NAMESPACE IMPORT, destructured, and this is the fifth time in this repo that
// the alternative has been paid for. `@ts-expect-error` covers exactly the next
// LINE, so adding `MUTATED` and `MUTATED_ROOTS` to a named list pushed the
// statement over the print width, prettier wrapped it, the `from` clause moved
// four lines down off the directive, and `tsc` went red while the suite stayed
// green. A namespace import is one line whatever is destructured off it.
// @ts-expect-error — plain .mjs tools, no types.
import * as scope from "../scripts/mutation-scope.mjs";
const { MUTATED, MUTATED_ROOTS, mergeRanges, onlyMutated, rangesFromDiff, toMutateArg } = scope;
// @ts-expect-error — as above.
import { KNOWN_SURVIVORS, reportBody, scoreByFile, survivorsOf } from "../scripts/mutation-triage.mjs";

/**
 * The mutation job has never produced a report. Four runs were killed at
 * GitHub's 6h ceiling and five failed outright; Monday's left the arithmetic
 * behind — 3,254 of 18,724 mutants in 5h49m, so ~33 hours at that rate against
 * a 6 hour limit, with 671 survivors already.
 *
 * So the run is scoped to the week's diff, and these are the two pure halves of
 * that: which lines to mutate, and which survivors nobody has ruled on. Both
 * are tested without Stryker, because neither can be exercised by running the
 * job — it does not finish.
 */

describe("choosing what to mutate from a diff", () => {
  it("takes the + side of a hunk, which is the only side a mutation range can mean", () => {
    // `-` counts describe the file as it WAS. Mutating those line numbers would
    // point at whatever now happens to sit there.
    const diff = ["+++ b/src/core/chart.ts", "@@ -10,8 +12,3 @@", "+ a", "@@ -40 +50,2 @@", "+ b"].join("\n");
    expect(rangesFromDiff(diff)).toEqual([
      { file: "src/core/chart.ts", start: 12, end: 14 },
      { file: "src/core/chart.ts", start: 50, end: 51 },
    ]);
  });

  it("reads a missing count as one line, not zero", () => {
    // `@@ -5 +7 @@` is a single-line hunk. Defaulting to 0 would drop it.
    expect(rangesFromDiff("+++ b/src/core/a.ts\n@@ -5 +7 @@")).toEqual([{ file: "src/core/a.ts", start: 7, end: 7 }]);
  });

  it("contributes nothing for a pure deletion", () => {
    // `+0` means the new file gained no lines here, so there is nothing to mutate.
    expect(rangesFromDiff("+++ b/src/core/a.ts\n@@ -5,4 +7,0 @@")).toEqual([]);
  });

  it("ignores a deleted file", () => {
    expect(rangesFromDiff("+++ b/dev/null\n@@ -1,5 +0,0 @@")).toEqual([]);
  });

  it("keeps only what stryker.config.json actually mutates", () => {
    const rs = [
      { file: "src/core/chart.ts", start: 1, end: 2 },
      { file: "scripts/round-pools.mjs", start: 1, end: 2 },
      { file: "src/core/types.ts", start: 1, end: 2 },
      { file: "src/core/samples.ts", start: 1, end: 2 },
      { file: "src/render/powerpoint.ts", start: 1, end: 2 },
      { file: "scripts/triage.mjs", start: 1, end: 2 },
      { file: "test/chart.test.ts", start: 1, end: 2 },
    ];
    // types.ts and samples.ts carry `!` negations in `mutate`; render/ and test/
    // are outside it. Mutating any of them would instrument a file Stryker was
    // never told to touch, and the ranges would be silently ignored.
    //
    // `scripts/round-pools.mjs` was added on 2026-09-29 and is the reason the
    // pooled readers were split out of `triage.mjs` at all — see that file's
    // header. `triage.mjs` itself stays out: it reads the archive off disk, so
    // its own tests cannot run in Stryker's sandbox.
    expect(onlyMutated(rs).map((r: { file: string }) => r.file)).toEqual([
      "src/core/chart.ts",
      "scripts/round-pools.mjs",
    ]);
  });

  /**
   * THE REGEX AND THE GIT PATHSPEC HAVE TO AGREE, AND THEY DID NOT.
   *
   * `main()` ran `git diff … -- "src/core"` with the path hardcoded, while the
   * filter was `MUTATED`. So widening `MUTATED` — or `stryker.config.json`'s
   * `mutate`, which the CLI `--mutate` overrides anyway — reached a diff that
   * could not contain the new file. The scope would come back empty, the job
   * would print "no changes", and the module would never be mutated once.
   *
   * A green run that measures nothing is the exact failure the whole extraction
   * was done to end, so it gets a test rather than a comment.
   */
  it("diffs every root the filter is willing to mutate", () => {
    for (const root of MUTATED_ROOTS as string[]) {
      // A file directly under the root — for a root that IS a file, itself.
      const sample = /\.(ts|mjs|js)$/.test(root) ? root : `${root}/sample.ts`;
      expect(MUTATED.test(sample), `${root} is in the git pathspec but ${sample} is not mutated`).toBe(true);
    }
    // And the other direction, for the two that matter today: nothing the filter
    // accepts may sit outside every root, or its changes never reach the diff.
    for (const f of ["src/core/chart.ts", "scripts/round-pools.mjs"])
      expect(
        (MUTATED_ROOTS as string[]).some((r) => f === r || f.startsWith(`${r}/`)),
        `${f} is mutated but no git pathspec would ever show its diff`,
      ).toBe(true);
  });

  it("refuses a file name that is not plain path characters, since the scope reaches a shell", () => {
    for (const name of [
      'src/core/a"b.ts',
      "src/core/$(id).ts",
      "src/core/a b.ts",
      "src/core/a;b.ts",
      "src/core/`x`.ts",
    ])
      expect(MUTATED.test(name), name).toBe(false);
    expect(MUTATED.test("src/core/sub-dir/chart_2.ts")).toBe(true);
  });

  it("merges hunks that are close, so one edited function is one range", () => {
    const rs = [
      { file: "a.ts", start: 10, end: 12 },
      { file: "a.ts", start: 15, end: 16 },
      { file: "a.ts", start: 90, end: 90 },
    ];
    expect(mergeRanges(rs)).toEqual([
      { file: "a.ts", start: 10, end: 16 },
      { file: "a.ts", start: 90, end: 90 },
    ]);
  });

  it("formats the spelling Stryker's mutate accepts", () => {
    expect(toMutateArg([{ file: "src/core/chart.ts", start: 120, end: 160 }])).toBe("src/core/chart.ts:120-160");
  });

  it("produces nothing at all when no mutated file changed", () => {
    // The workflow reads empty as "quiet week, exit after the dry run". An
    // accidental "" entry would become `--mutate ""` and mutate everything.
    expect(toMutateArg(mergeRanges(onlyMutated(rangesFromDiff("+++ b/docs/README.md\n@@ -1 +1,3 @@"))))).toBe("");
  });
});

describe("deciding which survivors are news", () => {
  const report = {
    files: {
      "src/core/chart.ts": {
        mutants: [
          { status: "Survived", mutatorName: "EqualityOperator", location: { start: { line: 12 } }, replacement: ">" },
          { status: "Killed", mutatorName: "BooleanLiteral", location: { start: { line: 20 } } },
          { status: "Timeout", mutatorName: "ArithmeticOperator", location: { start: { line: 30 } } },
          { status: "Ignored", mutatorName: "StringLiteral", location: { start: { line: 40 } } },
        ],
      },
    },
  };

  it("finds only the survivors, keyed file:line:mutator", () => {
    expect(survivorsOf(report)).toEqual([
      {
        key: "src/core/chart.ts:12:EqualityOperator",
        file: "src/core/chart.ts",
        line: 12,
        mutator: "EqualityOperator",
        replacement: ">",
      },
    ]);
  });

  it("counts a Timeout as killed and drops Ignored from the denominator", () => {
    // A timed-out mutant WAS caught — the suite hung on it rather than passing.
    // An ignored one was never run, so scoring it would move the percentage
    // without anyone changing a test.
    expect(scoreByFile(report)).toEqual([{ file: "src/core/chart.ts", killed: 2, total: 3, pct: 66.7 }]);
  });

  it("holds only rulings: a well-formed key and a reason, never a bare ok", () => {
    // It was empty on purpose until there was a real report to rule on (#723, 2026-12-23). An entry made
    // without a decision silences a finding nobody looked at, so the value must say what was decided.
    for (const [key, why] of Object.entries(KNOWN_SURVIVORS)) {
      expect(key, "key is file:line:mutator").toMatch(/^[\w./-]+:\d+:[A-Za-z]+$/);
      expect(String(why).length, `${key} has no reason`).toBeGreaterThan(40);
    }
  });

  it("says how many survived as well as how many are new", () => {
    const body = reportBody([{ key: "a:1:X", replacement: "y" }], [{ key: "a:1:X" }, { key: "b:2:Y" }], []);
    expect(body).toContain("1 surviving mutant(s) nobody has ruled on, of 2");
    expect(body).toContain("no exposure");
  });

  it("warns that a single overall percentage is not the finding", () => {
    // The run mutates only the week's diff, so the headline score moves with
    // the size of the diff and means nothing across weeks.
    const body = reportBody([], [], [{ file: "a.ts", killed: 1, total: 4, pct: 25 }]);
    expect(body).toMatch(/single overall percentage is not/);
  });
});
