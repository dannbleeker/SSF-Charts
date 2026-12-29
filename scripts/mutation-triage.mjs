/**
 * WHICH SURVIVING MUTANTS NOBODY HAS RULED ON YET.
 *
 * A surviving mutant is a line this repo changed and no test noticed (one a test
 * ran and let through, or `NoCoverage`: one no test ran at all) — which is
 * the question `stryker.config.json` says the job exists to ask: "Which
 * assertions are decorative? ... Three guards in one session turned out to pass
 * against the code they were written to catch. Nobody has ever checked the other
 * two thousand."
 *
 * **`KNOWN_SURVIVORS` IS THE LOAD-BEARING HALF**, exactly as `KNOWN_ISSUES` is
 * for the office-js sweep, and for the reason that file states outright:
 * without it "the sweep reports the same twenty issues forever and is ignored
 * within a month". With it the report is precisely "here is something nobody
 * here has looked at".
 *
 * A surviving mutant is not automatically a defect. Three honest reasons to
 * keep one, and recording WHICH is the point:
 *
 *   equivalent   the mutant cannot change observable behaviour. `>=` to `>` on
 *                a loop bound that a later clamp makes unreachable is the
 *                classic, and `src/core` is full of shrink-to-fit loops.
 *   unasserted   the behaviour is real but deliberately not asserted — a
 *                cosmetic default nothing depends on.
 *   accepted     a genuine gap somebody decided not to close, with the reason.
 *
 * "No exposure" is a legitimate entry and an important one: it records that
 * somebody checked, which is otherwise indistinguishable from nobody looking.
 *
 * Usage:  node scripts/mutation-triage.mjs reports/mutation/mutation.json
 * Exit:   0 nothing new · 3 at least one survivor nobody has ruled on
 *         · 2 the report could not be read
 *
 * 3 IS THE FINDING, matching `flaky.mjs` and `check-published-install.mjs`, so
 * the workflow must wrap the call in `set +e` or the step dies on the one
 * outcome the job exists to produce.
 */

import { readFileSync } from "node:fs";
import { isMain } from "./is-main.mjs";
import { listOf, readArgs, readInput } from "./cli-args.mjs";
import { firstChars, inertTitle } from "./inert.mjs";

/**
 * Survivors already ruled on, keyed `file:line:mutatorName`.
 *
 * The value is WHAT WAS DECIDED and why — never a bare "ok". A key met in a
 * future report can then be traced to a decision without re-deriving it.
 *
 * EMPTY ON PURPOSE, 2026-09-17. The job has produced zero reports in its life —
 * four runs killed at GitHub's 6h ceiling and five outright failures — so there
 * is not one real survivor to seed this with. Filling it from guesses would be
 * worse than leaving it bare: every guessed entry silences a finding nobody
 * looked at, which is the exact failure the table exists to prevent.
 */
export const KNOWN_SURVIVORS = {
  // RULED ON 2026-12-23 (#723), `poolSettleAsks` in scripts/round-pools.mjs. 29 survived; 16 were killed by new
  // tests in test/triage.test.ts (describe "poolSettleAsks: what the settle-ask counters say about a round"),
  // each proven by applying the mutation by hand and seeing that test go red. The 13 below are EQUIVALENT: no
  // input can tell them from the original, and each was applied by hand and left the whole file green. Keys carry
  // the line, so an edit above them re-files them as new, which is the table working as designed.
  //
  // THE SHARED PROOF. Entries are read twice, by two loops over the same `all`. The first loop (line ~2475)
  // reads `e.message` and `e.data?.charts` WITHOUT `?.`, so a null or undefined entry throws there before the
  // second loop starts; in the second loop an entry is therefore always an object, and `?.` on it is dead. A
  // settle entry is the stronger case: it got past a regex on `e.message`, so it is an object by construction.
  "scripts/round-pools.mjs:2528:ArrayDeclaration":
    'equivalent. `?? []` becomes `?? ["Stryker was here"]`, a one-element list whose element is a string; every use of an element reads `.message`, which is undefined on a string, so `String(undefined ?? "")` is "", matches none of the regexes, and the entry is skipped in both loops. Covered and surviving (a round with no trace is in the tests).',
  "scripts/round-pools.mjs:2529:EqualityOperator":
    'equivalent. `i <= es.length` reads `es[es.length]`, undefined; `e?.message` gives "", which does not match /settle delay/, so the loop `continue`s. The one extra pass does nothing.',
  "scripts/round-pools.mjs:2531:OptionalChaining":
    "equivalent, both mutants (`e.message`, `e.scope`). `e.message`: e is never null here (shared proof). `e.scope` is evaluated only when the left side of `||` was false, i.e. the message matched, so e is an object.",
  "scripts/round-pools.mjs:2531:StringLiteral":
    'equivalent for `?? ""` -> `?? "Stryker was here!"`: a fallback that matches /settle delay/ in neither spelling. NOTE THE KEY IS SHARED with the `"error"` -> `""` mutant on the same line, which IS killed (test: "does not take a failed sync\'s error line for an ask, whatever data it carries"); if that one ever returns here, this entry is hiding it, so check the replacement text.',
  "scripts/round-pools.mjs:2532:OptionalChaining":
    "equivalent for `e?.data` -> `e.data` (e is an object, it matched /settle delay/). NOTE THE KEY IS SHARED with `e?.data?.attempt` -> `e?.data.attempt`, which IS killed (a settle line with no `data` must count as unlabelled, not throw); if that one returns, check the replacement text.",
  "scripts/round-pools.mjs:2541:EqualityOperator":
    'equivalent. `j <= es.length` reads `es[es.length]`, undefined; `es[j]?.message` gives "", which matches no break pattern and no outcome pattern, so nothing is booked.',
  "scripts/round-pools.mjs:2542:OptionalChaining":
    "equivalent. `es[j].message`: j < es.length and entries are never null (shared proof).",
  "scripts/round-pools.mjs:2542:StringLiteral":
    'equivalent. A "Stryker was here!" fallback matches none of the break or outcome patterns, exactly as "" does.',
  "scripts/round-pools.mjs:2570:OptionalChaining": "equivalent. `e.message`: the entry is never null (shared proof).",
  "scripts/round-pools.mjs:2570:StringLiteral":
    'equivalent. A "Stryker was here!" fallback does not match /after its tags, the loose chart\'s slide lists/, as "" does not.',
  "scripts/round-pools.mjs:2571:OptionalChaining":
    "equivalent for `e?.data` -> `e.data` (the entry matched the look message, so it is an object). SHARED KEY with `e?.data?.oursListed` -> `e?.data.oursListed`, which IS killed (a look with no `data` is counted and names nothing); check the replacement text.",
  "scripts/round-pools.mjs:2572:OptionalChaining":
    "equivalent for `e?.data` -> `e.data`, as on 2571. SHARED KEY with `e?.data?.oursKnown` -> `e?.data.oursKnown`, which IS killed by the same test; check the replacement text.",
};

/**
 * The two statuses that mean "the engine changed this line and no test noticed".
 *
 * `Survived`: tests ran the line and none failed. `NoCoverage`: no test ran it at
 * all. `stryker.config.json` sets `coverageAnalysis: "perTest"`, under which a
 * non-static mutant that no test covers is reported `NoCoverage` and never run,
 * so it is the status a week of NEW code with no tests produces. It was dropped
 * here, which made "0 surviving mutant(s) nobody has ruled on" and exit 0 the
 * report for exactly that week — while `scoreByFile` in the same file counted
 * those mutants as unkilled, so the same report showed `new-feature.ts` at 0 of 2
 * under a headline of nothing found. Stryker's own clear-text reporter lists the
 * two together as undetected.
 */
const UNDETECTED = new Set(["Survived", "NoCoverage"]);

/** Stryker's json report -> the surviving mutants, flattened and keyed. */
export function survivorsOf(report) {
  const files = report?.files ?? {};
  const out = [];
  for (const [path, entry] of Object.entries(files)) {
    for (const m of entry?.mutants ?? []) {
      if (!UNDETECTED.has(m?.status)) continue;
      const line = m?.location?.start?.line ?? 0;
      out.push({
        key: `${path}:${line}:${m.mutatorName ?? "?"}`,
        file: path,
        line,
        mutator: m.mutatorName ?? "?",
        replacement: firstChars(String(m.replacement ?? ""), 80),
        // Kept apart in the list: a line no test RUNS needs a test, where one
        // that ran and survived needs a better assertion. Present only when true.
        ...(m.status === "NoCoverage" ? { uncovered: true } : {}),
      });
    }
  }
  return out.sort((a, b) => a.key.localeCompare(b.key));
}

/** Per-file kill rate, worst first — the 43-row table a person can act on. */
export function scoreByFile(report) {
  const rows = [];
  for (const [path, entry] of Object.entries(report?.files ?? {})) {
    const mutants = entry?.mutants ?? [];
    const scored = mutants.filter((m) => m?.status !== "Ignored" && m?.status !== "CompileError");
    if (!scored.length) continue;
    const killed = scored.filter((m) => m.status === "Killed" || m.status === "Timeout").length;
    rows.push({ file: path, killed, total: scored.length, pct: Math.round((1000 * killed) / scored.length) / 10 });
  }
  return rows.sort((a, b) => a.pct - b.pct);
}

/** The markdown body for the issue the workflow files or updates. */
export function reportBody(fresh, all, rows) {
  const lines = [];
  lines.push(`${fresh.length} surviving mutant(s) nobody has ruled on, of ${all.length} that survived this run.`);
  lines.push("");
  lines.push(
    "A survivor is a line the engine changed and **no test noticed**. Not all are defects — a mutant can be " +
      "equivalent, or cover behaviour deliberately left unasserted. Decide which, then add it to " +
      "`KNOWN_SURVIVORS` in `scripts/mutation-triage.mjs` **with what was decided**, including " +
      '"no exposure", which records that somebody checked. A survivor left out of that table comes back next week.',
  );
  if (fresh.length) {
    lines.push("");
    lines.push("### Not yet ruled on");
    lines.push("");
    for (const s of fresh.slice(0, 50))
      lines.push(
        `- ${inertTitle(s.key)} → ${inertTitle(s.replacement)}${s.uncovered ? " — no test runs this line" : ""}`,
      );
    if (fresh.length > 50) lines.push(`- …and ${fresh.length - 50} more (see the artifact)`);
  }
  if (rows.length) {
    lines.push("");
    lines.push("### Kill rate by file, worst first");
    lines.push("");
    lines.push("| file | killed | of | % |");
    lines.push("| --- | ---: | ---: | ---: |");
    for (const r of rows.slice(0, 15))
      lines.push(`| ${inertTitle(r.file).replaceAll("|", "\\|")} | ${r.killed} | ${r.total} | ${r.pct} |`);
    lines.push("");
    lines.push(
      "A file low in that table is the finding. A single overall percentage is not — it moves with the " +
        "scope of the run, and this run mutates only the week's diff.",
    );
  }
  return lines.join("\n");
}

function main(argv) {
  const {
    files: [path],
  } = readArgs(argv, { usage: "usage: node scripts/mutation-triage.mjs <mutation.json>", min: 1, max: 1 });
  // NOT exit 3. A report that cannot be read is "not attempted", and reporting
  // it as the finding would file a missing file as a clean bill or a defect.
  const report = readInput(path, (p) => {
    const json = JSON.parse(readFileSync(p, "utf8"));
    if (typeof json?.files !== "object" || json.files === null)
      throw new Error("that is not a Stryker report — no files in it");
    for (const file of Object.values(json.files)) listOf(file?.mutants, (m) => typeof m.status === "string", "mutants");
    return json;
  });
  const all = survivorsOf(report);
  const fresh = all.filter((s) => !(s.key in KNOWN_SURVIVORS));
  console.log(reportBody(fresh, all, scoreByFile(report)));
  process.exit(fresh.length ? 3 : 0);
}

if (isMain(import.meta.url, process.argv[1])) {
  main(process.argv.slice(2));
}
