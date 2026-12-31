import { describe, expect, it } from "vitest";
import { readdirSync, readFileSync } from "fs";
import { execFileSync } from "child_process";

/**
 * The CI configuration is code, and one line of it took the site down for an
 * afternoon.
 *
 * Nothing else in this suite reads `.github/workflows`, so every default in
 * them is unexamined until it costs something. On 2026-08-06 one did: six
 * consecutive Pages deployments were cancelled by `actions/deploy-pages@v4`'s
 * ten-minute default timeout while GitHub was still reporting
 * `deployment_in_progress`, and the site served an eight-hour-old build through
 * four merged pull requests.
 *
 * These are not tests of GitHub. They pin the handful of workflow settings this
 * repo has had to learn the hard way, so the next person to touch the file has
 * to do it deliberately.
 */
describe("the Pages deploy workflow", () => {
  const pages = readFileSync(".github/workflows/pages.yml", "utf8");

  it("waits far longer than the action's default before giving up", () => {
    // The failure mode is worse than "the deploy is slow". On timeout the
    // action CANCELS the deployment GitHub is still working on, so a slow Pages
    // backend does not cost one deploy — it costs every deploy, and each re-run
    // restarts the same race. Five re-runs produced five cancellations.
    const match = pages.match(/timeout:\s*(\d+)/);
    expect(match, "the deploy step accepts the 10-minute default timeout again").toBeTruthy();
    const ms = Number(match![1]);
    // Strictly greater than the default, not merely present: a `timeout: 600000`
    // would satisfy "is set" while changing nothing at all.
    expect(ms, `timeout is ${ms}ms — the default that cancelled six deployments is 600000`).toBeGreaterThan(600_000);
  });

  it("CI can be run by hand when the automatic trigger does not fire", () => {
    // Not hypothetical. On 2026-08-06 the `pull_request` event produced no CI
    // run at all for PR #300 — CodeQL ran on the same event seconds later, and
    // this workflow was `active` and unmodified; closing and reopening the PR
    // did not fire it either. `test` is the only required check, so a missed
    // trigger blocks the merge outright, and without a dispatch the only lever
    // left is pushing a commit nobody wanted.
    const ci = readFileSync(".github/workflows/ci.yml", "utf8");
    expect(ci, "CI has no manual trigger — a missed event would be unrecoverable").toMatch(/workflow_dispatch:/);
  });

  it("publishes the newest commit that passed, not the one whose run started it", () => {
    // Merges in quick succession finish CI in any order: the site went back to an older build, and two uploads of the
    // skill zip ran at once and left the release without it.
    const skill = readFileSync(".github/workflows/publish-skill.yml", "utf8");
    for (const text of [pages, skill]) {
      expect(text).toContain("max_by(.run_number)");
      expect(text).toMatch(/cancel-in-progress:\s*false/);
    }
    expect(pages).toContain("ref: ${{ steps.newest.outputs.sha || github.ref }}");
    expect(pages, "the triggering run's commit may be older than one already live").not.toContain(
      "workflow_run.head_sha",
    );
    expect(skill).toContain("run-id: ${{ steps.newest.outputs.id }}");
    expect(
      readFileSync(".github/workflows/ci.yml", "utf8"),
      "the upload is back in a run that cannot see newer ones",
    ).not.toContain("action-gh-release");
  });

  it("keeps a run that will publish nothing out of the publish queue", () => {
    // GitHub keeps one pending run per group and takes the group before the job's `if`: a red run or a fork's pull
    // request cancelled the pending publish of a good build and was then skipped.
    const flat = (s: string) => s.replace(/\s+/g, " ").replace(/\( /g, "(").replace(/ \)/g, ")");
    const skill = readFileSync(".github/workflows/publish-skill.yml", "utf8");
    for (const text of [pages, skill]) {
      const gate = flat(/\n {4}if: >-\n((?: {6}.*\n)+)/.exec(text)![1]).trim();
      const group = flat(/\n {2}group: >-\n((?: {4}.*\n)+)/.exec(text)![1]);
      expect(group, "the queue and the job's test have drifted apart").toContain(gate);
      expect(group).toContain("github.run_id");
    }
  });

  it("never cancels a Pages deploy that is already running", () => {
    // `cancel-in-progress: true` would mean a second merge kills the first
    // merge's deployment mid-flight, which is how a green pipeline ends up
    // serving neither commit.
    expect(pages).toMatch(/concurrency:/);
    expect(pages, "a queued Pages deploy may not cancel the one in flight").toMatch(/cancel-in-progress:\s*false/);
  });
});

describe("a workflow step that reads an exit code", () => {
  /**
   * `code=$?` under Actions' default shell never runs.
   *
   * Every `run:` block is executed as `bash -e {0}`, so a non-zero exit from a
   * bare command ends the step on the spot — the next line does not run. Two
   * sweeps in this repo are built on reading a deliberate exit code (3 = "there
   * is something to report"), and one of them captured it without disabling
   * `-e` first. The step died the instant the sweep found something, `code` was
   * never read, `found=yes` was never written, and the "File the report" step
   * was skipped by its own `if`. The one outcome the job exists to produce was
   * the one outcome it could not produce, and it looked like a broken sweep.
   *
   * `office-js-watch.yml` had the `set +e` guard from the day it was written.
   * `quality-sweep.yml` never did — the same author, the same pattern, one file
   * protected and one not, which is how this class of bug survives in this repo.
   * Checked rather than remembered.
   */
  const dir = ".github/workflows";
  const files = readdirSync(dir).filter((f) => /\.ya?ml$/.test(f));

  it("turns `set -e` off first, or the finding kills the step meant to report it", () => {
    const offenders: string[] = [];
    let captures = 0;
    for (const file of files) {
      const lines = readFileSync(`${dir}/${file}`, "utf8").split("\n");
      for (let i = 0; i < lines.length; i++) {
        if (!/^\s*[A-Za-z_]\w*=\$\?\s*$/.test(lines[i])) continue;
        captures++;
        let guarded = false;
        // Backwards to the top of this `run:` block only — a `set +e` in some
        // other step of the same file protects nothing.
        for (let j = i - 1; j >= 0; j--) {
          if (/^\s*(-\s+)?(run|uses|name|id|with|env|shell):/.test(lines[j])) break;
          if (/^\s*set \+e\s*$/.test(lines[j])) {
            guarded = true;
            break;
          }
          if (/^\s*set -e\s*$/.test(lines[j])) break;
        }
        if (!guarded) offenders.push(`${file}:${i + 1}  ${lines[i].trim()}`);
      }
    }
    expect(offenders, "these capture $? under `bash -e`, so the line never runs when it matters").toEqual([]);
    // A detector that scanned nothing reports a clean sweep. Both sweeps read an
    // exit code, so finding fewer than two means the scan stopped working.
    expect(captures, "no `code=$?` found at all — the scan matched nothing").toBeGreaterThanOrEqual(2);
  });
});

describe("the source tree stays searchable", () => {
  /**
   * One NUL byte makes grep and ripgrep classify a whole FILE as binary.
   *
   * `trace.ts` carried one for months — a deliberate separator, `${scope}\0
   * ${message}`, joining a Map key. The property it wanted was right: a
   * character that cannot appear in either half. The character was wrong, and
   * the cost was not the key: every codebase search silently skipped the file,
   * printing "binary file matches" instead of a line. The step-line formatter's
   * drop rule lived in that file and was wrong the whole time; a sweep for it
   * would never have matched.
   *
   * A file nothing can search is a file nothing will fix, so this is checked
   * rather than remembered.
   */
  // 30s, not the default 5. This test reads EVERY tracked source file, so its
  // runtime tracks the SIZE of the repo rather than the health of the code — it
  // measured 3.8s under coverage instrumentation and had started timing out
  // intermittently. A default deadline here is really a deadline on how large
  // the repo may get, and the failure it produces points at whichever file was
  // added last instead of at anything wrong. Raise the bound; keep the sweep.
  it("has no invisible control character in any tracked source file", { timeout: 30_000 }, () => {
    const files = execFileSync("git", ["ls-files", "*.ts", "*.mjs", "*.js", "*.json", "*.md", "*.html", "*.css"], {
      encoding: "utf8",
      maxBuffer: 8 << 20,
    })
      .split("\n")
      .filter(Boolean);
    // Widened from NUL to every C0 control except tab, newline and carriage
    // return, because NUL is not the only one that gets in — and the second one
    // did, hours after this test was written. A python heredoc patching a regex
    // turned `\b` into a literal BACKSPACE (0x08) inside `GANTT_DATE_ROW`,
    // which reads as a word-boundary in the diff, is invisible to grep and to
    // the Read tool, and silently changed what the pattern matched. `CLAUDE.md`
    // has a rule against patching escapes that way; a rule is not a check.
    // Written as a character-code test rather than a regex literal on purpose:
    // a regex range for the control characters has to SPELL them, and spelling
    // them is what put four of them in this very line the first time it was
    // written. Codes cannot be mangled by whatever edits this next.
    const isControl = (code: number) => code < 32 && code !== 9 && code !== 10 && code !== 13;
    const hasControl = (text: string) => {
      for (let i = 0; i < text.length; i++) if (isControl(text.charCodeAt(i))) return true;
      return false;
    };
    const withControl = files.filter((f) => hasControl(readFileSync(f, "utf8")));
    expect(withControl, "a control character here is invisible in every tool that reads it").toEqual([]);
    // The scan is only worth anything if it actually read the tree.
    expect(files.length, "the file list came back empty, so nothing was checked").toBeGreaterThan(100);
  });
});

describe("workflow script text", () => {
  const dir = ".github/workflows";
  const files = readdirSync(dir).filter((f) => /\.ya?ml$/.test(f));

  /** The text of every `run:` block, with the line it starts on. */
  const runBlocks = (text: string) => {
    const lines = text.split("\n");
    const out: { line: number; body: string }[] = [];
    for (let i = 0; i < lines.length; i++) {
      const m = /^(\s*)(?:-\s+)?run:\s*(.*)$/.exec(lines[i]);
      if (!m) continue;
      const indent = m[1].length;
      const body = [m[2]];
      for (let j = i + 1; j < lines.length; j++) {
        const l = lines[j];
        if (l.trim() !== "" && l.length - l.trimStart().length <= indent) break;
        body.push(l);
      }
      out.push({ line: i + 1, body: body.join("\n") });
    }
    return out;
  };
  /** Values an outsider can shape: a step output, the event payload, a dispatch input. Name a safe one here. */
  const UNSAFE = /\$\{\{\s*(?:steps\.|github\.event\.|github\.head_ref|inputs\.)/;
  const ALLOWED: string[] = [];

  it("never pastes a step output, event field or input into a run block", () => {
    // `${{ }}` is replaced BEFORE the shell sees the script, so a value holding a quote or `$(`
    // becomes code. Pass it through `env:` and read `$NAME`.
    const offenders: string[] = [];
    let blocks = 0;
    for (const file of files) {
      for (const b of runBlocks(readFileSync(`${dir}/${file}`, "utf8"))) {
        blocks++;
        for (const m of b.body.matchAll(/\$\{\{[^}]*\}\}/g)) {
          if (UNSAFE.test(m[0]) && !ALLOWED.includes(m[0])) offenders.push(`${file}:${b.line}  ${m[0]}`);
        }
      }
    }
    expect(offenders).toEqual([]);
    expect(blocks, "no run block found, so the scan matched nothing").toBeGreaterThan(20);
  });

  it("files a report only into the workflow's own issue: exact title, authored by the Actions bot", () => {
    // A fuzzy title search over all authors let an outsider's like-titled issue capture the weekly report, and a
    // locked one stopped it. The four filing steps are kept alike here rather than shared: the report job has no checkout.
    let filing = 0;
    for (const file of files) {
      for (const b of runBlocks(readFileSync(`${dir}/${file}`, "utf8"))) {
        if (!/gh issue create/.test(b.body)) continue;
        filing++;
        const at = `${file}:${b.line}`;
        expect(b.body, `${at} takes the first fuzzy hit`).not.toMatch(/--jq '\.\[0\]/);
        expect(b.body, `${at} must match the title exactly`).toContain("select(.title == $t and");
        expect(b.body, `${at} must take only the Actions bot's own issue`).toContain(
          '.author.login == "app/github-actions")',
        );
        expect(b.body, `${at} must read author`).toContain("--json number,title,author");
        expect(b.body, `${at} must pipefail so a failed search is not an empty hit`).toContain("set -o pipefail");
        expect(b.body, `${at} must file a new issue when the comment fails (a locked issue)`).toMatch(
          /if \[ -n "\$existing" \] && gh issue comment/,
        );
      }
    }
    expect(filing, "no filing step found, so the scan matched nothing").toBeGreaterThanOrEqual(4);
  });

  it("a pipeline in a run block runs under pipefail, or its first command's failure is hidden", () => {
    const offenders: string[] = [];
    let piped = 0;
    for (const file of files) {
      for (const b of runBlocks(readFileSync(`${dir}/${file}`, "utf8"))) {
        const lines = b.body.split("\n").filter((l) => l.trim() !== "|" && !/^\s*#/.test(l));
        if (!lines.some((l) => /(^|[^|])\|([^|]|$)/.test(l))) continue;
        piped++;
        if (!/set -o pipefail|set -[a-z]*o pipefail/.test(b.body)) offenders.push(`${file}:${b.line}`);
      }
    }
    expect(offenders, "these pipe without pipefail (Actions' bash -e checks only the last command)").toEqual([]);
    expect(piped, "no pipeline found, so the scan matched nothing").toBeGreaterThanOrEqual(4);
  });

  it("never runs an unpinned `npx --yes` of a package the lockfile does not hold", () => {
    // `npx --yes pkg` installs whatever npm serves that day, unlocked, and runs it. A package in package-lock.json
    // is the locked copy; any other needs an exact `@x.y.z`.
    const lock = JSON.parse(readFileSync("package-lock.json", "utf8")).packages as Record<string, unknown>;
    const offenders: string[] = [];
    let seen = 0;
    for (const file of files) {
      for (const b of runBlocks(readFileSync(`${dir}/${file}`, "utf8"))) {
        for (const m of b.body.matchAll(/\bnpx\s+(?:--yes|-y)\s+(\S+)/g)) {
          seen++;
          const spec = m[1];
          const name = spec.replace(/(?<=.)@.*$/, "");
          const pinned = /^(?:@[^/]+\/)?[^@]+@\d+\.\d+\.\d+$/.test(spec);
          if (!pinned && !lock[`node_modules/${name}`]) offenders.push(`${file}:${b.line}  ${spec}`);
        }
      }
    }
    expect(offenders).toEqual([]);
    expect(seen, "no `npx --yes` found, so the scan matched nothing").toBeGreaterThanOrEqual(1);
  });

  it("the detector sees the pattern it exists for", () => {
    const sample = '      - run: |\n          npx stryker run --mutate "${{ steps.scope.outputs.scope }}"\n';
    const found = runBlocks(sample).flatMap((b) => [...b.body.matchAll(/\$\{\{[^}]*\}\}/g)].map((m) => m[0]));
    expect(found.filter((x) => UNSAFE.test(x))).toEqual(["${{ steps.scope.outputs.scope }}"]);
  });

  it("the Pages build job uses no npm cache, and no checkout keeps a token", () => {
    // The build job publishes what it builds; a restored cache is input an earlier run controlled.
    const pagesText = readFileSync(`${dir}/pages.yml`, "utf8");
    expect(pagesText.split("\n").filter((l) => /^\s*cache:\s*npm/.test(l))).toEqual([]);
    for (const file of files) {
      const lines = readFileSync(`${dir}/${file}`, "utf8").split("\n");
      lines.forEach((l, i) => {
        if (!/^\s*-\s*uses:\s*actions\/checkout@/.test(l)) return;
        const step = lines.slice(i, i + 6).join("\n");
        expect(step, `${file}:${i + 1} checkout keeps its token for later steps`).toMatch(
          /persist-credentials:\s*false/,
        );
      });
    }
  });

  it("the build jobs of the two release workflows cannot write contents", () => {
    for (const [file, job] of [
      ["ci.yml", "release-skill"],
      ["release.yml", "release"],
    ]) {
      const text = readFileSync(`${dir}/${file}`, "utf8");
      const at = text.indexOf(`\n  ${job}:`);
      // The job that writes follows it, or (ci.yml) lives in a workflow of its own and the builder is the last job.
      const found = text.indexOf("\n  publish", at);
      const next = found < 0 ? text.length : found;
      expect(at, `${file} lost job ${job}`).toBeGreaterThan(-1);
      expect(text.slice(at, next), `${job} installs and builds, so it may not write`).not.toMatch(/contents:\s*write/);
    }
  });
});

describe("a job that can write issues or contents runs no dependency code", () => {
  /**
   * `npm ci` and `npx` run other people's install scripts and binaries. `quality-sweep.yml` gave `issues: write` to
   * the whole workflow, so its three sweeps ran `npm ci` with a token that could write issues; the filing now lives
   * in a `report` job that installs nothing.
   */
  const dir = ".github/workflows";
  const files = readdirSync(dir).filter((f) => /\.ya?ml$/.test(f));
  // Any write scope is a writer, bar security-events (CodeQL's upload, which runs the analyser and no repo script),
  // and so is `write-all`. A Pages deploy's `pages`/`id-token` are writers too; it runs no dependency code.
  const writes = (perms: string) =>
    /^\s*write-all\s*$/m.test(perms) ||
    [...perms.matchAll(/^\s+([\w-]+):\s*write\s*$/gm)].some((m) => m[1] !== "security-events");
  // Every package-manager command runs someone's code (scripts, binaries, lifecycle hooks), so any `npm <word>` does.
  const DEPENDENCY_CODE = /\b(?:npm[ \t]+[a-z]|(?:npx|pnpm|pnpx|yarn|bunx?)\b)/;

  /** Each job's effective permissions text (its own block, else the workflow's) and its steps, comments removed. */
  const jobsOf = (text: string) => {
    const lines = text.split("\n").filter((l) => !/^\s*#/.test(l));
    const top = lines.findIndex((l) => /^permissions:/.test(l));
    let workflowPerms = "";
    if (top >= 0) {
      workflowPerms = lines[top].replace(/^permissions:/, "") + "\n"; // `permissions: write-all` is one line
      for (let i = top + 1; i < lines.length && (lines[i] === "" || /^\s/.test(lines[i])); i++)
        workflowPerms += lines[i] + "\n";
    }
    const at = lines.findIndex((l) => /^jobs:/.test(l));
    const out: { name: string; perms: string; body: string }[] = [];
    let cur: { name: string; lines: string[] } | null = null;
    const jobs: { name: string; lines: string[] }[] = [];
    for (let i = at + 1; i < lines.length; i++) {
      const m = /^ {2}([A-Za-z_][\w-]*):\s*$/.exec(lines[i]);
      if (m) jobs.push((cur = { name: m[1], lines: [] }));
      else if (cur) cur.lines.push(lines[i]);
    }
    for (const j of jobs) {
      const own = j.lines.findIndex((l) => /^ {4}permissions:/.test(l));
      let perms = workflowPerms;
      if (own >= 0) {
        perms = j.lines[own].replace(/^ {4}permissions:/, "") + "\n";
        for (let i = own + 1; i < j.lines.length && /^ {5,}\S/.test(j.lines[i]); i++) perms += j.lines[i] + "\n";
      }
      out.push({ name: j.name, perms, body: j.lines.join("\n") });
    }
    return out;
  };

  it("holds in every workflow", () => {
    const offenders: string[] = [];
    let jobs = 0;
    let writers = 0;
    for (const file of files) {
      for (const j of jobsOf(readFileSync(`${dir}/${file}`, "utf8"))) {
        jobs++;
        if (!writes(j.perms)) continue;
        writers++;
        if (DEPENDENCY_CODE.test(j.body)) offenders.push(`${file}: job ${j.name}`);
      }
    }
    expect(offenders, "these jobs can write issues or contents and also run npm or npx").toEqual([]);
    expect(jobs, "no job found, so the scan matched nothing").toBeGreaterThan(8);
    expect(writers, "no writing job found, so the scan matched nothing").toBeGreaterThanOrEqual(3);
  });

  it("the detector sees the pattern it exists for", () => {
    const bad = "permissions:\n  contents: read\n  issues: write\n\njobs:\n  sweep:\n    steps:\n      - run: npm ci\n";
    const [job] = jobsOf(bad);
    expect(writes(job.perms) && DEPENDENCY_CODE.test(job.body)).toBe(true);
    const good = bad
      .replace("  issues: write\n", "")
      .replace("  sweep:\n", "  sweep:\n    permissions:\n      issues: write\n");
    const [own] = jobsOf(good.replace("      - run: npm ci", "      - run: gh issue list"));
    expect(writes(own.perms) && DEPENDENCY_CODE.test(own.body)).toBe(false);
    expect(writes(own.perms)).toBe(true);
  });

  it("counts every write scope but security-events, write-all, and each package-manager command", () => {
    expect(writes("      pull-requests: write\n")).toBe(true);
    expect(writes("      id-token: write\n")).toBe(true);
    expect(writes("  write-all\n")).toBe(true);
    const [wa] = jobsOf("permissions: write-all\n\njobs:\n  a:\n    steps:\n      - run: x\n");
    expect(writes(wa.perms)).toBe(true);
    const [ja] = jobsOf("permissions: {}\n\njobs:\n  a:\n    permissions: write-all\n    steps:\n      - run: x\n");
    expect(writes(ja.perms)).toBe(true);
    expect(writes("      security-events: write\n      contents: read\n")).toBe(false);
    for (const cmd of [
      "npm test",
      "npm t",
      "npm exec x",
      "npm start",
      "npm rebuild",
      "yarn",
      "pnpm i",
      "bun install",
      "bunx x",
    ])
      expect(DEPENDENCY_CODE.test(`      - run: ${cmd}`), cmd).toBe(true);
    expect(DEPENDENCY_CODE.test("          cache: npm\n")).toBe(false);
  });
});
