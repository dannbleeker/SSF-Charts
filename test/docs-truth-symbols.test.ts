import { describe, expect, it } from "vitest";
import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import ts from "typescript";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { ALWAYS_ASKED_IDS, PROBE_IDS } from "../src/render/host-probe";
import { ink } from "./text-ink-overlap-helpers";

/**
 * A doc that names a symbol is a claim that the symbol exists. Five docs and
 * comments named things the code no longer had (`MIN_TICK_FS`, `acceptedTrade`,
 * `PARTIAL_RENDER_THRESHOLD`, `legendClearOfGrid`) and one said "one declared
 * exception" about a gate that had none. Nothing noticed, because nothing read
 * the prose against the code.
 *
 * Two kinds of pin here: every backticked code-looking identifier in the
 * top-level docs must exist somewhere in the code tree, and the specific facts
 * those corrections stated are checked against the code that decides them.
 */
const read = (p: string) => readFileSync(p, "utf8");
const walk = (d: string, out: string[] = []): string[] => {
  for (const e of readdirSync(d)) {
    if (e === "node_modules" || e === ".git") continue;
    const p = join(d, e);
    if (statSync(p).isDirectory()) walk(p, out);
    else out.push(p);
  }
  return out;
};
const SELF = "test/docs-truth-symbols.test.ts";
/**
 * Every name the CODE has: its identifiers, and the texts that are one name ("a-config-key"). A sentence in a string is prose like a
 * comment, and one that kept a renamed function's old name vouched for every other mention of it.
 */
const names = new Set<string>();
for (const p of [...walk("src"), ...walk("scripts"), ...walk("skill"), ...walk("test"), "package.json"]) {
  if (p.replace(/\\/g, "/").endsWith(SELF)) continue;
  if (/\.(html|json|css|ps1)$/.test(p)) for (const w of read(p).match(/[A-Za-z_$][\w$]*/g) ?? []) names.add(w);
  if (!/\.(ts|mjs|js|cjs)$/.test(p)) continue;
  const visit = (n: ts.Node): void => {
    if (ts.isIdentifier(n) || ts.isPrivateIdentifier(n)) names.add(n.text);
    // A text without a blank in it is a name or holds one ("items/id"); a sentence is prose.
    else if (
      ts.isStringLiteralLike(n) ||
      ts.isTemplateHead(n) ||
      ts.isTemplateMiddleOrTemplateTail(n) ||
      ts.isRegularExpressionLiteral(n)
    )
      for (const w of (/\s/.test(n.text) && !ts.isRegularExpressionLiteral(n) ? "" : n.text).match(
        /[A-Za-z_$][\w$]*/g,
      ) ?? [])
        names.add(w);
    ts.forEachChild(n, visit);
  };
  visit(ts.createSourceFile(p, read(p), ts.ScriptTarget.Latest, false));
}

const docFiles = [
  "CLAUDE.md",
  "README.md",
  ...readdirSync("docs")
    .filter((f) => f.endsWith(".md"))
    .map((f) => `docs/${f}`),
  ...readdirSync("skill")
    .filter((f) => f.endsWith(".md"))
    .map((f) => `skill/${f}`),
];

/** lowerCamelCase with at least two parts, or UPPER_SNAKE with at least two parts. */
const CAMEL = /^[a-z][a-z0-9]*(?:[A-Z][a-z0-9]*)+$/;
const SNAKE = /^[A-Z][A-Z0-9]*(?:_[A-Z0-9]+)+$/;

/**
 * Names that are not ours or are deliberately gone, each with the reason. Keep it
 * short: a name that is merely stale goes out of the doc, not into this list.
 */
const ALLOWED = new Set<string>([
  // Names from other people's code, quoted so the reader can look them up:
  "msoGroup", // the PowerPoint object-model group type (PUBLISHING, STORE-LISTING)
  "copyTo", // an Office.js method that does not exist for shapes (RESEARCH)
  "normAutofit", // an OOXML element the chart text boxes do not carry (BACKLOG)
  "fixAvailable", // a field of `npm audit` output (BACKLOG)
  "endOfLine", // a prettier option (ROUND-LOOP-JOURNAL)
  "setSelectedDataAsync", // an Office.js method we do not call (RESEARCH, ROUND-LOOP-JOURNAL)
  "getItemByCreationId", // an Office.js method that does not exist (ROUND-LOOP-JOURNAL)
  // Names of things that no longer exist, named as history in dated records:
  "finishCharts", // RESEARCH, ROUND-LOOP-JOURNAL: what `groupAndTagAll` was then
  "settledByBinding", // ROUND-LOOP-JOURNAL: the counter of a removed route
  "lastAnswered", // ROUND-LOOP-JOURNAL: a term of `idleMs`
  "MIN_READABLE", // CLAUDE: a constant that was weighed and never made
  "resolveCharts", // BACKLOG: the old whole-deck resolver, kept as a warning
  "origLost", // ROUND-LOOP-JOURNAL: a diagnostic counter of that round
  "fromRecovered", // ROUND-LOOP-JOURNAL: a removed guard, quoted in its postmortem
  "tagAnchorIndex", // the round loop's records: an experiment that was reverted
  "partsFitScene", // WHAT-WE-KNOW: "is gone" - the removed proof of ownership
  "ownsIdenticalList", // WHAT-WE-KNOW: same sentence
]);
/** Chrome network error codes quoted in the round records. */
const isAllowed = (s: string) => ALLOWED.has(s) || /^ERR_[A-Z0-9_]+$/.test(s);

const symbolsIn = (text: string): string[] => {
  const found = new Set<string>();
  for (const m of text.matchAll(/`([^`\n]+)`/g)) {
    const tok = m[1].trim().replace(/\(\)$/, "");
    if (CAMEL.test(tok) || SNAKE.test(tok)) found.add(tok);
  }
  return [...found];
};

describe("every code-looking name in the docs exists in the code", () => {
  for (const file of docFiles) {
    it(file, () => {
      const missing = symbolsIn(read(file)).filter((s) => !isAllowed(s) && !names.has(s));
      expect(missing, `${file} names symbols found nowhere in src/, scripts/, skill/ or test/`).toEqual([]);
    });
  }
});

describe("a comment in src or scripts names only what the code has", () => {
  /** The comments of a file and the lines that are a text in quotes: what the probe, the bot and the gates print names code too. */
  const mentions = (p: string) =>
    lines(p)
      .filter((l) => /^\s*(\/\/|\/?\*)/.test(l) || /"[^"]*`\w+(?:\(\))?`[^"]*"/.test(l))
      .join("\n");
  const lines = (p: string) => read(p).split("\n");
  /** Names that are not ours, or that stand for a kind of name. */
  const FOREIGN = new Set([
    "angleRange", // OOXML
    "mathMultiply", // OOXML
    "sldIdLst", // OOXML
    "notesMasterIdLst", // OOXML
    "STACK_TRACE_ERROR", // a name vitest prints
    "exportAsBase64Presentation", // Office.js, as the next four
    "addTable",
    "getLinkedTextRangeOrNullObject",
    "mergeCells",
    "useDestinationTheme",
    "getOnlyItem", // Office.js
    "getItemByCreationId", // the Office.js method that does not exist
    "rIdN", // any relationship id
    "sN", // any series index
    "newIndex", // an index in a formula
    "lastAnswered", // a term of `idleMs`
  ]);
  it("so a renamed or deleted function takes its mentions with it", () => {
    const missing = [...walk("src"), ...walk("scripts")]
      .filter((p) => /\.(ts|mjs)$/.test(p))
      .flatMap((p) => symbolsIn(mentions(p)).map((s) => [s, p]))
      .filter(([s]) => !names.has(s) && !FOREIGN.has(s))
      .map(([s, p]) => `${p}: ${s}`);
    expect(missing).toEqual([]);
  });

  it("and cites the backlog by heading: its numbered items are pruned and renumbered", () => {
    const cited = [...walk("src"), ...walk("scripts"), ...walk("test")]
      .filter((p) => /\.(ts|mjs)$/.test(p) && !p.replace(/\\/g, "/").endsWith(SELF))
      .flatMap((p) =>
        lines(p)
          .filter((l) => /BACKLOG(\.md)?\W{0,4}item \d/.test(l))
          .map((l) => `${p}: ${l.trim()}`),
      );
    expect(cited).toEqual([]);
  });
});

describe("the label-overlap gate has no exception", () => {
  it("README and MANUAL say so, and the code agrees: a point label over a tick drops the tick", () => {
    expect(read("README.md")).not.toContain("one declared exception");
    expect(read("docs/MANUAL.md")).not.toContain("declared exception");
    expect(read("docs/MANUAL.md")).toContain("with no exception");
    // The sweep is of the sample charts, at 6 to 32 pt; the README claims no more.
    expect(read("README.md")).toMatch(
      /No label of a sample chart drawn on top of another, at 6–32 pt .*a tick number under a point label is dropped/,
    );
    expect(read("README.md")).not.toContain("at any size or font");
    let pairs = 0;
    for (const fontSize of [6, 8, 10, 14, 18, 24, 32])
      for (const [w, h] of [
        [60, 300],
        [80, 60],
        [120, 90],
        [300, 60],
        [160, 120],
        [200, 150],
        [480, 300],
      ])
        for (const horizontal of [false, true])
          for (const kind of ["scatter", "bubble"] as const) {
            const ts = (
              buildChart({ ...sampleConfig(kind), width: w, height: h, horizontal, style: { fontSize } } as never)
                .nodes as any[]
            ).filter((n) => n.kind === "text" && n.text?.trim());
            const b = ts.map(ink);
            for (let i = 0; i < ts.length; i++)
              for (let j = i + 1; j < ts.length; j++)
                if (
                  Math.min(b[i].x1, b[j].x1) - Math.max(b[i].x0, b[j].x0) > 1 &&
                  Math.min(b[i].y1, b[j].y1) - Math.max(b[i].y0, b[j].y0) > 1
                )
                  pairs++;
          }
    expect(pairs).toBe(0);
  });
});

describe("the host-probe hint carries no count that can rot", () => {
  it("the pane states no number of questions, and the real counts are what the code says", () => {
    const html = read("src/taskpane/taskpane.html");
    const hint = html.slice(html.indexOf('<h3 class="run-label">Host probe</h3>'), html.indexOf('id="demo-probe"'));
    expect(hint).toContain("fixed list of questions");
    expect(hint).not.toMatch(/\b(?:\d+|twenty|thirty|forty)[- ]?\w*\s+(?:fixed\s+)?questions/i);
    // Every run asks the always-asked ones; follow-ups only add to them.
    expect(PROBE_IDS.length).toBeGreaterThan(ALWAYS_ASKED_IDS.length);
  });
});

describe("AppLocker list names every npm script that nests `npm run`", () => {
  it("CLAUDE.md names them all", () => {
    const scripts = JSON.parse(read("package.json")).scripts as Record<string, string>;
    const md = read("CLAUDE.md");
    const start = md.indexOf("AppLocker blocks an npm script");
    const para = md.slice(start, md.indexOf("```bash", start));
    const nesting = Object.entries(scripts)
      .filter(([, v]) => /npm run /.test(v))
      .map(([k]) => k);
    expect(nesting.length).toBeGreaterThan(0);
    for (const n of nesting) expect(para, `${n} nests npm run but is not in the list`).toContain("`" + n + "`");
  });
});

describe("SKILL.md does not measure the distance to another line", () => {
  it("no 'N lines above it' self-reference", () => {
    expect(read("skill/SKILL.md")).not.toMatch(/\b\d+\s+lines?\s+(?:above|below)\b/);
  });
});
