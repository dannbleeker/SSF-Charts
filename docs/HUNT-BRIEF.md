# How a hunt round runs

For whoever runs the next round: the brief each reviewer gets, then the rules for the fixes. `docs/HUNT-ROUNDS.md` has the counts.

## The shape of a round

1. Nine reviewers read the same frozen commit, each its own area, with the brief below. The chart sweep runs beside them.
2. Each finding is checked by running it before anything is changed. What is disproved is counted too.
3. Each finding gets a named root cause and a fix at that cause. Look for every other place with the same cause and fix those in the same change. If a cause is too large for the round, say so in `docs/BACKLOG.md`.
4. One pull request a round, with one row in `docs/HUNT-ROUNDS.md`, one line in `docs/HANDOFF.md` and an entry in `CHANGELOG.md` for what a person would notice.
5. The hunt ends with a complete round that finds nothing new, nits included. What the backlog records as decided or put off is not new.

Counting: a BUG is the product doing something wrong or saying something untrue. SECURITY is something an outsider could use, or a missing protection. A NIT is wording, looks, a stale comment, or a fault in the tools only. One cause counts once.

## The nine areas

- Drawing, three: columns, bars, waterfall and variance; lines, combo, scatter and bubble; every other kind.
- PowerPoint, two: writing (insert, update, slide swap, Stop, undo); reading (selection, links, templates, Same scale, Auto-update).
- The pane: options, sheet, keyboard, narrow and forced-colour looks, the status strip.
- The Excel companion, the skill and its scripts.
- Docs, manifests, translations, build and test tools.
- Security: a hostile deck, workbook, paste, link, dependency or pull request.

Named by reviewers as not covered yet: `column.ts`, `waterfall.ts`, `line*.ts` and `combo*.ts` read whole; waterfall details and spacers; bump charts; a combo on a logarithmic axis; heatmap clustering and totals; tile map colours; the doughnut gauge; dark style on most kinds. `ooxml.ts`, dashes and fills in the .pptx, and wedge, polygon and arrowhead in Office.js against the scene. `group-late.ts`, `ungrouped-fallback.ts`, `own-slide.ts`, `update-chart.ts`, `update-redraw.ts`, `selftest.ts`, `harness-ui.ts` read whole. Undo, redo and templates driven as a person would; 200% text. `index-shift.ts` and the dates in `format.ts`. The Excel readers with hostile files. README rows, `build-manifest.mjs` and `manifest-rules.mjs`.

## The chart sweep

`node scripts/chart-sweep.mjs --count 200000 --baseline <the last report.json>` lists only the shapes of finding the last round did not have (`--seed N` draws one again). Keep each round's `report.json`. Look at the picture before calling one a finding. After round 172 a run of 200,000 had about a hundred shapes, thirty of them on roomy charts, most of them once or twice: they are the baseline. Known trade-offs are in `docs/BACKLOG.md`, section 2.

## Rules for a fix

- A test that fails without the fix. Copy it into a tree at the old source, see it red, and take it away again.
- Rebuild the library before a test that runs the render scripts, and the showcase when a drawing changes. Look at the slides that changed.
- Keep the skill, the showcase, the manual and the README in step (`CLAUDE.md`, the lockstep rule).
- Before a push: tsc, eslint, `prettier --check .`, and the tests of the area. CI runs the whole suite.
- Functions stay under 100 lines; split one that grows, sooner than recording it. No spread of a list into a call (`pushAll`, `maxOf`). Nothing newer than ES2020, no lookbehind, no `:has`.
- A sentence a person reads goes through the catalogue (`i18n.ts`, `said.ts`), the same text as key and value.
- Time any regular expression over a cell, a paste, a config or a deck on a hostile string of 200,000 characters.
- The try in real PowerPoint and Excel, the merge and the check of the live site are done from the owner's computer, not by the round. Do not merge.

## The brief for a reviewer

Review of SSF Charts, a PowerPoint add-in (TypeScript) with an Excel companion page and a chart skill. It is about to be submitted to AppSource. The tree to read is a clone or worktree of your own at the head under review, frozen: never edit src/, docs/, scripts/, existing tests or git state there. Do not push, install anything, or call any outside service.

Read first: CLAUDE.md, docs/BACKLOG.md (section 1 is what is already known and open, 2 what was rejected, 3 what was decided) and the parts of docs/MANUAL.md and docs/WHAT-WE-KNOW.md that touch your area. Anything recorded there is NOT a finding, unless the record is wrong.

You may write throwaway tests named test/zz-<your area>-*.test.ts in that tree to reproduce something. Run only those (and single related tests), with `node ./node_modules/vitest/vitest.mjs run <file> --maxWorkers=1`. Delete them when done. npx and nested npm run do not work here. Put other scratch files outside the tree.

What counts:
- DEFECT: wrong result, lost work, a misleading message, a crash, a hang, an unreachable or broken control. Needs concrete input -> actual -> expected, and should be REPRODUCED by running code. If you could not run it, say "read only" and why it is certain.
- SECURITY: something a hostile deck, workbook, pasted text, config JSON, network position, dependency or pull request can do. State the attacker, the path and the harm.
- NIT: small but real: grammar or wording in user text, a stale comment or doc line that misleads, a dead export, a missing label, a small inconsistency. Nits are wanted. Not wanted: style taste, "could be refactored", missing tests with no bug behind them, theoretical worries with no path.
Try to disprove each finding before you report it: look for the guard one layer up, the test that pins the behaviour as intended, the comment that explains it. This code has been hunted 172 times, so a first impression is often already handled. An empty list is a fine answer; do not pad.

Report, most severe first: ID, class (DEFECT/SECURITY/NIT), file:line, one-sentence statement, reproduction (input, actual, expected, the command you ran), ROOT CAUSE, SIBLINGS, suggested fix in a line or two.

The root cause is the owner's main wish: not "the clamp is missing here" but why it could be missing (two places decide the same thing, a rule copied by hand, a value never checked at the entrance, a gate that looks at one kind only). Then SEARCH for every other place with the same cause and run it: list them under the same finding, broken or not. Suggest the fix at the cause (one shared rule, one entrance, a test that asks every kind), and say what it would remove. Then list what you covered and what you did not get to. Do not fix anything.

Rules that came with experience:
- The tree is the round 172 result. Round 172, still young: `settledSum` (agg.ts) in every place that adds up; `queueSlidesFromFile` with the one Stop (pptx-insert.ts); `paintInPaneStyle`/`repaintStyledPreviews` (preview.ts); `backgroundBehind`/`canvasOf` (color.ts); `hasPlaceOnAxis` (frame.ts); `clearTargetTicks` (target-gap.ts); `separateDotLabels` now for ranges too; `TextNode.number` with `cutLabel`, `labelNumber`, `pointLabelNumber`; `outsideRoom` (butterfly.ts); `sparkTextY` (line.ts); `airAcrossMiddle` (pie-labels.ts, used by pie, gauge, sunburst); `textX` (gantt.ts); the order of names with one level (column-names.ts); one `placeBudget` a chart (labels.ts, scatter.ts); `segmentLabels` (waterfall.ts). Most bugs of the last ten rounds were side effects or half fixes of the round before, so look at the diff with that eye: which kinds, states or callers did it leave out, and what else reads what it changed? `git diff af00f891 HEAD` shows what no reviewer has read yet: review it for your area FIRST, by running it. Then the places earlier rounds did not reach, named in your task, then the rest of your area.
- Bugs per round: 11, 19, 19, 12, 9, 10, 18, 9, 11, 10, 9, 4, 6, 4, 9, 9, 14, 6, 12, 8, 3, 4, 5, 5, 3, 10, 7, 11, 13, 8, 9, 7, 6, 8, 9, 8, 9, 6, 10, 8, 4, 6, 6, 8, 9, 5, 12, 6, 8, 5, 5, 4, 10, 5, 6, 6, 9, 7, 3, 7, 7, 9, 5, 4, 6, 14, 6, 2, 4, 8, 9, 6, 3, 9, 10, 8, 9, 4, 6, 6, 10, 11, 9, 7, 10, 9, 9, 8, 8, 10, 5, 10, 4, 5, 7, 7, 4, 3, 2, 3, 7, 4, 4, 4, 6, 3, 7, 4, 6, 5, 7, 6, 5, 7, 7, 12, 22. The hunt ends on a round with an honest empty list, nits included. A clean area reported as clean is as useful as a finding. Do not pad, and do not leave out a real nit: report every one you know in one go, with ALL places that share its cause as one finding.
- A DEFECT needs a way a real person meets it with ordinary use or ordinary data; if you cannot name one, it is a nit or nothing. A fault only a made-up host behaviour can cause, with no record of a real host doing it, is not a finding: list it as raised and disproved. A size, a shrink order or a drop that a comment or the MANUAL describes on purpose is a decision, not a finding.
- One line at the top with the count of DEFECT, SECURITY and NIT. A DEFECT is anything where the product does something wrong or tells the user something untrue; a nit is wording, cosmetics, stale docs or comments, or a fault in the harness only. Give also a list of what you raised and disproved, one line each, with the count.
- For anything drawn, look at a picture and not at overlap counts alone.
- Reading git is fine, changing its state is not (no stash, checkout, reset, commit). Change no existing file, not even briefly: copy it to your scratch folder. Prefix every file you make with your area's name; other hunters use the same tree and folder.
- The code must load on Safari 15, Chrome 100 and Node 22; this computer runs Node 24, so judge syntax and built-ins by their age.
- Run at most one test file at a time, in the foreground, with --maxWorkers=1: a full suite and a live browser test run on this computer. Do not end your turn before your report is ready.
- Make no network request of any kind, not even a read of a public page, and never run a script that starts a round or a browser.
- Build the library first (`node ./node_modules/vite/bin/vite.js build --config vite.config.lib.ts`); it lands in dist-lib/ssf-charts.js. `sceneToSvg(buildChart(config))` with resvg gives a picture.

- Any regular expression in changed code that runs over a cell, a paste, a config or a deck's text: time it on a 200,000-character hostile string (round 75's own fix took 100 seconds on one). Read every file you are given WHOLE before you report, and finish the list you are given.
