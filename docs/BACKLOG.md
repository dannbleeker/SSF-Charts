# Backlog

**This is the only backlog document, and §1 is the whole open list. If a thing is not on that list, it is not open.**

- §0 is the product's health, in numbers a test checks.
- §1 is what is open.
- §2 is what was rejected. Do not propose it again without new evidence.
- §3 is what was decided, and what the live rounds taught, when forgetting it would reopen a settled question.

An item leaves this file when it ships. What shipped is in the README feature table, the CHANGELOG and git. What was measured
about PowerPoint is in `WHAT-WE-KNOW.md`.

**Pruned 2026-12-24, from 7,578 lines.** The full text, with every table and trace behind the summaries below, is one command away:

    git show e7e611d:docs/BACKLOG.md

Code comments and tests cite some headings here by name. Those headings are kept word for word, so search the repo before renaming one.

## 0. Product health, measured 2026-09-06

Split on whether a build contains the two-master fix (`6dfaa4b`, 2026-09-04). **As of round 497**:

    era / arm        rounds   all-green   scenario pass rate
    PRE-fix  16:9       250         194                96.9%
    PRE-fix  4:3         48          28                94.3%
    post-fix 16:9        76          55                97.2%
    post-fix 4:3         45          32                96.9%

    crash records:  93 deaths on PRE-fix builds, 18 on post-fix, 111 total
                    from 117 files — a FILE IS NOT A DEATH, see below

- **Do not re-derive this table by hand. Run `test/backlog-health-table.test.ts`.** It reads the rows and the round number above and
  computes them again from `rounds/`. It changes only when a person moves the anchor.
- A round is all-green when every scenario ran and passed. A skip counts against it, in both columns. About 43% of the entries that are
  not ok are skips, not failures.
- The 54 rounds that recorded no slide size (023 to 078) are in neither row.
- One death can leave two files, a written report and a downloaded run. The test counts distinct deaths.
- The verdicts inside one round are not independent, so all-green describes a session, not nineteen separate trials.

**A chart is still editable after the deck is closed and reopened.** Measured by hand on 2026-09-06: 51 slides, 33 tagged shapes, none
unread, and one chart loaded for editing. No scenario tests it, because the driver cannot close and reopen a document. A deck downloaded
and opened in desktop PowerPoint was not tried.

## 1. Open

**As of 2026-12-27, 22 are open.** The details are under the list, by number. Work tracked in another document belongs here too: this
list has gone stale before because work done elsewhere did not reach it. `test/backlog-open-count.test.ts` checks the count and the
numbers.

    5  office-js reports to Microsoft (owner)
    23  submitting to AppSource (owner)
    25  hand checks in an ordinary browser, before submitting (owner)
    26  release machinery: two choices (owner)
    27  design calls: five small ones (owner)
    28  where a value-axis unit goes on a crowded chart (owner)
    29  issue #723 (owner)
    32  the Excel page offers 10 of the 25 chart kinds (after launch)
    33  a label with a line break is boxed as one line in some layouts
    34  scatter: four inconsistencies
    35  charts made by the skill carry no scene fingerprint
    36  legacy charts and copies that nothing can tell apart
    37  a half-written recolour that is then reverted
    38  behaviour not yet seen on a real host
    39  a doomed round trip when a picture is exploded
    40  a crowded slide is slow to draw on
    41  the live harness: measurements nobody has finished
    42  a content-security policy for the pages (after launch)
    43  the Office.js address (owner)
    44  private vulnerability reporting (owner)
    45  sentences the renderer builds in English, outside the catalogue
    48  combos and Same scale

### For the owner

**5. Office.js reports.** Nothing is filed, and nothing may be without the owner's word, because it goes out under their name. Drafts A and
B are dead (their mechanism was disproved on 2026-09-06). Draft C is withdrawn, because our own runs contradict it. In order: run
`docs/repro/select-then-read.yaml` in Script Lab and comment on office-js#7111, then run `docs/repro/new-slide-shape-list.yaml` and file a
smaller Draft D as a new issue. The top of `docs/OFFICE-JS-DRAFTS.md` has the reasons.

**23. AppSource.** Everything that feeds it is done except the owner pressing submit. The advice is to do item 25 first. If certification
fails on Mac, fix the finding or withdraw that host in Partner Center. Never edit `<Requirements>` to drop a platform: the package then
fails validation, because web, Windows, Mac and iPad are one host there (office-js#6658).

**25. Hand checks.** Update, Explode and Same Scale by hand in an ordinary browser, with a real mouse drag, and the charts in desktop
PowerPoint. Every live result so far comes from one test browser, one account and one deck.

**26. Release machinery.**

- Pages publishes whichever tested commit's CI finishes last, so re-running CI on an older `main` commit rolls the live site back. The fix
  would deploy only when the commit is the tip of `main`.
- The `skill-latest` tag never moves, and a CI re-run on an old commit replaces its zip with an older build.

**27. Design calls.**

- `contrastInk` (white or dark text on a fill) switches at 0.35. Some fills get white text at under 3:1, such as `#1baf7a` at 2.82.
  Recommended: go dark only where white falls under 3:1 (luminance above 0.30). It is one constant and a new set of snapshots.
- On a transparent chart the axis break hides nothing, so only its two zigzag lines mark the cut. Accept it, fill the band white, or split
  the bars around the gap (the proper fix). `candlestick` fills a rising body with the background for the same reason.
- Pane borders and grid hairlines are under 3:1 contrast in both themes.
- Formulas typed in the datasheet are not stored with the chart, so reopening it shows their values. The manual says so.
- With "Category + %", a Pareto's line points show the category and not the cumulative share. That is the line chart's rule.
- A Pareto's first line marker and its "48%" sit on the first bar's own number when that bar's share is near half of the value axis. A value
  axis that ends at the total would start the line at the bar's top, as textbooks draw it, and lower every bar. Recommended after launch.
- Automatic decimals print one decimal when the largest value is under ten, also where every value is whole: 3, 6 and 8 incidents read
  "3.0", "6.0" and "8.0". Decimals 0 fixes it by hand. Recommended after launch: no decimal where all values are whole, which changes
  charts people already have.

**28. The value-axis unit.** Since round 82 the plot gives the unit a line of its own over the top number, while the plot keeps half the
chart's height. What is left is charts too low for that, and long units: the unit is cut at 40% of the width and yields to the title. The
alternatives are the end of the axis, inside the top tick, or a gutter of its own, and each redesigns every chart. It is still the
largest family in `test/overlap-budget.test.ts`, with none left in the showcase.

**29. Issue #723.** Closing it is the owner's.

**43. The Office.js address.** This is the owner's decision. Microsoft's CDN page (updated 2026-12-02) tells add-ins to move from
`appsforoffice.microsoft.com` to `https://officeapis.public.onecdn.static.microsoft/1/office.js` and names the new address for Marketplace
add-ins. Certification policy 1120.1 (version 1.67) still names the old address, and no end date is given. Recommendation: submit with the
old address, which the policy names, and move after approval.

**44. Private vulnerability reporting.** The owner turns on GitHub's private vulnerability reporting for the repository, then `SECURITY.md`
is pointed at it. Today it is off, and `SECURITY.md` says so and sends reporters to a public issue.

### Product work

**32. The Excel page.** It offers 10 of the pane's 25 chart kinds. Deferred until after launch by the owner on 2026-12-24.

**33. Line breaks in labels.** These still get a one-line box, so the second line falls outside it: the names in butterfly, funnel, gantt,
mekko and radar; the slope chart's period headers; the tile map's glyph legend; scatter and bubble axes; the ends of the heatmap and tile
map scales; heatmap row and column names; a combo's secondary ticks and line names; data, segment and pie labels; callouts and the
waffle legend. The shared tools are `labelLines` and `extraLinesHeight` in `src/core/scene.ts`. The other side of the same item: the series
names in the right margin (`seriesLabels` on stacked, clustered and line charts) are never wrapped. A long name shrinks to about 6 pt to fit the margin
on one line where two lines of a readable size would fit. Not built.

**34. Scatter.** `spreadCap` works out the ticks a second time instead of taking the layout's. The bubble size key is fitted against
`chromeTop` where the other legends use `legendTop`. The trajectory joins the undisplaced points when `scatter.spread` has moved the
markers. No gate sees that one: a fix needs a showcase chart with both options on.

**35. Skill-made charts.** Their first edit in the add-in is a full redraw. Stamping the fingerprint was built and held back on purpose:
members are matched by position, and a skill file's shapes had no names to check, so a reordered group could get text on the wrong bar.
Each shape carries the engine's name since round 129, so what is left is to stamp and to try it in PowerPoint.

**36. Legacy charts and copies.** "Legacy" means drawn by a build that wrote no owner tags or nonce.

- One this build never touched has no binding. If only its anchor was dragged, it reads as a copy: it is redrawn and its old shapes stay,
  with a note.
- PowerPoint hands out shape ids again after a reopen. A listed part is not bound, so a stranger with a reused id and the same engine name
  can be taken for a part. Only `list-fit.ts` guards that, and a wedge or a line has no size to compare. A chart pasted into another deck can meet the same (round 63, on
  the fake host: 4 of 36 runs with colliding ids and engine names).
- A copy pasted to the same place on another slide is not told apart.
- `withTrueAnchor` does not mend a chart whose by-id read was refused, or a deck chart of one shape. Both move by their ink offset on the
  first edit. Tests pin both, so a change shows.

**37. A half-written recolour or retitle.** If the edit is reverted in the pane before the next Update, nothing tells the pane which shapes
kept the half-written colour or text. Also, a Stop during a stalled in-place write waits for its timeout.

**38. Not seen on a real host.**

- The sweep of dead bindings, and the Update of a Ctrl+D copy of a legacy chart.
- The read-back after a write that stalls, and the slide swap since round 53.
- Rotation written in place, on lines and arrowheads.
- Bindings after a copy into another deck, after undo, with co-authoring, and on the desktop.
- A resize from another corner, along one axis, or of a chart without bars.

**39. The doomed round trip.** When a picture is exploded, the update asks the picture for its group. The host refuses the whole sync, and a second
read repairs it, about once a round. Explode knows the shape is a picture, so the fix is a flag from that caller. It costs time, not
correctness.

**40. Crowded slides.** A chart on a new slide goes in as a file, in under a second. On a slide with content it is drawn shape by shape, and every
shape already there makes the next batch slower. The pane offers the chart a slide of its own instead. The cost itself is not removed.

**45. English built outside the catalogue.** `scanGap` in `src/render/deck-scan.ts`, and the error texts of `src/render`, reach a pane note as
finished English. It matters only when the pane gets a second language, and is best done then, all at once.

**48. Combos in Same scale.** Combo, Pareto, bump, radar, violin and candlestick charts, and tables of sparklines, take no part: the run sets the axis of the kinds whose range it can
work out from the columns alone, and says how many it left. Recommended, if someone asks for it: combos whose lines share the columns' axis first.

### The live harness

**41. Measurements nobody has finished.** None is a known product defect.

- `two slides claiming one slot` has failed in a third way that is instrumented, not explained (demo path only). Read its two trace lines
  the next time.
- `insert onto a slide that already has content` failed with "1 of 2 new charts are re-editable" in rounds 102, 467 and 497. If it
  happens again soon, find out which of the two charts lost its settings.
- Does the fourth re-read (`REREAD_LAST_RETRY_MS`) group the charts that three re-reads leave loose? Read "the re-read came back whole on a
  retry" in the next rounds.
- `scanSettleMs` has been run once, so the reason the first chart of a rescale is slow is unknown.
- `SETTLE_MS` in `src/render/pptx-insert.ts` rests on a withdrawn issue. Only a pair of rounds at 0 can justify removing it.
- No scenario draws on the document's own first slide. Adding one changes the set of verdicts, so it is the owner's call, and it must
  remove its own shapes.

### Hardening

**42. A content-security policy.** None of the pages has one. No injection is known; a meta policy limiting scripts to the site itself and
Microsoft's domains would be a second layer. It needs a trial on the real host, because Office.js loads more files itself and is moving
domain (item 43). Deferred until after launch.

## 2. Rejected or already covered (do not re-propose)

- **A time estimate as the gate for dense charts.** The gate counts shapes because it guards against a crash, and shapes are what the
  add-in controls. The time model missed by +99, +24, +23 and -61% on rounds it had not seen. Microsoft publishes no limit, and
  this host does not offer `untrack()` (`office-proxy-read.ts` calls it where a host has it). The budget is 105 since 2026-09-06.
- **A binding instead of the settings tags.** Bindings do work here, against what this file said until 2026-12-23. They ship as extra proof
  beside the tags. As a route for writing tags they rescued nothing in 180 rounds.
- **`Shape.creationId` as the way to match shapes.** See §3, "Retire the positional group-member mapping".
- **A faster path for picture updates.** It would save about 40 ms of 810.
- **Waiting after a slide is added, before using it.** It made the probe answer 1 question of 25 instead of 19 of 26.
- **Settling the count `addSlides` checks with.** No shortfall in 128 adds. If one ever appears, this is the first thing to try.
- **Retrying a file insert that lands short.** The slides arrive late, so a retry inserts them twice.
- **Deleting a slide by index when its id cannot be confirmed**, and **deleting shapes by name or as "the last N".** Either can delete the
  user's own content.
- **Sweeping the probe's scratch slides in the middle of a run.** Four attempts, four reverts. The sweep at the end works.
- **Filing stub round files for runs that never started.** `rounds/` holds rounds only.
- **Splitting up `layoutCombo`.** It reads and removes nodes another layout drew, so helpers that return nodes cannot replace its parts. Only
  the scale arithmetic at its top could move out.
- **Fewer secondary ticks to clear a two-axis combo's margin.** It fixed 8 overlaps and cost 1,394 tick numbers. If it is ever revisited,
  place the ticks first and fit the names into the gaps, because a tick's place is fixed and a name's is not.
- **A golden-image gate on the generated deck.** The fonts a deck asks for are not in CI, so the baseline would change with every
  LibreOffice update, and a gate that cries wolf gets switched off. What exists: `validate-ooxml.mjs`, `verify-deck.mjs` and
  `visible-charts.mjs`. The gap is real but narrow: nothing looks at the pixels of the skill's own output. Never use a LibreOffice round trip as a
  stand-in for PowerPoint: it silently deleted every tag in the deck.
- **An image or icon node, and scatter or bubble icons.** PowerPoint's API has no `addImage`. The one route is a picture fill, and it stores
  the picture once per point. Shape as a category shipped as `scatter.markers`. A logo as a marker would be the only reason to reopen this.
  The skill's `render: "image"` already calls pptxgenjs's `addImage`, and that does not make the `image-size` advisory in
  `DEPENDENCY-ALERTS.md` live: pptxgenjs 4.0.1 never loads that package (checked 2026-12-24).
- **A font of your own in charts.** Decided by the owner on 2026-12-24 (it was item 46). The engine measures every label with Segoe UI, so a
  wider font would break each fit it has been swept for. A style's `fontFamily` is stored, no renderer draws with it, and an import says so.
- **Icons in heatmap cells.** They would need a new datasheet convention. The real gap shipped as `heatmap.symbols`.
- **An X marker and a five-point star.** The preview and PowerPoint would draw different areas (16% for the star), which breaks "area
  shows size" in the deck only.
- **Dragging waterfall connectors.** Office.js has no drag, and a moved connector would point at a level that is not there. Shipped
  instead: `waterfall.detailGroups`.
- **Scatter on a combo.** There is no second x scale beside categories. Shipped instead: `type: "marker"`.
- **Moving bubbles apart in two directions.** Both axes are data. Shipped instead: `scatter.spread`, one axis with a printed cap.
- **Gantt capacity against load.** It is a stacked column with a `Target` row. The manual has the recipe.
- **A dial with a needle.** Bullet charts replace it. The half-circle gauge did ship.
- **Sankey, chord, arc, ridgeline and stream graphs.** They need curves, and few decks want them.
- **A combo's point number clear of its own line on a small chart.** At 320 x 200 with a target row and a footnote a number can stand on the line it
  belongs to. Making the line an obstacle was tried in round 72: it pushed other numbers onto text, because there is no room left.
- **A combo's point number clear of a column's top edge.** Where a point stands just under the top of a column, its number crosses the edge. Lifted over
  the edge it would stand where the column's own number does and read as that, so it stays by its point.
- **Pictograms with icon libraries.** Waffle covers the need.
- **Histogram as a kind.** It is `clustered` with `gapWidth: 0`. Only sorting raw samples into bins is missing.
- **Choropleth maps, 3D charts and drill-down.** Out of scope, see `CLAUDE.md`.
- **A read-only permission for the Excel companion.** It only reads, but Office needs `ReadWriteDocument` for the Excel API it reads with.
- **GitHub's own workflow actions pinned by commit.** They are pinned by version tag; a third party's action is pinned by commit.
- **Population pyramid, dot chart and radar markers.** Already there: `butterfly`, `decorations.barStyle: "dot"`, and radar's own markers.

## 3. Findings from the round archive

### Decided by the owner

- **Mac is not measured, and the add-in is submitted anyway** (2026-09-28, item 21). It is decided, not tested. No document may say it was.
- **Below 1.10: WARN AND PICTURE** (2026-08-31, item 10). A host without PowerPointApi 1.10 loses ink on 18 of 123 charts, 9 of them wholly:
  those **9 keep only their labels**. The manifest now requires 1.10, so no certified host takes that path.
- **A European paste is read by its own numbers** (item 11). Each pasted block decides whether a comma is a decimal mark.
- **An ambiguous date is refused**, unless the chart's own locale settles it. See `CLAUDE.md`.
- **The own-slide offer gives advice and no seconds** (2026-09-05, item 20). The durations failed on data they were not fitted to.
- **A partial group is kept only when it holds most of the chart** (2026-08-19). The shapes left out are not listed for deletion.
- **`an edit after the person resizes a chart`** may kill the host at most 13 times per 1000 runs before the gate stops (2026-12-14).
- **CodeQL's two cache-poisoning alerts on `pages.yml` (15, 16) are false positives**, dismissed by the owner on 2026-12-25. They fear a
  manual run that builds a commit named by someone else, but a manual run takes no input, builds the branch it is started on, and needs
  write access to start. Splitting the checkout step per trigger did not satisfy CodeQL.
- **CodeQL's warning on pasted HTML is a false positive** (2026-12-23).

### The fourth bug hunt, 2026-12-15

Eight decisions, all applied 2026-12-18. The numbers are cited by tests.

1. An Insert does not touch the selection when it read an empty one.
2. The settings are written with the last part of an in-place update.
3. Explode leaves a pane alone if the person changed it after pressing.
4. Only "100%=" is the denominator row. A series named "100%" is a series.
5. A series with no name and no values is written with `""` as its name.
6. A gauge keeps a band for its labels, unless it is too short to pay for it.
7. A share above zero and under 0.5% prints one decimal, never "0%". (A share under 0.0005% still prints "0.000%", and a tiny slice's label is left out when it would collide with a neighbour's.)
8. Same Scale sets the pane's scale only if its two boxes were not changed meanwhile.

Two rules came out of the 49 numbered rounds after it. **A chart is known by its shape id and draw nonce, never by its name.** **Silence is
never good news:** "gone" is said only from a listing that answered in full, and everything else is "not confirmed".

#### Left open after round 54

Everything that was left open after rounds 53 and 54 is in §1: items 30 to 32 and 36 to 38.

### The third bug hunt, 2026-10-25

Its open decisions are items 26, 27 and 33 in §1.

**Closed afterwards.** The thousands separator is one switch (`numberFormat.grouping`). A combo's line labels follow `labelContent`. A
thousands group cannot start with 0, so `0.500` is a half. Same Scale answers chart by chart.

**What the fixes left undone.** The skill's missing fingerprint is item 35, and `withTrueAnchor` is in item 36. Explode hands its chart to the
pane only if the person did not change the pane meanwhile.

**The resize scenario.** It asks nothing in about four runs of ten, because its chart did not group and there is no group to read. Both
times it killed the host, it was deleting by id straight after such a failed read. It no longer does that.

### Judgement calls from the hunts of 2026-10-19

Not defects. Each can be changed if someone minds: Insert batch puts every chart on a new slide, the first too. Clearing a series row drops
its colour. A negative bubble is an outline. A half-typed boxplot summary is read as observations. A measured zero in a
column or a waterfall draws no bar and prints no number, as a bar too short for its number prints none (a dot, a line and a funnel print it). A butterfly's legend is dropped when it
would leave the bars under 8 pt. A waterfall's hatched gap to its target covers the part of the bar it lies over, a whole small bar at worst (its number moves out and stays readable); drawing the gap narrower than the bar would show both, and would change every waterfall that has a target. `none` as a background means transparent.

### Grouping and settings

**READ THIS FIRST: a chart on a freshly added slide could not be grouped.** It can now. The old rate (1%) and the fix (36 of 36) are both
history, so quote the recent window `npm run rounds` prints and never the pooled number.

**Grouping is what saves a config.** Over the first rounds, 2% of grouped charts lost their settings and 66% of loose ones did. A group's
handle is new and unread, so the host accepts a tag on it.

**THE RE-READ NEVER MATCHES OUR IDS.** For a while after a draw, the host lists the new shapes under other ids than it gave at creation, or
does not list them. Later reads settle most of them.

**Why the tag target is not simply moved.** Three needs conflict: the handle must be unread when the tag is written, the re-read needs every
id, and the tag must not land before the chart is whole. Tagging the last shape instead was built and taken out.

**Grouping refusals are not rare.** 119 of 464 rounds had at least one. "Usually 0" is a median. The gate prints the spread, so read that. A
finding is a round far above the worst ones, not a number above zero.

**Retire the positional group-member mapping with `Shape.creationId`: refused by the host.** It reports 1.10 and does not fill the field in, 25
rounds of 25. The mapping by position stays, guarded by the test that checks where node 0 is written. The order is inferred, not
documented by Microsoft.

**Two questions production answered before the probe sheet could.** A tag on a group does read back: the product depends on it all day. And the
update reads a group's members through the group, so finding a member by id from the slide does not matter.

### Slides, masters and deletes

**The "4:3 crash" was a two-master crash.** `slides.add` needs `slideMasterId` beside `layoutId`. Without it the add was undone, on decks
with two masters, at any slide size. The layout must also come from the last slide's master (round 54).

**The by-index fix works at 16:9 and cannot work at 4:3.** The title is wrong and kept because code cites it. The observation holds: the
slide itself was gone, so no way of naming it could help. The cause was the masters, above.

**A slide added in this session cannot be deleted by the id it was added under.** The host gives it a new id once it settles. The refusal is
correct and must stay. The fix is to compare the deck before and after.

**The sweep deleted nothing seven times, and that is what killed the tab.** `what a chart kind costs` could not delete its charts by id, the
slide filled up, and the host died. Reading the collection instead recovered none of them, because the ids differ. It was removed.

**An inserted `.pptx` does not bring its own master.** Four inserts of four left the deck with one.

**The file insert fails in two ways that never meet.** The count comes late (4 short and then over, fixed by `settledSlideCount`), or the call
takes over 45 seconds and lands. Do not add them up.

**`insert on top of an earlier run` and `two slides claiming one slot` fail together.** They share one host call. Treat a pair as one event.

### Drawing speed

- Every shape already on a slide makes the next batch slower: ten more shapes made a batch 1.5 times slower in 95% of draws.
- **The batch limit counts shapes, and the cost is statements.** Ten styled text boxes cost 3.4 times as much as ten bare ones. If the limit is
  revisited, count statements.
- What makes some charts dearer than others cannot be read from the archive: chart, scenario and slide always vary together.
- The `table` element that "did not draw" (item 24) was the probe's own polling. Ask the host nothing while a draw runs.
- A deck scan's second page works (item 17). Making the page smaller costs more than it saves.
- A redraw that remains is one of two correct ones: the chart becomes a picture, or its shapes cannot be matched.

### Crashes

- **The deck scan was the last step in 41 deaths, all from 2026-08-27 to 09-01, and in none of the 33 after.** The step is logged just before
  a host call, so it says where a hang showed and not what caused it. The scan already has a time limit. Change nothing on this number.
- **`same scale across the deck` dies early and across a wide spread.** An earlier version said every one of its ten deaths landed at 420 to 600
  seconds. One of them did.
- The death gate compares rates, not counts. A raw count ranks how long a scenario runs.
- Rounds that died were syncing about 15% faster than rounds that lived (office-js#6329). It is a correlation. The key `syncs` means two
  things in the trace, so filter by message first.

### Reading the archive

**ROUND 254 IS OUR OWN COMMIT.** Eleven probe answers change there because `77f9ca4` changed how the probe gets its slide, not because
PowerPoint did. Do not pool answers across it.

**Round 454 is a second boundary of ours.** From there, samples carry `acquired`, and a sheet can have one more row.

**Round duration is a fourth denominator trap.** Rounds got 47% longer because the list grew from 12 scenarios to 19. Per scenario the usual
time fell.

- Most rounds needed a repair before they could start: 231 of 263. That is the loop working.
- The first question about the slide size has always timed out at 4 seconds, and it still gives the answer in half the rounds. So neither
  removing it nor shortening it is free.
- office-js#5022 was withdrawn by its reporter. This add-in already prevents its cause.
- A slow start to a round does not predict anything useful about it.

### Text over text

`test/overlap-budget.test.ts` holds the current numbers and the families that remain (the newest: ten panels in a 160 x 120 chart at 18pt). Do not quote an old count: each widening of the sweep
found new shapes, so totals from different sweeps cannot be compared.

- **A clamp moves a label onto something else.** Five defects had that one cause. Shift the whole strip, shrink the label, or test the
  position after the clamp.
- **Measure what is drawn:** the same size, the same weight, and the ink rather than the box.
- Small multiples whose panels would have no height are not built, and the chart is drawn whole.
- Moving the unit down to the title's edge was measured and was worse: it lands on the category names.

### Method

- A gate is only as wide as its sweep. Name what it does not cover.
- Write the prediction down before the round runs.
- Run a build twice before believing a change in either direction.
- Check a number a second, independent way before quoting it.
- When the instrument and the product are both suspects, test the instrument first. It has been the cause more often.
- A second script beside a gate must use the gate's own cases, or it answers another question.
