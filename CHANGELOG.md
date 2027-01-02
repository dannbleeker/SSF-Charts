# Changelog

Notable changes, newest first. Dates are the release date.

This file starts at 0.4.0, the release that renamed the project. Earlier
releases are in the git history and on the [releases page][releases]; there was
no changelog before this one, and inventing entries for 451 commits after the
fact would produce a document nobody could trust.

## Unreleased

Fixes from the bug, performance and security hunts from 2026-12-15 on. Each was
reproduced before it was touched and carries a test that fails without it;
`docs/HUNT-ROUNDS.md` counts them round by round, and `docs/BACKLOG.md` has what was decided.

### Changed

- **Round 221, pasting** a CSV whose header ends on a word that names a column ("Month, Index") keeps two columns where its rows are numbered, and a unit per something ("EUR/MWh", "km/h", "DKK/share") keeps one column. Test: `test/clipboard-grid.test.ts`.
- **Round 221, a chart made by the skill** stays in place when it becomes a picture after its title was deleted by hand, and Stop ends the read of a picture chart's size at Update too. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Round 221, the skill's scripts** say when a value in `hundredPercent` or `xExtent` could not be read or runs past the last category, and a title of `false` no longer names a preview file. Tests: `test/skill-scripts-unreadable-values.test.ts`, `test/render-batch-file-names.test.ts`.
- **Round 221, a cascade stage name with a line break** shows the same numbers and the whole name, as the name written with a space does. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 221, a waterfall number** is no longer made smaller into a bar where the zero line runs through it. Test: `test/a-number-is-not-struck-by-the-zero-line.test.ts`.
- **Round 221, a trend line's note and a callout** are shrunk, or left out, on a chart too small for them instead of running off it, and a dot label keeps off its column's total. Tests: `test/a-note-on-a-small-chart-stays-on-it.test.ts`, `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 220, names and labels of two lines** stay inside cascade, combo, slope, scatter quadrant, line point and dot charts. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 220, a waterfall number** that did not fit outside its bar, or only smaller there, is set inside the bar. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 220, a title deleted by hand** no longer moves a picture chart down at an Update, and a hand-given size is read again after PowerPoint refused a group read. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Round 220, Stop** also ends Same scale's reads of picture sizes. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Round 220, pasting** a column under more unit headings ("Sales, KG", "Salg, antal", "Sales, i mio. kr.") keeps it one column, and a crafted heading no longer stalls the paste. Test: `test/clipboard-grid.test.ts`.
- **Round 219, a picture chart resized by hand** keeps its size when Same scale redraws it, and the pane is told the size the chart was kept at. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Round 219, Stop** on a redraw PowerPoint was silent about leaves no loose shapes behind. Test: `test/a-stop-ends-a-draw-the-host-is-silent-on.test.ts`.
- **Round 219, names and labels of two lines** stay off headers and titles on bump, slope, waterfall, butterfly, funnel and pie charts. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 219, a chart made by the skill with sloped lines** no longer moves at an Update after its title was deleted by hand. Test: `test/fix-v4-legacy-origin-anchor.test.ts`.
- **Round 219, pasting** a column under a heading such as "Sales, mio.kr.", "Sales, tDKK" or "Stock, Units" keeps it one column. Test: `test/clipboard-grid.test.ts`.
- **Round 219, small things.** The manual says that Stop gives up on a silent PowerPoint after about ten seconds, and the chart size boxes keep their text size at large browser fonts.
- **Round 218, labels of two lines** have their room also on waterfalls, funnels, dot and range charts, line, combo, slope and bump charts, heatmaps, waffles, gantts and pies, or are left out where it cannot be had. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Round 218, a chart resized by hand** keeps that size also when Same scale redraws its picture, when "Insert as picture" is ticked on it, and when a stuck Update rebuilds it. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Round 218, pasting** a column under a heading such as "Sales, DKKm" or "Share, pct." keeps it one column. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 218, Stop** also ends soon while PowerPoint says nothing about a batch of shapes or a repair's write. Tests: `test/a-stop-ends-a-draw-the-host-is-silent-on.test.ts`, `test/half-written-in-place-update-is-read-back.test.ts`.
- **Round 218, a line chart made by the skill** takes its new colour at an update: its sloped lines are drawn as the add-in draws them. A chart already on a slide that has a sloped solid line (line, combo, stack with connectors, radar, pie leader lines) is redrawn in full the first time. Test: `test/a-sloped-line-is-one-shape-in-every-writer.test.ts`.
- **Round 218, small things.** A picture from the skill has a title in its alt text. A repair finds the "not complete" banner inside a group when a picture has the chart's name too, and Explode no longer asks a picture for its group. Tests: `test/one-shape-slide-carries-alt-text.test.ts`, `test/reconcile-index-writes-prove-their-slide.test.ts`, `test/explode-unconfirmed-is-not-gone.test.ts`.
- **Fewer refused round trips on an ungrouped or picture chart.** PowerPoint refuses a whole sync that asks a shape that is no group for its group, and the add-in could ask it of a picture or an ungrouped chart, then try again. It now reads the shape's kind first and does not ask. The stand-in PowerPoint used by the tests now refuses the same way.
- **Backlog, a label with a line break** now has room for both lines: its box holds them, and a name, a bar's number or a label beside a ring is made smaller, or left out, where its row or bar cannot take two lines. Test: `test/a-label-of-two-lines-stays-inside.test.ts`.
- **Backlog, a scatter or bubble trajectory** runs through the markers where overlap relief has moved them. The relief cap and the size key now use the same ticks and legend position as the rest of the chart. Test: `test/a-scatter-trail-and-its-size-key.test.ts`.
- **Backlog, a chart made by the skill** carries the fingerprint of what was drawn, so its first edit in the pane changes only the shapes that differ instead of redrawing the chart. Test: `test/fix-v3-datasheet-and-fingerprint.test.ts`.
- **Backlog, Stop during an update** of a chart that PowerPoint has stopped answering about now ends within about half a minute of the press, not after the write's whole deadline, also where PowerPoint answers nothing at all. Test: `test/half-written-in-place-update-is-read-back.test.ts`.
- **Backlog, a picture chart resized by hand** keeps that size when Update draws a new picture, as it already did for Explode. Test: `test/a-picture-chart-keeps-the-size-it-was-given.test.ts`.
- **Backlog, a chart** whose redraw was interrupted no longer jumps at the next update when the shape that redraw had reached was
  made taller or wider by hand from its top or left edge.
- **Round 215, tests:** two slow tests have their own time limit, after one ran out of the general 20 seconds in the check on `main` and held back a publish. Test: `test/a-combo-lines-numbers-are-placed-and-inked-once-moved.test.ts`.
- **Round 217, pasting** a column under a heading with two or more commas ("Sales, net, USD") keeps it one column, and a two-column text under "Month, Sales" is two columns again. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 217, security (low):** pasting text with a very long run of brackets no longer freezes the pane. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 217, a callout** moves off a value line's number where there is a clear spot, and stays put where there is none, so the second move no longer carries other bubbles across the chart. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 217, a band's** name longer than its band is no longer printed over by a number or a bubble. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 217, nits:** an arrow between two equal values leaves no dot; a generated slide's chart has its title as the alternative text's title; the manual and skill say that a change from zero or less is printed as an amount. Test: `test/a-plate-a-bubble-a-heading-and-a-name.test.ts`.
- **Round 216, pasting** one Excel column under a heading with a comma ("Sales, USD") no longer splits its numbers into two columns. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, a value line's** number and a callout's tail no longer run through each other. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, a band's** plate no longer covers another band's name or cuts into a callout's box, and a name is no longer dropped for a piece of tail that is cut away afterwards. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, a difference** arrow pointing down has its caption moved past its tail where that is where the room is. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, a sparkline's** difference level ends at the last value and is not picked up past it, where the short piece read as a minus sign. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, nit:** a callout steps the few points off another callout's tail. Test: `test/a-number-a-plate-a-caption-and-a-heading.test.ts`.
- **Round 216, nits:** two sentences in the manual on which pie names are left out. Test: none, wording only.
- **Round 215, a sparkline's** dashed difference level no longer runs through the last value. Test: `test/a-sparkline-level-a-callout-and-a-band-plate.test.ts`.
- **Round 215, a callout** is no longer moved aside for a value line's number that moves away afterwards. Test: `test/a-sparkline-level-a-callout-and-a-band-plate.test.ts`.
- **Round 215, nits:** a band's name is kept where its plate only meets another label's line spacing, and the plate no longer covers part of an arrow or a callout's tail. Test: `test/a-sparkline-level-a-callout-and-a-band-plate.test.ts`.
- **Round 214, a callout** moves off where its tail would run through a waterfall's "Gap" number or a median label, also one far above the column. Test: `test/a-callout-tail-and-a-band-plate-keep-off-numbers.test.ts`.
- **Round 214, a pie or doughnut** no longer draws one side of the ring much smaller so that a slightly larger slice is named instead of a smaller one. Test: `test/pie-label-largest-first.test.ts`.
- **Round 214, nits:** the plate behind a band's name no longer covers part of a total beside it. Test: `test/a-callout-tail-and-a-band-plate-keep-off-numbers.test.ts`.
- **Round 213, a waterfall** with a blank row in the datasheet keeps its total and value marks on the rows you typed them when re-opened in the pane. Test: `test/a-waterfall-mark-a-callout-tail-a-summary-box-and-a-steep-combo.test.ts`.
- **Round 213, a callout's tail** no longer runs through a waterfall's "Gap" number or a median label. Test: `test/a-waterfall-mark-a-callout-tail-a-summary-box-and-a-steep-combo.test.ts`.
- **Round 213, a pie or doughnut** that cannot name every slice names the larger ones. Test: `test/pie-label-largest-first.test.ts`.
- **Round 213, security:** a combo of very many columns and steep lines no longer takes over ten seconds to build. Test: `test/a-waterfall-mark-a-callout-tail-a-summary-box-and-a-steep-combo.test.ts`.
- **Round 213, nits:** a box plot's summary box stays inside the value scale, and "Same scale", stopped while it draws a chart, says what may be left on the slide. Test: `test/a-waterfall-mark-a-callout-tail-a-summary-box-and-a-steep-combo.test.ts`, `test/slide-adds-that-the-count-missed-and-stopped-same-scale.test.ts`.
- **Round 212, long numbers** on a combo's line no longer run into one another, and are all drawn on a sideways chart; a line chart's numbers keep off the value axis's numbers. Test: `test/a-combo-number-box-and-arrow-gutter.test.ts`.
- **Round 212, the second axis** stands clear of a difference arrow also with few columns, a wide gap or a large font. Test: `test/a-combo-number-box-and-arrow-gutter.test.ts`.
- **Round 212, security:** a combo with very many steep lines no longer takes seconds longer to build. Test: `test/a-combo-number-box-and-arrow-gutter.test.ts`.
- **Round 212, nits:** a waterfall re-opened in the pane keeps a number typed in a total column on the row you typed it; the manual says when a second-axis number makes way for the change caption; a combo's zero line no longer runs through the second axis's "0". Test: `test/a-combo-number-box-and-arrow-gutter.test.ts` (not the manual line).
- **Round 211, the second axis** of a combo keeps all its numbers beside a difference arrow, whatever the columns and however long the numbers, and a line's own name starts past the arrow. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts`.
- **Round 211, security:** a combo of very many columns and lines built from a deck or pasted settings no longer freezes the pane for minutes. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts`.
- **Round 211, nits:** the change caption stands over a second-axis number before it covers a series name, the second axis's "0" no longer reads as "-0", a value line's number is left out where it would leave the top of a short chart, and the manual says where a variable pie's radius starts. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts` (not the manual line).
- **Round 210, combo numbers** are placed by judging the finished chart, so a column's number is no longer left under the line, and a line's number no longer lost, by round 209's choice. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts`.
- **Round 210, a difference arrow** on a combo with a second axis no longer runs through that axis's numbers. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts`.
- **Round 210, nits:** a combo line's number steps off a waterfall's dashed rules. Test: `test/a-combo-arrow-and-line-numbers-keep-off-the-axis-and-rules.test.ts`.
- **Round 209, a combo line's number** is no longer left out because a column's number took a corner of its bar where the line's number would go. Test: `test/a-combo-column-number-keeps-off-lines-at-every-angle.test.ts`.
- **Round 209, a heatmap's column headers** shrunk to fit are said whole, not cut to "J…" or left out at some widths; the Gantt column headings and the "no data" key likewise. Test: `test/a-heatmap-header-shrunk-to-fit-is-said-whole.test.ts`.
- **Round 209, nits:** a very short heatmap no longer hangs its column totals over the title, and the skill's reference names the SVG script as the zip does. Tests: the same file and `test/skill-docs.test.ts`.
- **Round 208, a column's number on a sideways combo** is moved off the line and its mark again, as on an upright one, and is no longer held on a mark by the zero line. Test: `test/a-combo-column-number-keeps-off-lines-at-every-angle.test.ts`.
- **Round 208, a column's number with a line still through it** goes on to a clear place in its bar, and a chart with hundreds of value lines is drawn several times faster. Same test file.
- **Round 208, a combo line's number** is said again where a column's number had taken its place. Same test file.
- **Round 208, nits:** the manual and the skill's reference say what Excel and the preview now do.
- **Round 207, a column's number under a combo's line** is moved once every line is drawn, so it lands on no value line, difference level or zero line, and one in a bar with room is no longer left struck. Test: `test/a-number-moved-off-a-combo-line-keeps-off-every-line.test.ts`.
- **Round 207, a column's number beside a line's number** moves along its bar, so "+9" and "95" do not read as one. Same test file.
- **Round 207, a line's number under the growth arrow** steps to the side of its point. Same test file.
- **Round 207, a combo of many long lines** no longer takes some twenty seconds to draw (security, low). Same test file.
- **Round 207, a ring number on radial bars** moved off one spoke's name is checked against the next too. Test: `test/a-radar-ring-number-clears-the-next-spoke-name-too.test.ts`.
- **Round 207, the SVG preview of a chart larger than a slide** is drawn at the size the deck draws it. Test: `test/render-batch-size-bound.test.ts`.
- **Round 207, Excel with a chart or a shape selected** says no cells are selected, not that several ranges are. Test: `test/excel-multi-area-selection-note.test.ts`.
- **Round 207, nits:** a short heatmap drops its legend's zero with the two ends, a short calendar drops month names with no line for them, and picking a saved template another pane removed says so. Tests: `test/a-heatmap-legend-and-calendar-months-stay-on-the-chart.test.ts`, `test/template-delete-of-one-already-gone.test.ts`.
- **Round 206, numbers struck in a waterfall combo** by a value line or a line's stretch move along their bar, or up and along, where neither up nor along alone has room. Test: `test/a-waterfall-combo-number-leaves-the-lines.test.ts`.
- **Round 206, a line's number at an axis break** is no longer moved onto its own marker where another place is clear. Test: `test/a-point-number-leaves-the-cut-clear-of-its-line.test.ts`.
- **Round 206, a line's numbers on a sideways chart** stay on the canvas where they move off one another. Test: `test/a-sideways-number-stays-on-the-canvas.test.ts`.
- **Round 206, a long ring number on a radar** ("5,000 million DKK") is moved or left out, not written across a spoke's name. Test: `test/a-radar-ring-number-clears-the-spoke-names.test.ts`.
- **Round 206, a sideways Marimekko** reserves the share each name is printed with, so "Denmark (100%)" is not cut. Test: `test/a-sideways-mekko-keeps-a-name-beside-its-share.test.ts`.
- **Round 206, Same scale pressed twice** gives the same scale the second time. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 206, a butterfly's series headers** are measured bold, as drawn. Test: `test/a-butterfly-header-is-fitted-as-bold-as-it-is-drawn.test.ts`.
- **Round 206, nits, elsewhere:** the chart sweep draws Marimekko and waterfall combos, and the regression runbook, handoff page and a code comment are brought up to date.
- **Round 205, a line's number at an axis break** is no longer moved off the break onto its own line, where another place is clear. Test: `test/a-point-number-leaves-the-cut-clear-of-its-line.test.ts`.
- **Round 205, nits, on the chart:** a line's number at the foot of a sideways chart stays whole, and a sideways waterfall measures its bold total as bold. Test: `test/a-sideways-number-stays-on-the-canvas.test.ts`.
- **Round 205, nits, elsewhere:** a greyed button among the options looks greyed, and the publishing runbook, handoff page and two code comments are brought up to date.
- **Round 204, a red check or an outside pull request** can no longer hold back the publishing of a build that passed. Test: `test/workflows.test.ts`.
- **Round 204, a waterfall column's number at an axis break** goes past the break under or over its bar, where round 203 could still slide it into the cut or onto its line. Test: `test/a-slid-number-stays-out-of-the-axis-break.test.ts`.
- **Round 204, nits:** the tool that waits for a deploy answers "live" when a later build holds the awaited change. Test: `test/fix-k7-harness-gaps-and-docs.test.ts`.
- **Round 203, the live site and the skill download** always come from the newest build that passed its checks, also when several changes are merged in quick succession. Test: `test/workflows.test.ts`.
- **Round 203, a waterfall column's number at the height of an axis break** no longer ends in the cut or costs a line its number (a fault from round 202). Test: `test/a-slid-number-stays-out-of-the-axis-break.test.ts`.
- **Round 203, nits:** a Pareto with only lines prints their values without a percent sign, and a very large Pareto with clustered columns keeps its Log scale box. Test: `test/a-pareto-split-into-panels-keeps-its-log-scale.test.ts`.
- **Round 202, a waterfall column's number slid clear of a line** no longer lands in the cut of a broken axis (a fault from round 201). Test: `test/a-slid-number-stays-out-of-the-axis-break.test.ts`.
- **Round 202, a Pareto drawn as small multiples** keeps its Log scale box live, as its panels are logarithmic (a fault from round 201). Test: `test/a-pareto-split-into-panels-keeps-its-log-scale.test.ts`.
- **Round 202, nits:** the skill reference and manual on a Pareto's log scale, the Gantt progress fill and the style buttons, a code comment, and the `minimatch` advisory in the development tools.
- **Round 201, a combo column's number that only a line runs through** slides along its bar, so it is not left struck and the line keeps its number. Test: `test/a-segment-number-only-a-line-crosses-slides-along-its-bar.test.ts`.
- **Round 201, a Pareto chart** greys Log scale, which it does not draw, instead of Axis break, and keeps its percent axis where the box was ticked. Test: `test/axis-break-is-greyed-on-a-log-scale.test.ts`.
- **Round 201, nits:** a queued agenda insert keeps the colours of its press, the manual and the Excel note name the right manifest files, and the manual says when the pane names the style in force. Tests: `test/a-queued-agenda-insert-keeps-the-style-of-its-press.test.ts` and `test/excel-nohost.test.ts`.
- **Round 200, a sideways clustered combo** keeps a line's number over bars below zero (a fault from round 199), and keeps a column's number off the bar over it in any Segment order. Test: `test/a-callout-over-a-combo-number-and-a-covered-column-number.test.ts`.
- **Round 200, a ring number on a scale below zero** moved off a name is left out instead of landing by another ring. Test: the same file.
- **Round 200, nits:** typing in a very large sheet with Log scale ticked no longer reads it whole on each key, the Excel tests' fake also refuses unloaded counts, and a comma in the handoff. Tests: `test/axis-break-is-greyed-on-a-log-scale.test.ts` and `test/excel-hidden-helper-column-is-not-left-out.test.ts`.
- **Round 199, a callout tail** stops short of a combo line's own number. Test: `test/a-callout-over-a-combo-number-and-a-covered-column-number.test.ts`.
- **Round 199, a difference or growth arrow** is not drawn from a log-scale zero that has no point (dot, lollipop, range, and a line with no series named). Test: the same file.
- **Round 199, a clustered combo with overlap** no longer moves a column's number under the next bar. Test: the same file.
- **Round 199, a radar or radial ring number** moved off a name is left out instead of landing by another ring. Test: the same file.
- **Round 199, Excel** no longer says rows are unread for whole columns (a fault from round 198), and counts hidden rows past the window among those left out. Test: `test/excel-hidden-helper-column-is-not-left-out.test.ts`; its fake now refuses a property nothing loaded.
- **Round 199, nits:** Axis break stays live on a log scale with nothing over zero, the status strip keeps Stop on its first line, and two passages of the manual and one list in the docs. Test: `test/axis-break-is-greyed-on-a-log-scale.test.ts` and `test/status-note-scrolls-and-forced-colors.test.ts`.
- **Round 198, a dot, lollipop or range chart on a log scale** draws no point for zero or less. Test: `test/a-log-dot-a-waterfall-combo-and-a-radial-number.test.ts`.
- **Round 198, a combo over waterfall columns** reads a line's own numbers for an arrow or callout set to it. Test: the same file.
- **Round 198, a callout** stays where it stood over a number lifted above its own point (a fault from round 197). Test: the same file.
- **Round 198, a horizontal line chart** colours a cell's number without making it bold, so none is lost (from round 197). Test: the same file.
- **Round 198, radial bars** keep the outer ring's number off the category name over it. Test: the same file.
- **Round 198, a pale cell colour** on independent line axes leaves the number its series colour. Test: the same file.
- **Round 198, Explode** of a chart the pane did not hold can be undone with Ctrl+Z. Test: `test/fix-v2-pane-explode-locale.test.ts`.
- **Round 198, a cell typed with a decimal comma** no longer writes itself back over an undo or a paste. Test: `test/datasheet-typed-decimal-comma.test.ts`.
- **Round 198, Excel** also leaves the sentence out for whole columns, and where hidden rows are all that lie past the window. Test: `test/excel-hidden-helper-column-is-not-left-out.test.ts`.
- **Round 198, nits:** Axis break is greyed on a log scale, the status strip no longer squeezes its note and timer, one spelling of PowerPointApi, a stale comment and two lists in the docs. Test: `test/axis-break-is-greyed-on-a-log-scale.test.ts`.
- **Round 197, Same Scale** reads a combo's range from its data, not from an axis minimum already stored on it. Test: `test/a-cell-colour-and-a-struck-number-on-lines.test.ts`.
- **Round 197, a callout's tail** no longer strikes through a combo's or a line's number or a column total. Test: the same file.
- **Round 197, a cell's own colour** on a combo point colours the number without making it bold or the marker larger, so no name is cut and no number lost; on a line or combo point it is written only where it can be read on the background, and a horizontal line chart colours its numbers too. Test: the same file.
- **Round 197, the pane** offers a series for a line chart's difference arrow, leaves out column controls a combo's columns cannot use, and keeps Axis scale on a slope or sparkline chart that also says bump. Test: `test/pane-offers-what-the-chart-as-drawn-reads.test.ts`.
- **Round 197, Excel** no longer says rows or columns were not read when only hidden cells lie past the window. Test: `test/excel-hidden-helper-column-is-not-left-out.test.ts`.
- **Round 197, nits:** the manual and skill reference on which charts read a difference series and cell colours, and the experiment script's browser session folder.
- **Round 196, a cell's own colour** is drawn on a combo's line and marker points, and on slope, bump and sparkline points. Test: `test/a-cell-colour-on-every-line-point-and-a-shared-floor.test.ts`.
- **Round 196, Same Scale** no longer leaves numbers below the shared minimum on the first press where a set minimum gives way. Test: the same file.
- **Round 196, a callout's tail** no longer strikes through the growth caption. Test: the same file.
- **Round 196, a combo with a set axis minimum** counts the room for the line's number from that minimum. Test: the same file.
- **Round 196, the pane** offers no Axis scale boxes on a bump chart or a combo over 100% or Mekko columns. Test: `test/no-axis-scale-boxes-where-no-axis-reads-them.test.ts`.
- **Round 196, nits:** two docs sentences on which charts read Axis scale and radar panels, a script's header, and the tracker sweep's exit code with `--json`.
- **Round 195, a set Axis scale end** no longer sends the other end far past the data when an Error or Target row, a value line, small multiples or a combo's line is added. Test: `test/a-set-axis-end-holds-the-other-near-the-data.test.ts`.
- **Round 195, Gantt** dates of holidays outside the plan no longer stretch the axis. Test: `test/a-gantt-holiday-a-butterfly-share-and-a-gauge-leader.test.ts`.
- **Round 195, a butterfly's negative value** shown as a share keeps its minus. Test: the same file.
- **Round 195, a pie or gauge leader** no longer touches a label at twelve o'clock. Test: the same file.
- **Round 195, Same Scale** shows negative numbers on the first press where a chart has a set minimum of zero and another takes the axis below it. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 195, Insert batch** takes the style in force when the button is pressed, not when its turn comes.
- **Round 195, docs:** what the dot styles do with IBCS notation, and what radar bars and a stacked radar do with per-spoke scales.
- **Round 194, Insert batch** draws each chart in the imported or deck style, under the chart's own. Test: `test/insert-batch-draws-in-the-style-in-force.test.ts`.
- **Round 194, dot, lollipop and range charts** have solid legend chips, as their dots are. Test: `test/a-dot-chart-a-hidden-band-row-and-an-unsummable-index.test.ts`.
- **Round 194, a band row that is not drawn** is no longer read by an arrow or a callout. Test: the same file.
- **Round 194, security:** a chart with an object where a number or name belongs no longer leaves the pane without its controls. Test: the same file.
- **Round 194, Excel** refuses a table whose numbers are not filled in, as the manual says. Test: `test/excel-generate-hygiene.test.ts`.
- **Round 194, Same Scale** does not keep a minimum of zero or more as yours once the shared axis starts below zero. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 193, numbers in bars** are no longer moved off their bar by a value line and left white on the background, and a combo line's number over a broken axis is inked for the cut. Test: `test/a-number-in-its-bar-or-over-the-cut-stays-readable.test.ts`.
- **Round 193, series names** under a callout's bubble step past a number to the room under it. Test: the same file.
- **Round 193, legend chips** are solid for the charts whose marks are solid. Test: the same file.
- **Round 193, Same Scale** keeps the lower set minimum on a second press. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 192, series names** moved out from under a bubble no longer land on other text, and the search has a work limit. Test: `test/a-moved-number-or-name-lands-on-nothing.test.ts`.
- **Round 192, broken axes** keep a combo column's number out of the cut and a waterfall's off the zero line on both sides of it. Test: the same file.
- **Round 192, Same Scale** gives both charts one axis on the first press where a set minimum is over a chart's negative numbers. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 192, the difference arrow's series box** says what it reads on 100% and Marimekko charts.
- **Round 191, difference arrows** on 100% and Marimekko charts read the named series, not the column totals, and the pane offers the series box there. Test: `test/a-number-in-its-bar-and-a-name-in-sight.test.ts`.
- **Round 191, waterfall numbers** moved for an axis break keep off the zero line. Test: the same file.
- **Round 191, series names** move out from under a callout's bubble that cannot move off them. Test: the same file.
- **Round 191, the render scripts** suggest "agenda" for a wrongly written kind. Test: `test/skill-scripts-unknown-kind-refused.test.ts`.
- **Round 190, Update and Explode** that fail no longer take another chart with the same settings for the one they drew. Test: `test/a-twin-chart-is-not-the-new-one.test.ts`.
- **Round 190, numbers under callouts** are lifted clear more often, over a line where nothing else is free. Test: `test/a-number-and-a-name-are-not-left-unread.test.ts`.
- **Round 190, series names** stay apart and in the order of their lines where a callout or the title is in the way. Test: the same file.
- **Round 190, 100% charts** draw a series' growth arrow level too. Test: the same file.
- **Round 190, the pane's number boxes** take every minus sign a cell takes. Test: the same file.
- **Round 189, 100% charts** draw no difference arrow between two shares and no rising growth arrow, only the change in figures; a column with nothing positive reads its negative total. Test: `test/a-100-percent-chart-draws-no-change-from-its-shares.test.ts`.
- **Round 189, numbers under callouts** move within their bar, and never onto a growth arrow or another line. Test: `test/a-lifted-number-and-a-name-keep-their-places.test.ts`.
- **Round 189, series names** are not moved onto the title or a callout. Test: the same file.
- **Round 189, Excel dates** of one format in one row or column are all written the same way when one cell is too narrow to show its date. Test: `test/excel-date-time-headers.test.ts`.
- **Round 189, the Excel page** no longer says that generating again refreshes the chart on the slide.
- **Round 188, numbers under callouts** stay where they belong: a number inside a bar stays in it, and a total is no longer left hanging where a bubble was. Test: `test/a-lifted-number-and-a-name-keep-their-places.test.ts`.
- **Round 188, a combo's numbers** are no longer dropped to make way for a value line's label that moves afterwards. Test: the same file.
- **Round 188, a sideways line chart** keeps a number on its point's side of the zero line, where there is room. Test: the same file.
- **Round 188, series names** of a line chart keep the order of their lines when numbers crowd the right side. Test: the same file.
- **Round 188, Excel time headers** ignore text a format prints in quotes. Test: `test/a-narrow-time-header-reads-as-the-time.test.ts`.
- **Round 188, the pane's tabs and menu** leave arrow keys held with Alt, Ctrl or Meta to the browser. Test: `test/a-held-arrow-is-left-to-the-host.test.ts`.
- **Whole numbers print without a decimal.** A chart of 3, 6 and 8 read "3.0", "6.0" and "8.0"; on automatic decimals it now reads 3, 6 and 8, on the value axis too. Charts you already have change at their next update. Test: `test/whole-numbers-print-no-decimal.test.ts`.
- **A Pareto's line starts at the top of the first bar.** The bars' axis ends at their total. It ended at the largest bar, and the line began inside that bar, often on its number. Charts you already have change at their next update; an axis you set stays. Test: `test/pareto-line-starts-at-the-first-bar.test.ts`.
- **Long series names take two lines** in the margin at the right, where they shrank to about 6 pt. Test: `test/long-series-names-take-two-lines.test.ts`.
- **Same scale takes in combos** whose lines share the columns' axis. Value lines past the data now widen the axis of such a combo too. Test: `test/same-scale-takes-combos-with-one-axis.test.ts`.
- **Round 176, combo line numbers** are inked and placed after they have moved: none is white on white, on another line's number, under another line, or across a column's top. Test: `test/a-combo-lines-numbers-are-placed-and-inked-once-moved.test.ts`.
- **Round 176, dot, lollipop and range labels** that have free room are drawn again, and charts with thousands of them build in under a second, not three. Tests: `test/a-dot-label-with-room-is-not-dropped.test.ts`, `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 176, legend keys** keep their nudge when you type into an empty series row. Test: `test/a-legend-nudge-keeps-its-series-past-a-blank-row.test.ts`.
- **Round 176, the options panel** gives each control its own words: a click on "log scale", "to" or "suffix" no longer acts on another box. Test: `test/a-rows-words-act-on-their-own-control.test.ts`.
- **Round 176, a waterfall's mean line** leaves out spacers and "of which" columns, and a callout on an empty "of which" column points at its level. Test: `test/a-callout-on-an-empty-step-points-at-its-level.test.ts`.
- **Round 176, a tile map too small for mini bars** is described and coloured as the plain map it draws. Test: `test/a-map-too-small-for-bars-is-read-as-a-plain-map.test.ts`.
- **Round 176, dates** with a long run of spaces no longer stall the chart, and a few more dates that do not exist are refused. Test: `test/a-date-is-read-at-one-bounded-entrance.test.ts`.
- **Round 176, a very long title in a huge font** builds in seconds. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 176, see-through colours** leave no stripes on pie slices and areas. Test: `test/a-see-through-colour-leaves-no-stripes-in-a-pieced-mark.test.ts`.
- **Round 176, narrow charts and panes** keep the scatter colour key on the chart and the option boxes as wide as their hints. Test: `test/a-narrow-frame-holds-the-colour-key-and-the-hints.test.ts`.
- **Round 177, a waterfall's mean** no longer counts empty steps or spacers, no growth or difference arrow is drawn to or from an empty step, and an "of which" part after a gap stands on the part before it. Test: `test/a-waterfall-measures-what-was-filled-in.test.ts`.
- **Round 177, numbers on see-through fills** are inked for the colour you see, so none is white on a pale fill, and Harvey balls have no stripes. Test: `test/ink-on-a-see-through-fill-is-judged-as-seen.test.ts`.
- **Round 177, combo line numbers** stay sideways when a column's number is near, are inked in very large charts too, and add no empty decade to a logarithmic axis. Tests: `test/a-sideways-combo-keeps-its-line-numbers.test.ts`, `test/ink-on-a-see-through-fill-is-judged-as-seen.test.ts`.
- **Round 177, large dot and combo charts** from a shared file can no longer stall PowerPoint for minutes. Test: `test/work-on-one-spot-is-bounded.test.ts`.
- **Round 177, the options panel** keeps a tick box and the series colours on their own rows. Test: `test/a-narrow-pane-keeps-boxes-and-cells-in-view.test.ts`.
- **Round 177, dates** that name no real day are refused in more spellings. Test: `test/a-date-is-read-at-one-bounded-entrance.test.ts`.
- **Round 178, dates** with a time beside them are read again: round 177 had refused real days such as 29 February. Test: `test/a-time-beside-a-date-is-not-its-day.test.ts`.
- **Round 178, Harvey balls** in see-through text show empty as empty. Test: `test/a-see-through-colour-tints-as-it-is-seen.test.ts`.
- **Round 178, a value line** no longer strikes through a clustered-stacked chart's totals. Test: `test/a-level-line-moves-a-stacks-total.test.ts`.
- **Round 178, a combo's highest line number** keeps its full size on a logarithmic axis, a set maximum and a waterfall. Test: `test/a-combos-top-line-number-has-room.test.ts`.
- **Round 178, sideways line charts** with many categories shrink or drop their numbers instead of printing them on each other, and sideways combo numbers keep a space between them. Tests: `test/a-sideways-lines-numbers-fit-their-rows.test.ts`, `test/a-sideways-combos-numbers-keep-a-space.test.ts`.
- **Round 178, tints** of see-through colours match the colour you see, and the pane says when a slope, bump or sparkline chart leaves the band rows out. Tests: `test/a-see-through-colour-tints-as-it-is-seen.test.ts`, `test/carried-row-is-said-and-has-no-swatch.test.ts`.
- **Round 179, Same scale** puts slope charts and sparklines on the shared scale too. Test: `test/same-scale-reads-where-a-slope-chart-or-sparkline-starts.test.ts`.
- **Round 179, a chart inside a group you made** is no longer passed over in the selection: Same scale, Edit and Explode say to ungroup it. Test: `test/a-chart-inside-a-group-you-made-is-not-left-out-of-the-selection.test.ts`.
- **Round 179, clustered-stacked totals** are fitted to their own column instead of printing through each other. Test: `test/a-clustered-stacks-totals-fit-their-own-columns.test.ts`.
- **Round 179, gantt** figure columns and bracket labels keep to their own room. Test: `test/a-gantts-figures-and-brackets-keep-to-their-own-room.test.ts`.
- **Round 179, sideways line charts** with two close dates keep their other numbers, and sideways waterfall combos keep a space between numbers. Tests: `test/a-sideways-lines-close-dates-keep-the-other-numbers.test.ts`, `test/a-sideways-waterfall-combos-numbers-keep-a-space.test.ts`.
- **Round 179, scatter** group legends stay above the plot when there are marginals on the right. Test: `test/a-scatters-group-legend-stays-above-the-plot.test.ts`.
- **Round 179, dumbbell charts** with a blank last category put a colour chip beside each series name. Test: `test/a-dumbbell-with-a-blank-last-category-still-says-whose-name-is-whose.test.ts`.
- **Round 179, an axis break** no longer strikes through a band's name or hides a dot. Test: `test/a-band-name-and-a-dot-keep-off-the-axis-break.test.ts`.
- **Round 179, typing in a very large sheet** no longer stalls the pane on each key. Test: `test/an-edit-of-a-paused-sheet-reads-none-of-it.test.ts`.
- **Round 179, dates** that do not exist are refused even with an hour and a zone beside them. Test: `test/a-time-beside-a-date-is-not-its-day.test.ts`.
- **Round 180, a chart inside a group you made** is also found when the group is nested deep, or is at least refused when the group will not open, and after a press made while the pane was writing, and by Insert, which no longer draws over it. Test: `test/a-chart-inside-a-group-you-made-is-not-left-out-of-the-selection.test.ts`, `test/a-press-made-while-a-write-runs-stays-refused.test.ts`.
- **Round 180, gantt** bracket names and column headings use the room that is free, and a very low chart leaves bracket rows out instead of crowding the tasks. Test: `test/a-gantts-bracket-names-and-column-headings-use-their-room.test.ts`.
- **Round 180, Same scale** on slope charts and sparklines takes their value lines, targets and whiskers into the scale, and a logarithmic combo whose columns have nothing over zero keeps its bars. Test: `test/same-scale-holds-a-slope-charts-lines-and-targets.test.ts`.
- **Round 180, a paused very large sheet** is not read on each key by sunburst and tile map options. Test: `test/an-edit-of-a-paused-sheet-reads-none-of-it.test.ts`.
- **Round 180, combo lines** with no value over zero have room for their numbers. Test: `test/a-combos-line-numbers-have-room-when-no-value-is-over-zero.test.ts`.
- **Round 180, a target gap** no longer pushes a waterfall number onto the cut of a broken axis. Test: `test/a-target-gap-keeps-numbers-out-of-the-axis-break.test.ts`.
- **Round 180, a sideways dumbbell** keeps each number in its own row. Test: `test/a-sideways-dumbbells-numbers-stay-in-their-own-row.test.ts`.
- **Round 180, dates close together** on a line chart: two or three have their numbers stacked, and a sideways chart names one of them. Tests: `test/a-line-numbers-on-close-dates-do-not-print-on-each-other.test.ts`, `test/a-sideways-date-lines-tight-cluster-still-has-a-name.test.ts`.
- **Round 181, a chart inside a group you made** is no longer reported as gone when you update or explode the chart the pane holds, and a selection that could not be read is no longer called a lost chart. Tests: `test/a-chart-inside-a-group-you-made-is-not-left-out-of-the-selection.test.ts`, `test/explode-unconfirmed-is-not-gone.test.ts`, `test/a-press-made-while-a-write-runs-stays-refused.test.ts`, `test/a-refused-selection-is-said-as-its-own-read-would-say-it.test.ts`, `test/two-untitled-charts-of-one-slide-are-named-once.test.ts`.
- **Round 181, gantt tasks** keep pointing at the right task in the After row when a column is added or removed, and many section rows no longer slow the drawing down. Tests: `test/a-gantts-task-numbers-follow-their-tasks-when-a-column-comes-or-goes.test.ts`, `test/a-gantts-figure-column-is-measured-once-and-as-it-is-drawn.test.ts`.
- **Round 181, category, series and line numbers** on low or crowded charts are no longer printed on each other, into the title or unevenly spread. Tests: `test/a-rescued-category-name-is-clear-of-the-names-beside-it.test.ts`, `test/a-line-number-is-moved-only-where-it-reads-better.test.ts`, `test/names-spread-to-fit-are-left-where-they-were-spread.test.ts`.
- **Round 181, variance, dot and total numbers** fit the room they have, and stay by their own row and bar. Tests: `test/variance-numbers-fit-their-own-room.test.ts`, `test/a-sideways-dot-number-keeps-to-its-row-among-blank-ones.test.ts`, `test/a-falling-columns-total-is-lifted-past-its-target-tick-alone.test.ts`.
- **Round 181, sparklines** with error whiskers are scaled from the first series, and a pie that says semi is drawn like any other. Tests: `test/a-sparklines-whiskers-stand-on-its-first-series.test.ts`, `test/a-pie-is-laid-out-alike-whatever-semi-says.test.ts`.
- **Round 182, a gantt's After numbers** follow their tasks when a task column is inserted or removed, on any gantt. Test: `test/a-gantts-task-numbers-follow-their-tasks-when-a-column-comes-or-goes.test.ts`.
- **Round 182, a chart inside a group you made** is not called gone where PowerPoint would not say what your groups hold, and Explode with nothing selected asks you to ungroup it. Test: `test/a-chart-inside-a-group-you-made-is-not-left-out-of-the-selection.test.ts`.
- **Round 182, dot, lollipop and range numbers** stand clear of error whiskers and target ticks. Test: `test/a-dot-charts-numbers-stand-clear-of-whiskers-and-targets.test.ts`.
- **Round 182, a line's numbers** are moved off the title only where they are under its words. Test: `test/a-line-number-is-moved-only-where-it-reads-better.test.ts`.
- **Round 182, callouts** on very crowded charts no longer take many seconds to place. Test: `test/a-spent-callout-search-builds-no-more-spots.test.ts`.
- **Round 182, zeros on upright dot charts** are not struck through by the baseline. Test: `test/a-number-is-not-struck-by-the-zero-line.test.ts`.
- **Round 182, pies and waffles:** a pie asked to pull out a slice with nothing in it is no longer shrunk, and an empty waffle stays on its frame. Test: `test/a-slice-with-nothing-to-show-pulls-nothing.test.ts`.
- **Round 182, bump charts and sparklines** draw no whiskers or target ticks off the chart, and Same scale reads a sparkline with band rows right. Test: `test/a-whisker-stays-where-it-has-a-place.test.ts`.
- **Round 182, small charts** keep legend chips, totals, brackets and milestones on the chart. Test: `test/a-small-frame-keeps-its-marks-on-the-chart.test.ts`.
- **Round 183, no pale specks at the tip of a slice.** In PowerPoint for the web, Harvey balls and exploded pie slices showed pale specks at the centre. A solid slice now has a few larger triangles under its fine ones there, and its fine ones do not stick out past the centre on small, exploded and Harvey-ball pies. Test: `test/a-solid-slice-has-no-pale-tip.test.ts`.
- **Round 183, numbers and the zero line.** Dot, lollipop, range and line numbers are no longer struck through by the zero line, and a zero at the top of a chart stays on it. Test: `test/a-number-is-not-struck-by-the-zero-line.test.ts`.
- **Round 183, sparklines** leave a gap at a missing value instead of drawing across it. Test: `test/a-sparkline-breaks-at-a-missing-value.test.ts`.
- **Round 183, Bridge gaps** joins a combo chart's line too. Test: `test/bridge-gaps-joins-a-combo-line.test.ts`.
- **Round 183, smaller ones:** one selected chart that is too large to read says so, a time of day in a narrow Excel column reads as the time, and Copy steps and the stop self-test no longer report what they could not see. Tests: `test/selection-read-config-budget.test.ts`, `test/a-narrow-time-header-reads-as-the-time.test.ts`, `test/pane-host-actions.test.ts`, `test/fix-h4-selftest-and-probes.test.ts`.
- **Round 184, numbers and the zero line.** Line, combo, dot, lollipop and range numbers keep off the zero line in more places, and a sideways line or area chart now draws it. With Gridlines on, box plots, violins and candlesticks have their zero gridline. Tests: `test/a-number-is-not-struck-by-the-zero-line.test.ts`, `test/a-value-axis-has-a-line-at-zero.test.ts`.
- **Round 184, Bridge gaps** on a combo keeps column numbers off the joined stretch. Test: `test/bridge-gaps-joins-a-combo-line.test.ts`.
- **Round 184, sideways totals** struck by a Target tick no longer print on a dot's number. Test: `test/a-moved-total-stays-off-the-dot-numbers.test.ts`.
- **Round 184, narrow Excel columns:** durations, elapsed times and percent headers read as the cell shows them. Test: `test/a-narrow-time-header-reads-as-the-time.test.ts`.
- **Round 184, smaller ones:** Update no longer gives a count of left-behind shapes for a chart an older build drew, two self-tests no longer report what they could not see, the short task pane keeps its out-of-date warning, and the manual and notes are corrected. Tests: `test/old-chart-is-one-shape-by-its-fill.test.ts`, `test/fix-h4-selftest-and-probes.test.ts`, `test/selftest.test.ts`.
- **Round 185, numbers and the zero line.** Keeping off the zero line no longer costs a number: line and combo numbers are drawn (with the line through them where there is no other place) instead of being left out or printed on each other, and the last step that moves labels keeps off it too. Test: `test/a-number-is-never-lost-to-the-zero-line.test.ts`.
- **Round 185, slope charts** name a series that only has a value in a middle period. Test: `test/a-number-is-never-lost-to-the-zero-line.test.ts`.
- **Round 185, radar small multiples** with per-spoke scales or a peer band are drawn as one chart, since both compare the series, and each panel of radial bars takes its series' colour. Test: `test/radar-small-multiples-compare-or-keep-colour.test.ts`.
- **Round 185, reopening a waterfall** with an empty series row above its data no longer adds that series to the legend. Test: `test/pane-state.test.ts`.
- **Round 185, smaller ones:** time and percent headers from a narrow Excel column follow the cell's format, and an absurdly large number there no longer stops Generate; a deck scan notices a slide replaced while it runs; a semi-circle gauge no longer offers Explode slices; and some notes and self-test verdicts are more exact. Tests: `test/a-narrow-time-header-reads-as-the-time.test.ts`, `test/deck-scan-reads-tag-keys-before-values.test.ts`, `test/a-gauge-offers-no-explode.test.ts`, `test/old-chart-is-one-shape-by-its-fill.test.ts`, `test/selftest.test.ts`.
- **Round 187, line and combo numbers** no longer move onto target ticks, error bars, value lines or arrows when they step off the zero line, two numbers that had room are no longer left out, and the difference caption is no longer printed on one. Test: `test/a-number-keeps-clear-of-everything-drawn.test.ts`.
- **Round 187, callouts:** a column total that a callout bubble would cover, with no other place for the bubble, goes up over it, where there is room. Test: `test/a-number-keeps-clear-of-everything-drawn.test.ts`.
- **Round 187, a table made from a waterfall** no longer adds a Target row into its totals. Test: `test/pane-state.test.ts`.
- **Round 187, smaller ones:** narrow Excel columns show the decimals of elapsed seconds and very large percents in full. Test: `test/a-narrow-time-header-reads-as-the-time.test.ts`.
- **Round 186, numbers beside the zero line.** A line or combo number moves off the zero line only after every number has its place and only into free room, so the move no longer drops or buries another number. A sideways number is no longer printed on its own point's marker. Test: `test/a-number-steps-off-a-line-only-into-free-room.test.ts`.
- **Round 186, callouts** no longer lift a column total, or another number, off its column; series names, line labels and the difference caption still step clear of a callout. Test: `test/a-number-steps-off-a-line-only-into-free-room.test.ts`.
- **Round 186, a waterfall's opening total** survives reopening the chart when an empty series row, or a Target row, stands above the data. Test: `test/pane-state.test.ts`.
- **Round 186, slope charts** name a series that only has a value in a middle period without the value, which stood under the last period. Test: `test/a-number-is-never-lost-to-the-zero-line.test.ts`.
- **Round 186, smaller ones:** radar small multiples have a ring at or beyond the highest value; time and percent headers from a narrow Excel column show the digits and decimals their format asks for; and some self-test and update counts are more exact. Tests: `test/radar-small-multiples-compare-or-keep-colour.test.ts`, `test/a-narrow-time-header-reads-as-the-time.test.ts`, `test/selftest.test.ts`, `test/old-chart-is-one-shape-by-its-fill.test.ts`.
- **Round 175, a combo's nudged legend keys** follow their own series when a row is removed or added. Test: `test/a-combo-nudge-follows-its-own-series.test.ts`.
- **Round 175, column totals on dot, lollipop and range charts** clear the marks and keep their size; a stacked chart set to dots no longer lifts its totals off its bars. Test: `test/a-total-clears-the-dot-only-where-there-is-one.test.ts`.
- **Round 175, a small tile map set to mini bars** draws a plain map of the first series; it drew blank tiles. Test: `test/a-glyph-map-too-small-for-bars-is-a-plain-map.test.ts`.
- **Round 175, dot and range charts with long labels** build two to three times quicker, and a shaded gap between stepped lines quicker too. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 175, a callout on a waterfall step of zero or a blank** points at the level there, not at zero. Test: `test/a-callout-on-an-empty-step-points-at-its-level.test.ts`.
- **Round 175, close lines on a narrow combo** keep their numbers apart from the next category's. Test: `test/combo-numbers-of-close-lines-stay-apart.test.ts`.
- **Round 175, a date that does not exist, written with a weekday** ("Sat, 2026-02-31") or a time ("Feb 31 14:00 2026"), is no date. Test: `test/a-date-that-does-not-exist-is-refused-with-a-weekday.test.ts`.
- **Round 175, small multiples** name each panel with its scenario. Test: `test/a-panel-names-its-scenario.test.ts`.
- **Round 175, the log scale box** stays beside its words in a narrow pane, and the manual and README say what a forecast column looks like in PowerPoint.
- **Round 174, ring slices and radar bars on a slide** are filled to their outer edge: a thick ring or a wide slice showed slivers between its pieces, and a thin slice poked out. Test: `test/a-ring-slice-stays-inside-its-angles.test.ts`.
- **Round 174, dot, lollipop and range charts with huge fonts or thousands of long names** build in seconds; they could run for a minute or run out of memory. A long line chart builds quicker. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 174, a date that does not exist** ("31 Feb 2026 14:00") is no date; it became 3 March. Test: `test/a-day-that-does-not-exist-is-no-date-with-a-time.test.ts`.
- **Round 174, a combo's nudged labels** follow a row or column edit to their own series. Test: `test/a-combo-nudge-follows-its-own-series.test.ts`.
- **Round 174, two combo lines close together** both print their numbers, clear of each other's markers. Test: `test/two-close-combo-lines-both-say-their-numbers.test.ts`.
- **Round 174, a smooth line on unevenly spaced dates** no longer loops back on itself, and a stepped line's ribbon steps with it. Test: `test/a-smooth-line-on-uneven-dates-runs-forward.test.ts`.
- **Round 174, slope and bump charts** name a scenario series as the other charts do. Test: `test/slope-and-bump-print-the-scenario.test.ts`.
- **Round 174, a column total** clears a dot or marker at the top of its column, and a waterfall's connector crosses a step of zero or a blank. Test: `test/a-total-clears-its-dot-and-a-connector-crosses-an-empty-step.test.ts`.
- **Round 174, a narrow pane or 200% zoom** keeps the focused datasheet cell clear of the names column, keeps the arrow and value-line tick boxes beside their words, and the group chevron beside its name. A paste ends the "Undo delete" offer. Tests: `test/a-narrow-pane-keeps-boxes-and-cells-in-view.test.ts`, `test/template-delete-offers-undo.test.ts`.
- **Round 173, doughnuts, gauges, sunbursts and radar bars on a slide** end each slice at its angle. In PowerPoint a corner of the next slice stood on it. Charts already on slides change at their next update. Test: `test/a-ring-slice-stays-inside-its-angles.test.ts`.
- **Round 173, a confidence band and the shading between two lines** follow the lines: on a logarithmic axis, and on stepped, smooth or bridged lines. An area sparkline no longer hides an earlier series' line. Test: `test/a-ribbon-runs-where-its-lines-run.test.ts`.
- **Round 173, dot, lollipop and range charts** keep the series names apart, draw a measured 0 on a range chart, and keep a number off a number further along. A sideways waterfall sizes its "Gap" labels to the rows. Test: `test/dots-and-ranges-keep-their-marks-apart.test.ts`.
- **Round 173, a butterfly's single series facing a stack** keeps room for its numbers, and a tile map of one value shows that value by its colour. Test: `test/a-lone-flank-and-a-one-value-map-say-their-numbers.test.ts`.
- **Round 173, nudged labels** of a Gantt chart's owner and remark, and of a combo's stacked waterfall, follow a row or column edit. Test: `test/gantt-gutter-nudges-and-a-month-with-a-year.test.ts`.
- **Round 173, a narrow pane or 200% zoom** keeps the datasheet readable, and tick boxes and group names no longer wrap badly. Undo by keyboard ends the "Undo delete" offer. Tests: `test/a-narrow-pane-keeps-boxes-and-cells-in-view.test.ts`, `test/template-delete-offers-undo.test.ts`.
- **Round 173, on a scatter without a background and with light text** the low end of the colour scale is dark, and a logarithmic line draws no difference arrow to a point it does not have. Test: `test/a-ribbon-runs-where-its-lines-run.test.ts`.
- **Round 172, a label of a name and a number** is cut in the name. On a slope, a line or a butterfly the number went. Test: `test/a-label-keeps-its-number.test.ts`.
- **Round 172, a table of sparklines and a butterfly of thin bars** print every number. The first row's or the longest bar's was left out. Test: `test/a-label-keeps-its-number.test.ts`.
- **Round 172, the series names beside a stack** whose last column has blanks stand in the order of the stack. Test: `test/a-label-keeps-its-number.test.ts`.
- **Round 172, a milestone on a Gantt chart's last day** no longer covers the start of the owner or the remark. Test: `test/a-label-keeps-its-number.test.ts`.
- **Round 172, a sum that cancels out** is 0, in a cell's formula, a total and a waterfall's percentages. It printed twelve decimals, or a percentage in the quadrillions. Test: `test/a-sum-that-cancels-out-is-zero.test.ts`.
- **Round 172, Stop** also holds back the slide that takes another one's place. Test: `test/a-stop-before-the-one-write-writes-nothing.test.ts`.
- **Round 172, the previews of the elements and the agenda** follow a change of style. Test: `test/a-style-change-reaches-every-preview.test.ts`.
- **Round 172, a chart without a background and with light text** has dark numbers on its pale parts. Test: `test/marks-with-no-place-and-ink-on-an-unpainted-canvas.test.ts`.
- **Round 172, a mean, an arrow or a whisker at zero or less** is not drawn on a logarithmic axis, where it has no place. Test: `test/marks-with-no-place-and-ink-on-an-unpainted-canvas.test.ts`.
- **Round 172, a narrow sunburst** is drawn; its outer names took all of its room. Test: `test/sunburst.test.ts`.
- **Round 172, a random sweep of the chart settings** found numbers that were missing, struck through or on top of each other: on sideways bars, dots, ranges, lines, combos, bubbles and deviations. Test: `test/charts-the-sweep-of-settings-found-wrong.test.ts`.
- **Round 171, line labels, the growth arrow and value lines** keep out of the way of numbers on every chart: a line's label is not cut at the edge of an upright chart, an arrow does not end in the grand total, and a value line does not strike through the numbers of a combo or a box plot. Test: `test/a-number-in-the-way-gives-way-on-every-chart.test.ts`.
- **Round 171, Stop** also holds back a chart that goes in as one picture or as a slide of its own: nothing is added after it. Test: `test/a-stop-before-the-one-write-writes-nothing.test.ts`.
- **Round 171, a chart link** pasted into a tab that shows the pane no longer loads the pane again, which lost what was not saved. Test: `test/pane-stored-style-and-share-link-are-checked.test.ts`.
- **Round 171, the number of a radar's outer ring** keeps clear of the name over it. Test: `test/overlap-budget.test.ts`.
- **Round 171, a sideways chart** gives a line's label a box as wide as its text, and draws no number below the picture. Test: `test/a-number-in-the-way-gives-way-on-every-chart.test.ts`.
- **Round 171, a waterfall gap's label** is clear of the level a difference arrow is measured from. Test: `test/a-number-beside-its-bar-is-clear-of-its-row.test.ts`.
- **Round 171, a Harvey ball** can be seen in the dark style. Test: `test/elements-gantt2.test.ts`.
- **Round 171, the radar in the gallery** no longer comes with a set axis, which stayed behind when the numbers were changed. Test: `test/a-number-in-the-way-gives-way-on-every-chart.test.ts`.
- **Round 170, a waterfall with targets** always prints the size of a gap where its column has room for one: numbers of the bar the gap covers took the place. None of them lands on the series names over the chart, on a value line, or, by a broken axis, on another number. Test: `test/a-number-beside-its-bar-is-clear-of-its-row.test.ts`.
- **Round 170, zero or less as an end of a logarithmic axis** is no end anywhere. A line, a target or a value line under the columns was drawn at the foot, and small multiples lost their common axis. Test: `test/a-set-scale-that-is-not-used-is-said.test.ts`.
- **Round 170, a table of sparklines** says so when no row uses the set axis end. Test: `test/a-set-scale-that-is-not-used-is-said.test.ts`.
- **Round 170, the pane** stays where it was scrolled to when a long run ends. Test: `test/focus-the-pane-moves-is-shown.test.ts`.
- **Round 170, a chart link** pasted into a tab that already shows the pane opens its chart, and Ctrl+Z goes back. Test: `test/pane-stored-style-and-share-link-are-checked.test.ts`.
- **Round 169, the skill's scripts** refuse a chart the pane would not open: no list of series or categories, or a series without a list of values. They wrote it without that series and reported success. Test: `test/a-chart-the-pane-refuses-is-not-written.test.ts`.
- **Round 169, a waterfall with targets** keeps the gap's label and the numbers beside it clear of the zero line, upright too, and two numbers of one column clear of each other. Test: `test/a-number-beside-its-bar-is-clear-of-its-row.test.ts`.
- **Round 169, a number on a plate** can be read on a chart without a background, and takes its plate along when it is moved. Test: `test/a-plate-hides-what-is-under-it.test.ts`.
- **Round 169, a set axis end that is not used** is said for a Pareto chart, for a minimum equal to the maximum and for zero or less on a logarithmic axis too, and by the skill's scripts. Test: `test/a-set-scale-that-is-not-used-is-said.test.ts`.
- **Round 169, Insert batch with a tile map of numbers** says that the categories are no codes, where it showed a programming error. Test: `test/a-tile-map-without-a-map-is-nothing-drawn.test.ts`.
- **Round 169, "Edit it"** shows the title box it moves the keyboard to. Test: `test/focus-the-pane-moves-is-shown.test.ts`.
- **Round 168, a whole table from Excel** can be pasted with its headings, at the grey corner cell. That cell took no focus, and so no paste, and from any other the table landed shifted. Test: `test/the-corner-cell-takes-a-whole-table.test.ts`.
- **Round 168, Delete template pressed twice** keeps the note that says Undo delete brings the template back. Test: `test/template-delete-offers-undo.test.ts`.
- **Round 168, a tile map of names that are no codes** is not put on a slide, and the pane says why. The sentence drawn in its place went in as the chart. Test: `test/a-tile-map-without-a-map-is-nothing-drawn.test.ts`.
- **Round 168, a waterfall's number beside its bar** stands clear of the zero line, of the rule over a group of details and of the gap to a target. Test: `test/a-number-beside-its-bar-is-clear-of-its-row.test.ts`.
- **Round 168, value lines past the data at both ends** each stand at their own value. Test: `test/value-lines-past-both-ends-hold-the-axis.test.ts`.
- **Round 168, a set end of the axis that the chart cannot use** is said under the preview. Test: `test/a-set-scale-that-is-not-used-is-said.test.ts`.
- **Round 168, security: callouts, bands and value lines full of long texts** no longer hold the pane for up to a minute. Test: `test/callouts-bands-and-lines-together-are-quick.test.ts`.
- **Round 167, Same scale** takes no end from a chart that is drawn without it. It wrote such a leftover to every chart, which could empty them. Test: `test/same-scale-keeps-a-set-minimum.test.ts`.
- **Round 167, a sideways waterfall** prints the number of a thin bar at the right edge, on its left. It was left out. Test: `test/a-sideways-waterfall-prints-every-number.test.ts`.
- **Round 167, dates such as 01/03/2025 as categories** are read in the chart's number locale by the calendar heatmap, the spacing of a line and the growth rate, as a Gantt already did. Test: `test/category-dates-are-read-in-the-charts-locale.test.ts`.
- **Round 167, a value line on a candlestick, violin, sparkline or slope chart** stands at its value also where an axis end is set that the data cannot live in. Test: `test/a-pin-just-past-the-data-is-not-used.test.ts`.
- **Round 167, a value line at 0** on a chart whose axis does not start there is held by the axis. It stood at the foot, which was another value. Test: `test/a-pin-just-past-the-data-is-not-used.test.ts`.
- **Round 167, security: a text holds 40 lines.** A crafted chart with hundreds of texts of a thousand lines each held the pane for 20 seconds and more. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 166, an axis end set just past the data** is not used, and nothing on the chart is placed as if it were. The columns could be missing, or the targets, value lines and growth arrow stood by a scale that was not drawn. Test: `test/a-pin-just-past-the-data-is-not-used.test.ts`.
- **Round 166, a set scale on a 100% chart or a Marimekko**, which have their own axis, changes nothing. It moved the title and the growth arrow. Test: `test/a-scale-no-axis-reads-changes-nothing.test.ts`.
- **Round 166, a growth arrow** on a chart with a set maximum clears the number of a tall column between its ends. Test: `test/a-growth-arrow-passes-over-the-unit.test.ts`.
- **Round 166, an Update that waited and found its chart gone** says "Nothing was updated.", not "Done.". Test: `test/fix-p1-write-races.test.ts`.
- **Round 166, boxes and lists that cannot be used** for the chosen chart look greyed out, as the note above them says. Test: `test/status-note-scrolls-and-forced-colors.test.ts`.
- **Round 166, a calendar heatmap's description** counts a day that is listed twice once. Test: `test/a-pin-just-past-the-data-is-not-used.test.ts`.
- **Round 166, a long name of several lines** in a narrow Marimekko column keeps the start of each line. Test: `test/a-name-has-room-in-a-label.test.ts`.
- **Round 166, security: a category or series name holds 300 characters**, not 2,000. A crafted chart with long names still held the pane for seconds in some scripts. Test: `test/a-name-has-room-in-a-label.test.ts`, `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 165, a radar with a scale its numbers lie outside** (a minimum of 50 left in the box over values up to 30) is drawn on its own scale, as the other charts are. It put every value on the outer ring. Test: `test/a-scale-the-data-cannot-live-in-is-not-used.test.ts`.
- **Round 165, a growth arrow** also clears the unit of the axis where the maximum is set, and where a wide unit stands over both its ends. Test: `test/a-growth-arrow-passes-over-the-unit.test.ts`.
- **Round 165, a chart that goes on the selected slide** because its own is not in the deck says so when it had to go over what is there. Test: `test/a-chart-that-went-to-another-slide-is-said.test.ts`.
- **Round 165, Ctrl+Z** after the same chart type, template or JSON was chosen twice goes back at the first press, and Ctrl+Y is kept. Test: `test/chart-swap-is-undoable.test.ts`.
- **Round 165, security: a label costs what it has room for**, not what its name is long. A crafted chart of 2,000-character names in Arabic, or with one dash, held the pane for up to 30 seconds. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`, `test/a-long-name-is-cut-as-a-short-one.test.ts`.
- **Round 165, in Windows high contrast** the mark in the pane's header is drawn. Test: `test/status-note-scrolls-and-forced-colors.test.ts`.
- **Round 164, "100% = N" under a pie or a 100% chart** and the value labels over it have the same decimals: a pie of 4.4, 5.6 and 4.1 stood over "100% = 14", and is now 4, 6 and 4 over it. Small multiples of waterfalls share the decimals of their totals too. Test: `test/a-noted-total-and-a-worked-out-one-share-the-decimals.test.ts`.
- **Round 164, "Working…"** no longer comes back when nothing runs, after Edit selected chart was pressed beside an Auto-update that was still writing. Test: `test/a-run-keeps-the-strip-and-a-narrow-pane-its-sheet.test.ts`.
- **Round 164, a chart whose own new slide is not in the deck** goes beside what stands on the selected slide, not over it. Test: `test/a-chart-that-went-to-another-slide-is-said.test.ts`.
- **Round 164, a growth arrow** passes over the unit of the axis. On a falling series it struck it through. Test: `test/a-growth-arrow-passes-over-the-unit.test.ts`.
- **Round 164, two Arabic names in one label** are in their order again (round 163 turned them). Test: `test/an-arabic-name-keeps-its-number-whole.test.ts`.
- **Round 164, security: names at the length limit** no longer slow a chart of many labels down to 12 seconds. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 164, the first step of a process flow** has the room its missing notch leaves, and the arrow in a table cell keeps clear of its number. Test: `test/a-first-step-and-a-marked-cell-have-their-own-room.test.ts`.
- **Round 163, a stacked column or a pie of small numbers** prints 4.4, 3.4 and 2.4 and no longer 4, 3 and 2: a total sets the decimals of a chart only where it is printed. Test: `test/a-number-that-is-not-drawn-does-not-round-the-others.test.ts`.
- **Round 163, the unit of a chart that hides its axis's numbers** has a line of its own too. It stood behind the first column, and a unit of two lines was left out. It also stands clear of the first column's total and of a line's first number. Test: `test/a-chart-gives-its-unit-a-line-of-its-own.test.ts`.
- **Round 163, a note about a cell during an Update, an Explode or a Same Scale** no longer takes Stop away when it ends (round 162 had it for an Insert only). Test: `test/a-run-keeps-the-strip-and-a-narrow-pane-its-sheet.test.ts`.
- **Round 163, the question before a slow insert** scrolls in a low pane, where its last answers were out of reach. Test: the same file.
- **Round 163, an Arabic name and its percentage** in one label: the number stays whole, after the name. Test: `test/an-arabic-name-keeps-its-number-whole.test.ts`.
- **Round 162, a note about a cell during an Insert** no longer takes Stop, the progress bar and the seconds away when it ends: the strip goes back to what the run said last. Test: `test/a-run-keeps-the-strip-and-a-narrow-pane-its-sheet.test.ts`.
- **Round 162, a screen reader that went to the text under the datasheet** scrolled the whole pane out of sight. It stays in place. Test: the same file.
- **Round 162, a wide datasheet in a pane at 200%** shows a whole cell: its label column scrolls away with the rest there. A low pane has a smaller header and smaller buttons. Test: the same file.
- **Round 162, a horizontal chart** gives the unit of its axis a line of its own, as an upright one does. It stood on the first category's name, and a unit of two lines was left out. Test: `test/a-chart-gives-its-unit-a-line-of-its-own.test.ts`.
- **Round 162, a process flow** is laid out for the notch PowerPoint draws, and the preview draws the same one. A long highlighted name lost its first letters on the slide. Test: `test/a-chevron-is-as-deep-in-the-deck-as-in-the-preview.test.ts`.
- **Round 162, the difference arrow over a small change** on a line chart stands clear of the last value with its head too. Test: `test/the-difference-arrow-stands-clear-of-what-is-written-beside-its-point.test.ts`.
- **Round 162, numbers a chart does not draw** (a butterfly's third row, a Marimekko's negative cell) no longer decide how many decimals the others have. Test: `test/a-number-that-is-not-drawn-does-not-round-the-others.test.ts`.
- **Round 161, an arrow over a small change** gives it in as many decimals as it needs ("-0.4%") and no longer says "0%". Test: `test/an-arrow-does-not-call-a-small-change-none.test.ts`.
- **Round 161, the unit of a horizontal chart with a second axis** stands on the legend's row and no longer among the numbers of that axis. Test: `test/a-sideways-second-axis-has-a-row-of-its-own.test.ts`.
- **Round 161, Ctrl+Z back to an edit** made before the same chart was read again reaches the slide when Auto-update is on. Test: `test/an-undone-swap-does-not-make-the-imported-style-the-charts-own.test.ts`.
- **Round 161, a group's name on two lines** over a cascade has a band as high as both. Test: `test/cascade.test.ts`.
- **Round 160, a period such as "Jan-Jun 24"** is a label and no longer read as a day in 2001, so a line chart over half years is evenly spaced and names each. Test: `test/a-period-of-months-is-not-a-date.test.ts`.
- **Round 160, the second axis of horizontal bars** has a row of its own under the legend and prints every number. Test: `test/a-sideways-second-axis-has-a-row-of-its-own.test.ts`.
- **Round 160, a trend line** is not drawn where every X is the same, and says nothing of R² and p where every Y is, whatever the number. Test: `test/a-trend-over-one-value-says-nothing.test.ts`.
- **Round 160, Ctrl+Z back to a chart of the deck** does not write it to its slide when Auto-update is on. Test: `test/an-undone-swap-does-not-make-the-imported-style-the-charts-own.test.ts`.
- **Round 160, an emoji** in a long part of a generated deck stays whole. Test: `test/an-emoji-is-whole-in-a-long-part-of-a-deck.test.ts`.
- **Round 160, a legend name moved with `labelOffsets`** takes its colour along. Test: `test/what-belongs-to-a-label-moves-with-it.test.ts`.
- **Round 160, the manifests** carry version 1.0.2.0: two descriptions and a button's name had changed since 1.0.1.0. Test: `test/manifest.test.ts`.
- **Round 159, the small slices of a pie or doughnut** have readable names: where two stand close they slide along the side, also when they would just fit at 5 pt. Test: `test/pie-label-crowding.test.ts`.
- **Round 159, small multiples of columns** share one scale also when the chart was a table of sparklines before. Test: `test/a-sparkline-option-on-another-kind-changes-nothing.test.ts`.
- **Round 159, a chart that comes back by Ctrl+Z** follows the imported or deck style as before, and *Remove style* works on it. Test: `test/an-undone-swap-does-not-make-the-imported-style-the-charts-own.test.ts`.
- **Round 159, a label moved with `labelOffsets`** takes its plate and the end of its leader along. Test: `test/what-belongs-to-a-label-moves-with-it.test.ts`.
- **Round 158, a chart on a slide of its own** and a chart rebuilt on a new slide are recognised also when someone else adds or deletes a slide at that moment; no second copy is drawn. Test: `test/a-slide-someone-else-adds-or-deletes-does-not-hide-ours.test.ts`.
- **Round 158, a function with a colon or comma forgotten**, such as `=SUM(B2D2)`, is a gap and no longer a sum of the two ends. Test: `test/formula-blanks.test.ts`.
- **Round 158, a sparkline's growth arrow** passes over the line, or is left out where there is no room. Test: `test/the-growth-arrow-of-a-sparkline-passes-over-its-line.test.ts`.
- **Round 158, the grid with a screen reader:** the row and column buttons act on the cell it moved to. Test: `test/a-row-is-removed-where-the-person-was-not-where-tab-passed.test.ts`.
- **Round 157, the grid from the keyboard:** + Row, − Row, + Column and − Column act on the cell you were in. Tab on the way to the button moved them to the last one. Test: `test/a-row-is-removed-where-the-person-was-not-where-tab-passed.test.ts`.
- **Round 157, a dense chart that went in as a picture** without its settings is not said to be editable or explodable. Test: `test/a-picture-without-its-settings-is-not-offered-for-editing.test.ts`.
- **Round 157, equal values stand equally high** in small multiples and after Same scale also where one chart's difference arrow is not drawn. Test: `test/the-difference-arrow-stands-clear-of-what-is-written-beside-its-point.test.ts`.
- **Round 157, an insert that is stopped or fails** says that an empty slide may have been added, where PowerPoint would not say. Test: `test/own-slide-is-waited-for-and-taken-back.test.ts`.
- **Round 156, a chart on a slide of its own** goes there also where PowerPoint lists the new slide late. It went on the selected slide and left an empty one. Test: `test/every-add-waits-for-the-listing-and-owns-up-to-its-slides.test.ts`.
- **Round 156, a Stop while an agenda is being added** takes its slides back out. It blamed another editor and left them. An agenda that PowerPoint counts short is drawn, or says how many slides may be left. Test: `test/every-add-waits-for-the-listing-and-owns-up-to-its-slides.test.ts`.
- **Round 156, a difference arrow that is not drawn** (a blank end) takes no room from the chart. Its caption and dashed level stand clear of the name and value of a sparkline, and one too small for that is drawn without the arrow. Test: `test/the-difference-arrow-stands-clear-of-what-is-written-beside-its-point.test.ts`.
- **Round 156, Same scale** says how many charts hold the maximum. It printed `{n}`. Test: `test/i18n-fills-each-placeholder-once.test.ts`.
- **Round 156, the store text and the manual** say that the pane asks before a very dense chart goes in as a picture on the web. Test: `test/certification-notes.test.ts`.
- **Round 155, a difference arrow on a sparkline, a small slope or a bump chart** stands clear of the last value and the names. It went through them. Test: `test/the-difference-arrow-stands-clear-of-what-is-written-beside-its-point.test.ts`.
- **Round 155, an agenda** waits for PowerPoint's slide list to show its new slides, and says how many it added when it never does. It could say 0 were added when all were in the deck. Test: `test/agenda-keeps-its-slides-when-the-deck-changes.test.ts`.
- **Round 155, a chart inserted on a slide of its own, or as a picture,** says to select it and press **Edit it** to change it. The note promised the pane would load its data on its own. Test: `test/pane-host-actions.test.ts`.
- **Round 154, an agenda** keeps to the slides it added when the deck changes while it is drawn. A slide added, moved or deleted ahead of them sent the remaining chapters onto the wrong slides, some of them the user's own. Test: `test/agenda-keeps-its-slides-when-the-deck-changes.test.ts`.
- **Round 154, a difference arrow on a line or area** stands at the point it measures to, and its dashed level starts at the other. On a line of 24 months it stood on the month after. `Target` ticks of neighbouring points no longer run into one line. Test: `test/what-stands-beside-a-mark-stands-at-its-mark.test.ts`.
- **Round 153, a band over categories** (`decorations.bands`, axis "x") is as wide as its categories on every chart. It was measured from the mark, so on a mekko it ran half over both neighbours with its name on the wrong one, and two bands side by side on a line chart overlapped. Test: `test/a-category-band-is-as-wide-as-its-category.test.ts`.
- **Round 153, undo with the Palette box or "Use deck theme" in focus** keeps the focus there. Test: `test/pane-undo-keeps-options-focus.test.ts`.
- **Round 153, a chart PowerPoint is asked to group a second time** is found when PowerPoint renamed its slide in between. Test: `test/a-slide-moved-mid-draw-keeps-its-chart.test.ts`.
- **Round 153, the template box** goes through the starters with the arrow keys; every press began at the first one again. Test: `test/template-picker-reapply.test.ts`.
- **Round 152, a radar in PowerPoint** is its outlines only. A stacked radar and a peer range also got the edges of their fills, which PowerPoint cannot fill: lines from ring to ring that the preview does not have, and enough shapes for a larger one to go in as a picture. Test: `test/a-fill-alone-is-no-shape-in-powerpoint.test.ts`.
- **Round 152, a stacked radar's ring numbers** stand over the bands on a small plate; the bands tinted them. Test: `test/radar.test.ts`.
- **Round 152, "Sept"** is read as September in dates, as "Sep" is. Test: `test/date-words-are-read-without-the-engine.test.ts`.
- **Round 152, the Excel companion** no longer takes a quantity for a date when its number format has a `\"` before a quoted word. Test: `test/excel-dates.test.ts`.
- **Round 152, a slide PowerPoint renamed and then stopped answering for** is found again, so the shapes of the failed draw and the empty slide are taken away. Test: `test/an-added-slide-renamed-or-deleted-is-accounted-for.test.ts`.
- **Round 151, a chart on a slide of its own that fails or is stopped.** The added slide is taken back or named even when PowerPoint renamed it meanwhile, and if it was deleted the note says that what was drawn is on the slide you had selected. A chart that goes on your slide in the end is no longer said to have had its picture refused. Test: `test/an-added-slide-renamed-or-deleted-is-accounted-for.test.ts`.
- **Round 151, a stacked radar** goes all the way round; the sector between the last spoke and the first was missing. Test: `test/radar.test.ts`.
- **Round 151, a pie's breakout labels** lose the end of a long name and keep the percentage; they lost the percentage. Test: `test/pie-breakout-fit.test.ts`.
- **Round 151, a heatmap with no values** has a grey "no data" key, the colour of its cells; it was blue. Test: `test/heatmap-keys-its-grey-cells.test.ts`.
- **Round 151, pasted zeros.** Excel's dash is read as 0 beside negative numbers and numbers with a decimal comma too. Test: `test/an-accounting-zero-is-a-zero.test.ts`.
- **Round 150, a chart on a slide of its own.** If the slide is deleted while the chart is being grouped, or right after a picture is drawn, the chart goes on the slide you are on, as it did earlier in the draw; the note said it was inserted. A chart whose slide PowerPoint renamed meanwhile can be updated, and a list of slides PowerPoint refuses for a moment no longer stops the draw or leaves the chart as loose shapes. Test: `test/a-slide-moved-mid-draw-keeps-its-chart.test.ts`.
- **Round 150, the numbers of a combo's line** beside an axis break stay by their point; one could stand in a column on the other side and read as its value. Test: `test/a-moved-total-keeps-off-a-combos-line.test.ts`.
- **Round 150, a tile map with small bars** keeps room for its series key when the first series is empty. Test: `test/tilemap-glyph-colour.test.ts`.
- **Round 150, pasted zeros.** The dash of every one of Excel's comma styles is read as 0, whatever its decimals or currency. In a CSV file's text so is one with decimals or a currency. Test: `test/an-accounting-zero-is-a-zero.test.ts`.
- **Round 149, a slide added, moved or deleted while a chart is drawn.** A chart going on a slide of its own, or a batch of them, finds its slide again before every step. The rest of the chart could land on the neighbouring slide. If its slide is deleted, the chart goes on the slide you are on and the note says so. Test: `test/a-slide-moved-mid-draw-keeps-its-chart.test.ts`.
- **Round 149, a chart you resized** keeps its size at its next update when an earlier version laid it out another way, if it has a title. Test: `test/a-resize-of-an-earlier-versions-chart-is-kept.test.ts`.
- **Round 149, pasted zeros.** The dash Excel's accounting and comma styles print for zero is read as 0; it was read as an empty cell. Test: `test/an-accounting-zero-is-a-zero.test.ts`.
- **Round 149, a stacked butterfly** offers a colour for every series it draws; it offered two. Test: `test/options-panel-colour-pickers.test.ts`.
- **Round 149, a total moved off an axis break** keeps off the lines and markers of a combo. Test: `test/a-moved-total-keeps-off-a-combos-line.test.ts`.
- **Round 148, the datamark axis on sideways charts and butterflies.** Its dashes are drawn there too; ticking the box changed nothing. Test: `test/sideways-datamark-axis.test.ts`.
- **Round 148, a Marimekko** keeps no empty strip for a value axis it never draws, and the pane no longer offers it Value axis, Datamark axis and Gridlines. A Marimekko you already have with Value axis on gets wider at its next update. Test: `test/sideways-datamark-axis.test.ts`.
- **Round 148, Same scale** gives a chart back its own minimum once the chart that set it for all of them has none any more. Test: `test/same-scale-forgets-its-own-minimum.test.ts`.
- **Round 148, numbers beside an axis break** stay on their bar's side of the cut where there is a free place on it; the number of a short column could stand over the cut, far from its column. Test: `test/total-stands-clear-of-a-value-line.test.ts`.
- **Round 148, small things.** The notes of a large sheet count series and not the blank rows between stacks, and **+ Row** follows the same count. A table whose only content is a Harvey ball can be inserted.
- **Round 147, a chart whose update stopped part-way** keeps its place too when it is drawn as a picture next, when one of its shapes was made larger by hand, and, with no group, when it was resized and dragged. It moved by up to 69 points, or went back to where it had been. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 147, totals beside an axis break.** A column's total no longer stands under a value line or a difference arrow's level in the gap, nor in the bar below it, and a value line's number with no free place covers a column and not another number. Test: `test/total-stands-clear-of-a-value-line.test.ts`.
- **Round 147, text that was cut or made small with room to spare.** A Gantt's "Today" near the right edge, the title of a combo with a second axis, and a waterfall's numbers beside a large total that is not shown. Test: `test/text-keeps-the-room-it-has.test.ts`.
- **Round 147, small things.** A pasted column of `3,5.` or `5,5'` stays one column. The manual says how to give an Excel import a chart type its list lacks: change `"kind"` in the JSON, since a type picked in the pane replaces the data.
- **Round 146, pasted numbers with a unit.** A column of `1 234,5 kg` or `1,00,000 kg` stays one column. It was split at the comma, and the second half stood over the data to the right. Test: `test/datasheet-paste-csv-units.test.ts`.
- **Round 146, an axis break** that swallows a whole segment leaves out its number too, which stood alone in the gap. Test: `test/a-label-keeps-off-the-axis-break-and-the-arrow.test.ts`.
- **Round 146, a chart whose update stopped part-way** keeps its place when it was then resized and dragged, wherever the update stopped. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 146, small things.** A stacked chart from JSON with a series marked as a line keeps its stacks when it is opened. A number under both a mean line and a difference arrow's level leaves them. Same scale ends on a round number with a logarithmic chart in the set.
- **Round 145, a chart PowerPoint refused the settings of at first** and that got them afterwards keeps its place at its next edit. It moved by up to 290 points. Ungrouped pies, doughnuts, sunbursts and radars with no place on record stay too, and so does a chart whose title was then deleted. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 145, a chart whose update stopped part-way** and of which one shape was then resized by hand or brought to the front stays where it is. It could land outside the slide. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 145, a number beside a value line.** A waterfall's number that gives way to the mean line no longer lands on the zero line. Test: `test/total-stands-clear-of-a-value-line.test.ts`.
- **Round 145, a bubble chart's size key** is left out where its circles are too small for their numbers; two empty circles read as bubbles. Test: `test/bubble-size-key-corner.test.ts`.
- **Round 145, small things.** A doughnut whose first series is blank prints no "0". A blank row under the last series no longer puts all series in one stack. A pasted `1,3/15/2026` with no header is two columns again. The arrow's series box stops at the last series.
- **Round 145, security.** A prepared deck with a long list of parts on a very large chart could hold the pane for minutes at an update. Test: `test/a-prepared-parts-list-costs-one-look.test.ts`.
- **Round 144, a chart whose place was never written down** (PowerPoint refused that write, or Stop was pressed) keeps its place at its next edit. The changed bars landed beside the others, or the chart moved, by up to 112 points on a chart with no title. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 144, a chart whose update stopped part-way** also keeps its place when it was then resized and dragged, copied, or had its title deleted. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 144, small things.** A chart with no numbers at all prints no grand total and no "0" in a doughnut or gauge.
- **Round 144, a combo with stacks side by side** has columns of their full height. Its axis ended at the sum of the stacks, not at the tallest one, and a line under columns below zero could stand at a wrong value. Charts you already have change at their next update; an axis you set stays. Test: `test/same-scale-takes-combos-with-one-axis.test.ts`.
- **Round 144, `otherBucket` on a clustered or 100% chart with stacks in its data** gives one "Other", not one per stack. Test: `test/a-chart-has-one-other.test.ts`.
- **Round 144, a pasted column with units such as `6,5 l/100 km` or `3,5 m^2`** stays one column. Test: `test/datasheet-paste-csv-units.test.ts`.
- **Round 143, stacks listed alternately** in a chart from JSON (by product, with the stack by region) are the same chart after it is opened in the pane. The pane put the series in another order, and the callouts, arrows, moved labels and colours stayed behind on another series; a combo could get another line. Test: `test/a-chart-opens-with-its-stacks-as-it-was.test.ts`.
- **Round 143, a 100% chart with a blank row in its sheet** is one column again. The two parts were drawn on top of each other. Test: `test/a-chart-opens-with-its-stacks-as-it-was.test.ts`.
- **Round 143, the Palette box** says "Custom" for a chart in colours of its own, and "Default" can be picked over them. "Export style" gives the colours and fonts the pane draws with. Test: `test/the-palette-box-says-what-is-in-force.test.ts`.
- **Round 143, a pasted column of numbers with a unit such as `3,5 m²` or `1,5 CO2`** stays one column. Test: `test/datasheet-paste-csv-units.test.ts`.
- **Round 143, a narrow cascade** keeps its counts and shares (from round 142, never released), and a low bar holds its number whole. Test: `test/name-value-labels-cut-the-name-not-the-value.test.ts`.
- **Round 143, a tile map with empty columns** finds its map by the codes that are there. Test: `test/tilemap-names-what-it-leaves-out.test.ts`.
- **Round 143, a chart whose update stopped part-way** stays where it is, or where you dragged it since, also when the update moved every shape of it (from round 142, never released). Finding its place no longer takes minutes in a prepared file with a very large chart. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 143, small things.** `1,5E+06`, as a Danish Excel shows it, is read as a number. A narrow Mekko column no longer reads "US (…".
- **Round 142, options written by hand**: the words in a list (`labelContent`, `scatter.markers`) and a yes for `multiples` are read in any capitals, and a series' `stack` and a style's `fontSize` also as text. `["Percent"]` took every label off the chart. Test: `test/an-option-word-is-read-the-same-everywhere.test.ts`.
- **Round 142, the render scripts read a config as the engine does.** `"render": "Image"` was written as shapes, `"map": "US"` hid the note about codes with no tile, and a width written as text was not fitted to the slide. Test: `test/the-scripts-read-options-as-the-engine-does.test.ts`.
- **Round 142, a chart opened in the pane** holds the numbers it draws. A cell written as `"1,234"` or `"35%"` in a config is a blank to the chart, but the data sheet read it as typed, and the next Update drew it. Test: `test/an-opened-chart-holds-the-numbers-it-draws.test.ts`.
- **Round 142, US states in the pane's tile map** are drawn on the US. Five of the codes are countries too, which kept the map of Europe with Delaware's number on Germany. Test: `test/fix-k3-dates-numbers-and-locale-in-the-engine.test.ts`.
- **Round 142, a calendar that begins with a whole month** names it, and says its years (from round 141, never released). Test: `test/heatmap-dense-cells-and-month-labels.test.ts`.
- **Round 142, a narrow Mekko column** keeps its name where the share finds no room beside it (from round 141, never released). Test: `test/name-value-labels-cut-the-name-not-the-value.test.ts`.
- **Round 142, a moved callout label in small multiples** follows its callout when a column goes and the callout is on every panel (from round 141, never released). Test: `test/a-nudged-list-label-keeps-its-place.test.ts`.
- **Round 142, a chart whose update stopped part-way** stays where it is at the next one. The stopped update had moved the chart's corner, and the next read that as you having dragged it, up to 80 points. Test: `test/a-chart-left-part-way-stays-where-it-is.test.ts`.
- **Round 142, small things.** "Save style to deck" saves the style of the moment you pressed it. An element's insert lets go of a selected shape first, as a chart's does: PowerPoint on the web can delete it. An agenda's `highlight` may be written as text.
- **Round 141, options written by hand** (JSON) are read however they are spelled, "Tukey" as "tukey" and `"false"` as off, and a word no option knows leaves the default. Each chart type compared the word itself, and a misspelled one could draw another chart. Test: `test/an-option-word-is-read-the-same-everywhere.test.ts`.
- **Round 141, an update that stopped half-way** no longer shrinks the chart at the next one. Bars that had already got their new length were taken for a chart you had made smaller. Test: `test/half-written-in-place-update-is-read-back.test.ts`.
- **Round 141, a line's number beside the cut of an axis** is moved before it is lost or cut through (from round 140, never released). Test: `test/a-name-and-its-colour-stay-together.test.ts`.
- **Round 141, a year's calendar that begins with the last days of December** names every month. It named every other one. Test: `test/heatmap-dense-cells-and-month-labels.test.ts`.
- **Round 141, a table pasted from a program that gives only HTML** has no line breaks of the page's source in its cells. Test: `test/clipboard-html-only-paste.test.ts`.
- **Round 141, a label you moved** beside a value line stays with its line when "Value line: mean" is ticked or cleared, and one beside a callout in small multiples stays when a column goes. Test: `test/a-nudged-list-label-keeps-its-place.test.ts`.
- **Round 141, Undo in the data sheet** also brings back the options the typing had greyed out. Test: `test/options-panel-says-why-a-number-format-does-nothing.test.ts`.
- **Round 141, "Save style to deck" and "Use deck style"** wait for an action under way, and "Use deck theme" never changes a chart you have gone to since. Test: `test/an-action-that-waits-says-so.test.ts`.
- **Round 141, a chart an update left half-way** is protected as any other when it was pasted from another deck (from round 140, never released). Test: `test/a-pasted-charts-list-names-no-neighbour.test.ts`.
- **Round 141, small things.** A row with no name is called by its number in the note about too many values. A name with no room beside its value leaves the value (since round 142 the name, on a Mekko's axis). `"multiples": true` makes small multiples. Two names around a sunburst no longer touch where one between them was left out.
- **Round 140, a recolour or retitle that stopped half-way** is made whole by the chart's next update. Loading the chart again and pressing Update changed nothing and said all was well, over a chart in two colours. Test: `test/half-written-in-place-update-is-read-back.test.ts`.
- **Round 140, a stepped area** shows its last value (`"before"`: its first), which was drawn nowhere, and an area with one category is drawn. Test: `test/area-names-stand-at-their-own-bands.test.ts`.
- **Round 140, a combo line's numbers on a broken axis** stay with their points. Some were carried across the cut (from round 139, never released). Test: `test/a-name-and-its-colour-stay-together.test.ts`.
- **Round 140, a sunburst with one ring** leaves room for the value beside a name, which cut the name short. Test: `test/sunburst.test.ts`.
- **Round 140, − Row and − Column** follow a range typed with spaces, `=SUM(B2 : B4)`. It became an error. Test: `test/formula-with-a-leading-space-moves-with-its-cells.test.ts`.
- **Round 140, label nudges** follow the names of a slope chart, callouts and shaded bands through an added or removed row or column, and stay put in small multiples. Test: `test/pane-index-offsets-kinds.test.ts`.
- **Round 140, a shared link with more data than a chart holds** says so. The note was wiped as the pane opened. Test: `test/pane-stored-style-and-share-link-are-checked.test.ts`.
- **Round 140, an edit that leaves a chart nothing to draw**, made just before you go to another chart, says that the chart was not updated. Test: `test/a-note-names-the-chart-it-is-about.test.ts`.
- **Round 140, small things.** A process flow with tabs in its names no longer says they are cut short. The note about a slide that may have been rebuilt stays through the next automatic update. Notes about a chart you have left say how to get back to it. A name of two lines stays on the canvas.
- **Round 139, a warning about a chart stays** when Auto-update draws another chart. With Auto-update on, "The chart on the slide may no longer match its data" went away when the next chart you worked on was drawn. Test: `test/a-note-names-the-chart-it-is-about.test.ts`.
- **Round 139, a failed update of a chart you have left** says which chart it was, and how to get back to it. It said "Press Update chart again", which by then updated another chart. Auto-update says all that a pressed Update says. Test: the same.
- **Round 139, Same scale (selection) and Explode** change nothing when a chart you had selected is gone at their turn. They went to whatever was selected by then. Test: the same.
- **Round 139, names beside an area chart** stand at their own bands where a value is zero or two are equal at the end. Test: `test/area-names-stand-at-their-own-bands.test.ts`.
- **Round 139, names of a dumbbell chart** stand at their level again and have no chip (from round 138, never released). Test: `test/names-beside-columns-show-their-colour.test.ts`.
- **Round 139, the chip before a name** moves with the name, and nothing is drawn on it. A callout or a line's name could cover it. Test: `test/a-name-and-its-colour-stay-together.test.ts`.
- **Round 139, small things.** A combo line's numbers keep off the lines of a broken axis. Buttons that cannot be pressed look it. A note about loose shapes no longer speaks of a rest that is not there.
- **Round 138, Update of a pie, doughnut, sunburst or gauge** does not stall PowerPoint. A slice was sent as one piece of up to 60 shapes, and PowerPoint for the web never answered. The slices now go in small batches as everything else does. Test: `test/redraw-batches-are-ten-on-every-slide.test.ts`.
- **Round 138, names beside clustered columns** have a chip of their colour and stand in the order of the columns. They were black and in the order of the last columns' heights, so nothing said which name was which column's. Test: `test/names-beside-columns-show-their-colour.test.ts`.
- **Round 138, an area chart with its segments in order of value** draws no band across another. Two series that changed places between two categories were drawn through each other, with white between them. Test: `test/segment-order-mekko-area.test.ts`.
- **Round 138, a size you gave a chart by hand** is kept also when PowerPoint refuses the first read of it, which it does at every Explode. Test: `test/fix-x4-keep-the-resize.test.ts`.
- **Round 138, callouts on a sunburst** with an empty or zero category point at the right slice. Test: `test/callouts-point-at-the-tile-or-slice-they-name.test.ts`.
- **Round 138, the big percentage of a waffle with one share** is whole on a square or narrow chart, where it was cut. Test: `test/waffle.test.ts`.
- **Round 138, "2019 - YTD" and "24-DEC"** on a KPI tile are no falls, and "3- %" is one. Test: `test/kpi-delta-dash-and-length.test.ts`.
- **Round 138, a value line without a value** is no line in the pane either, whose box read "undefined". Test: `test/a-value-line-without-a-value.test.ts`.
- **Round 138, small things.** The violin and candlestick samples have a value axis. A region given twice on a tile map takes the colour of the row it is drawn from. A note about a chart you have left says which chart it is about.
- **Round 137, charts without a title stay where they are.** A pie, doughnut or violin chart without one moved across the slide at every update (from round 136, never released). Test: `test/fix-x4-keep-the-resize.test.ts`.
- **Round 137, a chart whose title you deleted by hand** keeps its place and size also as a line, combo, stacked column or pie chart, and also when the skill made it. Test: the same.
- **Round 137, Explode keeps the size you gave the picture.** It drew the shapes at the old size. Test: the same.
- **Round 137, an area chart that crosses zero** stands on one side of the zero line at a time. Between a value above and one below, it was filled on both sides at once. The bands of a stacked area meet without white dashes between them. Test: `test/line.test.ts`.
- **Round 137, callouts on treemaps and sunbursts** point at the tile or slice they name. All of them pointed at the middle of the chart. Test: `test/callouts-point-at-the-tile-or-slice-they-name.test.ts`.
- **Round 137, an edit on its way to the slide** by Auto-update gets there when you go to another chart first; it was dropped without a word. Test: `test/a-press-goes-to-the-chart-it-was-made-for.test.ts`.
- **Round 137, Undo and waiting updates** know everything a write changed of the chart. After an Explode, Undo made the chart a picture again, and an update that waited brought back an old size. Test: `test/copies-of-a-chart-learn-what-a-write-changed.test.ts`.
- **Round 137, − Row and − Column after an Undo** act on the cell you clicked, not on the first one. Test: `test/pane-undo-keys.test.ts`.
- **Round 137, a value line or band written with capitals or spaces** in the JSON is moved with the rows and shown in the pane as it is drawn. Test: `test/pane-moves-indices-as-the-engine-reads-them.test.ts`.
- **Round 137, small things.** A two-line footnote does not run into a bump chart or a sparkline. The note after an Explode stops saying that an edit is being applied once it is. "1.234- DKK" is a fall on a KPI tile. Whole medians print whole also with the mean drawn. An untitled chart's template is offered under the chart type's name.
- **A waterfall of thousands of bars with a target** is drawn in seconds again (from round 135, never released). Test: `test/one-rule-for-currencies-log-points-and-list-limits.test.ts`.
- **Round 136, a chart whose title you deleted by hand** stays where it is at the next update, at the size you gave it. It moved down and went back to its old size. Test: `test/fix-x4-keep-the-resize.test.ts`.
- **Round 136, Undo after a size was kept.** Ctrl+Z to a chart that Same scale or an update had redrawn at your size brought back the old size, and the next update shrank it. Test: `test/undo-keeps-a-size-a-write-kept.test.ts`.
- **Round 136, Insert batch says** when a chart went on the selected slide because its own slide was not found. Test: `test/a-chart-that-went-to-another-slide-is-said.test.ts`.
- **Round 136, bump charts.** A difference arrow names the two ranks, as in "1 → 3", and a growth arrow says n/a. They read +200% and a yearly growth for a fall from first to third. Test: `test/a-rank-is-no-quantity-and-a-band-no-series.test.ts`.
- **Round 136, band rows on slope, bump and sparkline charts** are left out. They were drawn as lines. Test: the same.
- **Round 136, the number of a line's highest point** on an untitled combo with an axis of its own keeps its size; it shrank to 6 pt. Test: `test/pareto-top-label-keeps-its-size.test.ts`.
- **Round 136, small things.** "12.--" is a price, and "12.-5" is no number. A minus after a number with spaces or apostrophes in it is a fall on a KPI tile. A value line without a `mode` stands at its value. A difference between equal values has no arrowhead. `pareto` is read on clustered and combo charts only. A two-line title is suggested as a template name with a space in it. Test: `test/a-rank-is-no-quantity-and-a-band-no-series.test.ts`.
- **Round 135, numbers the chart works out from whole ones** keep their fraction: a box plot's median, the ticks of a butterfly, the gap to a target. A median of 2.5 read "3" with the rule above. Clustered columns are no longer rounded for a sum nobody prints. Test: `test/numbers-worked-out-keep-their-fraction.test.ts`.
- **Round 135, a chart resized by hand keeps its size** at the next update also when the skill or an earlier version drew it. Test: `test/fix-x4-keep-the-resize.test.ts`.
- **Round 135, a price like "12.-"** is 12 in the datasheet and no fall on a KPI tile. Test: `test/numbers-worked-out-keep-their-fraction.test.ts`.
- **Round 135, small things.** A Pareto with a value line over its total makes room for it, and a combo on a misspelled base is measured by Same scale as the stacked columns it is drawn as.
- **Round 134, a planned task that has not started.** A Gantt row with a baseline and no dates yet is drawn as a task with its plan; it became a section header and the plan was left out. Test: `test/a-label-without-room-gives-way.test.ts`.
- **Round 134, a Gantt or a candlestick chart whose rows are empty is said.** It drew an empty grid with no word about it. Test: the same.
- **Round 134, labels with no room.** A line's number no longer prints over the title of a low chart or panel, the caption of a difference arrow no longer lands on the bars of a crowded chart, a number on a thin bar steps beside its whisker, and the numbers of value lines keep off the axis under an axis break. Test: the same.
- **Round 134, a loose half-filled Harvey ball** is not taken for a piece of a deleted chart. Test: `test/pieces-left-skips-another-charts-shapes-and-agenda-shapes.test.ts`.
- **Round 134, a chart with hundreds of thousands of fields** is refused before anything reads them; a prepared file could freeze the pane. Test: `test/many-fields-refused-and-more-marks-of-a-change.test.ts`.
- **A chart pasted into another deck deletes nothing of its neighbours.** Its list of shapes can name ids that older charts there hold; a listed shape without an owner is deleted only where the chart itself draws one. Test: `test/a-pasted-charts-list-names-no-neighbour.test.ts`.
- **Every sentence of the layer that talks to PowerPoint is in the pane's catalogue,** so a second language reaches them. Test: `test/every-sentence-of-the-renderer-is-in-the-catalogue.test.ts`.
- **Security problems can be reported privately,** through GitHub's own form; `SECURITY.md` has the link.
- **Round 134, small things.** A KPI tile knows more arrows and a minus after the number. The note about Undo delete goes with its button.
- **Round 133, broken axes with several value lines.** The numbers of value lines by the axis break no longer print on top of each other, and three lines there strike no total. Test: `test/value-line-numbers-by-a-cut-keep-apart.test.ts`.
- **Round 133, a short difference arrow.** Its caption stays over the axis; it could stand in the row of the category names. Test: `test/a-difference-caption-is-no-category-name.test.ts`.
- **Round 133, a Gantt without its rows is said.** One with no Start and End pair and no Milestone row drew an empty grid, and the pane said nothing. Test: `test/a-table-without-its-rows-and-other-size-notes.test.ts`.
- **Round 133, an update of a chart that is gone.** The note no longer takes the shapes of an ungrouped KPI tile, table, process flow or checkbox for loose pieces of that chart, to be deleted. Test: `test/pieces-left-skips-another-charts-shapes-and-agenda-shapes.test.ts`.
- **Round 133, small things.** The description of a scatter or bubble chart counts points. A long treemap name is cut with an ellipsis, where it was left out. Copy chart link says when a chart is too large for a link.
- **Round 132, a button pressed while another action runs.** Explode and Same scale (selection) go to the charts that were selected at the press. An Update that waits still writes the edit it was pressed for when Edit selected chart reads the chart back meanwhile. Two quick presses of Save style to deck leave one style; they could leave two, which read as none. Test: `test/a-waiting-press-keeps-its-selection-and-two-saves-one-style.test.ts`.
- **Round 132, axes several charts share.** Same scale gives box plots over zero one minimum, where each kept its own. Same scale and small multiples end on a labelled line past the highest and lowest values. Test: `test/shared-axis-ends-and-what-a-chart-leaves-out.test.ts`.
- **Round 132, what a chart cannot draw is said.** A candlestick chart without rows named Open, High, Low and Close, and a series with more values than there are categories, in the pane and in the skill. Excel's "nothing to chart" names the hidden rows. Test: the same file.
- **Round 132, broken axes and bubble charts.** Totals, the number of a value line and callouts keep off the lines of an axis break and off the value line itself. A trend's statistics keep off the size key. Test: `test/value-lines-and-bubbles-keep-off-the-cut-and-the-size-key.test.ts`.
- **Round 132, security.** A prepared chart with millions of empty lists in it is no longer read: it took over four seconds and 700 MB.
- **Round 131, a button pressed while another action runs.** Update goes to the chart it was pressed for, also when another chart was opened in the pane while it waited, and an insert takes the style of the press. An auto-update that fails while an action waits is said at the end of that action, once. Focus goes back to the button pressed last. Test: `test/a-press-goes-to-the-chart-it-was-made-for.test.ts`.
- **Round 131, Stop.** Stop pressed while an update makes its slide or its picture ends it there. Before, the slide was swapped or the picture drawn all the same. Test: `test/stop-between-the-rungs-of-an-update.test.ts`.
- **Round 131, signs, log scale and broken axes.** A KPI change reads the same currencies as the datasheet, and "LTM (12 months)" is no fall. A combo's line of zero or less on a log scale is a gap; it stood at the foot of the chart. The caption of a difference arrow keeps off the lines of an axis break. A target typed as 0.5 reads "0.5". Test: `test/one-rule-for-currencies-log-points-and-list-limits.test.ts`.
- **Round 131, the skill says what it leaves out.** A file with more categories, series or notes than a chart holds names the lists and the numbers. Test: `test/skill-scripts-chapters-and-kind-hints.test.ts`.
- **Round 131, security.** Two ways a prepared file could keep the add-in busy are closed: a long waterfall with targets, and a palette of millions of colours.
- **Round 130, broken axes.** A number that an error bar, a target or a line moved could end on the lines of the axis break, or inside it where it cannot be read. It now goes to the nearest clear place, and the hatched gap of a waterfall's target no longer covers the break. Test: `test/a-label-keeps-off-the-axis-break-and-the-arrow.test.ts`.
- **Round 130, arrows, gauges and signs.** The names at the end of a slope or bump chart start past a difference arrow; it ran through them. A gauge's total fits the hole and no longer runs across the ring. A KPI change of "DKK (5)" or "kr. (5)" points down. On a log scale a target or value line of zero or less is not drawn, and a chart with nothing over zero has an ordinary axis. Tests: the same, and `test/gauge-labels.test.ts`.
- **Round 130, a button pressed while another action runs.** It uses what the boxes held when it was pressed, says that it waits, or that the question below needs an answer first, and has its own "Working…" with Insert locked when its turn comes. An error from the action before it is said again at the end. Test: `test/an-action-that-waits-says-so.test.ts`.
- **Round 130, a slide PowerPoint did not confirm it had deleted.** The add-in looks whether the slide is gone before it says it could not be removed. Test: `test/a-slide-deleted-by-position-is-looked-for-patiently.test.ts`.
- **Round 129, one action at a time.** An element or an agenda inserted while a chart was still being drawn wrote to the slide at the same time. Every button waits its turn now; picking a chart up to edit does not. Test: `test/buttons-take-turns-and-say-what-they-are.test.ts`.
- **Round 129, callouts and arrows.** On stacked columns and areas with values below zero a callout, a level arrow or a growth arrow that names a series reaches the end of that series; it stood at the sum of all. On a line, one that names a series with a blank there points at the highest line instead of zero. On bump and slope charts the growth arrow runs under the period names, and a bump chart draws no value line outside its ranks. Test: `test/names-numbers-and-anchors-reach-their-marks.test.ts`.
- **Round 129, names.** A cascade stage too low for text has its name and number over it. A thin sunburst slice is named where there is room, and a long name there gives way to its number. The rows of a table of sparklines share their columns, so a period stands under the same period. A calendar of one value shows the number of its colour. A KPI change of "£(5)" points down. Test: the same.
- **Round 129, big charts from the skill.** Every shape in a deck the skill writes has the engine's name, as on a slide the add-in drew. A shape with none made the writer count the whole slide, so 65,000 shapes took 90 seconds and 98,000 never finished; now 65,000 take 22 seconds and 131,000 take 45. One chart may now have 131,072 shapes, as many as the add-in draws. Tests: `test/a-deck-writer-names-every-shape.test.ts`, `test/render-pptx-one-chart-too-big.test.ts`.
- **Round 129, what PowerPoint did not confirm.** The note no longer says an added slide, or a blank one used while drawing, is still there when only the answer to its delete was lost, and a deck style whose save was not answered is not called refused. Tests: `test/own-slide-is-waited-for-and-taken-back.test.ts`, `test/deck-style-save-says-why-and-small-wording.test.ts`.
- **Round 128, callouts on lines.** A callout on a line below zero points at the point, not at the zero line. On a sparkline and a bump chart it points at the highest line of its period, or the one it names; a bump chart also takes value lines and a difference arrow by rank. Test: `test/a-callout-on-a-line-reaches-its-point.test.ts`.
- **Round 128, a slide PowerPoint did not confirm.** When the add of a new slide is not answered in time, the note says an empty slide may be in the deck, where it said none was added. Clearing a new slide's placeholders has an end too. Tests: `test/an-add-nobody-answered-may-have-landed.test.ts`, `test/every-host-call-has-a-deadline.test.ts`.
- **Round 127, waiting for PowerPoint.** Every call the add-in makes to PowerPoint now has an end. A chart inserted as a picture could wait for ever, with the pane on "Working…"; so could adding or looking up a slide. A test reads the renderer for a wait without one. Tests: `test/every-host-call-has-a-deadline.test.ts`, `test/a-picture-nobody-answered-is-not-waited-for.test.ts`.
- **Round 127, what could not be read is said.** When PowerPoint does not answer the last look for a second copy of a chart, the note says there may be one. A chart inside a group whose settings do not read stops Same scale, as one on the slide itself does. Test: `test/a-picture-nobody-answered-is-not-waited-for.test.ts`.
- **Round 127, bubbles drawn as diamonds or triangles** have their points' names, which were all left out. Test: `test/bubble-labels-clear-their-own-marker.test.ts`.
- **Round 127, grouped box plots.** The difference arrow stands beside the last category's boxes; with two or three categories it was drawn inside them. Test: `test/a-grouped-box-plot-speaks-of-every-group.test.ts`.
- **Round 127, waterfalls and pastes.** A detail group whose `of` is not a column before its members is ignored, no dotted connector is drawn before the first bar, and an icon-font character in a pasted table stays in its cell. Tests: `test/waterfall-detail-group-of-no-column.test.ts`, `test/clipboard-html-only-paste.test.ts`.
- **Round 127, cascades.** A low bar keeps its stage's name when the numbers are turned off. Test: `test/cascade-short-bar-keeps-its-name.test.ts`.
- **Round 126, a bridge's opening total.** A total with only blank or zero columns before it is the opening level, in the pane as on the slide; the pane kept a typed value only in the first column and wrote the others over. A blank column added before it no longer turns it into an increase. Test: `test/pane-waterfall-opening-total-carried.test.ts`.
- **Round 126, grouped box plots.** The mean line, the arrows and callouts read the group with the highest median, as a clustered chart its tallest bar. They read the first group alone, and skipped a category whose first group was blank. Test: `test/a-grouped-box-plot-speaks-of-every-group.test.ts`.
- **Round 126, true and false as text.** `"title": false`, or a suffix, footnote, callout, band or KPI text set to true or false, draws nothing; round 125 drew the word. Test: `test/a-switch-is-no-text.test.ts`.
- **Round 126, answers PowerPoint did not give.** Five places took no answer for one: a stopped update that had changed only alignment was called finished; a chart whose settings would not read was left out of Same scale without a word; a slide that was added but could not be counted was followed by a second copy as a picture; the clean-up after a failed draw could wait for ever, and said shapes "could not be removed" on a slide it had not found; a slide deleted by its place was reported as kept while the deck still listed it. Tests: `test/a-change-no-read-can-see-is-not-proven.test.ts`, `test/deck-scan-reads-tag-keys-before-values.test.ts`, `test/a-slide-count-that-does-not-answer-is-not-a-failed-insert.test.ts`, `test/sweep-says-may-remain-for-an-unresolved-stray.test.ts`, `test/a-slide-deleted-by-position-is-looked-for-patiently.test.ts`.
- **Round 126, an arrow from a value line.** `difference.fromValueLine` written as text ("1") keeps its line when the pane's boxes are edited. Test: `test/pane-moves-indices-as-the-engine-reads-them.test.ts`.
- **Round 125, the Other bucket.** A series or category called "Other" keeps its colour and pattern when the rest goes into it, and a growth arrow on it measures the bucket, not the tallest column. Each stack of a clustered-stacked chart is folded by itself; the tail of one was counted in another's total. `labels.other` as a number no longer stops the chart. Test: `test/a-chart-has-one-other.test.ts`.
- **Round 125, the grand total.** Where every column is equally tall, the grand total ran into the last column's own total, or stood over that column as if it were its. It has a line of its own over them there. Test: `test/grand-total-clears-last-total.test.ts`.
- **Round 125, callouts and KPI tiles.** A bubble steps off an error bar or target tick it would hide. A KPI number in full-width, Arabic or Indic digits is drawn; the tile was blank. Tests: `test/a-callout-lies-over-the-whiskers.test.ts`, `test/a-kpi-number-is-never-cut.test.ts`.
- **Round 125, imported charts in the pane.** The pane reads a category or series index as the engine does ("2", 1.6, a band from 3 to 1), so arrows, callouts and bands follow their column when one is added or removed. An arrow with `series: null` was deleted. Test: `test/pane-moves-indices-as-the-engine-reads-them.test.ts`.
- **Round 125, security.** A Gantt with lanes and thousands of owners froze the pane for up to fourteen seconds; the rows are grouped in one pass.
- **Round 124, one "Other" per chart.** The Other bucket, a pie's breakout and a plan's owner lanes each added their own "Other" beside one that was in the data already. The rest now goes into that series, slice or lane. Test: `test/a-chart-has-one-other.test.ts`.
- **Round 124, callouts and KPI tiles.** A callout's bubble lies over the error bars and target ticks, which ran through its sentence. A long number on a KPI tile is drawn smaller, down to 5 pt, where it was cut to "DKK…" or left out. A Pareto's last "100%" and the grand total keep a space between them. Tests: `test/a-callout-lies-over-the-whiskers.test.ts`, `test/a-kpi-number-is-never-cut.test.ts`, `test/grand-total-clears-last-total.test.ts`.
- **Round 124, Explode.** Explode refuses the same tags as Edit selected chart, in the same words. On a chart whose tag held a series without values it replaced the picture and then said "Failed: Cannot read properties of undefined". Test: `test/explode-refuses-what-edit-refuses.test.ts`.
- **Round 124, blank texts.** A title, footnote, callout or band name of only spaces is none, and takes no room. Test: `test/a-text-of-only-spaces-is-no-text.test.ts`.
- **Round 123, tabs in texts and small multiples.** A tab in a text is a space on the slide, as it is in the preview: a numbered list pasted from Word into the agenda jumped to PowerPoint's next tab stop. The panels of small multiples are equally high when one series' name has a line break. After Insert as new the pane no longer offers "Edit it" for the chart it has just deselected. Tests: `test/a-tab-in-a-text-is-a-space.test.ts`, `test/a-text-of-two-lines-is-measured-as-two.test.ts`, `test/a-deselect-by-the-pane-takes-the-banner-down.test.ts`.
- **Round 123, security.** The estimate that sizes a box plot before it is built no longer copies a list of millions of entries. Test: `test/a-list-is-no-series.test.ts`.
- **Round 122, what the pane says is selected, and rows named Start or Today.** "Edit it" is offered when the chart selected on the slide is another than the one the pane holds, also after Undo, Import and Clear, and a size or a scale that is being typed is left as it is. Numbers written as text in a row named "Start", "End" or "Today" are read on every kind of chart, where only a Gantt has date rows, and so are the two numbers of the quadrants' crossing. A bump chart takes no part in Same scale, as its axis is its ranks. An agenda has one line for its title and for each chapter, also when a pasted slide title has a line break. The weeks of a Gantt that starts at noon are drawn from midnight. Tests: `test/fix-p1-write-races.test.ts`, `test/fix-k5-pane-writes.test.ts`, `test/one-reader-for-a-series-cells.test.ts`, `test/a-text-of-two-lines-is-measured-as-two.test.ts`, `test/gantt-weekends-before-1970.test.ts`.
- **Round 122, security.** A made-up chart that is itself a list of millions of entries is refused at once, and the texts of tables, flows and tiles are held to the length a chart's are. Test: `test/a-list-is-no-series.test.ts`.
- **Round 121, texts of several lines, and the causes of round 120.** A text with a line break is measured with all its lines where labels keep clear of one another, in the footnote of small multiples and in tables: the growth caption and the unit of the value axis no longer stand on the second line of a title, a two-line footnote under small multiples keeps clear of the category names, and a table's row is as high as its cell of several lines. An arrow, a callout or a variance with no category or series named is not drawn from the first one, also after an Other bucket. Error bars on a sideways area chart stand on the stack. A Gantt before 1970 shades its weekends. A calendar has no "no data" key where every day it draws has a value. In the pane, Same scale leaves a number that is being typed as it is and follows each scale box on its own, a width typed during an Update no longer loses the height the chart was given on the slide, and a scale that comes back to its box is spelled in the chart's language. In JSON one rule reads a number written as text in every setting. A `decimals` over 20 draws in Safari 15 and Chrome 100. Tests: `test/a-text-of-two-lines-is-measured-as-two.test.ts`, `test/title-of-two-lines-keeps-its-second-line-clear.test.ts`, `test/an-arrow-that-names-no-category.test.ts`, `test/an-error-bar-stands-on-the-same-value-both-ways.test.ts`, `test/gantt-weekends-before-1970.test.ts`, `test/same-scale-follows-each-scale-box.test.ts`, `test/every-number-in-a-config-is-read-alike.test.ts`, `test/decimals-an-older-browser-accepts.test.ts`.
- **Round 121, security.** A made-up chart with a list of millions of entries where a series belongs no longer holds the pane for seconds, and the render scripts refuse a chart whose settings are longer than the add-in opens. Tests: `test/a-list-is-no-series.test.ts`, `test/skill-scripts-unknown-kind-refused.test.ts`.
- **Round 121, shorter code.** Two thirds of the comments in `src/` are gone or cut, with the code checked to be the same, and tests keep line numbers, dead names and numbered backlog items out of those that are left.
- **Round 120, tile maps, tables and dark slides.** The names of a tile map's mini bars are drawn smaller where they do not fit, down to about 5.5 points; the bars were left with no names. A table made from the datasheet is drawn in the text colours of the pane's charts, so it is read on a dark slide, and the other steps of a process flow are seen on a mid-grey one. A radar with a scale for each spoke keeps its peer band inside the web, a calendar given the same day twice draws one square for it (the last value, and the pane says so), and Same scale leaves the value lines of a sideways chart out, since that chart draws none. On a dark or grey slide the gridlines and the muted text of a style that names neither are worked out from the slide. Smaller: Escape closes the template name box from its buttons too, a Harvey ball of no number is an empty one, and the render scripts refuse a config nested deeper than the add-in opens. Tests: `test/one-day-one-square-and-a-band-in-its-web.test.ts`, `test/greys-and-legends-seen-on-any-light-slide.test.ts`, `test/tilemap-hint-names-what-it-leaves-out.test.ts`, `test/template-name-row-open.test.ts`, `test/skill-scripts-unknown-kind-refused.test.ts`.
- **Round 120, security.** A made-up chart whose decorations or label nudges are two million characters of text no longer holds the pane for seconds at every Update; they are read as none. Test: `test/a-part-that-is-text-costs-nothing.test.ts`.
- **Round 119, radar, grouped box plot and grey slides.** A radar whose spokes each have their own scale tells -20, -5 and 0 apart; all three stood on the centre. The legend of a grouped box plot has a row of its own over the plot, where the top gridline and a tall whisker ran through it. The steps of a process flow that are not the active one are seen on a light grey slide, and the axis on a mid-grey one. Smaller: a bubble chart's empty Size row is not read out as a series, a tile map too small for its mini bars has no legend for them, a style file's font size starts at 2 as the chart's does, and the render scripts say in words that a config is nested too deep. Tests: `test/radar.test.ts`, `test/greys-and-legends-seen-on-any-light-slide.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`.
- **Round 119, security.** A made-up chart whose language is a list or an object no longer freezes the pane; the pane reads it as English, as the chart does. Test: `test/a-locale-that-is-no-text-is-read-as-none.test.ts`.
- **Round 118, grey slides, small numbers on a log scale and the hexagon map.** On a light grey or cream slide the cells with no data and the default gridlines are seen; both had the colour of the slide. On a log scale 1.5 and 2.4 beside 4,500 are labelled as they are, not "2" and "2". The mini bars of a hexagon tile map end under the region's code at every font size. A page of slides that fails while a long deck is gone over again no longer makes Same scale refuse a deck it had read. A boxplot's median with the mean's mark right beside it keeps its number, under the line or under the mark. Tests: `test/dark-theme.test.ts`, `test/log-axis-floor-and-ticks.test.ts`, `test/tilemap.test.ts`, `test/deck-scan-reads-tag-keys-before-values.test.ts`, `test/boxplot.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`, `test/line-chart-spaces-only-real-dates-by-time.test.ts`.
- **Round 118, security.** A made-up chart with a very long language name no longer holds the pane or the render scripts for seconds, and neither does a cascade of thousands of stages at the largest font. Tests: `test/number-formatter-cache-is-bounded.test.ts`, `test/cascade.test.ts`.
- **Round 117, light slides, low boxes and slides that move.** On a light grey or cream slide weekend stripes, phase bands and quadrants are drawn as far darker than the slide as they are on white; they had all but vanished. The number of a boxplot's median stands inside a low box, not across its top edge. The mini bars of a hexagon tile map stay inside the hexagon. In a combo on a log scale a line's value under 1 keeps its digits, as the columns' do. A slide moved while a deck of more than 20 slides is read no longer hides a chart from Same scale. In Excel a date shown with AM/PM, or with a comma before the time, is read as the day the cell holds. A line, area, combo, Marimekko or waterfall chart is not described by a row with no number in it, and small multiples name every panel. A difference arrow set to start at a mean line that is not drawn starts at its column. Smaller: undo keeps the keyboard on the chart tile, the name of a scatter's colour scale is whole at large fonts, a scatter's band shows over every quadrant, and a date with a comma or a tab in it is read in more spellings. Tests: `test/dark-theme.test.ts`, `test/boxplot.test.ts`, `test/tilemap.test.ts`, `test/log-axis-floor-and-ticks.test.ts`, `test/deck-scan-reads-tag-keys-before-values.test.ts`, `test/excel-date-time-headers.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`, `test/difference-arrow-mean-anchor.test.ts`, `test/scatter-colour-scale-starts-where-a-dot-shows.test.ts`, `test/pane-undo-keeps-options-focus.test.ts`.
- **Round 117, security.** A made-up chart with a language name of a megabyte no longer holds the pane for seconds. Test: `test/a-field-of-the-wrong-kind-costs-nothing.test.ts`.
- **Round 116, times, whiskers and small numbers.** A date with a time as a database or a log writes it ("2026-01-15 08:00:00+02", a comma before the thousandths, two spaces) is a date again; round 115 had made it a label. An error bar is no longer drawn for a period with no value. On a log scale a value under 1 keeps its digits ("0.0010", not "0") beside values in the hundreds. A Gantt's long phase name ends before the phase's own figure. The two ends of a scatter's colour scale no longer print over each other. A combo of lines alone has no mean line at zero. In a deck of more than 20 slides, a slide put in while the deck is read no longer hides a chart from Same scale. On a dark slide weekend stripes, phase bands and other tints are as faint as on a white one. A chart is not described by a row with no number in it. Tests: `test/line-chart-spaces-only-real-dates-by-time.test.ts`, `test/error-row-widens-the-axis-by-what-the-whiskers-reach.test.ts`, `test/log-axis-floor-and-ticks.test.ts`, `test/gantt.test.ts`, `test/scatter-colour-scale-starts-where-a-dot-shows.test.ts`, `test/value-line-label-bounds.test.ts`, `test/deck-scan-reads-tag-keys-before-values.test.ts`, `test/dark-theme.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`.
- **Round 116, security.** A made-up Gantt with megabytes of text in its date cells no longer holds the pane for seconds, and the render scripts refuse a very large chart at once. Test: `test/datasheet-data-cell-cap.test.ts`.
- **Round 115, small mistakes in nine places.** A line chart whose categories are ratios or fractions ("1:100", "1/2") spaces them evenly; they were read as years and days. A long row name of a clustered heatmap is cut to its own box and no longer runs through the tree. The bubble size key prints the half ring as it is ("7.5", not "8"). A tile map with mini bars shows, of a region given twice, the last row with a value, as the plain map does. A Gantt's critical path does not start at a section header. A scatter is described by the points it draws. Undoing a change of chart type gives back the Same scale maximum that a table of sparklines had set aside. Rows that are all alike get no tree, and a calendar heatmap draws its days also at a very large font. Tests: `test/line-chart-spaces-only-real-dates-by-time.test.ts`, `test/heatmap-clusters-rows-with-blanks.test.ts`, `test/bubble-size-key-corner.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`, `test/gantt.test.ts`, `test/heatmap.test.ts`, `test/chart-swap-undo-gives-back-every-pane-field.test.ts`.
- **Round 114, the Gantt's critical path and spans.** The critical path is the chain that ends last, which is the one the finish date hangs on; it was the chain with the most days of work, also where that ended earlier. A bar's span on a Gantt of plain numbers keeps its own halves ("2.5–7.5", not "3–8"), and a range with a negative end is written "-500 – -100". A calendar heatmap, and a clustered one, stay inside their frame at very small sizes and large fonts: the key or a weekday that has no room is left out. Clustering leaves rows that are all alike in their order. Tests: `test/gantt.test.ts`, `test/gantt-plain-years-have-no-thousands-mark.test.ts`, `test/frame-fit.test.ts`, `test/heatmap-clusters-rows-with-blanks.test.ts`.
- **Round 113, equal panels, numbers near their point and years.** In small multiples an arrow on one series no longer makes that panel's bars shorter than the others' (it came with round 112). On a line chart with both targets and error bars a point's number stands over its own error bar and not over the target further up. A Same scale pin held for a sparkline table no longer lands on the next chart that is opened (round 112 too). A Gantt with plain years writes 2024 and not "2,024". Heatmap clustering compares two rows by the cells both have; a blank counted as a zero. A calendar heatmap of one value has the "no data" key for its grey days. A Pareto's percent sign matches the digits in Arabic, Persian and other scripts. Tests: `test/small-multiples-decorations-of-one-series.test.ts`, `test/numbers-clear-of-whiskers-and-outlines.test.ts`, `test/same-scale-keeps-a-set-maximum.test.ts`, `test/gantt-plain-years-have-no-thousands-mark.test.ts`, `test/heatmap-clusters-rows-with-blanks.test.ts`.
- **Round 112, small multiples, totals and numbers side by side.** In small multiples a callout or an arrow that names a series is drawn on that series' panel only, and no panel keeps an empty variance strip. A combo's total no longer stands under a line that peaks over its column where there is room above it. In a small chart too a bar's number keeps off its error bar, and a point's number beside its error bar no longer runs into the next one ("7066"). A blank cell of a sized heatmap is the grey square its key shows; it looked like a zero. A butterfly with a third row is sorted by the two that are drawn. A Same scale pin is back when a sparkline's second row is gone again. The chart search finds the type while "pie chart" is still being typed, and "combination". A Pareto's percent sign is written as the chart's locale does. Tests: `test/small-multiples-decorations-of-one-series.test.ts`, `test/numbers-clear-of-whiskers-and-outlines.test.ts`, `test/combo-totals-clear-the-line.test.ts`.
- **Round 111, error bars through numbers and dates in one spelling.** The lower half of an error bar no longer runs through the number of its own bar: the number stands in the part of the bar that is left, or beside the stem. A middle segment's number that a `Target` mark crosses is no longer lifted over the whole stack. The chart-type search takes several words ("stacked column", "line and bar"), plurals and "piechart". Day-first dates from Excel come through in one spelling along an axis. A pinned sparkline that gets a second row lets go of its Same scale pin in the pane. A butterfly is sorted by the size of its bars, also where one flank is stored as negatives. A radar's ring number stands left of the spoke where an outline would run through it, a treemap group without a name has no empty band, and a tile map that finds no grid says to set `map`. A made-up chart with a hundred thousand series no longer freezes the pane. Tests: `test/numbers-clear-of-whiskers-and-outlines.test.ts`, `test/chart-type-search-escape-clears.test.ts`, `test/excel-date-time-headers.test.ts`, `test/same-scale-keeps-a-set-maximum.test.ts`, `test/value-extent.test.ts`.
- **Round 110, the chart search and small drawing faults.** The chart-type search also finds a type by its other names (bar, column, bridge, donut, marimekko) and by what it can draw (Pareto, gauge, bullet). A short bar's number that makes way for a `Target` mark no longer lands on the error bar or on a value line. On a small chart with both arrows the growth arrow is not drawn through its own caption. On a mid-grey slide a line that crosses onto a band reads on both. A second `Band low` or `Band high` row, which is not drawn, is named under the preview. A table of sparklines with an old Same scale pin comes into the pane without it, and one with a single series left takes part in Same scale again. Tests: `test/chart-type-search-escape-clears.test.ts`, `test/target-marks-clear-of-bar-numbers.test.ts`, `test/labels-read-over-bands-and-clear-the-margins.test.ts`, `test/carried-row-is-said-and-has-no-swatch.test.ts`, `test/same-scale-keeps-a-set-maximum.test.ts`.
- **Round 109, numbers on their own marks and band rows.** In a small combo a line's number no longer ends on its own marker where there is room beside it: it goes under the point, or a little smaller over it, and a column's number makes room for it. A `Target` mark on the very edge of a band is seen on a dark slide, and a short bar's number goes past the end of the bar when the mark runs through it. On a line chart, `Band low` and `Band high` rows written before the first line leave its whiskers inside the plot, and one of them alone, which draws nothing, no longer stretches the axis. A table of sparklines that Same scale pinned in an older version is drawn with each row on its own scale again. Tests: `test/target-marks-clear-of-bar-numbers.test.ts`, `test/value-extent.test.ts`.
- **Round 108, Target marks, small multiples and numbers on fills.** A `Target` tick no longer runs through a bar's own number, and in narrow panels a waterfall's gap to its target is printed over the total's number and not through it. In a combo over a bridge, a number the line runs through in a short bar goes under the bar. A combo line's number is read on an area or a waterfall bar too. A sideways line's name never goes nearer to another line than to its own. A small-multiples chart with a blank series keeps the scale of the others, and band rows on an area chart no longer stretch its axis. A table of sparklines keeps its own scales in Same scale. A number written as text in a value line, a band or a callout is read as that number, and negative decimals on a Pareto chart no longer stop it. Many Error rows in small multiples are worked out once. Tests: `test/target-marks-clear-of-bar-numbers.test.ts`, `test/many-carried-rows-and-spelled-numbers.test.ts`, `test/value-extent.test.ts`, `test/combo-dips-and-names-clear-of-the-lines.test.ts`.
- **Round 107, low points, names and small multiples.** In an upright combo with any number of lines, the number at a line's low point goes under its point where there is room, also inside a column, as on a line chart. A sideways combo's line name goes further along its row rather than across a line. A bubble chart's size key never takes a point's label to come back in another corner. Same scale reads a chart drawn as small multiples by its panels, not by the stack they would make, and names radar charts among those that keep their own scale. Tests: `test/combo-dips-and-names-clear-of-the-lines.test.ts`, `test/value-extent.test.ts`, `test/same-scale-selection-with-one-value-axis-chart.test.ts`.
- **Round 106, names, keys and Same scale.** The name of a sideways combo's line keeps off the totals, the categories, the bars' numbers and the edge of a waterfall's last bar, smaller where it has no place at its size. A sideways Mekko combo keeps a narrow segment's number in its segment. A bubble chart's size key looks for a corner where the quadrants' names can make room before it is left out. A trend's caption finds more places clear of the bubbles and its line. Same scale says how many combo, Pareto, violin and candlestick charts keep their own scale, where it was silent. Tests: `test/marks-and-trails-keep-off-the-names.test.ts`, `test/bubble-size-key-corner.test.ts`, `test/same-scale-selection-with-one-value-axis-chart.test.ts`.
- **Round 105, keys, names and narrow bars.** A bubble chart's size key keeps its numbers off the colour ramp's and off the quadrants' names, and is left out where there is no room for both it and a name. The number of a sideways waterfall's bar that is too narrow for it stands beside the bar, clear of a combo line's mark. The name of a sideways combo's line is as wide as it needs instead of shrunk and cut off, and stands beside its line. A sideways combo with more than 10,000 numbers shrinks them again. On the Excel page, Copy pressed while the selection is read no longer replaces the note. Tests: `test/marks-and-trails-keep-off-the-names.test.ts`, `test/excel-generate-overlapping-presses.test.ts`.
- **Round 105, security.** A trajectory across a very large chart costs little more to draw than the chart without it. Test: `test/marks-and-trails-keep-off-the-names.test.ts`.
- **Round 104, marks and trails off the names.** A scatter's trajectory runs beside the names of its points where there is room. A combo line's mark over a waterfall keeps off the bar's number. Two numbers in one row of a sideways line or combo always keep a gap ("2830" was two numbers) and are no longer printed small where they can stand on either side of their points. The names of a sideways combo's lines go to two rows where one is too short. A quadrant too low for its name is drawn without it. The grey of a total bar is seen on every grey slide. The Excel page no longer keeps the last run's note while the next one reads. Tests: `test/marks-and-trails-keep-off-the-names.test.ts`, `test/sideways-numbers-keep-air-and-size.test.ts`, `test/excel-generate-overlapping-presses.test.ts`, `test/excel-date-time-headers.test.ts`.
- **Round 104, security.** The scripts write out the last kind of invisible character again, which round 103 had let through. Test: `test/scripts-print-a-files-text-on-one-line.test.ts`.
- **Round 103, numbers clear of their lines.** On a sideways line chart a number its own line would strike on both sides stands a little higher or lower, numbers moved side by side keep a gap, and none stands on its own mark. The numbers and names of close lines on a sideways combo keep off one another. A cascade's "(100.0%)" is no longer dropped. The grey of a total bar is seen on a grey slide. A segment's label that names its series carries the scenario code. A sentence added to the pane's note while nothing was showing is seen. Tests: `test/sideways-line-labels-stay-apart.test.ts`, `test/labels-read-over-bands-and-clear-the-margins.test.ts`, `test/explode-says-loose-and-kept-shapes.test.ts`, `test/gantt-dates-no-calendar-holds.test.ts`.
- **Round 103, security.** The rest of the characters nobody can see are written out by the scripts, the skill's among them, and a test report with one very long file path no longer holds a script up. Tests: `test/scripts-print-a-files-text-on-one-line.test.ts`, `test/red-in-every-run.test.ts`.
- **Round 102, names and numbers at a size that reads.** The plot of a combo gives up room for its line's name, so the names beside it stay at the chart's size, and beside a waterfall the name is off the last bar; the name carries the scenario code everywhere. A cascade's numbers are set smaller before a unit is cut or a number left out. A Marimekko's empty column no longer shrinks every name, and a series name with its scenario gets the room. A number at a low point of a sideways line stands left of the line's arms, and one on the dotted level of a difference arrow moves off it when a point of air is all there is. The growth and difference arrows read over a coloured band. A KPI change such as "+0:45 h" is a rise. A table or flow pulled up onto a shape by a full slide says so. Tests: `test/labels-read-over-bands-and-clear-the-margins.test.ts`, `test/sideways-line-labels-stay-apart.test.ts`, `test/kpi-delta-dash-and-length.test.ts`, `test/what-is-inserted-fits-the-slide.test.ts`, `test/explode-says-loose-and-kept-shapes.test.ts`, `test/gantt-dates-no-calendar-holds.test.ts`.
- **Round 102, security.** The render scripts, and the project's own, write out characters nobody can see; a prediction's text is printed on one line; a very long line in a test report no longer holds a script for minutes. Tests: `test/scripts-print-a-files-text-on-one-line.test.ts`, `test/red-in-every-run.test.ts`.
- **Round 101, notes, numbers and inks.** A chart placed over what is on a full slide is said to be; it went in under a green "Done.". A cascade's dropped number is set smaller, or loses its share, before it is cut. A combo's number at a dip of its line stands under the point, as on a line chart. A word half on a coloured band, a value line and a target mark over one are drawn in an ink that reads there. A KPI change such as "+0% vs 2025" is no change. A series name with its scenario, "Sales (FC)", gets the room to stand at full size. A gantt with an open end in 9999 has its years along the whole axis. Tests: `test/what-is-inserted-fits-the-slide.test.ts`, `test/labels-read-over-bands-and-clear-the-margins.test.ts`, `test/kpi-delta-dash-and-length.test.ts`, `test/gantt-dates-no-calendar-holds.test.ts`.
- **Round 101, security.** Four more of the project's own scripts print what a file holds, or what is wrong with it, on one line. Test: `test/scripts-print-a-files-text-on-one-line.test.ts`.
- **Round 100, agendas, inks and overlaps.** Agenda slides are made to the deck's slide size; on a 4:3 or a portrait deck they hung off the slide. A gantt whose dates are enormous numbers no longer freezes the pane, and shows them as numbers. A label over a pale band on a dark slide, and a red caption on a grey one, are drawn in an ink that reads there. The numbers of a combo's second axis stand beside a waterfall's last bar, not on it. In a scatter or bubble chart with bars along its edges, the size key and the points' names keep off them, and group names beside a colour scale get the rows they need. A KPI change such as "-US$ 2.1m", "DKK -3m" or "(3%) vs LY" is a fall, and "+0,0 %" is no change. Tests: `test/what-is-inserted-fits-the-slide.test.ts`, `test/gantt-dates-no-calendar-holds.test.ts`, `test/labels-read-over-bands-and-clear-the-margins.test.ts`, `test/kpi-delta-dash-and-length.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`.
- **Round 100, security.** The rest of the project's own reading scripts print a report's text on one line too. Test: `test/scripts-print-a-files-text-on-one-line.test.ts`.
- **Round 99, labels, signs and narrow slides.** At an axis break no line runs through a column's total, and a label with no height for it beside the break is left out. The lowest values of a scatter's colour scale are dots that can be seen, on a light and on a dark slide, and the scale's numbers stand clear of the plot. A waterfall that opens on a loss gives its totals their own sign in percent. A KPI change typed as "(3,1 %)", "↓ 3 %", "€-3" or with any other minus is a fall, and a lone "-" is no change. The spoken description of a tile map and a Marimekko counts what is drawn, and the pane names a region given twice. A chart much wider than tall is scaled onto a portrait slide, and a process flow says when a step's name is cut. The caption of a curved trend stands clear of the curve. Tests: `test/axis-break-labels.test.ts`, `test/scatter-colour-scale-starts-where-a-dot-shows.test.ts`, `test/label-content-waterfall-butterfly-funnel.test.ts`, `test/kpi-delta-dash-and-length.test.ts`, `test/a-map-and-a-marimekko-are-described-as-drawn.test.ts`, `test/tilemap-hint-names-what-it-leaves-out.test.ts`, `test/what-is-inserted-fits-the-slide.test.ts`.
- **Round 99, security.** Two more of the project's own checking scripts print a deck's or a log's text on one line, and a deck's slot settings have the same size limit as its chart settings. Deck text in a note is on one line and cannot turn the text after it round. Tests: `test/ooxml-validate.test.ts`, `test/crash-forensics.test.ts`, `test/verify-deck.test.ts`, `test/deck-text-is-clipped-in-notes.test.ts`.
- **Round 98, signs, labels and slides.** On a waterfall that opens on a loss, a gain is a gain in percent too: +20 from -100 said -20%. No value label stands half in the white of an axis break. A bubble chart's quadrant name leaves its corner to the size key where another corner is free. A KPI change typed with a dash ("–3,1 %") is a fall, with its arrow and colour, and a long one is set smaller before it is cut. A table and a process flow are made no wider than the slide, so that they fit a portrait one; a table that only just fits its height is put where it fits. A scenario that is none of the five is ignored. Tests: `test/label-content-waterfall-butterfly-funnel.test.ts`, `test/axis-break-labels.test.ts`, `test/bubble-key-off-the-quadrant-names.test.ts`, `test/kpi-delta-dash-and-length.test.ts`, `test/a-table-and-a-flow-fit-the-slide.test.ts`, `test/series-scenario-is-one-of-the-five.test.ts`.
- **Round 98, security.** In the reports of the project's own checking scripts, a line break in a deck's or a crash report's text no longer starts a line that passes for one of the script's. A deck whose chart settings are a hundred million brackets is refused at once. Tests: `test/verify-deck.test.ts`, `test/crash-forensics.test.ts`.
- **Round 97, names, numbers and shares.** The percent on a segment of a clustered-stacked chart is its share of its own stack; it was divided by the whole category. No line to a pie's label runs through another slice's name beside a breakout. A scatter or bubble point's name never prints over a quadrant's name. A KPI tile's number is shrunk until all of it fits: "12.345.678" was not drawn at all and "4,2 mio. kr." was cut. The number of the current agenda chapter can be read on a dark slide. A table that just fits the slide goes up to its margin; under a title, or at 37 to 39 rows, its foot hung off the slide. Tests: `test/parts-of-a-whole-say-which-part.test.ts`, `test/pie-breakout-fit.test.ts`, `test/scatter-quadrant-names-keep-off-the-marks.test.ts`, `test/elements-fit.test.ts`, `test/agenda-takes-the-slides-style.test.ts`, `test/table-of-a-huge-sheet-is-refused-at-once.test.ts`.
- **Round 97, security.** The project's own checking scripts print no terminal codes from a deck, a crash report or a log. A small deck that names one large tag thousands of times, or a crash report with one very long step, no longer holds them up. Tests: `test/verify-deck.test.ts`, `test/crash-forensics.test.ts`.
- **Round 96, tables, pies, scatters and Marimekko.** A long table is drawn smaller to fit the slide, and the pane says so where it cannot be; its last rows hung off the slide under a note that all was well. The dashed line to a pie's breakout bar stops at a label it cannot miss, such as that of the slice beside "Other". A scatter's names that dodge the trend no longer cost the axis its numbers. A sorted Marimekko follows the widths it draws where a cell is negative. A calendar cuts no month at the right edge. Tests: `test/table-of-a-huge-sheet-is-refused-at-once.test.ts`, `test/labels-clear-of-the-marks-beside-them.test.ts`.
- **Round 96, security.** The script that checks a deck reads a hostile slide once; 350 KB of broken XML held it for two minutes. It prints a deck's titles without the terminal codes in them. Test: `test/verify-deck.test.ts`.
- **Round 95, names and numbers.** The names of scatter and bubble points keep off the partition lines and the trend where there is room. A line's number at a dip rises between the arms where another line stands under it, one beside an error bar takes the side its own line does not cross, and two close points no longer print theirs as one ("147146"). A pie's label beside the breakout bar ends before the bar, which hid its value, and more of them keep clear of the dashed lines. A calendar of several years prints no weekday on another and says which year its months are in. A funnel names every stage or none. Test: `test/labels-clear-of-the-marks-beside-them.test.ts`.
- **Round 95, wide tables.** A table too wide for its cells to be read is no longer inserted blank without a word: the pane says what is cut short, or that there are too many columns. A table of more cells than a slide can hold is refused at once. Tests: `test/element-insert-empty-text.test.ts`, `test/table-of-a-huge-sheet-is-refused-at-once.test.ts`.
- **Round 94, numbers clear of the marks beside them.** A number at a dip that its own line struck goes under its point, and one close pair of points no longer keeps the whole chart's numbers where they run together. The R² note of a trend clears the points, the lines and the names. The dashed rule over a waterfall's detail columns no longer runs through a number, nor the dashed line to a pie's breakout bar through a label. The ring numbers of radial bars stand over the bars; the first bar hid half of each. The date on the done part of a gantt bar can be read on a dark theme. A funnel label with the stage's name in it gives up the name before the number. Tests: `test/neighbouring-line-numbers.test.ts`, `test/scatter-trend-note-clears-the-points.test.ts`, `test/labels-clear-of-the-marks-beside-them.test.ts`.
- **Round 94, the scale, Excel and the scripts.** The scale of a combo with a waterfall holds a step whose parts go both ways; the part past the end was cut off. Changing a setting in the Excel page while Generate runs drops that run, so its text is not that of the earlier settings. The scripts name `categories` that are no list, and a chart whose title has no letters for a file name is saved under its kind. A very long title over hundreds of value lines is measured once. Tests: `test/combo-waterfall-scale-holds-every-part.test.ts`, `test/excel-generate-overlapping-presses.test.ts`, `test/skill-scripts-unreadable-values.test.ts`, `test/render-batch-file-names.test.ts`.
- **Round 93, lines.** A line chart with about 2,000 points in a very small frame no longer takes up to half a minute to draw. A number at the foot of a dip goes under its point; the point's own marker kept it from there, so it stayed on its neighbour. A bump chart names a line only at the edges it reaches: beside the last column, the name of a line that stopped earlier read as its rank there. Tests: `test/neighbouring-line-numbers.test.ts`, `test/bump-bridges-gaps.test.ts`.
- **Round 93, the pane, the skill and the Excel page.** Ctrl+Z after a Same scale brings a chart back with the shared scale; the next Update took it off the slide again. A chart whose stored settings are nested past any chart is named as one the pane cannot open, not passed over. A gantt whose `series` is no list is told so. The Excel page lets go of its text when the chart type, the title or Transpose changes. Tests: `test/undo-after-same-scale-keeps-the-shared-scale.test.ts`, `test/same-scale-unbuildable-chart.test.ts`, `test/tag-readers-bounded.test.ts`, `test/skill-scripts-unreadable-values.test.ts`, `test/excel-output-follows-the-settings.test.ts`.
- **Round 92, numbers on lines and project plans.** The numbers along one line step aside for their neighbours where the points stand close: 24 months of "1,200" and "1,500" ran together as "1,2001,500". A plan's dependency arrows go behind the bars and their dates, a long phase name ends before its summary bar, and the today line runs unbroken past the phase rows. A value line's number is no longer struck by a difference arrow's level line and clears a point's number. A bump chart follows Missing-data bridge. Tests: `test/neighbouring-line-numbers.test.ts`, `test/gantt-paint-order.test.ts`, `test/value-line-number-clears-the-difference-line.test.ts`, `test/bump-bridges-gaps.test.ts`, `test/value-line-number-is-not-on-a-column.test.ts`.
- **Round 92, axes.** A logarithmic axis begins low enough for targets, error bars and the lines of a combo; one under the smallest column was drawn at the foot, as if it had that value. Test: `test/axis-foot-holds-every-mark.test.ts`.
- **Round 92, the pane and the skill.** After Same scale on logarithmic charts, switching Log scale or Horizontal off no longer leaves the logarithmic foot as the linear axis' minimum. A config whose `series` is no list is refused in words. The skill says how to write a date it could not read, and file names keep their combining marks. Tests: `test/axis-break-and-log-scale-off-on-a-sideways-chart.test.ts`, `test/skill-scripts-unreadable-values.test.ts`, `test/render-batch-file-names.test.ts`.
- **Round 92, security.** Chart settings in a deck nested past 32 levels are refused before they are read, wherever they are read. The build no longer runs install scripts of the packages it uses. Test: `test/tag-readers-bounded.test.ts`.
- **Round 91, project plans and value lines.** A dependency arrow to a task that starts before the other ends no longer runs back through that task's bar and dates: it runs beside the bar and points at its edge. A baseline of one day is drawn, and a task typed end before start has its arrows and its place on the critical path as one typed the right way round. The today line lies behind the bars, whose dates it struck. A value line's number stays by its line: with totals on, a wide one was carried up over the first column's total, which its line then struck. Tests: `test/gantt-dates-are-not-struck.test.ts`, `test/gantt-reversed-baseline.test.ts`, `test/value-line-number-is-not-on-a-column.test.ts`.
- **Round 91, logarithmic axes.** Same scale and small multiples give logarithmic charts one foot; they shared the maximum only, so the same value stood at different heights. A value line at zero no longer keeps such an axis from holding the one above it, and a log setting left behind on another chart type changes nothing. Tests: `test/log-charts-share-a-foot.test.ts`, `test/value-line-past-the-axis.test.ts`.
- **Round 91, the pane and the skill.** A chart in a deck with a stray setting nested a hundred thousand levels deep is refused in words; it loaded, and then no Update could write it and Same scale failed for the whole deck. The skill's guide says where a config holds Mekko widths and 100% denominators (`data.xExtent`, `data.hundredPercent`), and its scripts read a config saved in the Windows code page. Tests: `test/config-check-depth-and-empty-entries.test.ts`, `test/same-scale-unbuildable-chart.test.ts`, `test/tilemap-names-what-it-leaves-out.test.ts`.
- **Round 90, value lines, totals and bands.** A value line's number shows the decimals that were typed: a target of 99.5 over whole columns said "100". Two lines close together at the top of the chart each show their number; one hid the other's. A value line no longer runs through the first column's total, whose place its own number held, or through the last one's, whose place the grand total held. A line below the lowest mark of a logarithmic axis makes the axis longer. A band on a scatter or bubble chart lies under the quadrants' names and lines, which it hid. A screen reader is no longer told that a line chart's band is two more series. Tests: `test/numbers-that-stand-by-their-own-mark.test.ts`, `test/value-line-past-the-axis.test.ts`, `test/band-stripes-draw-before-band-names.test.ts`, `test/describe-chart-says-only-what-is-drawn.test.ts`.
- **Round 90, the scripts and the pane.** The scripts read a config saved as UTF-16, as Windows PowerShell's `>` writes it, and a note on a tile map names the codes of the map that is drawn. A chart in a deck with hundreds of thousands of value lines, or stray settings inside one, no longer holds the pane up. Tests: `test/tilemap-names-what-it-leaves-out.test.ts`, `test/a-field-of-the-wrong-kind-costs-nothing.test.ts`.
- **Round 89, value lines and totals.** A value line past the data makes the axis longer: a target of 2,000 over columns of 610 was drawn at the axis' last mark, 800. Of several value lines close together the ones in the middle have their number on the line itself, side by side, so none reads as another line's. On a small chart the grand total stands over the last column's own total, which it had pushed above itself. A comment's line stops at a waterfall step's number that moved over a value line. Tests: `test/value-line-past-the-axis.test.ts`, `test/numbers-that-stand-by-their-own-mark.test.ts`, `test/callout-tail-stops-above-the-label-on-its-anchor.test.ts`.
- **Round 89, the pane and the scripts.** A chart in a deck with a million stray settings no longer holds the pane up at every edit. The red note that the browser would not delete a style stays red. The scripts refuse a tile map that would draw one line of text, name the codes of the map that is set, and name the right slide size for an agenda. Tests: `test/a-field-of-the-wrong-kind-costs-nothing.test.ts`, `test/style-remove-imported.test.ts`, `test/tilemap-names-what-it-leaves-out.test.ts`, `test/skill-scripts-unreadable-values.test.ts`, `test/skill-chart-larger-than-the-slide.test.ts`.
- **Round 88, names and numbers on each other.** A bump chart names lines that share a rank under each other. Of three value lines close together the middle one's number stands on a plate, not under a line. The bars beside a bubble chart begin and end on its ticks, as a scatter's do. Tests: `test/bump-names-of-a-shared-rank.test.ts`, `test/numbers-that-stand-by-their-own-mark.test.ts`, `test/bubble-marginals-stand-on-the-ticks.test.ts`.
- **Round 88, the pane and the Excel page.** The note after a style is imported, used or removed names the fields the open chart keeps (it said the chart kept its style when only its font size was its own). Copy in the Excel page outside Excel no longer points at a button that is off. Tests: `test/style-remove-imported.test.ts`, `test/excel-copy-nothing-says-so.test.ts`.
- **Round 88, the skill.** A chart larger than the slide is fitted to it, and a note says so; it hung over both edges. Given two config files, `render-pptx.mjs` refuses; it wrote a deck over the second. Tests: `test/skill-chart-larger-than-the-slide.test.ts`, `test/skill-output-is-a-deck.test.ts`.
- **Round 88, security.** A deck whose chart settings hold a million stray fields cost up to fourteen seconds at every draw; an object of settings is read to its first 200 fields. A hatch, a band's colour or a radar's opacity that is a very long text is left out; it was copied into every mark, and Update failed. Test: `test/a-field-of-the-wrong-kind-costs-nothing.test.ts`.
- **Round 87, values.** Same scale reads a clustered-stacked chart to its tallest stack, not to the sum of all of them. The shares of a cascade and the running share of a Pareto no longer read 100% before they are. A gantt's working week written as weekday names no longer flattens every bar. Tests: `test/parts-of-a-whole-say-which-part.test.ts`, `test/scatter-gantt.test.ts`.
- **Round 87, numbers that ran together.** Of two value lines close together each has its number beside it; the lower one's stood on the upper line. In a sideways combo a total always keeps a gap from the line's number, and weeks W1 to W52 are thinned out before they touch. Test: `test/numbers-that-stand-by-their-own-mark.test.ts`.
- **Round 87, the pane.** Importing, using or removing a style says when the chart that is open keeps its own. Test: `test/style-remove-imported.test.ts`.
- **Round 87, security.** A deck or link whose chart settings hold a huge list or object where one value belongs (a text colour, the number language, the forecast's start) could freeze the pane for up to a minute; such a field is left out. Test: `test/a-field-of-the-wrong-kind-costs-nothing.test.ts`.
- **Round 86, numbers and names that could not be read.** In a combo a column's number keeps a space from the line's number beside it; "250" and "4" read as "2504". A value line's number leaves the column that is under it, for a gap or a plate. A quadrant's name leaves a corner a bubble covers. Twenty quarters on an axis are thinned out rather than drawn at 5 points, and a gantt's month names say the year where it changes. Tests: `test/combo-numbers-keep-a-space-apart.test.ts`, `test/value-line-number-is-not-on-a-column.test.ts`, `test/scatter-quadrant-names-keep-off-the-marks.test.ts`, `test/crowded-date-axis-keeps-whole-dates.test.ts`, `test/gantt-month-header-keeps-one-regular-step.test.ts`.
- **Round 86, values.** A value exactly on a histogram's edge counts to the bin above it, whatever its decimals. A share of 99.7% no longer prints "100%". The band of the peers in a radar passes a spoke none of them has a value on. Tests: `test/histogram-edge-value-goes-up.test.ts`, `test/share-decimals.test.ts`, `test/radar-blank-spoke-is-no-value.test.ts`.
- **Round 86, the pane and security.** The agenda preview is repainted when its tab is reached with the arrow keys. A deck whose chart style held a huge object where a colour belongs could freeze the pane for a minute; only numbers are checked now. Tests: `test/agenda-takes-the-slides-style.test.ts`, `test/colour-that-is-an-object-costs-nothing.test.ts`.
- **Round 85, axes and names.** A crowded axis of years, quarters or Danish months names every so many columns; it lost every name before. Months and other dates are thinned out rather than drawn at 5 points. A gantt's month names keep one regular step, so March is no longer the one that is missing. A blank cell in a radar is a corner the outline goes past, not a value of zero. Tests: `test/crowded-date-axis-keeps-whole-dates.test.ts`, `test/gantt-month-header-keeps-one-regular-step.test.ts`, `test/radar-blank-spoke-is-no-value.test.ts`.
- **Round 85, lines through text.** In a combo the columns' numbers keep clear of the line as well as its marks, a sideways combo no longer strikes out the line's name, and a bubble's name keeps off the quadrant lines where another place is clear. Tests: `test/combo-segment-number-off-the-line-and-marks.test.ts`, `test/sideways-combo-line-name-not-struck-by-its-line.test.ts`, `test/quadrant-lines-keep-point-labels-clear.test.ts`.
- **Round 85, colour keys and dark slides.** A stacked waterfall names its series in a legend, which **Series labels** switches off. The agenda is drawn in the colours the charts use, so it can be read on a dark slide, and the skill's agenda takes a `style`. Tests: `test/waterfall-stacked-has-a-series-legend.test.ts`, `test/agenda-takes-the-slides-style.test.ts`.
- **Round 85, security.** A chart file with a list of 100,000 items where the number format belongs kept the skill busy for 14 seconds; only the format's own fields are read now. Test: `test/number-format-keeps-only-its-fields.test.ts`.
- **Round 84, names and numbers that ran together.** A crowded date axis writes every so many whole dates, evenly spaced, rather than losing names. On a sideways line chart two close values keep their numbers apart, on the other side of the mark, and a number with no clear place is left out. In a combo the column's number steps off the line's mark. A mekko's axis title stands over the column totals, a grouped box plot's legend starts past the axis title, and a bubble's label tries closer places before it lands on a quadrant's name. Tests: `test/crowded-date-axis-keeps-whole-dates.test.ts`, `test/sideways-line-labels-stay-apart.test.ts`, `test/combo-line-clears-column-numbers.test.ts`, `test/mekko-axis-title-clears-totals.test.ts`, `test/boxplot-group-legend-clears-axis-title.test.ts`, `test/scatter-label-snug-slot.test.ts`.
- **Round 84, captions and colours.** The difference arrow's text keeps off its own dashed line and is allowed its real bold width, so it no longer touches the next column or loses its end at the edge. A waterfall's white number is never wider than its bar, not by a point, and stays off the zero line in a bar that crosses it. A name in a series colour takes the text colour where that colour all but vanishes on the slide. Tests: `test/difference-caption-clears-its-level-line.test.ts`, `test/difference-caption-bold-ink-allowance.test.ts`, `test/waterfall-number-off-the-zero-line.test.ts`, `test/waterfall-number-wider-than-its-bar.test.ts`, `test/series-colour-names-read-on-the-canvas.test.ts`.
- **Round 84, the pane.** When PowerPoint refuses every chart of a Same scale, the note names each one instead of saying no chart was changed. Undoing a Transpose gives back the arrows you had taken off, and a reference to row 0 is an error, not a cell. Tests: `test/same-scale-a-stalled-chart-is-not-also-never-reached.test.ts`, `test/transpose-undo-gives-back-the-whole-chart.test.ts`, `test/formula-row-zero-is-no-cell.test.ts`.
- **Round 84, security.** The skill's deck check reads a hostile slide in a second instead of a minute, and its scripts print at most 40 characters of a wrong key. Tests: `test/verify-deck.test.ts`, `test/skill-scripts-input-guards.test.ts`.
- **Round 83, readable numbers and captions.** In a waterfall with many bars, a number wider than its bar stands over it in dark text; it was written in white and ran out over the white slide, so "+1,500" read "1,50". The difference arrow's text goes over the arrow's head rather than on the next column, a growth arrow's text never lands on columns far from its arrow, a point's label goes round the quadrant names, a sideways chart's legend starts past the axis title, an axis title of two lines is drawn, and a sideways gap's label takes the side where it fits. Tests: `test/waterfall-number-wider-than-its-bar.test.ts`, `test/captions-off-the-columns-and-names.test.ts`, `test/axis-title-stands-over-the-top-number.test.ts`.
- **Round 83, the pane.** Same scale stopped after PowerPoint had refused a chart says both, and no longer blames PowerPoint for the chart you stopped. **Undo delete** leaves a template another pane saved under the name since as it is. The texts about an automatic picture say that **Explode** turns it back in the desktop app only. Tests: `test/same-scale-a-stalled-chart-is-not-also-never-reached.test.ts`, `test/same-scale-stop-after-a-stall-says-what-stayed.test.ts`, `test/template-delete-offers-undo.test.ts`.
- **Round 83, security.** A number suffix holds 60 characters; one of thousands, printed on every number, could make a small shared chart freeze the pane. Test: `test/number-suffix-is-kept-short.test.ts`.
- **Round 82, texts that stood on something.** The axis title ("EURm") has a line of its own over the top number. The growth arrow's text keeps off the mean line and the columns, the difference arrow stands left of the series names however many columns there are, its text is never cut off at the right edge, the bubble size key keeps off the quadrant names, and the gaps of a sideways waterfall with a target are written in their own rows. Tests: `test/axis-title-stands-over-the-top-number.test.ts`, `test/growth-caption-off-the-mean-line.test.ts`, `test/difference-arrow-beside-many-columns.test.ts`, `test/bubble-key-off-the-quadrant-names.test.ts`, `test/waterfall-target-gap-labels.test.ts`.
- **Round 82, Same scale.** Stopped after PowerPoint had refused another chart, it says which shapes may still be on the slide. Test: `test/same-scale-stop-after-a-stall-says-what-stayed.test.ts`.
- **Round 82, security.** Where the slide size can only be read from the whole deck, a deck over 64 MB is not copied into memory for it. Test: `test/slide-size-export-cap.test.ts`.
- **Round 81, the growth arrow.** It is placed after the labels have settled, so the grand total, a difference caption and the number it points at no longer stand on it, and its text takes the nearest free place along it. Test: `test/growth-arrow-is-drawn-after-the-labels-settle.test.ts`.
- **Round 81, a waterfall with a target.** The hatched gap covers no number, and its label stands clear, inside the chart, and short where the columns are narrow. Test: `test/waterfall-target-gap-labels.test.ts`.
- **Round 81, the pane and dates.** A chart selected before the pane opened is offered at once. Excel hours keep their hour in a narrow column and past midnight; a pasted row that starts "Mon, 1 Jan" stays in columns. A chart skipped in a batch takes its empty slide with it. Tests: `test/edit-it-opens-the-chart-tab.test.ts`, `test/excel-date-time-headers.test.ts`, `test/datasheet-paste-csv.test.ts`, `test/batch-insert-skipped-chart-leaves-no-empty-slide.test.ts`.
- **Round 81, a slow host.** A chart grouped late, by a call PowerPoint answered too late, is found again and stays editable. Test: `test/late-grouping-that-times-out-is-looked-for.test.ts`.
- **Round 80, the growth arrow.** One rule in `src/core/growth-arrow.ts` replaces four special cases: the arrow is placed last and passes over everything drawn between its ends, its own two columns and the labels that error bars and targets have moved included. Where the chart has no more height, its lower end comes up. "CAGR n/a" stands clear of the columns too. Test: `test/growth-arrow-passes-over-everything.test.ts`.
- **Round 80, dates.** Excel headers that are hours of one day keep the hour, and a pasted date with a time zone stays one column. Tests: `test/excel-date-time-headers.test.ts`, `test/datasheet-paste-csv.test.ts`.
- **Round 80, the code.** A dozen comments left behind by the function they describe went back to it, and the check that finds them sees past a blank line. Test: `test/doc-comment-stands-on-its-code.test.ts`.
- **Round 79, the growth arrow.** The arrow clears the marks and labels at its own two ends, where another series stands higher than the one it measures. An arrow down to a zero passes over the columns between, and an untitled Mekko with both arrows keeps its caption clear. Test: `test/growth-arrow-lowers-past-labels.test.ts`.
- **Round 79, other drawing.** A small variance is written with the decimals it needs instead of "+0", and a shortened pie name never ends in half an emoji. Tests: `test/variance-delta-is-never-a-false-zero.test.ts`, `test/pie-label-largest-first.test.ts`.
- **Round 79, security.** A drawing of over 15,000 shapes is not tidied, and the panels of small multiples count together, so a chart at the caps with 256 callouts builds in 2 seconds and not 8. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 79, the pane.** A pasted table whose rows start on a date (`Jan 5,100,200`) keeps its columns. The note about a formula that gives no number also comes when the removed row or column held one itself. The request for a template name goes away with the question. Tests: `test/datasheet-paste-csv.test.ts`, `test/formula-note-ends-with-the-formula.test.ts`, `test/template-name-row-open.test.ts`.
- **Round 79, the code.** 72 comments that described another function than the one below them stand on their own again. Test: `test/doc-comment-stands-on-its-code.test.ts`.
- **Round 78, numbers that were missing.** A cascade's stage too short for three lines says its name, number and share on two or one. A violin and a box plot draw a category with a single reading. Tests: `test/cascade.test.ts`, `test/violin.test.ts`, `test/boxplot.test.ts`.
- **Round 78, other drawing.** A waterfall's and a line's numbers step off a value line. A chart whose growth arrow is not drawn keeps its plot; an untitled Mekko makes room for its arrow's caption. The tile map's message fits a small chart. Tests: `test/total-stands-clear-of-a-value-line.test.ts`, `test/growth-arrow-lowers-past-labels.test.ts`.
- **Round 78, security.** A drawing of over 30,000 shapes, which nobody can read and PowerPoint gets no part of, is not tidied, so 256 series take 3 seconds and not 41. The skill's picture mode refuses a chart too big for it before drawing it. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 78, the pane.** Pasted dates such as `Mon., Jan 5, 2026` and `January 5, 2026 14:00` stay in one column. A template with an empty name asks for one. Removing a row or column that a formula needs says that the formula gives no number. Tests: `test/datasheet-paste-csv.test.ts`, `test/template-name-row-open.test.ts`, `test/formula-note-ends-with-the-formula.test.ts`.
- **Round 77, the growth arrow.** Where a column between the arrow's ends is taller than they are, the chart is laid out once more with the room the arrow lacks, instead of the arrow being pushed in among the bars. On 3,196 random charts the arrow struck 155 bars where it struck 1,949. A chart with a set axis maximum keeps its plot. Test: `test/growth-arrow-lowers-past-labels.test.ts`.
- **Round 77, other drawing.** A segment's number steps off a value line or difference level that runs through it. A Gantt bar's label keeps clear of the milestone at its end. Tests: `test/total-stands-clear-of-a-value-line.test.ts`, `test/gantt.test.ts`.
- **Round 77, security.** A config at the size caps (callouts over thousands of categories, or thousands of points on one spot) could freeze the pane for 8 to 17 seconds; the work is now bounded. Test: `test/charts-at-the-caps-build-in-seconds.test.ts`.
- **Round 77, the pane and the Excel page.** A pasted column of long dates (Monday, January 5, 2026) stays one column. After an Update or Explode the view returns to the slide it was on also where PowerPoint names a selected slide without its suffix. A Same scale refused before it wrote anything says that nothing was changed. The Excel page's note lists labels as the chart shows them. Tests: `test/datasheet-paste-csv.test.ts`, `test/view-comes-back-when-the-host-keeps-the-old-selection.test.ts`.
- **Round 76, drawing.** The growth arrow of a waterfall is no longer put down among the bars with its caption on one of them. A column total crossed by the dotted level of a difference arrow stands just over it. Tests: `test/growth-arrow-lowers-past-labels.test.ts`, `test/total-stands-clear-of-a-value-line.test.ts`.
- **Round 76, the pane and the Excel page.** A failed Update that left shapes on the slide no longer says that nothing was changed. The Excel page's note about a missing header shows each value in its own cell's format (a percent could be 100 times off). Test: `test/excel-header-times-and-note-corner.test.ts`.
- **Round 75, licences.** The published site carries the licence notices of the libraries it bundles (`third-party-notices.txt`), written by the build, which fails when a bundled package has no licence text. Test: `test/third-party-notices.test.ts`.
- **Round 75, drawing.** On a line or combo chart with little room above, the growth arrow stays over the points instead of dropping among them with its caption on the line. Test: `test/growth-arrow-over-a-line-stays-off-it.test.ts`.
- **Round 75, the datasheet.** A version number such as 2022.3.20 is a label, not a date (round 74 read it as one, and a line chart lost labels); year-first dotted dates may carry a time of day. The Excel page takes times of day as headers. Tests: `test/year-first-dots-only-in-excels-forms.test.ts`, `test/excel-header-times-and-note-corner.test.ts`.
- **Round 75, the pane.** Notes say Cmd+Z on a Mac in PowerPoint for the web too. The note after Explode ends when another chart is picked. The three buttons of the slow-insert offer wrap instead of being cut off at large text. A Stop before anything was written says so in one sentence. Test: `test/mac-web-shortcuts-and-stale-pane-notes.test.ts`.
- **Round 74, drawing.** A growth arrow is lowered into a column only where the room above ends, so it no longer runs through the line of a line chart (a fault of round 73's fix, caught before it was merged). A difference arrow for a series that is gone keeps its room beside the series names. The skill's deck reads a hex colour without its `#` as the preview does. Tests: `test/growth-arrow-over-a-line-stays-off-it.test.ts`, `test/bare-hex-same-in-every-sink.test.ts`.
- **Round 74, the datasheet.** The note about pasted text cells ends when the cells change, counts only what the paste brought, and counts `e` and `=` as text except on a waterfall. A date written 2026.01.15 is read as one; "Mon 1" is not. The Excel page says when the header row is hidden and when a column of numbers was used as names. Tests: `test/paste-text-cells-note-scope.test.ts`, `test/year-first-dotted-dates-and-weekday-numbers.test.ts`, `test/excel-names-column-and-hidden-header-say-so.test.ts`.
- **Round 74, the pane.** A stopped, stalled or cut-short Same scale says everything the finished one says: shapes left behind, a chart the pane lost track of, settings not kept. A stopped Insert batch says what was skipped and what a chart lost. Notes name the button that was pressed, follow the Auto-update box, and on a Mac say Cmd+Z. A style the deck refused is reported as that, and the old one stays. Tests: `test/stopped-runs-say-what-they-left-and-controls-by-name.test.ts`, `test/deck-style-save-says-why-and-small-wording.test.ts`.
- **Round 73, drawing.** A growth arrow over a peak no longer runs through the peak's number: it is lifted as far as the room allows and stands just inside the column's top where it cannot pass over the number. A total moved over a value line never lands on another line, an arrow or a callout. A difference arrow that starts at a value line has its room beside the series names again. Tests: `test/growth-arrow-lowers-past-labels.test.ts`, `test/total-stands-clear-of-a-value-line.test.ts`, `test/difference-lead-only-where-it-is-used.test.ts`.
- **Round 73, the datasheet.** A table of whole numbers with points between the thousands (1.234.567) is read as such; those cells were left empty and 987.654 was read a thousand times too small. A paste says how many of its value cells held text. Tests: `test/european-two-dot-groups.test.ts`, `test/paste-says-text-cells.test.ts`.
- **Round 73, the pane.** Export style says when it replaced text of your own in the JSON box. A stopped or stalled Same scale says how many charts were rescaled, which lost their settings and which were left out. With Auto-update off, a loaded chart says to press Update chart. The Excel page's note about a missing header row cuts long cells. Tests: `test/same-scale-every-ending-says-the-same-clauses.test.ts`, `test/excel-selection-without-header-says-so.test.ts`.
- **Round 73, scripts.** A lone `-` is refused as an unknown argument instead of taken as a file name.
- **Round 72, drawing.** The growth arrow stands over every column between its ends; on a waterfall it ran through them. Its caption never lies on its own arrow, and is no longer shrunk to 5.5 pt on a Mekko that also has a difference. A total that a mean or value line runs through stands just over the line, where there is room. A Mekko without a title has a row for the difference caption. The room round 71 took for the arrow on a line chart is taken only where the arrow is drawn, and on a small chart only the arrow's own width. Tests: `test/growth-arrow-clears-the-columns-between.test.ts`, `test/growth-caption-never-on-its-own-arrow.test.ts`, `test/total-stands-clear-of-a-value-line.test.ts`, `test/difference-caption-alone-never-on-a-number.test.ts`, `test/difference-lead-only-where-it-is-used.test.ts`.
- **Round 72, the datasheet.** Part codes and units, "RS-232", "RM-101", "10 ft", stay text (shipped with round 71). Undo of a change of chart type gives back the series colours a Transpose had put aside, and the plain axis a Datamark tick had replaced. Tests: `test/currency-words-read-only-what-they-are.test.ts`, `test/chart-swap-undo-keeps-transpose-carry.test.ts`, `test/chart-swap-undo-gives-back-every-pane-field.test.ts`.
- **Round 72, the pane.** A pasted chart whose `numberFormat`, `labels` or another group of settings is a text or a list has that group left out, not spread into one entry per character. Insert batch says when a chart was cut to what a chart holds. After a Stop, Same scale says how many charts were rescaled. Explode says so when PowerPoint would not say what the slide holds. Tests: `test/config-parts-that-must-be-objects.test.ts`, `test/slide-adds-that-the-count-missed-and-stopped-same-scale.test.ts`, `test/explode-reads-the-slide-after-a-throw.test.ts`.
- **Round 72, the skill.** Both scripts refuse an unknown flag or an extra argument with the usage, and `--help` works anywhere. Test: `test/skill-scripts-agenda-cap-and-output-word.test.ts`.
- **Round 71, drawing.** On a line or area chart the difference arrow no longer runs through a series' name: the names stand right of the arrow and its caption. Where no arrow is drawn (100% stacked, Mekko) the caption stands over its own column, not over the next one's total. Test: `test/difference-arrow-clears-the-series-names.test.ts`.
- **Round 71, the datasheet.** Amounts with a currency written as a word, "99,00 zł", "1 234,50 Kč", "12,50 lei" and those of some twenty more countries, are numbers; they became blanks without a word, or split into two columns. A percent sign in front, as Turkish writes it, is read. A formula that gives no number says so also when it is pasted as a one-cell table. Tests: `test/currency-one-list-for-splitter-and-reader.test.ts`, `test/number-percent-sign-before-the-digits.test.ts`, `test/datasheet-paste-one-cell-html-table.test.ts`.
- **Round 71, the pane.** Explode stopped before it began says that nothing was changed; it said "Exploded to native shapes". Shapes PowerPoint takes but then does not list are said as possibly missing, not as lying loose on the slide. A chart whose picture was refused is no longer also said to have gone in as a picture. Same scale no longer says "needs at least two charts" when PowerPoint did not say how many slides there are. A stopped batch says how many charts went in. Tests: `test/explode-unconfirmed-is-not-gone.test.ts`, `test/shapes-the-slide-never-kept-are-missing-not-loose.test.ts`, `test/update-of-a-refused-picture-says-so.test.ts`, `test/same-scale-slide-count-unanswered-is-not-an-empty-deck.test.ts`, `test/stopped-batch-says-how-many-went-in.test.ts`.
- **Round 71, the skill.** The skill package carries the licence of the engine it ships. Test: `test/skill-package-dependencies.test.ts`.
- **Round 70, drawing.** A difference arrow's caption no longer stands on the next column or candle: "+31%" was half on it. It takes the first clear place beside, above or below its arrow, and one that was clear stays. A band's name keeps clear of a chart's lines, and a second band no longer paints over the first one's name. On a line chart the number of a point at the top of the chart has room above its mark, where it was printed on it. The middle of a heatmap's legend uses the chart's number format. Tests: `test/difference-caption-stands-clear.test.ts`, `test/band-name-keeps-clear-of-data-lines.test.ts`, `test/band-stripes-draw-before-band-names.test.ts`, `test/top-point-label-clears-its-mark.test.ts`, `test/heatmap.test.ts`.
- **Round 70, the pane.** When PowerPoint refuses the picture of a chart that is updated or rescaled, the note says that shapes were drawn; it said "Done." When the browser blocks the clipboard, "Copy chart link" opens the tab with the box that holds the link, and selects it. A second press on "Save as template" keeps the name typed so far, and no longer saves twice. Buttons that need PowerPoint say so when the pane is open in a browser. Tests: `test/update-of-a-refused-picture-says-so.test.ts`, `test/copy-link-refused-shows-the-box.test.ts`, `test/template-name-row-open.test.ts`, `test/buttons-outside-powerpoint-say-why.test.ts`.
- **Round 70, the datasheet.** The note about a formula that gives no number goes when the sheet is edited or undone, and says that arguments are separated by commas and decimals by a point. A single table cell copied from a program that puts only HTML on the clipboard is pasted; nothing happened. `=1.E3` is no longer rewritten as a cell when a row or column comes or goes. Tests: `test/formula-note-ends-with-the-formula.test.ts`, `test/datasheet-paste-one-cell-html-table.test.ts`, `test/formula-exponent-after-a-point-is-not-a-cell.test.ts`.
- **Round 69, drawing.** A band's name that is longer than its band is whole: "Promotion window" over one column stood on a plate that ended after "Promotion wi", and the last letter of "Price increase" went behind the next column. A band drawn in a colour with transparency hides the data behind its name, the years of a bump chart keep clear of its first line, and a treemap or a sunburst, which have no axis, draw no band. A process flow holds at most 12 steps and says how many it left out. Tests: `test/band-name-wider-than-its-band.test.ts`, `test/bump-period-labels-clear-the-first-row.test.ts`, `test/process-flow-step-cap.test.ts`.
- **Round 69, the datasheet.** `AVERAGE` works, as `AVG` does. A typed or pasted formula that gives no number says so; it left a gap in the chart without a word. A paste that was cut to fit and held European numbers says both; the second note hid the first. `5.` is a number, Shift+Enter goes up, and a table inside an e-mail's layout table is the one that is pasted. Tests: `test/formula-average-and-no-number-note.test.ts`, `test/datasheet-paste-notes-do-not-hide-each-other.test.ts`, `test/formula-number-with-a-trailing-point.test.ts`, `test/datasheet-navigation-keys-with-modifiers.test.ts`, `test/clipboard-html-only-paste.test.ts`.
- **Round 69, the pane.** When PowerPoint refuses a picture and shapes are drawn instead, the note says that; it said "Inserted as a picture". Some 1,000 lines that no action could reach any more, about a chart deleted before its new one was drawn, are gone. Tests: `test/picture-refused-by-the-host-is-not-said-to-have-landed.test.ts`, `test/old-shape-sentences-carry-no-redrawn-lead.test.ts`.
- **Round 68, drawing.** A band's name is no longer hidden under the data: "Target zone" behind a first tall column read "Tar". It takes the first clear place in its band, the gap over a low column included, and where data fills the band all the way it stands in front of the data on a small plate in the band's colour. On a line chart the growth caption looks for a clear place along its arrow before it stands on a number. Sideways combo charts no longer draw two numbers through each other. Tests: `test/band-name-is-not-hidden-by-data.test.ts`, `test/growth-caption-looks-along-its-arrow.test.ts`, `test/sideways-combo-numbers-of-close-lines.test.ts`.
- **Round 68, the pane.** A shared chart link with a full stop, a bracket or a line break stuck to its end opens its chart, and one that was cut short says so instead of showing the sample chart without a word. A note no longer promises that Undo restores a chart that it also says is still on the slide. A chart put on a slide of its own instead of as a picture says so when the pane has changed since Insert was pressed. Notes about several charts no longer read as one chart. Cells of a table inside a pasted cell are kept apart. Tests: `test/pane-state.test.ts`, `test/lost-settings-note-does-not-promise-undo-beside-an-old-chart.test.ts`, `test/pane-host-actions.test.ts`, `test/shapes-left-over-several-charts-does-not-say-this-chart.test.ts`, `test/clipboard-html-only-paste.test.ts`.
- **Round 67, drawing.** On a combo chart a line's number that moves under its point also clears the columns' own labels, so it is no longer left out for standing on one, and numbers that stack over a category stand in the order of their lines. A band's name gives way to the totals and the arrows, in its own band. A Mekko's name that is cut keeps its share. Tests: `test/combo-point-labels-of-close-lines.test.ts`, `test/band-name-gives-way.test.ts`, `test/one-long-stage-name-keeps-the-size.test.ts`.
- **Round 67, the pane.** Undoing "− Column" or "⇄ Transpose" also brings back the moved label of a scatter point whose X is blank for now. The note after Same scale no longer blames PowerPoint for a chart that was deleted meanwhile. An area chart, or a line chart with one of the two, says that a "Band low" or "Band high" row is not drawn. "− Row" and "− Column" say why nothing was removed. Paragraphs in a pasted table cell are kept apart. Tests: `test/parked-nudges-follow-and-forget.test.ts`, `test/fix-m3-same-scale-per-item.test.ts`, `test/carried-row-is-said-and-has-no-swatch.test.ts`, `test/datasheet-remove-at-the-end-and-without-a-cursor.test.ts`, `test/clipboard-html-only-paste.test.ts`.
- **Round 67, security.** "Copy chart link" holds the chart only; it carried the pane's own address, in which Office puts the host, its version and the language. The two reads of a slide's tags that had no size budget have one, so a deck made to fill the memory is given up on instead. Tests: `test/pane-state.test.ts`, `test/slide-writing-tag-reads-are-budgeted.test.ts`.
- **Round 67, the skill and the scripts.** On Windows the render scripts refuse an output name with ":" or another character Windows does not allow; they reported success and left an empty file. The remaining maintenance scripts refuse a mistyped argument and answer `--help` before they do anything. Tests: `test/skill-scripts-shared-block.test.ts`, `test/scripts-refuse-bad-arguments-plainly.test.ts`, `test/salvage-crashed.test.ts`.
- **Round 66, drawing.** On a line chart with lines close together each number stands on its own line's side, in the order of the lines; the lower line's number could stand above the upper line and read as its value. On a combo chart the column totals clear the line, its marks and its numbers, upright and sideways, and the numbers of close lines keep apart. All-zero data has an axis of "0" and "1". One long name is cut on a funnel, a sideways Mekko and a semi gauge, where it shrank every other name, and a sunburst's inner name is cut where it was left out. Tests: `test/line-labels-close-series.test.ts`, `test/combo-totals-clear-the-line.test.ts`, `test/combo-point-labels-of-close-lines.test.ts`, `test/one-long-stage-name-keeps-the-size.test.ts`, `test/ring-names-are-cut-before-they-are-shrunk-or-dropped.test.ts`, `test/auto-decimals-of-zero-data.test.ts`.
- **Round 66, the datasheet.** A division by zero inside a formula is an error, as in Excel; `=B2/(C2/D2)` with D2 = 0 gave 0. A formula with a space before the "=" moves with its cells when a column comes or goes. "− Row" and "− Column" keep working after the last row or column went, and say so when no cell is chosen. The moved label of a scatter point whose X is blank for now is kept when columns come and go, and is never handed to another chart. Tests: `test/formula-division-by-zero-is-an-error.test.ts`, `test/formula-with-a-leading-space-moves-with-its-cells.test.ts`, `test/datasheet-remove-at-the-end-and-without-a-cursor.test.ts`, `test/parked-nudges-follow-and-forget.test.ts`, `test/edit-cell-skips-the-point-scan-when-nothing-follows-points.test.ts`.
- **Round 66, the pane.** When a chart is no longer where the pane left it, the note also says what to do after an undo in PowerPoint: select the chart and press Edit it. The shapes of another chart, or of an agenda, are no longer taken for the pieces of the one that is gone. Tests: `test/pieces-left-skips-another-charts-shapes-and-agenda-shapes.test.ts`, `test/update-of-an-ungrouped-chart-says-its-shapes-are-still-there.test.ts`.
- **Round 66, security.** The skill scripts and `render-batch.mjs` print text out of a workbook or a config with every control character and direction mark written out, so a made-up name cannot send commands to a terminal. Test: `test/skill-scripts-notes-print-no-control-characters.test.ts`.
- **Round 66, the scripts.** Nine more maintenance scripts refuse a mistyped argument and answer `--help` before they write, poll or start anything. Test: `test/scripts-refuse-bad-arguments-plainly.test.ts`.
- **Round 65, drawing.** A target mark no longer runs through the total or the point label it stands over. One very long name no longer shrinks a radar, a semi gauge, a sunburst or a waffle to a dot: the name is cut or made smaller instead. A tile map reads UK as GB and EL as GR, and the pane and the scripts name the categories that match no tile, which were left out without a word. Data that is all zero prints "0" and not "0.00", and a heatmap with blank cells explains the grey ones. Tests: `test/target-tick-clears-the-labels-it-stands-over.test.ts`, `test/one-long-name-does-not-shrink-the-plot.test.ts`, `test/tilemap-names-what-it-leaves-out.test.ts`, `test/tilemap-hint-names-what-it-leaves-out.test.ts`, `test/auto-decimals-of-zero-data.test.ts`, `test/heatmap-keys-its-grey-cells.test.ts`.
- **Round 65, the datasheet and the pane.** A moved label of a scatter or bubble chart follows its point when a typed, cleared or pasted cell makes or unmakes a point, and through undo and redo. On a sideways chart every control the chart ignores is greyed out, with the reason in a line below. "Edit it" opens the Chart tab from any tab. A shared link to a chart without a type opens as the JSON box opens it, a link that holds no chart says so, and "Chart loaded from a shared link." can be read. A slide chart of a type this version lacks is refused in words and left alone. The "⋯" menu scrolls in a low pane. Tests: `test/pane-undo-scatter-nudges.test.ts`, `test/sideways-chart-greys-every-ignored-control-with-a-visible-reason.test.ts`, `test/edit-it-opens-the-chart-tab.test.ts`, `test/a-shared-link-and-import-style-know-a-config-with-no-kind.test.ts`, `test/a-chart-of-a-kind-this-version-lacks-is-not-rewritten.test.ts`, `test/actions-menu-stays-inside-a-narrow-pane.test.ts`.
- **Round 65, the scripts.** Twelve maintenance scripts read their command line in one shared way. Test: `test/scripts-refuse-bad-arguments-plainly.test.ts`.
- **Round 64, drawing.** A label lifted off its error bar steps beside it when another label stands above; on a line chart with several lines it landed on another line's label. A target mark on the first or last point of a line stays on the chart. Tests: `test/whisker-label-lifts-only-onto-a-free-spot.test.ts`, `test/target-tick-stays-on-the-canvas.test.ts`.
- **Round 64, the datasheet.** Adding or removing a column of a scatter or bubble chart keeps each moved label on its own point. Transposing twice keeps a bridge's opening total, and colours of single points and Gantt day fractions follow their cells when the sheet has a "100%=" row or an empty row between stacks. Undoing a paste over the first category keeps what was set after it. A label that begins with "=" is text and is never rewritten. Tests: `test/pane-undo-scatter-nudges.test.ts`, `test/pane-transpose-keeps-opening-total.test.ts`, `test/pane-transpose-per-point-follows-sheet-rows.test.ts`, `test/pane-undo-of-a-paste-over-the-first-category.test.ts`, `test/pane-labels-are-never-shifted.test.ts`.
- **Round 64, the pane.** When a chart was ungrouped in PowerPoint, Update says that loose chart shapes are still on the slide and to delete them first; the old advice drew a second chart beside them. A note that shapes were left on the slide is no longer taken away by the next automatic update. A chart whose title is not text no longer breaks a note. Axis break and Log scale are greyed out, with the reason, on a sideways chart, which ignores both. A configuration without a chart type is opened as the stacked chart it is drawn as. Tests: `test/update-of-an-ungrouped-chart-says-its-shapes-are-still-there.test.ts`, `test/axis-break-and-log-scale-off-on-a-sideways-chart.test.ts`, `test/chart-kind-lookups-own-keys-and-unknown-kind-refused.test.ts`.
- **Round 64, the skill and the scripts.** Both skill scripts refuse an agenda whose chapters are missing, empty or not a list, and an agenda title that is no text is left out with a note. The maintenance scripts answer a wrong argument with how to use them. Tests: `test/skill-scripts-agenda-chapters-and-title-refused-plainly.test.ts`, `test/scripts-refuse-bad-arguments-plainly.test.ts`.
- **Round 63, drawing.** On a line chart with several series only the label of the line that carries the error bars goes above them, and another line's label steps beside; the two were printed on each other. The totals of stacks side by side stay clear of error bars, their caps included. Where every stack is negative, error bars, arrows and callouts stand on the deepest one. Tests: `test/whisker-stands-on-its-own-stack-and-label.test.ts`, `test/whisker-labels-cost.test.ts`.
- **Round 63, the pane.** A bridge whose first column is a total with a value keeps that total when it is opened, edited and updated; it turned into an increase. "Insert as picture" refuses a chart with nothing to draw, as shapes do, where it put a blank picture on the slide or in place of a good chart. A moved label stays with its series when a row is renamed to or from "Error" or "Target". A note that nothing was updated goes when the next automatic update lands. Same scale and Insert batch give the right reason when they refuse, and the "⋯" menu fits a pane 160 pixels wide. Tests: `test/pane-waterfall-opening-total-carried.test.ts`, `test/pane-waterfall-opening-total-and-paste.test.ts`, `test/picture-of-nothing-is-refused.test.ts`, `test/nudge-follows-a-rename-of-a-role-row.test.ts`, `test/same-scale-selection-with-one-value-axis-chart.test.ts`, `test/actions-menu-stays-inside-a-narrow-pane.test.ts`.
- **Round 63, security.** A title or a chart type out of a deck is cut to 80 characters where a note repeats it, and at most five charts are named. A made-up deck could put megabytes in the pane's note and freeze it. Test: `test/deck-text-is-clipped-in-notes.test.ts`.
- **Round 63, the skill.** Both scripts refuse an agenda highlight that is no chapter, and say when a title or a name is no text. `render-svg.mjs` refuses a chart with nothing to draw, as `render-pptx.mjs` does. Tests: `test/skill-scripts-no-marks-and-unreadable-text.test.ts`, `test/skill-scripts-agenda-cap-and-output-word.test.ts`.
- **Round 62, writing to the slide.** On a deck without a blank layout, a slide that somebody else adds while the pane adds its own keeps its title and text; they could be deleted. A chart goes on the blank slide the pane added and never on a slide that arrived beside it. Insert and Insert batch put nothing on the slide for a chart that would show only its title and axes, and say so; a scatter chart says that it needs rows named X and Y. Tests: `test/slide-add-keeps-a-persons-slide.test.ts`, `test/insert-empty-chart-says-nothing-drawn.test.ts`.
- **Round 62, drawing.** Where stacks stand side by side, growth and difference arrows, the mean line, error bars and callouts follow the tallest stack; they floated far above it. Error bars leave no empty band under the axis and strike no number through. Labels of close dots keep apart, small multiples print one number of decimals, a growth arrow on a 100% chart has room for its text, and "1.-7. feb" is a label and no date. A value typed in a waterfall's first total is the opening level; it was dropped. Tests: `test/clustered-stacked-decorations-speak-of-the-tallest-stack.test.ts`, `test/error-row-widens-the-axis-by-what-the-whiskers-reach.test.ts`, `test/dot-labels-of-close-values-keep-apart.test.ts`, `test/cagr-arrow-headroom-and-waterfall-opening-total.test.ts`.
- **Round 62, the pane.** A row called "Error" or "Target" that is drawn as error bars or target marks is named under the preview, and drawn as a series when it is the only one. Ctrl+Y after an undone chart type brings back the title and options set since. A moved label stays with its series when a row above it goes. Tests: `test/carried-row-is-said-and-has-no-swatch.test.ts`, `test/redo-of-a-chart-swap-keeps-later-edits.test.ts`, `test/nudge-counts-series-as-the-engine-does.test.ts`.
- **Round 62, the skill.** The scripts say how many values they could not read ("35%", "1,234"), and refuse a chart where none could be read, and agenda chapters that are not text. "bar chart", "pareto" and other common names are understood in the hint. Tests: `test/skill-scripts-unreadable-values.test.ts`, `test/skill-scripts-chapters-and-kind-hints.test.ts`.
- **Round 61, drawing.** On a clustered chart a callout points at the bar it names, or at the tallest one, and an error bar stands on the bar it measures; both stood at the middle of the cluster. A callout keeps off the start and the head of a growth or difference arrow. With overlapping bars, a value label is centred on the part of its bar that shows. A week over a month's end ("Dec 31-Jan 6") is a label. The first date on a Gantt chart keeps clear of the column heads. Horizontal range labels keep apart. Tests: `test/callout-points-at-its-clustered-bar.test.ts`, `test/error-bar-stands-on-its-clustered-bar.test.ts`, `test/callout-clears-arrow-ends.test.ts`, `test/clustered-overlap-label-on-visible-strip.test.ts`, `test/gantt-first-tick-label-clears-the-column-heads.test.ts`, `test/range-labels-of-close-dots-keep-apart.test.ts`.
- **Round 61, writing to the slide.** An agenda insert counts the shapes on its slides and says which slides are incomplete, where it said "Done." Test: `test/agenda-insert-checks-its-shapes-landed.test.ts`.
- **Round 61, the panes.** On the Excel page the last Generate wins when two overlap, and whole columns read a full 256 series and 4,096 categories wherever the table starts. "Use deck style" says when PowerPoint is too old to read one. Ctrl+Z while a colour picker is open no longer loses a step. Stop, saving a template and a style pasted as a chart each say what happens. Tests: `test/excel-generate-overlapping-presses.test.ts`, `test/excel-whole-columns-named-table-at-the-limit.test.ts`, `test/history-colour-pick-after-undo.test.ts`, `test/status-stop-says-stopping-in-the-note.test.ts`.
- **Round 61, the skill and the build.** The scripts refuse a chart kind they do not know ("bar", "donut") and name the nearest one, where they drew a column chart. The pages are built for Safari 15 and Chrome 100, which lost the narrow-pane layout. Tests: `test/skill-scripts-unknown-kind-refused.test.ts`, `test/build-target-keeps-max-width.test.ts`.
- **Round 60, writing to the slide.** A group PowerPoint made late is taken as the chart only when it holds the chart's shapes and nothing else, and a group found on the slide is never taken apart; a caption grouped with a loose chart by hand is safe. A PowerPoint that does not answer costs one wait and not one per chart. Tests: `test/late-group-adopts-only-the-chart-itself.test.ts`, `test/late-group-looks-stop-at-a-silent-host.test.ts`.
- **Round 60, drawing.** A callout's line stops above the column's total and no longer strikes it through, and two callouts keep apart. "Jan 1-7" and the like are labels and no dates. "1 200 000" is never shortened to "1 …". On a horizontal range chart the totals stand after the value labels. Tests: `test/callout-tail-stops-above-the-label-on-its-anchor.test.ts`, `test/callouts-clear-each-others-boxes.test.ts`, `test/date-day-ranges-are-labels.test.ts`, `test/ellipsis-never-cuts-a-space-grouped-number.test.ts`, `test/sideways-total-clears-dot-labels.test.ts`.
- **Round 60, the panes.** The Excel page scrolls in a short pane, where its note was out of reach. Windows high contrast shows the active tab, the chosen chart type and the progress. A very long note scrolls in its own box, with Stop in sight. Tests: `test/excel-page-scrolls-in-a-short-pane.test.ts`, `test/status-note-scrolls-and-forced-colors.test.ts`, `test/live-region-dynamic-messages.test.ts`.
- **Round 60, the skill.** The scripts say when an agenda is cut at 16 chapters, and refuse an output word that is a flag or the input file. Test: `test/skill-scripts-agenda-cap-and-output-word.test.ts`.
- **Round 59, writing to the slide.** A chart that PowerPoint grouped only after the pane had stopped waiting can be found and edited; it used to vanish from the pane's view. After a rolled-back write the next Update finds the chart again. When PowerPoint adds a slide and then does not say which, the note says an empty slide may be left. Tests: `test/late-group-after-a-grouping-timeout.test.ts`, `test/update-bare-answer-names-the-anchors-nonce.test.ts`, `test/add-slide-for-chart-says-a-slide-may-be-left.test.ts`.
- **Round 59, drawing.** A callout moves to the nearest place that covers no number or name; on a Marimekko it used to cover the totals. Dates with a month in words ("Jan 2026") are read by our own code, so a Mac draws the same time axis. Tests: `test/callout-box-clears-every-label.test.ts`, `test/date-words-are-read-without-the-engine.test.ts`.
- **Round 59, entering data.** Numbers such as "1 23 456" are no dates, a pasted table's merged cells end with their section, SUM outside the sheet is 0 as in Excel, and Undo after "Insert as new" still knows the first chart. Tests: `test/space-separated-date-year.test.ts`, `test/clipboard-html-only-paste.test.ts`, `test/formula-blanks.test.ts`, `test/undo-keeps-the-chart-insert-as-new-copied.test.ts`.
- **Round 59, the project's own checks.** The weekly reports go only into the workflow's own issue, and the manifest validator is a fixed version. Test: `test/workflows.test.ts`.
- **Round 58, writing to the slide.** An ungrouped chart whose settings PowerPoint first lost and then took no longer doubles at the next Update. Stopping an agenda insert says the slides it had added were removed, and a Stop no longer warns of a shape that never landed. Tests: `test/update-bare-ungrouped-keeps-parts-list.test.ts`, `test/agenda-stop-says-what-it-took-back.test.ts`, `test/stop-in-proof-wait-counts-no-phantom-group.test.ts`.
- **Round 58, the drawing and the skill.** A curved trend with too few different x values draws the straight fit instead of nothing. A shortened name keeps whole numbers and flags. Alt text keeps a space at every kind of line break, and a treemap's counts only the tiles drawn. The skill refuses a preview or a picture that is too big, naming the chart, and the weekly checks on GitHub run other people's code without write access. Tests: `test/render-batch-size-bound.test.ts`, `test/render-pptx-one-chart-too-big.test.ts`, `test/workflows.test.ts`.
- **Round 58, the datasheet and the pane.** The Difference arrow's series box follows the sheet's series count; undo and redo keep naming a chart that Update, Same scale or Explode redrew; "+ Row" and "+ Column" stop at 256 series and 4,096 categories; a CSV of digits only splits into columns; a date written as three numbers with spaces reads as a date; an HTML table paste keeps its rowspans; whole Excel columns at the limits read no more than the block; a style import says when its font is not used (charts keep Segoe UI). Tests: `test/undo-follows-a-redrawn-chart.test.ts`, `test/datasheet-add-stops-at-the-chart-limits.test.ts`, `test/datasheet-paste-csv.test.ts`, `test/clipboard-html-only-paste.test.ts`.
- **An update deletes the old chart only when the new one is on the slide.** PowerPoint can answer that the new chart was grouped and its settings saved, and keep neither. The old chart was then gone and the new one could not be edited. The pane now reads the slide first, and keeps the old chart when the new one is not whole. An insert whose group did not stay says so. Test: `test/new-chart-is-proven-before-the-old-goes.test.ts`.
- **Pasting a table that has only web formatting is bounded while it is read,** so a page with huge column spans cannot freeze the pane. Test: `test/clipboard-html-only-paste.test.ts`.
- **Excel: whole columns read like the same cells selected as a block.** With an empty first column, A:D took the first column of numbers for series names without a word. A table far below hidden rows is no longer called hidden, and "Read only the first N rows" is said only when data was left out. Tests: `test/excel-whole-columns-read-like-the-rectangle.test.ts`, `test/excel-hidden-rows-then-table-says-stopped-early.test.ts`, `test/excel-clip-sentence-only-when-data-was-left-out.test.ts`.
- **Alt text lists what is drawn, in words.** A zero slice, a Gantt lane header and the "|" between levels are no longer read aloud, and a slide with a single shape has alt text too. Tests: `test/describe-chart-says-only-what-is-drawn.test.ts`, `test/one-shape-slide-carries-alt-text.test.ts`.
- **A label too long for its place loses letters of its name, not its number,** in a waffle's legend and a cascade's remainder. A small sunburst keeps its inner labels on their ring. Tests: `test/name-value-labels-cut-the-name-not-the-value.test.ts`, `test/sunburst-inner-labels-stay-on-their-ring.test.ts`.
- **The skill refuses a chart with a title and nothing else.** An all-zero pie with a title was reported as made. Test: `test/draws-no-marks.test.ts`.
- **The pane by keyboard and screen reader.** "Skip the grid" jumps past the grid, and the chart-type tiles are named by their captions. Tests: `test/datasheet-skip-link.test.ts`, `test/gallery-tile-is-named-by-its-caption.test.ts`.
- **Notes say what happened.** Stop says what became of a slide it had added, Same scale no longer counts a failed chart twice, and the late-answer sentence is added only to the note an action ended on. Series, category and slice boxes stay inside the data, and a damaged saved template can be deleted.
- **Same scale counts a chart PowerPoint would not answer for.** When one chart's update failed and another landed, the note still said "Same scale applied to 2 charts". It now says "Same scale reached 1 of 2 charts" and that the deck is not on one scale. Test: `test/same-scale-a-thrown-chart-is-not-counted-as-reached.test.ts`.
- **A late answer from PowerPoint no longer replaces what an action ended on.** "Host answered late ... eventually SUCCEEDED" stood over an insert that had left nothing. The action's own note stays, and an error note gets one sentence: check the slide before trying again. Test: `test/late-sync-answer-keeps-the-actions-outcome.test.ts`.
- **Stopping "Insert batch" takes back the empty slide it had added,** as a single insert does. Test: `test/batch-insert-stop-takes-back-its-empty-slide.test.ts`.
- **The pane's boxes show what is in use.** A width or height too small to use, and an emptied from/to category, go back to the value the chart has when the box is left. Tests: `test/pane-size-boxes-put-back-size-on-change.test.ts`, `test/pane-emptied-category-box-is-the-first.test.ts`.
- **Notes count in the singular too, and advise what helps.** "1 row", "1 chart" and "1 loose shape" have their own sentences in the pane and on the Excel page. When a deck-wide Same scale cannot see every chart, the note says to select the charts or ungroup them where trying again would not help. Deleting a template another pane already removed says so and offers no Undo.
- **Security review, 2026-12-24: no way in from a deck, a workbook or pasted text was found.** Hardened: release jobs build without write access, no outsider text reaches a shell or a bot comment unescaped, and the site's build uses no shared cache. `SECURITY.md` is new, and the privacy page says why the Excel page's manifest asks for read/write.

- **A chart's alt text lists what the chart draws.** A pie, doughnut, waffle, funnel, treemap, sunburst or cascade draws its first series only (a pie also draws a `Radius` row, or the second series with `variableRadius`, as the radius); a tile map without glyph bars, a butterfly past its two flanks and a calendar heatmap likewise. The text named every row. A series or category with no name is counted now ("2 data series, 1 named: B" where it said "1 data series: B" over two bars), and a waterfall's blank spacer columns stay out of the count. Test: `test/describe-chart-draws-what-is-drawn.test.ts`.
- **An untitled Pareto's last label keeps its size.** The cumulative line ends at 100%, the top of the plot, 8pt under the edge of a chart with no title, so the 100% label shrank to 6.2pt (the others are 10pt) and stood above the canvas, at every size. An untitled Pareto now has the headroom of a chart with totals (11pt more over the plot); a titled one is unchanged. Test: `test/pareto-top-label-keeps-its-size.test.ts`.
- **A waffle's legend joins the name and the percent with one space.** It used two, which an SVG preview shows as one and PowerPoint as two. Test: `test/waffle.test.ts`.
- **The skill says so when a chart draws nothing, and its decks are named SSF Charts.** `render-pptx.mjs` wrote a blank, untagged slide and exited 0 for an all-zero untitled pie or an empty funnel; it now makes an error slide ("Chart 2 failed: nothing was drawn") and exits 1, and a failing chart counts toward the deck's size bound. `render-svg.mjs` exited 0 and wrote nothing for `[]` and gave no hint for a `{"charts": [...]}` wrapper; it answers as `render-pptx.mjs` does. A deck's document properties said "PptxGenJS Presentation" and named PptxGenJS as author and company; they say SSF Charts. Test: `test/skill-scripts-input-guards.test.ts`.
- **The demo gallery's captions are readable, and its second heading is a heading of level 2.** The caption colour was under 4.5:1 on white.
- **Edit selected chart and Explode refuse a selection of several charts.** They took the first chart PowerPoint answered for, which could be another than the one meant. Now nothing is changed and the note says "2 charts are selected — select one chart and try again. Nothing was changed."; the "Edit it" banner is not shown either. One chart beside a shape PowerPoint did not answer for is "did not answer, try again". Test: `test/several-charts-selected-is-refused.test.ts`.
- **The Excel page says when cells are shown in thousands or millions.** A cell with a format such as `#,##0,` still arrives as its full number, and the note now says how many there are ("3 data cells are shown in thousands in Excel; the chart uses their full numbers."). Test: `test/excel-cells-shown-in-thousands-note.test.ts`.
- **A legacy chart whose anchor alone was dragged away now takes its old shapes with it on Update, when its own binding says it is the original.** An ungrouped chart of an older build (no draw nonce, no owner tags) whose anchor was dragged by itself was read as a Ctrl+D copy: it was redrawn at the anchor and the old shapes stayed. The add-in now keeps a shape binding (PowerPointApi 1.8) as an extra proof beside the nonce and owner tags, never instead of them: its id says the slide and the chart (`powerchart-a.<slide>.n<nonce>` for a chart this build draws, `powerchart-a.<slide>.s<shape id>` for an older chart, bound at its first in-place Update), and a binding counts only when it names the anchor's own shape. A copy, a twin on a copied slide, a stranger on a reused id, a refused, throwing or silent host prove nothing, and the chart is judged as before. A redraw deletes the replaced anchor's binding; a bounded sweep removes dead bindings of ours, never one that is not ours. No new text. Tests: `test/anchor-binding-proves-a-dragged-anchor-the-original.test.ts`, `test/anchor-binding-housekeeping.test.ts`; measurements in `docs/evidence/bindings-2026-12-23.md`.
- **An update that stopped halfway is read back, never called "unchanged".** On PowerPoint for the web (2026-12-23, `docs/evidence/live-2026-12-23.md`) 34 of a chart's 40 shapes were written in place, one sync never answered, the redraw stalled as well, and the note said the chart was unchanged while its bars stood at two scales. After an in-place write has started, the chart is read back in a fresh context (box, text, fill, rotation, font) and compared with the old and the new chart: all new finishes the update, all old is proven untouched, a mix is carried on or written back and read again. When that cannot be proven the note says: "The chart on the slide may no longer match its data: PowerPoint stopped part-way through updating it, so some of its shapes are old and some new. Don't use it as it is. Press Update again (or Undo)." (also: "... would not say how far it got ...", the Stopped forms, and Same scale's "1 chart may no longer match its data: B1 ..." / "{n} charts may no longer match their data: ..."); Same scale never lists such a chart as unchanged. The next Update or Same scale repairs a half written chart in place instead of redrawing it as a resize. The shapes of a stalled draw that landed after its deadline are now removed (they were never proven the draw's). A chart left half written is now healed whenever no single factor fits its shapes' sizes (the first rule missed a chart with a CAGR arrow, live), so a hand-stretched single bar is rewritten in place with the rest instead of redrawn. A delete that the host lists late is no longer called ignored: the sweep of a failed draw, the delete of the old chart and the delete of an added slide re-read the slide on the draw's schedule and delete once more before saying shapes could not be removed, and a Stop leaves them "may remain". Tests: `test/half-written-in-place-update-is-read-back.test.ts`, `test/same-scale-half-written-chart-is-named.test.ts`, `test/draw-that-timed-out-but-landed-is-swept.test.ts`, `test/delete-that-lists-late-is-not-ignored.test.ts`.
- **Explode works right after an Update, and its failure note decides from a fresh read.** Right after an Update the pane is editing the chart but nothing is selected, and Explode said "Select an inserted chart first"; it now takes the chart the pane is editing (read by id and draw nonce, and only when nothing at all is selected), and keeps the old message when the pane holds none. When Explode threw after its redraw started it said "PowerPoint stopped answering ... The slide now holds 1 shapes" over a chart that was whole on the slide; it now reads the deck first: a whole rebuilt chart is a success, "PowerPoint stopped answering" is said only when it did, and a partly landed chart is counted ("only 1 of the rebuilt chart's 40 shapes is on the slide").
- **No note says "chart(s)" or "shape(s)" any more.** Same scale, the failed-redraw notes, the deck-scan gap and the unanswered-selection error say "1 chart was ..." and "2 charts were ..." as two sentences each, and the catalogue holds no "(s)" key (a test fails on one). Same scale also names a chart it could not redraw once: "PowerPoint would not redraw 1 chart - B1. It was not rescaled and is unchanged.", not the same name in two sentences.
- **The manual, `WHAT-WE-KNOW.md` and `BACKLOG.md` describe the redraw as it works now, with the live traces behind it.** A redraw draws first and deletes last, a failed one leaves the chart as it was, the slide is rebuilt only after a fresh read, and a slide of its own is waited for; the trace lines the claims rest on are in `docs/evidence/live-2026-12-23.md` (the slide and document names are taken out). Round 53's backlog paragraph is complete and Explode's open item is closed.
- **"Put it on a slide of its own" waits for the slide it added, and cleans up after a failed draw.** On PowerPoint for the web (2026-12-23, `docs/evidence/live-2026-12-23.md`) the deck's listing did not hold the added slide yet, so the chart was drawn on the slide the user was looking at; the draw then timed out and the added slide stayed in the deck, empty, with nothing said. The pane now asks the deck again every half second for up to six seconds before it gives up on the slide; a chart that still goes on the selected slide is said to have ("The slide added for the chart did not show up in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it."); and a draw that fails on the added slide takes it back out when it is proved ours (by id, in the deck) and empty (a fresh count of exactly 0), saying "The slide that was added for the chart was empty and has been removed.", or "An empty slide was added for the chart and is still in the deck — delete it." when the delete did not take, or that it holds some of the chart's shapes, or that PowerPoint would not say. Tests: `test/own-slide-is-waited-for-and-taken-back.test.ts`.
- **A failed redraw no longer replaces a slide whose old chart is still whole.** On PowerPoint for the web (2026-12-23, `docs/evidence/live-2026-12-23.md`) the new chart's shapes never landed, the repair stalled, the old chart was still on the slide, and the pane still rebuilt the slide, which took the speaker notes, transition and animation with it and put the chart at the middle of the slide. The pane now reads which chart is on the slide (shape id and draw nonce) before it considers a rebuild: while the old chart is whole it stays, nothing is replaced, and the note says "Nothing was changed: the chart on the slide is as it was. Try again." (with what the failed draw may have left, as before). A rebuild happens only when the whole deck was read and holds neither the old chart nor a whole new one, and the chart it builds keeps its left and top; a chart drawn as a picture is never rebuilt as shapes. A redraw that did land whole before something later threw now counts as done. Tests: `test/update-keeps-the-old-chart-when-it-is-untouched.test.ts`.
- **Any change that fits the chart's shapes is written in place, however many shapes it touches.** The 80% limit is gone. Measured on PowerPoint for the web (2026-12-23): 34 of 40 shapes in place took 37 to 40 s and finished 4 of 4; the redraw of the same edit took 87 to 133 s and failed or swapped the slide 2 of 4 times.
- **A redraw draws the new chart FIRST and deletes the old one after (Update, Explode, Same scale, Auto-update).** On PowerPoint for the web (2026-12-23) a delete followed by a draw lost charts: a first batch answered and never landed, a 40-shape sync that never answered after the delete, a cold listing in the deleting context, a closing sync refused. Now the new chart is drawn beside the old one, proven whole by count in a fresh context (several reads, seconds apart, before "missing"), grouped and tagged, and only then is the old one deleted by id in a context of its own and checked gone. A failure before that leaves the OLD CHART UNTOUCHED and the note says "Nothing was changed"; a failure at the delete leaves both and says which to delete. A first draw the host shows late (after a repair redrew it) is found by its ids and removed, or said ("a second copy").
- **Same scale redraws one chart at a time**, each in its own context; a chart that fails stays as it was and is named ("N chart(s) were not rescaled and are unchanged: ..."), the rest go on.
- **A pie's inside labels are at least 8pt, or they go outside.** They shared one size that shrank to 5pt, a slide-sized pie of five regions with name, value and percent drew "Hovedstaden 1,840,000 32%" at 5pt with empty frame around it. Now a label that cannot be 8pt (or the chart's own size, if smaller) inside its slice hangs outside with a leader line where there is room, and where more than half of the labels do not fit they all go; the rest are drawn as large as they fit. A label with no room outside goes back inside under 8pt, down to 5pt, with the old last resorts (name cut, number kept; the smallest share left out first). Owner decision of 2026-12-23: some existing pies look different on their next update. A pie whose inside labels were 8pt or more is unchanged; doughnuts, gauges and variable-radius pies are unchanged; no pie shows fewer names or a smaller smallest label. Test: `test/pie-inside-label-size.test.ts`, and `test/pie-label-geometry-sweep.test.ts` asks the size rule of the sweep.
- **A held Enter or Space no longer presses anything twice.** Auto-repeat of a key held on Insert answered the slow-insert question, added slides and pressed Stop; on the more-actions button it pressed its first item; on "Save as template" it saved. One capture-phase guard (`held-key.ts`, in the pane and the Excel page) cancels a REPEATED Enter or Space on a button, link, summary, menu item, tab, option, checkbox, radio or select and on a one-line box outside the datasheet. Typing, arrows, Backspace, Tab, a repeated Enter in the datasheet (it moves down) and in a text area keep repeating. The keyup of a press that began on another control (focus moved mid-press) is swallowed too, so a key held through a focus change presses nothing.
- **The more-actions menu closes when Tab leaves it,** without taking the focus back.
- **A wide datasheet scrolls sideways in a box of its own.** From six columns (the label column counts) each column keeps about 80 px, with the first column and header row sticky and the focused cell scrolled into view. Measured on 1,000 rows x 30 columns: keystroke to paint about 385 ms before, 65 ms after.
- **A long template name, a long series name and long text in a select no longer widen the pane** past their card.
- **A decimal comma typed into a data cell is read like the same cell pasted:** `12,5`, `0,75`, `1.234,5` become the number with the paste's own note; `1,234`, formulas and labels are untouched. The chart reads the number at every key and the box is rewritten when the cell is left; one undo step with the typing.
- **Accessible names:** tabs name their panels (`aria-controls`, `role="tabpanel"`, `aria-labelledby`); the decimals select, axis scale and break boxes, axis title, palette select and arrow/value-line checkboxes have names of their own ("Labels: decimals", "Axis scale minimum", "Axis break from value"); code chips in hint text are 7.62:1 (light) and 8.34:1 (dark) instead of 3.92:1.
- **The narrow pane:** tab labels are never cut (the row wraps), the more-actions button stays inside the pane and nothing scrolls sideways down to 175 CSS px (a 350 px pane at 200% zoom).
- **A timeout before anything was deleted now ends with what helps too.** An Update, Explode, Same Scale or Edit that gave up on PowerPoint before it
  deleted the old chart printed only "did not respond while ..."; the note now ends with "refresh the page, then check the slide", once, as one that
  timed out after the delete always did. The comment on `HOST_STALLED_HELP` named a test file that did not exist and is corrected.
- **A Stop pressed while a call waits for the view to settle no longer sends that call.** The wait that follows a view move used to end at once
  on Stop and send the waiting call straight into the window it protects, and that call may be a draw the Stop was meant to prevent. It now
  ends with the ordinary "Stopped." and the call is not sent. The calls that unwind a Stop (deleting the scratch slide, putting the view back,
  sweeping a failed draw) finish the wait and then go, and the selection banner's read is neither failed nor left stale by a Stop.
- **A wall clock stepped back no longer stretches the wait after a view move.** The pause before the next PowerPoint call (about a second) was
  measured with `Date.now`, so a clock set back by 5 s made the call wait 5 s. It now runs on `performance.now` and is capped at the settle.
- **Singular grammar in the notes about old shapes left on the slide.** With one shape left the notes said "1 of its shapes are still on the slide"
  and "at least 1 shape(s)". Every variant (Update, Stop, a stall, a deck-wide run, a redraw that went through) now says "1 of its shapes is still on
  the slide — delete it by hand" and "at least 1 shape of the old chart is still ...", and the plural stays for two or more.
- **A selection whose size Excel reports as NaN no longer spins.** `sizeOf` accepted any number; the window scan ends after looking at `size`
  rows, never true of NaN, so the pane kept asking. A size that is not a whole number of rows and columns is refused with "Excel reported a
  size for {range} that is not a number of rows and columns ..., select the cells again."
- **A blank slide the add-in could not remove is now said.** To redraw off-screen on a one-slide deck the add-in adds a temporary blank slide
  and deletes it afterwards; when the delete could not be confirmed it only wrote a console line, so a blank slide stayed in the deck unsaid (observed once in two stalled Explodes on PowerPoint for the web, 2026-12-22). Every action's note (Update, Explode, Same Scale, auto-update, any other, on success
  and on failure) now ends with "A blank slide the add-in used while drawing could not be removed. It is the last slide; delete it by hand."
  The position is said only when the deck's own listing showed the slide last. A leftover is not deleted on the next action: its id is not
  reliable on that host, so it is left and said.
- **A stall after the delete no longer reads as "removed".** On the real PowerPoint for the web (2026-12-22, twice in two tries) the delete of an
  Explode answered, the listing behind it was whole and did not name the picture, and the draw then got no answer for 45 s; PowerPoint crashed, the
  pane said "The chart was removed and not redrawn. Undo restores it", and the saved file still had the picture. A host that stops answering can
  lose changes it had already acknowledged, so after a timeout the redraw reads the slide again and decides from that read (named ids still there,
  whole and none named: removed, not answering or not whole: not confirmed). The note no longer promises Undo, no longer says "up to N shapes
  remain" when the fresh whole listing shows none, and ends with what helps: refresh the page, then check the slide. Same for Update, Explode,
  Same Scale, a Stop that follows one, and Insert's failed draw.
- **Insert says the picture rectangle PowerPoint refused and would not delete.** Update and Explode already said it; Insert (and Insert batch,
  and an Insert that got no id) printed a green "Done." over a stray rectangle. Both layers now read the whole `UpdateLeft` record instead of
  a hand-picked list, so the next field added there cannot be dropped again.
- **Notes no longer say a write was refused when PowerPoint simply never answered.** A chart whose settings write timed out (and may have
  landed) was reported as "no longer editable", and a parts list whose write timed out was reported as one PowerPoint "would not save".
  Both now say PowerPoint did not confirm it (click the chart and press Edit it; the next Update may leave the old shapes). A write PowerPoint
  really refused still says so. Insert also stops saying "would not save its settings" when its check of the slide saw nothing.
- **An Update whose delete could not be verified says one thing.** It used to give a count of the old chart's shapes left and, next to it, that
  they could not be counted. It now says PowerPoint did not confirm the old chart was removed, so it may still be on the slide.
- **A redraw that fails after a delete nobody could verify no longer says the old chart was removed.** When the listing read behind the
  delete was short or never answered, the note said "The chart was removed and not redrawn. Undo restores it" (and Same Scale counted the
  chart as "now empty"). It now says PowerPoint did not confirm the old chart was removed, so it may still be on the slide, and that Undo
  restores it if it was. A delete the host took, and one it ignored, say what they always said.
- **Explode no longer reports a clean success over a picture whose delete could not be verified.** Its note was built from a hand-picked
  list of five of the fields an update answers with and left out "PowerPoint did not confirm the old chart was removed". Every layer now
  takes the whole answer from one shared type, so a field added later cannot be dropped by one of them.
- **An Insert PowerPoint would not name no longer says "can't be reopened" over a chart that carries its settings.** When the slide's
  shape listing taken before the draw was short, an old shape it had hidden was taken for the new chart, and having no settings it
  made the pane say the chart could not be reopened. The pane now says it could not confirm, unless both listings are whole.
- **An Update whose check of the old chart's removal never got an answer no longer looks clean.** When PowerPoint refused the listing read behind
  the delete, the old chart could stay under the new one and nothing was said. The note now says PowerPoint did not confirm the old chart was removed.
- **An Update no longer calls the old chart removed on the word of a listing that cannot be the whole slide.** If PowerPoint answered the
  check behind the delete with an empty or short list while the slide held other shapes, an ignored delete left the old chart under
  the new one in silence; the note now says the removal was not confirmed. The same goes for the sweep that clears a failed redraw's
  leftovers: shapes it could not check are said to "may remain", not counted as removed.
- **A picture PowerPoint refused can no longer leave a stray shape without a word.** When the picture was refused after its rectangle had
  been created, the clean-up delete was never checked: the rectangle could sit beside the chart and the note said nothing. The note now
  says how many shapes of it stayed, or that one may still be there when PowerPoint could not show the slide's contents.
- **An Insert that could not name its chart no longer says it cannot be reopened unless PowerPoint showed the whole slide.** When the count of the
  slide's shapes was not answered, the check of what the new shapes carry could not tell a chart without its config from one it could
  not see; it now says it could not confirm, as it does for a short list.
- **A check that cannot show the old chart is gone still reports the shapes it can see.** When PowerPoint's list of the slide was not the whole
  slide, a shape of the old chart that the list still named was dropped from the count. It is counted now, and the note says "at least N
  could not be removed, and PowerPoint did not confirm the rest were", with Undo offered only for what may have been removed.
- A slide that is missing from a short list of the deck's slides is no longer reported as deleted.
- Two parsers of the generated deck's XML take time in proportion to the input on malformed files (100 KB of unterminated tags took 5 s).
- **Update, Explode and Same Scale no longer put a chart's settings on a group they find only by its name.** When PowerPoint
  would not give back a chart's identity after a redraw, the settings could land on a neighbouring chart that overlapped
  it. Now such a chart is reported as one the add-in could not identify (click it and press Edit it), and nothing is
  written onto any other chart. A chart whose settings could not be saved at all still says it is no longer editable.
  The repair tool (demo deck, harness and self-test only) still tags the one chart on a slide, but no longer touches a shape that already holds a chart's
  settings, or one that is not a chart (a table or a filled rectangle that happens to be named PowerChart); it reports
  such a chart as one it could not identify. A chart with no data to draw, which is a lone unfilled text box, is tagged
  as it was before.
- The **repair pass** of the demo deck, the harness and the self-test (never the pane's normal actions) no longer acts on a slide it did not plan
  for. It chose each slide by its position, so a slide inserted, moved or deleted while it ran could have its shapes grouped and
  tagged as a chart, its banner-named shape deleted, or another chart's settings written onto it. Each step now checks the slide
  is still the planned one and otherwise writes nothing and counts the step as refused.
- The **100%= row** of a datasheet must be spelled "100%=": a row named just
  "100%" is a series like any other, in the pane and from Excel.
- An **unnamed series with no values** is written with `""` in its name cell, so
  it no longer reads back as a stack separator. A blank row still separates.
- A **semicircle gauge** reserves a band above its arc for its labels, so a label
  is no longer drawn on the arc or on the label beside it.
- A **share that would round to 0%** prints one decimal ("0.3%") instead of "0%": pie,
  doughnut, gauge and breakout slices, Mekko widths, funnel conversions, and any label set to
  show a percent. A waffle does so only under a cell's worth, 1%.
- A **scale typed into its box** while Same Scale runs is kept, as the sizes are.

### Fixed

- **Insert agenda slides works in a deck of two slide masters.** On PowerPoint for the web (2026-12-23) the agenda failed with the host's words ("InvalidParam passed to Add(options): layoutId must belong to the slide master used for the new slide") in a deck whose last slide sat on a master with no Blank layout: the add-in took the first master's Blank and sent it with its own master, and the host refuses a layout of any master but the last slide's however it is sent (measured, `docs/WHAT-WE-KNOW.md`). A Blank layout now comes only from the last slide's master; when it has none the slide is added with nothing and inherits, and the empty placeholders that brings are removed. When the host refuses the options for any reason the add is tried once more with nothing, counted against what the refused batch left (nothing is added twice); when that fails too the note says "PowerPoint refused to add a slide to this deck, with a layout and without one. Check the deck for slides that were added, then try again." and no host text. The same goes for a chart's own slide, the demo deck and the scratch slides. Test: `test/slide-add-on-a-deck-of-two-masters.test.ts`.
- **An element is never shrunk, and says when it landed on top of something.** A place that fits only scaled down was taken for an element too and its position used at full size, so it hung off the slide or covered something; and a table that found no room landed on a chart with "Done." over it. `placeChart` takes `fullSize`: an element goes beside or below only at full size, then to the nearest free spot of its size on the slide (a scan of the edges of the shapes, within the margins), then the cascade; charts are placed as before. On the cascade the note says "No free room on the slide, so the table was placed over what is there. Drag it where you want it." (not when the slide could not be read). Test: `test/element-placement-never-shrinks-and-says-when-over.test.ts`.
- **The failed-insert note has a full stop between its sentences and says what is left on the slide.** "... while drawing shapes 1-10 of 23 (45s) PowerPoint stopped answering" had no stop (charts too), and an insert whose sweep found nothing of the failed draw said nothing of it; it now says "No shape from the failed draw remains on the slide." when the listing read after the failure is whole. Test: `test/failed-insert-note-is-two-sentences-and-says-what-is-left.test.ts`.
- **The Excel page's transpose checkbox stays beside its text.** In a pane about 350 px wide the box stood on a line of its own above "Series run across the top row (transpose)": `.field input` asks every control for 8rem and no less, so the box took 8rem and pushed the text down. A `.field` that holds a checkbox is now `.field-check` (no wrapping, the box its own size, the text wraps beside it); the pane's own checkboxes are in no `.field` and do not change. Test: `test/excel-transpose-checkbox-stays-beside-its-text.test.ts`.
- **The Excel page counts the data cells it read as empty because they hold text.** A cell that holds "n/a" or "tbd" is a gap in the chart, as documented, and nothing said so. The note under the JSON now says "1 data cell holds text that is no number and was read as empty." or "{n} data cells hold text that is no number and were read as empty." Blank cells, labels, percents, dates, a waterfall's total marks and a text cell that starts with `=` are not counted. Test: `test/excel-text-cells-gap-note.test.ts`.
- **A draw starts small and grows, so it survives a crowded slide.** On PowerPoint for the web (2026-12-23, `docs/evidence/live-2026-12-23.md`) ten shapes took 15 to 30 s on a slide of 60 to 120 shapes and the first batch of ten sometimes never answered in 45 s (a table of 23 shapes, chart B1, a redraw), so the draw failed before any rule could shrink the batch. The first sync now carries three shapes and the size follows the time per shape the last sync measured, towards ten (six for an in-place write) on a quick host and down to two on a slow one; a slide measured earlier in the run starts from that. A 40-shape chart on a quick slide costs one more sync (5 instead of 4). This replaces the rule below.
- **A slow slide gets smaller batches.** When a batch of a draw takes more than 12 s the next one carries half as many shapes (never fewer than 2, and not raised again within that draw), so a crowded slide does not run into PowerPoint's 45 s limit. On the web host a batch of ten took 27 s on a slide of 42 shapes and the next passed the limit.
- **An Update of a picture chart no longer says "the old chart's other shapes could not be counted".** A picture is one shape. When PowerPoint refused the by-id resolve and the slide was re-read, the anchor's fill was never read, so the count was "unknown" over a chart with nothing to count. The recovered anchors' fill is now read in a sync of its own (a refusal costs that answer only), and a picture fill ends the count. Same wording at the end of Same scale.
- **A failed action's note shows the message, not the host's statements.** A note used to end in "| code=5010 | debugInfo={...}" with PowerPoint's source statements (which can carry the chart's own text). The note now has the message and the sentences the pane added; code, location and statements stay in the trace of the same failure ("action failed"). A long unbroken word in a note wraps inside the pane instead of widening it.
- **"N of its shapes could not be removed" is said only of shapes the add-in saw.** A stray the host would not resolve by id (a delete nobody answered, then a rollback that left the slide empty) is now "may remain", as the note already says for an unanswered delete.
- **A run whose work landed is no longer failed by a refused closing sync.** On PowerPoint for the web (2026-12-23) the sync Office.js makes at the end of every run was rejected with "InvalidParam passed to GetItem(id)" after the chart was already drawn: an Explode ended "Failed" over a finished chart, an Update of a picture chart took it for a stall and replaced the whole slide (notes and animations lost, the chart back as shapes at the centre), and a Same scale ended in an error over charts it had redrawn. The callback's result is now kept when that one refusal comes after it; any other error, and a callback that failed before it had a result, are thrown as before.
- **An old chart the host brought back after a timed-out redraw is taken out again.** On PowerPoint for the web (2026-12-23) a redraw's delete answered, its draw timed out, and the host undid the delete: the old chart was on the slide beside the picture the pane then drew, and the note said "redrawn from scratch". The pane now looks for the old chart (by shape id and draw marker) after the picture, removes it and checks it is gone, and says the old chart may still be under the new one when it cannot.
- **An Explode that fails after drawing says what is on the slide, and the view comes back.** On PowerPoint for the web (2026-12-23) an Explode drew all 40 shapes, a read after it was refused, and the note said "Failed: InvalidParam passed to GetItem(id) | code=5010 | debugInfo=..." while the user stayed on slide 1 with slides 1 and 2 selected. The note now says how many shapes the slide holds and what to do, with no host text, and the view is put back also when the host kept the old slide selected beside the one it moved to.
- **A chart PowerPoint for the web would not list straight after drawing it is grouped a moment later.** On the web a redraw's slide listed as empty in the context that had deleted the old chart, so the new chart was left as about 40 loose shapes (2026-12-23); a listing taken afterwards named all of them. The chart is now grouped in a fresh context once its tags are on, as an ordinary grouped chart (Insert, Update, Same scale and Explode). A shape counts as the chart's only if its draw marker says so. If that fails too, the chart stays loose and the note says so, as before.
- **An Update or Explode no longer sends 40 shapes in one sync.** On PowerPoint for the web (2026-12-23) a redraw sent all 40 shapes of the default chart at once after the delete and got no answer in 45 s, 5 of 5 Updates and every Explode; the same 40 in batches of ten landed every time. Every slide, the one the view moved away from, the demo deck and the agenda included, now takes `SHAPES_PER_SYNC` (10); `OFFSCREEN_BATCH` and `SHAPES_PER_SYNC_OFFSCREEN` are gone. A deck of agenda slides costs more syncs for the drawing (the add itself still costs what it did). `docs/WHAT-WE-KNOW.md` has the measurements and what the view-settle pause is, and is not, known to do.
- **The pane no longer stops on Safari 16.3 and older.** Seven regular expressions used a lookbehind, which those browsers cannot parse, so a Mac on an older macOS got no pane at all. All are rewritten without one (six in `src/`, one in `skill/scripts/pptx-paint.mjs`, which the bundle takes in) and checked against the old patterns over millions of generated strings; a test fails on any lookbehind in either place. Nothing else in the bundle needs a browser newer than Safari 15.4.
- **Downloads give their object URL back later, not in the click.** The SVG and PNG downloads revoked the file's URL right after `a.click()`, which Firefox and Safari may take as a cancelled download; the JSON export had waited 60 s. One helper (`revokeDownloadUrlLater`) now does it for all three.
- **The ⋯ menu closes on Tab even when focus leaves the pane.** The menu is the last tab stop, so Tab from an item took focus out of the page and the focus-out that closed the menu named no target; the menu stayed open. A Tab (or Shift+Tab) inside it now closes it. The key is not cancelled and focus is not sent back to the button.
- **The Enter that confirms an IME conversion no longer saves the template name.** A Japanese, Chinese or Korean conversion ends with an Enter that arrives as keyCode 229 (or `isComposing`); the name box took it for "Save" and closed. One helper, `isImeKey`, now decides this for the template box, the held-key guard, the more-actions menu's Escape, Ctrl+Z and the datasheet's own check.
- **Elements cards stay inside themselves at a narrow pane.** At 175 CSS px (350 px at 200% zoom) the Harvey ball card's "Fill" label and slider and the Checkbox and Table cards' Insert buttons crossed the card's border by 2 to 18 px. The name row now wraps and a control line may shrink; from 300 px up nothing moves.
- **A label-and-control row wraps at a narrow pane.** At 175 CSS px (350 px at 200% zoom) the Excel page's Chart type select was 79 px wide and cut "stacked", "clustered" and "waterfall" (the PowerPoint pane's Chart title box was 63 px). The row now wraps, so the control takes a line of its own at its full width; at normal widths nothing moves.
- **The Excel page's chart-type list reads in the pane's words.** It showed the internal ids (`stacked100`, `mekko`); it now shows the labels from `CHART_KINDS` ("100%", "Mekko"), the same ten kinds in the same order with the same values, so the generated config is unchanged. The page's script builds the list from `CHART_KINDS`.
- **Insert batch counts a chart that is both uneditable and loose once, and its advice no longer makes doubles.** A chart PowerPoint would neither group nor tag was said to be "not editable from the pane — insert them again", and its loose shapes were not said at all, so inserting again put a second set on new slides beside the first. The note now says which charts of the list it is about, how many loose shapes they are on the slides (the anchors too), and to delete those shapes before inserting them again or to select and group them by hand. Loose shapes beside unconfirmed settings or an unsaved list of shapes are said too. A run with nothing refused reads as before; the single Insert, Same scale, agenda, elements and the demo deck do not share this summary.

- **An Insert says everything it has to say, not the first thing that matched.** When PowerPoint would neither group a chart nor save its settings, the note said only that the pane cannot re-open it and to insert it again, so a user who did got a second set beside the first one's loose shapes. It now says the chart is N loose shapes, that the pane cannot re-open it, and to delete them and insert it again or select them and group them by hand. The same went for loose shapes beside "PowerPoint would not confirm its settings" (now "At least N shapes could not be grouped...") and beside "would not save the list of its shapes", and for a rasterizer's warning ("... will be missing"), which every one of those hid; each is said now, in one note. An Insert that got no id back says it too.

- **"N shapes could not be grouped" counts what the slide holds.** When PowerPoint would not group a chart and the settings tag was refused as well, the chart's anchor is one more loose shape, and Same scale, Update and Explode counted it out: 190 said, 192 there. The count now follows what is known of the anchor: settings saved, as before (the anchor is the chart); refused, one more per chart; not confirmed, "At least N". A deck-wide run counts each chart by its own anchor and says "At least" when any is unconfirmed.

- **Tests that could not fail now can.** A mutation run left alive the pie hang-out pass (the loop never running, the never-worse guard, the final filter, the 1.08 of the exploded edge, the exploded filter and the right-hand order comparison), the `#suffix` split and the unknown-slide path of the Insert's re-plan, the picture made again for a slide of its own, and the two gates (`answered`) that keep one Insert from asking its second question for a slide the user chose. The sweep's rule, no name over a wedge, is met just as well by dropping a name, so `test/pie-hang-out-pass.test.ts` also pins the names kept: per family at least as many as at 5a760133 where nothing overlapped, and pinned counts for twelve charts that did. No product change.

- **The skill refuses ONE chart that is too big, instead of running for ever.** The deck's line let the first chart through however big, so one chart of 4,096 categories x 256 series (a million shapes) never finished writing. Measured on the writer, one chart takes 29 s at 32,777 shapes, 90 s at 65,553, 160 s at 69,649 and does not finish at 98,329; the 4,096 x 40 area chart (327,641 shapes) that `docs/WHAT-WE-KNOW.md` named as a chart that can be drawn had not finished at 160 s, and that entry is corrected. A chart past 66,000 shapes now stops at once (before it is built where the engine's estimate says so, and at the line otherwise) with "chart N: this one chart is too big to draw as shapes ... Use fewer categories or fewer series, or add "render": "image" to draw it as one picture (that takes up to about a million shapes)"; the other charts of the file are drawn and the run exits 1. `render: "image"` is not held to the line (4,096 x 40 took 6 s). A chart of 4,096 x 40 among others used to be refused by the deck's line with no file written; it is now refused as itself and the rest are written.

- **An Insert says so when the pane was edited while its question was open.** The chart that goes onto the slide has the data, settings and size from when Insert was pressed; edits made under the open question were never in it (that is kept, since the alternative is a chart that is neither what was pressed nor what is on screen when it lands). The finishing note now ends with "The chart has the data from when you pressed Insert, not the edits made since." when the pane's chart differs by then, and the manual says it.

- **An Insert that waited on the slow-insert question now ends on "Done." however another action settled meanwhile.** While the question was open, another action that posted a note (a JSON Import saying "Imported") made the Insert believe it had already spoken for itself, so it never said it had finished and the strip stayed on "Working… done" with its bar still sliding. The guard counted the settled notes the whole pane had posted since it began; it now asks what the note showing is when the action ends, and posts "Done." when that is still a busy one and no other guarded action is still running (whichever of two overlapping actions ends last says it). A settled note another action or a listener left is kept.

- **An exploded pie no longer prints a neighbour's name over the pushed-out slice.** In about a tenth of exploded pies and doughnuts (2 to 36 slices) a small slice's outside label hung from the plain radius and landed on the slice standing out beside it, so the name read as that slice's. A pie where no label is over a wedge is drawn exactly as before. Where one is, that label hangs out to the exploded edge and the move and route passes settle the rest; a name that still cannot be put clear goes, the smallest share first.

- **"A slide of its own" gives the chart that slide's size and note.** The placement and note were worked out on the crowded slide before the slow-insert question and read after it, so a chart sent to a new blank slide could be drawn shrunk into the crowded slide's free corner and the note still said "Placed beside the last chart and scaled to fit". The plan is now made again for the empty slide (full size, at the origin, no neighbours), for both the question about many shapes and the question about a picture, and the note is the ordinary "Done.".

- **The skill's deck writer counts slides as well as shapes, so a deck of tiny or empty charts is refused instead of ending in a heap dump.** The 300,000-shape line counted only the shapes drawn, so 20,000 charts of three bars (220,000 shapes) and 60,000 charts with nothing to draw (no shapes at all) went through to the writer and ended in a raw V8 dump under a 1 GB heap. A slide was measured at about 32 KB of heap beside its shapes (a shape is about 2 KB), and each slide now counts as 16 shapes (`SLIDE_SHAPES`). Such a file stops with "this file asks for N charts, but one deck holds at most 300,000 shapes, and each slide counts as 16 more than the shapes on it ... Split the file" and writes nothing. 8,000 small charts still work (and 11,111 of three bars, the new line, finish under 1 GB); the line for charts of 40 x 12 moves from 561 to 545. `docs/WHAT-WE-KNOW.md` said memory follows the shapes, which was wrong, and is corrected.

- **The Excel companion explains a multi-range selection.** With several separate ranges selected the note read "Failed: The current selection is invalid for this operation.", which says nothing to act on. Where Excel's error code is `InvalidSelection` (what `getSelectedRange` answers for several areas) the note now says that Generate needs one block of cells and how to get one: hide the columns or rows between the ranges, or copy them side by side, then select that block. Excel's own message follows in brackets; every other failure keeps its text unchanged.

- **A variable-radius pie no longer prints a name over the slice beside it.** Each outside label hung from its own slice's edge, so the name of a small slice sat on a neighbour drawn at a larger radius (63 of 200 random pies of 3 to 7 slices). The labels now hang from the outer edge of the largest slice and a leader line runs back to each slice inside its own sector, so no label or leader touches another wedge; with a slice exploded the neighbours' labels hang 8% further out. Every pie and doughnut without a variable radius is unchanged to the byte (2 to 36 slices, exploded or not, checked against the previous version). The label sweep test now covers variable-radius pies, plain and exploded, and asks that no outside label sits on any wedge.

- **An answer to the slow-insert question goes where you are, not where you pressed.** The pane worked out the free corner on the slide you pressed Insert on, then asked; "Add here anyway" after moving to an empty slide 2 drew the chart on slide 2 squeezed into slide 1's free corner, with the note "Placed beside the last chart and scaled to fit" about a chart that is not there. After the answer the pane now reads which slide is showing and, if it is another one, places the chart, sizes it, builds the picture and words the note for that slide, and reads the selection there again. It does not ask a second time. If the slide you pressed on was deleted meanwhile, the slide you land on is the one used.

- **The Excel companion says when the selection has no header row.** Selecting only data rows (Nord 1 2 / Syd 3 4 / Øst 5 6), or only numbers, turned the first row into category labels and the first column into series names with no word about it. The note now names the row that was used as labels when every cell of it past the corner is a number a header would not hold; years such as 2023 and dates are headers and get no warning, and neither does any ordinary selection.
- **Delete template says what it did.** With none of your own templates selected, Delete did nothing and said nothing; it now says why (nothing is saved, none is picked, or the pick is a starter, which stays). After a real delete the note names the template that was removed.
- **An imported style can be removed.** There was no way back from **Import style** short of clearing the browser's site data. **Remove style**, shown beside it while a style of your own is stored, deletes the stored copy, redraws the preview and says what is in force now (the deck's own style, or the defaults). The deck's stored style is never touched, and a browser that will not delete says the stored copy comes back on reload.
- **Same scale no longer overwrites an Axis scale maximum you set.** A score chart pinned at 100 (data 60 and 70) beside a chart with data to 80 ended at 80. The shared maximum is now the largest of every chart's data and every maximum you set, as the minimum already kept one you set; a maximum Same scale wrote itself is remembered (`autoMax`, beside the stored scale like `autoMin`) and follows the data on the next run, one written by an older build cannot be told from yours and is kept. When a maximum you set decided the axis the note names the chart and says to clear its Axis scale max to let the axis follow the data.
- **A keyboard user is no longer dropped to the top of the pane when the control they were on goes away.** Saving a template (the name box closes), answering the slow-insert question, the selection banner's "Edit it", the Stop button of a run that ends and the Insert button that is dead for the run each left focus on a hidden or disabled control, and the next Tab started from the top of the page. Focus now goes to the control that opened the box (Save as template, Insert), else a neighbour that is visible and enabled, through one helper (`src/taskpane/focus.ts`), and only when focus was in what went away: a person who has moved to the datasheet keeps it there. The slow-insert question also takes focus when it opens because Insert was pressed in the pane (it sits before Insert in the page, so Tab went away from it); a question that opens while someone types in the datasheet does not.

- **A deck of 300 charts no longer runs the skill's `render-pptx.mjs` out of memory, and a deck too big for one run is refused with a message.** 300 charts of 40 categories x 12 series ended in a raw V8 heap dump at 1 GB. The deck was written, read back and written again as base64, which costs about four times the memory of bytes; it now stays bytes from the write to the file (80 charts need about 90 MB of heap instead of about 350 MB; 300 need under 300 MB) and the output is the same file. A file whose charts add up to more than 300,000 shapes (561 charts of that size) now stops with "this file asks for N charts, but one deck holds at most 300,000 shapes ... Split the file", and writes nothing. The 123-slide showcase and decks of 100 or 300 such charts are not refused. `render: "image"` was looked at: it takes 1 to 2 seconds a chart (the rasteriser loads the system fonts each time) and is left as it is, now said in `skill/SKILL.md`. The lib gains `injectGroupsAndTagsToBytes`. Test: `test/render-pptx-deck-memory-and-bound.test.ts`.
- **Pasting long text into the datasheet no longer freezes the pane.** 600 pasted data cells of 32,767 characters took 10 to 24 seconds. A data cell longer than 1,024 characters (the limit the Excel companion already applied) is now a gap in the chart, as a text that is no number always was, and the datasheet reader, the European-number check and the CSV check no longer read it. The clipboard reader also builds each cell from slices instead of a character at a time, which was most of the cost. The grid keeps what was pasted, whole; a formula still works up to its own limit of 1,000 characters, and labels keep their own limit. The same block now pastes in about a second. Test: `test/datasheet-data-cell-cap.test.ts`.
- **A series colour of tens of thousands of characters no longer freezes the pane.** The swatch reader's `rgb()` pattern split a run of blanks two ways at every position, so a colour written as "rgb(1" and 40,000 spaces (from a share link, an imported config or a deck tag) held the pane for 6.4 seconds. The pattern is now linear, nothing is run on a colour over 200 characters (`MAX_COLOUR_CHARS`, the length a style colour was always held to), the engine and the deck writer read such a colour as no colour, and the pane's config gate drops a series colour or a per-category colour over the cap. Every accepted spelling (`#abc`, names, `rgb(10, 20, 200)`, `rgb(10 20 200 / 50%)`, `rgba(...)`) reads as before. Test: `test/colour-display-linear-and-capped.test.ts`.
- **An Insert that is waiting for your answer no longer says it is working, or blames PowerPoint after a minute.** A second Insert onto a slide that
  already holds a chart stops to ask whether to use a slide of its own, and waits for a click on one of its buttons as long as it takes; nothing hangs.
  But the status strip read "Working…" over the question, and after 60 seconds changed to "PowerPoint has not answered for 60s ... click Refresh
  there", the silence watchdog counting your time as the host's. It now reads "Waiting for your choice below.", the silence stays at zero while the
  question is open, and starts again from your answer. A script that drives the pane must answer the question (`#slow-offer-here`, `-own` or
  `-picture`); the test that does is `second-insert-waits-for-the-user.test.ts`.
- **The bubble size key no longer lies over a bubble.** The two reference rings were pinned to the top right of the plot and never looked at the
  points, so a big bubble up there was drawn under them (and its label could go with it). The key now takes the first corner (top right, top left,
  bottom right, bottom left) with no bubble, trendline, trend text or group legend under it, and where every corner is taken the one with least
  under it. A bubble chart whose top right is free is unchanged. The sample bubble chart and two showcase slides moved the key.
- **A small pie slice is named while there is room to name it, and the largest share keeps its label.** Nord 45, Syd 30, Øst 20, Vest 3 and
  Udland 2 drew the 3% and 2% wedges with no name anywhere: each outside label was given the gap to its nearest neighbour, so two that collided both
  fell under the minimum size and BOTH went (and a 0.05% sliver took the 1% label beside it). Labels are now judged from the largest share down:
  one is dropped only when it collides with a label that is kept. Before that, a label with no room on its own height slides along its side of
  the chart, in its slice's order and at most two label heights from it, with its leader line running to it, and a dropped label comes back
  shrunk to what its neighbours leave it (never under the 5pt minimum). A pie whose labels already cleared each other is unchanged. The gauge, whose
  labels do not move, keeps the larger of a colliding pair. A 24-slice pie now names all 24 wedges, the crowded ones small, where it used to drop three.
- **A pie label's leader line crosses nothing.** A leader touches the rim of its own wedge and stays clear of every other wedge, every label
  and every other leader; an exploded neighbour's leader stops before the slice that stands over it. Where no clear leader can be drawn the label is
  moved less, down to not at all, before it is left out, the smallest share first.
- **A pie label drawn inside its wedge no longer runs out of it, and a cut label keeps its number.** The inside label was fitted to the chord
  across its wedge, which is the width of a line at right angles to the wedge, so a name on a wedge pointing at 3 o'clock ran from the middle of
  the pie to past its rim: "Omsætning fra erhvervskunder i Region Hovedstaden 44%" left its blue wedge and the white "44%" was lost on the white
  slide, and "Nord 45%" touched the edge on a narrow pie. The text is now measured as drawn, a box against the wedge's shape, and a label is helped
  in this order: moved within its wedge, the one size for the inside labels made smaller (never below the 5pt minimum), put outside in the ordinary
  outside style when the whole label fits there, and last its NAME is cut with an ellipsis while the number stays ("Omsætning fra erhvervsk… 44%");
  where not even that fits no label is drawn, rather than one with its number gone. An outside label that is too wide for its room is cut the same way
  (it used to lose its end, which is the number). A pie whose labels already lay inside their wedges is unchanged, as is every shipped sample and
  showcase pie; on very small frames labels that used to be drawn half out of their wedge now hang outside it or are left out.
- **Stop closes the slow-insert offer.** Pressing Stop while an Insert waited on "a slide of its own?" left the question open with live buttons, and
  an answer clicked afterwards inserted the chart that had been cancelled. Stop now takes the question down, nothing is inserted, and the note says
  "Stopped" (not "Failed").
- **Pie labels squeezed together read as one size.** The labels of a crowd, and the one beside each end of it, are drawn at one size, the largest
  at which they all fit, and never larger than the names inside the wedges of the same pie. A size that would cut a name the room holds in full is
  not taken. A pie whose labels already cleared each other is unchanged, as is every shipped sample and showcase pie.
- **The add-in pauses for up to a second after it moves the view or the selection, before it asks PowerPoint anything else.** In an
  automated browser on PowerPoint for the web, a request made straight after such a move got no answer in 6 of 7 tries, and none was lost
  after a pause of 750 ms or more (23 of 23). Actions that move the view away and back take up to about 2 seconds longer. This does NOT
  cure the stall of Explode in that same browser: the next test, with the pause in, still stalled. See `docs/WHAT-WE-KNOW.md`.
- **A failed Update that ends in the host's "InvalidParam passed to GetItem(id)" now says what happened first.** The pane showed only that raw text. It now shows "PowerPoint would not look up one of the chart's shapes, so the update did not finish. Try again." followed by the host's words, which stay for whoever reports it. The chart was left as it was.
- **Updating a picture chart whose anchor lost its settings no longer says "That chart is no longer on the slide — insert it again".** The shape is still there; only its settings are gone, so the add-in cannot find the chart by them. Update and Explode now say "The add-in can't find that chart by its settings any more. It may still be on the slide — check the slide before inserting it again." The "no longer on the slide" sentence is kept for a shape or slide the host reported gone. Nothing is drawn or deleted either way.
- **A selection the host did not answer for is no longer "not an SSF chart".** The selection reads kept only the shapes whose settings key the
  host answered "present" for, so a chart whose key read went unanswered fell out of the selection: Edit selected chart said "The selection
  is not an SSF chart", Explode said "Select an inserted chart first", the banner hid itself, and Same Scale on a selection rescaled the charts
  it did hear from as if there were no others. All of them now say "Could not read the selected chart's settings: PowerPoint did not answer for
  N selected shape(s). Try again." (Same Scale also changes nothing). A chart that did answer later in the selection is still found, and a
  selection the host answered for in full that holds no chart still says it is not one.
- **An Update of a copy of an old-build chart no longer deletes the original's shapes unsaid.** A chart from a build before owner tags has a
  parts list that names no anchor, so a Ctrl+D copy carries the original's list. Updating the original and then the copy deleted shapes the
  copy's list named (the original's) and left the copy's own, with an empty note (23 shapes for a clustered chart, 66 for a heatmap). The
  update now compares the listed parts' loaded boxes with the scene its own old settings rebuild (`list-fit.ts`): when at least three sizes
  match and every part sits off by the same shift, the whole list is treated as another chart's, nothing of it is deleted, and the note says
  some shapes may still be on the slide. No new sync, and a chart too big to rebuild is left as it was.
- **Edit it** is offered, not "no longer editable", when PowerPoint would not let
  the add-in look at the slide after an Update (the shape list threw): the new
  chart's settings had been saved, and a look that saw nothing is not a finding
  that they were not. A write PowerPoint really refused still says the chart is
  no longer editable.
- **Update** no longer says "That chart is no longer on the slide" when
  PowerPoint answers "no such slide" for a slide it still lists, which it does
  for a slide added in the same session. It says it could not confirm the chart
  and left it as it is. A slide that is really gone still says so.
- Updating a **Ctrl+D copy of an ungrouped chart** says that the old chart's other
  shapes could not be counted and some may still be on the slide, as a failed
  redraw and a good one. The copy's own shapes were on nobody's list and the
  note was silent. Nothing is deleted.
- **Update** no longer says nothing when PowerPoint ignored the delete of the old
  chart and then listed the slide as empty: the old chart stayed under the new
  one with no note. It now says some of the old chart's shapes may still be on the
  slide, so check it. An Update that really removed the old chart says nothing.
- The **CAGR arrow** counts its periods between the categories as authored, so
  a category sort or Pareto ranking no longer changes the rate it prints. Its
  caption is also as wide as its text, so a point label on a combo line is moved
  clear of it instead of being drawn across its last characters.

- A slide with a **date, footer or slide-number placeholder** no longer hides its
  charts from Same scale and the deck scan, and copying a chart on such a slide
  no longer lets an edit to the copy rewrite the original. Selecting everything
  on such a slide (Ctrl+A) no longer stops Edit selected chart and Same scale
  reading the charts in the selection.
- **Explode** stopped part-way now clears the shapes it had drawn and lets go of
  the chart, as the manual says it does. Its closing note no longer says
  Auto-update is applying an edit that nothing is going to push.
- Pressing **Explode** while the pane picked up the same chart no longer claims
  you made an edit, and Explode no longer replaces a chart you opened or started
  in the pane while it ran (and the edit you typed into it), an edit typed while
  it waited behind an update, or a switch of Insert as picture. A chart you
  picked up while Explode ran and then edited is said to be ahead of the slide,
  not up to date.
- **Same scale** and inserting several charts from JSON now say in red when
  PowerPoint would not save some charts' settings, instead of reporting success.
  A chart whose settings did land is not counted, so the note never tells you
  to undo a rescale that worked.
- A **width or height typed while an update or Same scale ran** is kept, instead
  of being replaced by the size the chart had on the slide.
- Same scale no longer **takes the keyboard focus** from the box you are typing
  in when it finishes, or rewrites a number half-typed into the Axis break box.
- The **selection banner** follows the chart you clicked last, also when you click
  a second chart while the pane is still reading the first.
- The **IBCS variance tier** in percent mode prints in the chart's locale and
  decimals ("+5 %" on a German chart, "-0.3%" with one decimal) instead of
  always as a whole English percent.
- Edit selected chart, Explode, Same scale and Use deck theme **give up after
  four seconds** on a host that never answers the selection read, instead of
  waiting ninety. Reading the slide size can no longer hang an insert on a host
  that never answers the slide export or the file read; an export that is only
  slow still gives the size, and a best-effort step that answers late no longer
  puts "Host answered late" in red over an insert that worked.
- **Save style to deck** no longer deletes a deck style the pane could not read
  (it saved "nothing" over it). It saves what a deck style can hold (palette,
  fonts, and the negative and neutral colours), draws the charts with that, and
  says what it left out; with none of them in force it says there is nothing to
  save.
- **Import style** no longer puts a style in force when the browser would not
  store it, and refuses a palette that is not a list of colours, a list of
  charts (use Insert batch) or anything else that is not one style object.
- A **stacked waterfall** column with positive and negative parts stacks them up
  and down from where the column starts, as a stacked column does, instead of
  painting the negative part over the positive one.
- A **palette** or a series' colours given as one string (`"palette": "Blues"`,
  `"colors": "#ff0000"`) no longer paints the series with its letters (black in
  the preview, grey on the slide) and no longer breaks + Column and − Column
  in the datasheet.
- **− Column** no longer moves a series' colour and combo type onto the series
  below when the deleted column held an unnamed series' only value.
- The datasheet reads a hexadecimal or binary literal (`0x1A`, `0b101`) or a
  percent sign alone as no number, instead of as 26, 5 or 0.
- An **axis break** given as strings in JSON (`"from": "50", "to": "100"`) is
  read as numbers, so Insert batch and the skill draw the break the preview
  shows instead of silently leaving it out.
- Opening the pane on a deck whose style answers late no longer **pushes the
  selected chart** with Auto-update when nobody edited it.
- **Edit selected chart** on a shape carrying an SSF tag the pane cannot open (an
  agenda from an old deck, for example) says which tag it is instead of failing
  with a raw error after saying "Chart loaded".
- The skill's image mode writes **alt text** PowerPoint can open: a category
  name with a vertical tab or line break no longer makes the file invalid.
- A **heatmap's** row totals are printed whole instead of cut to "1,767,2…", and
  its column totals shrink to fit their columns instead of printing through
  each other.
- A **treemap** group's header is fitted to its group instead of running across
  the labels beside it, and a tile's name and the number under it are fitted to
  the tile instead of printing into the next one.
- A **pie's** names beside a breakout bar, and its outside labels on a
  variable-radius or exploded pie, no longer print through each other: they
  shrink, and as a last resort the smaller share's label is left out. The same
  holds for labels inside small slices; a name beside a breakout bar is shrunk
  to its room instead of cut short, and a leader line no longer points at a
  label that did not fit.
- A **Gantt** bar that starts or ends part-way through a day no longer moves to
  the start of that day when the chart is opened in the pane and applied.
- A **butterfly's** value-axis numbers shrink, and where even that cannot fit
  them are left out with the gridlines kept, instead of printing through each
  other at six figures and up.
- A chart that draws nothing (an untitled pie of zeros) no longer leaves a broken
  tag in the deck, and a legend entry for a very long series name no longer
  makes PowerPoint repair the file.

### Faster

- **The default chart updates in place.** A stacked chart with its CAGR arrow was never updated in place: one changed number moves `cagr-line` and
  `cagr-head`, and neither kind was writable, so every edit deleted and redrew all 40 shapes (30 to 150 s on PowerPoint for the web). On the slide
  both are plain shapes that are only turned: a diagonal line is a thin rectangle with a rotation, an arrowhead a rotated triangle. They are now
  written (left, top, width, height, rotation, colour, weight) with the numbers a fresh draw would give, from ONE function that both the draw and the
  update call (`segmentShape`, `arrowheadFrame` in `geometry.ts`). The edit is still a redraw whenever the shape would be of another type: an
  axis-parallel line that turns diagonal or back, a dashed diagonal that flips direction, a dash added, removed or changed, an arrowhead that
  appears or vanishes, a host without PowerPointApi 1.10. A chart someone resized is still redrawn: a gridline or axis that is not turned now
  counts in the size check, so a chart with no bars (a line chart) notices it too. Not yet seen on a live host: see
  `docs/WHAT-WE-KNOW.md`, "A redraw sends ten shapes a sync". Test: `test/inplace-line-arrowhead-geometry.test.ts`.
- **Insert** skips dropping the selection when nothing is selected, saving most
  of a second, and a retitle or recolour saves one round trip to PowerPoint.
- Typing in a datasheet with a **running total in formulas** is fast again: a
  365-day cumulative row took about 200ms per keystroke and now takes about 3ms.
  A balance that adds interest to itself (`=B2+(B2*0.05)`) is as fast past
  column 250, where it fell back to reading the row again for every cell.
- **Pasting** a large block (2000 rows by 20 columns) no longer spends 80ms
  padding the sheet one cell at a time.
- Typing in a large datasheet no longer parses the whole sheet just to caption
  the colour swatches (about 19ms per keystroke on 20 series of 1000 values).
- A wide **combo chart** with totals builds up to 3.7 times faster.

### Smaller things

- A note says its own count: "1 chart went in", "Rewrote 1 cell", "1 loose shape", "Charts 1 and 2 went in", in place of "1 chart(s)" and "1 shapes"
  (two catalogue keys per sentence, picked by `pluralKey` / `tn`). The notes of Same scale and of a failed redraw still carry "(s)".
- The build line says "A newer version is available: reload" instead of "SITE HAS <id>"; the id is in its tooltip.
- Import style with `{}` says it is the default style, not that it has no style field.
- Escape clears the chart-type search. A clipboard with HTML and no text pastes its first table, or says nothing was pasted.
- Delete template offers "Undo delete" until your next action. "+ Column" scrolls to the new column and focuses its header.
- A sunburst with grouped categories greys out Decimals, Suffix and Thousands separator and says why; the values are kept.
- The click targets of the "Paste straight from Excel" disclosure, the series colour pickers, the Size boxes and the tick-box labels are 24 x 24 px at least.
- `,5` is read as 0.5, `–300` and `−300` as minus 300, and `DKK 1.234,50` like `kr. 1.234,50`, in a typed cell, a paste and an Excel selection.
- A pie leader line under 2 pt is left out, and a bubble chart of all-positive data has no negative ticks.
- The Excel companion no longer takes a header row of percentages (10%, 20%) for data.
- Not changed: `render: "image"` still loads the system fonts for every chart (`docs/WHAT-WE-KNOW.md` records why it cannot be shared).

## 0.7.0 — 2026-12-15

**Re-install the manifest to pick up its new wording.** Both prod manifests
changed text only: the PowerPoint store description now says the densest
layouts arrive as a re-editable picture on the web, and the Excel getting-started
string describes Generate from selection. Requirements and permissions are
unchanged; the charts and the pane update without a re-install, as always.

**123 defects from two read-only bug hunts, fixed.** Every one was reproduced
before it was touched and every fix carries a test that fails without it. This
is what a person using the add-in will notice; `docs/BACKLOG.md` ("The two bug
hunts of 2026-10-19") lists what each fix left undone.

### Updating a chart no longer damages other charts

- A failed update that falls back to rebuilding the slide no longer replaces a
  slide that still holds a **second chart**, and recovering after PowerPoint
  refuses to read a shape no longer deletes a chart on **another slide** that
  happens to carry the same shape number.
- Editing a chart you have **resized** no longer leaves some shapes stretched and
  others at the original size. When the shapes on the slide no longer match what
  was drawn, the edit redraws the chart instead of writing over it, and the
  redraw **keeps the size you gave it** (and writes that size into the chart's
  config). A chart whose shapes the host will not report sizes for still redraws
  at the size it was drawn.
- Edits after **Bring to Front inside a chart group**, or after **copying an
  ungrouped chart** on the same slide, no longer write onto the wrong shapes.
- The origin, alt text, transparency and outline of a chart are kept true after
  a fast in-place edit.
- Update, Same scale, Explode and the auto-update now **take turns**. Loading
  another chart while an update is running no longer sends the update's data to
  it, and the "Edit selected chart" banner tells two charts with the same shape
  number on different slides apart.
- **Same scale** sees a chart you have grouped with a shape of your own.
- A stopped Update now says the chart was removed and that Ctrl+Z restores it,
  and the pane no longer keeps pointing at the deleted shape.
- **Insert batch** puts each chart on its own slide and skips (and names) a
  config it cannot read, instead of stacking every chart on the same spot or
  stopping at the first bad one. **Table from datasheet** prints what a formula
  computes, not the formula.
- The "PowerPoint has not answered for 60s" warning no longer appears on a
  pane that is being answered.

### Data comes in as the sheet shows it

- Excel: a percent cell arrives as the number it shows (3.5% is 3.5), hidden and
  filtered rows are skipped, blank rows and columns around a selection are
  trimmed, `[h]:mm` durations are no longer read as dates, a workbook on the
  1904 date system gives the right dates, and a date-formatted header keeps the
  text Excel shows.
- Datasheet: accounting negatives like `(1,234.50)` and currency cells paste as
  numbers, an Alt+Enter line break is visible and survives an edit, pasting a
  single Excel cell lands at the caret, Ctrl+Z in a text box undoes the text and
  not the datasheet, unticking *Datamark axis* gives back the axis the chart had,
  and `MIN`/`MAX` over a text cell or a circular reference now agree wherever the
  cell sits.
- A Gantt's *% Complete* is read per row, so a task typed as 1% is drawn 1%.
- `04/31/2026` is refused as a date instead of becoming 1 May, and a line chart
  whose date labels do not increase in the order you typed them is drawn in that
  order instead of jumping back.

### Charts draw what the data says

- The **mean line** and the difference and CAGR arrows no longer count a blank as
  zero (line, area, sparkline and slope included), a decoration's `series` index
  names the series it says, and a variance label no longer prints `++20`.
- **Every series is named** on line, area and combo charts, including a series
  with no value in the last category and the line of a combo with a secondary
  axis, a Pareto, or an area base. A combo's line name is placed where nothing
  else is.
- **Small and negative data** is drawn by what it is: butterfly, radar, funnel,
  violin, cascade and the pie's variable radius no longer treat 1 as a minimum
  in the data's own units (nor do combo charts, small-multiples radars and the
  tile map's mini-bars), a radar reaches below zero, a negative bubble is drawn
  as an outline, and a horizontal waterfall's outside label is no longer cut to
  four characters.
- A **doughnut** is a real ring: the hole is transparent, so it no longer shows a
  white disc on a slide that is not white.
- A **tile map** picks the grid that matches most of your codes (GB, NO and CH
  are no longer dropped from a mostly-EU set), a **boxplot** decides raw samples
  against summary rows per group, a **calendar heatmap** takes its scale from the
  row it draws, and the tile map's glyph key wraps instead of running off the
  chart.
- A Gantt's tasks with no owner sit under a header of their own, a smoothed line
  stays inside its data, a rank of 0 stays on the chart, and folding series into
  *Other* no longer prints a total of 0 for a category with no data.
- Colours: `background: "transparent"` (and `none`, `rgba(0,0,0,0)`, `#0000` and
  the other spellings of no canvas) is read as the slide behind it, a hex typo is
  no longer turned into a different colour, and an `hsl()` hue in a unit the
  engine cannot convert is refused instead of drawn as the wrong hue.
- A **line break in a label** (Alt+Enter in a datasheet cell) is measured by its
  widest line and boxed as many lines tall on the category and value axes, the
  legend and the series names, so a two-line label is no longer cut or left
  overflowing its box. Other chart kinds' labels still box a break as one line.
- Forecast markers are drawn as rings instead of a patch in the chart's colour, a
  **mekko** honours *label content*, a sideways lollipop's or dumbbell's label no
  longer sits on its own stem, a **butterfly** legend that cannot fit its chart
  is left out instead of running off the foot, and a **boxplot** with raw
  observations and the mean shown fits the mean marker to its slot.
- A scatter's trend caption follows the chart's locale (`R² = 0,31`, not `0.31`
  beside comma axes).
- Long agenda titles fit the slide, and agenda slides in one set share a font
  size.

### The preview and the generated deck match the add-in

- The SVG preview reads `RGB(…)` and `hsl(210deg …)` colours, draws a line break
  as two lines, and the generated deck keeps a dark slide background, alt text
  and a full-ring wedge without a seam.

### A third review, of the fixes themselves: 79 more defects

A third read-only hunt, of the code after the fixes above, found these. Several
were gaps in the earlier fixes; some were old.

- **A number is never printed cut in half.** The value axis was a fixed 34pt
  column, so a chart with values to 2,000,000 read `2,000…`, a sideways chart's
  last tick read `4,0…`, a scatter's x axis `5,…` and a waterfall's delta
  `+1,400,0…`. The column is now sized to the numbers (capped at 40% of the
  chart), end ticks stay on the chart, upright waterfall labels fit the box they
  are clipped to, a combo's secondary axis takes a gutter of its own where its
  numbers would be cut, and a sideways clustered-stacked chart prints one total
  per stack instead of one grand total. Charts whose numbers already fit are
  byte-identical, and none of the 123 showcase slides changed.
- **Dates are read by one rule.** `03-01-2026` was read as 1 March while
  `03.01.2026` was read as 3 January, and `15-01-2026` was refused. A date with
  one possible reading is now taken, one with two is read day-first only when the
  chart's locale says so and refused otherwise, as slash dates already were. The
  Excel bridge keeps the text Excel shows for a date label unless the pane would
  read a different day from it, and then delivers the date itself.
- **The datasheet reads more of what Excel writes:** the Swiss apostrophe
  (`1'234.50`), the Indian grouping (`12,34,567.89`), `R$` and `US$`, and
  Arabic-Indic digits; the Axis scale, Axis break and Value line boxes take the
  decimal comma; a deeply nested or long-chained formula can no longer freeze or
  crash the pane; a date-formatted Excel cell holding a huge number no longer
  fails Generate; a style file with a null palette is refused; *Insert as
  picture* keeps its remembered default; and a series colour pick is an undo
  step.
- **Blank categories and wrong-typed options.** Candlestick, boxplot, violin and
  mekko count a blank category as nothing (as the other layouts now do), a Pareto
  with a Target row above the data keeps its bars, a calendar heatmap with a
  one-character year typo no longer builds a 216,000-shape scene, a scalar where
  an index list belongs (`waterfall.totalIndices: 5`, `pie.explode: 0`) no longer
  crashes the chart, a fractional difference-arrow index no longer prints
  `NaN`, and a sideways combo flips a label that would not fit.
- **Locale:** the 100% chart's axis uses the chart's own percent format (`25 %`
  in de-DE), `de_DE` is read as `de-DE`, `decimals: "2"` is read as 2, a label cut
  by an ellipsis no longer splits a flag or a joined emoji, and a tile map whose
  pinned grid matches none of the codes yields to the grid the codes match.
- **The pane:** the colour pickers follow the datasheet after *+ Row*, rename and
  delete; the template-name row hides when it should; the actions menu takes
  focus from the keyboard; the Excel pane's output box has a name and its status
  is announced; keyboard focus survives a rebuild of the options; cell names
  follow the headers; the Stop button's hover is readable in the dark scheme;
  opening a chart with *Auto-update* on no longer writes it back to the slide;
  Same scale skips (and names) a chart whose config cannot be read instead of
  failing the whole deck; and the Localisation notes now say what a language
  reaches and what stays English.
- **The headless skill and the generated deck:** a skill-made agenda slide is no
  longer tagged as a chart (it broke Same scale and Edit), skill charts carry the
  origin the add-in's own deck writes so an untitled chart does not jump on its
  first edit, a no-canvas background spelling no longer paints the generated
  slide black, the SVG previewer paints the chart's own background, the final
  write names the path when it cannot be made, and an appended slide is deleted
  only when a fresh read shows it blank.

### Finishing what the third review left

- **A chart can switch the thousands separator off.** A scatter or bubble chart
  whose X values are years no longer has to print `2,015`: there is a *Thousands
  separator* box in the Labels group (and `numberFormat.grouping: false` in the
  config). It reaches axis ticks, value labels, totals and point labels, and the
  scatter Color key, the bubble Size key and a Gantt `Column` cell. Every chart
  that does not use it is unchanged.
- **Numbers:** the pane reads typed numbers for a `de_DE` config the way it reads
  `de-DE`; `0.500` in a block of European numbers is half, not five hundred; and a
  node with a missing coordinate is dropped instead of printing `NaN`.
- **A combo chart's line labels follow *Label content*.** They used to print the
  value whatever it said, upright and sideways alike; a Pareto asked for categories
  now shows them on the line. A list with nothing a point can print (*Percent* alone)
  still shows the value.
- **Same scale on a slide with several charts** now knows which of them it reached,
  so the pane keeps following the chart you have open instead of guessing.
- **The live resize test is fairer.** It draws a small chart early in the round and
  reports a stalled host as a skip with the reason, not as a failure of the
  add-in.
- **Big numbers on the value axis of line, area, box plot, candlestick and violin
  charts are readable.** The axis column now widens to the numbers (up to 40% of the
  chart), as it already did on column and waterfall charts, so a scale reaching
  2,000,000 prints at the normal size and no longer shrinks to 6pt or loses labels.
  A chart whose numbers already fit looks exactly as before.
- **Explode keeps what you typed while it ran.** A title or any other change made
  during the seconds Explode takes is no longer thrown away; the note says it has
  not been applied yet (or that Auto-update is applying it).
- **The label-locale box shows the locale a chart uses,** including `de_DE`, `en-GB`
  and `sv-SE`, instead of going blank, and a loaded `de_DE` is still saved as
  written.
- **Typed numbers with a zero-led thousands group** (`0 500`, `0,12,345`,
  `0.500.500`) are no longer read as large numbers.

## 0.6.1 — 2026-09-13

**This release changes who can install SSF Charts, and that is the whole
entry.** No chart is drawn differently and no pane control moved. If the add-in
already works for you, nothing here is visible.

### The required Office version went up: PowerPointApi 1.4 → 1.10

The manifest now asks for **PowerPointApi 1.10**. In practice: Microsoft 365 on
Windows from **Version 2601**, Office on the web (always), and **Mac 16.105** or
later. Retail Office 2024 qualifies on the same train.

**It is no longer installable on volume-licensed/LTSC Office, or on iPad.**
Microsoft lists 1.6 and later as *Not available* on volume-licensed builds —
LTSC tops out at 1.5 and iPad at 1.1 — so no update can bring either into a
working state.

**Why raise it, when the old floor let more people in.** Below 1.10 PowerPoint
cannot rotate a shape, and this engine draws pie slices, doughnuts, sunbursts,
radial bars and CAGR arrows by rotating shapes. Measured across the 123 charts
this project ships: **18 lose ink and 9 lose their subject entirely** — every
pie, every doughnut, every sunburst and the radial-bar radar arrived as a flat
picture with an explanatory message instead of editable shapes. Below 1.8 it was
worse again: no `Shape.group`, so a chart landed as about forty loose shapes.
The old floor was 1.4, which admitted all of that.

Nobody on a serviced Microsoft 365 channel loses access: every supported Windows
channel is on 2606 or later against the 2601 required, and the current Mac
release is 16.112.4 against 16.105.

**The floor also turns out to be the only lever there is.** An Office add-in
cannot declare which *platforms* it supports — one `<Host>` entry means web,
Windows, Mac and iPad together, and the store derives the platforms it certifies
from the requirements block. So a lower floor does not widen your options, it
widens what has to work everywhere. The reasoning is kept in full in
`manifest.xml`.

### Also

- The store listing's count of affected charts was published as 8 and is 9. The
  radial-bar radar had been filed with the charts that lose only their
  annotations; its eight bars are eight of the shapes that cannot be drawn. The
  figure is now re-derived by a test rather than remembered.
- `HighResolutionIconUrl` points at the 64px icon rather than the 32px one.

## 0.6.0 — 2026-09-12

The release that stops PowerPoint falling over on a deck with more than one
slide master. If you work from a corporate template, that is almost certainly
your deck, and this is the entry to read.

**Nothing here changes how a chart is drawn.** The geometry, the label
placement and the colours are untouched since 0.5.0, and that release's
text-overlap work has no sequel in this one. Everything below is about getting a
chart onto a slide, and about what the pane tells you while it does.

### Adding a slide crashed PowerPoint, and it was ours

Everything that adds a slide went through one call: the own-slide offer below,
**Agenda slides**, and **the demo deck**. That call asked for a layout without
saying which master it belonged to — and
`AddSlideOptions` is explicit that a `layoutId` sent without a `slideMasterId`
has to exist on the **default** master, which is whatever the previous slide
uses. On a deck with one master that is always true, which is why this worked
for months. On a deck with two it is an error, and PowerPoint's answer to a
rejected add is not a message: it discards the revision, **resets your undo
history and rolls the deck back**.

Bucketed over 220 archived runs by how many masters the deck had:

    1 master  /  1 layout   @ 16:9     9 of 182  =   5%
    2 masters / 12 layouts  @ 16:9     4 of   4  = 100%
    2 masters / 12 layouts  @ 4:3     27 of  30  =  90%

Hold the deck fixed and the aspect ratio changes nothing; hold the ratio at
16:9 and the deck moves it from 5% to 100%. This was filed as "the 4:3 crash"
for two weeks and 4:3 was along for the ride, because that arm had only ever
run on the two-master deck.

The layout and its master are now sent together, and the added slide is built
from **the deck's own master** rather than whichever one came first — so a
chart added to a template's second master no longer arrives styled from the
first.

### A too-dense chart is now offered a real choice

A chart with more shapes than the web host will draw onto a busy slide used to
be rasterised **before anyone was asked** — the offer then priced a picture,
and so never fired. You are now asked, and the chart can go on a slide of its
own as editable shapes rather than as a flat image. It stays re-editable:
select it and the pane reloads its data.

Two further faults in the same path, both of which made the offer useless
rather than dangerous, are fixed with it — it handed the host a slide id the
host refuses, and then targeted the new slide by that id instead of by its
position.

- **A third button, "Insert as a picture"**, sits alongside "Put it on its own
  slide" and "Add here anyway" — offered only where this PowerPoint can
  rasterise, and never the default, because a picture is not editable.
- **The "Insert as picture" tick is remembered** between charts instead of
  resetting every time.

### Messages that dropped what you needed to know

Four, all the same shape: the pane has one message slot and the last write
wins.

- **A setback mid-insert was destroyed** by the busy note that follows it, so
  when your chosen route failed you were told only the outcome.
- **Same Scale said one of the three things it had to say.** A run that both
  rescued charts as pictures and degraded others showed only the degraded
  clause — losing the rescued count, and with it the pointer to "Explode to
  native shapes", which is the control that turns them back.
- **The insert promised a door that Explode refused.** A chart inserted as a
  picture said *"Explode to native shapes turns it back"* while Explode
  declined on the very same test.
- **The own-slide offer quoted the wrong number** when it explained itself.

### Smaller, and one you may notice

- **The shape budget rises from 90 to 105**, on the first evidence that ever
  bore on it, and the effect is on YOUR insert rather than on the demo deck —
  no demo item ever exceeded 90, so nothing there was gated or is un-gated now.
  Counted per kind at three frame sizes, the newly admitted are **waffle** (103
  shapes at every size), **sunburst** (at 320×220 and 480×300, still a picture
  at 640×400) and **violin** (at 640×400). **Tile map stays gated** at 111–122.
- **The Harvey ball, checkbox, process flow, KPI tile and table previews** are
  no longer unnamed images to a screen reader; each now carries a text
  alternative describing what it shows.
- **A frozen-host warning stopped pointing at a button you do not have.** The
  60-second "PowerPoint has not answered" message ended by naming a download
  that only exists after a test run.
- **The add-in's high-resolution icon** now points at the 64×64 asset Office
  asks for, in all four manifests, rather than an 80×80 one. Reinstall from
  this release's `manifest-prod.xml` to pick it up.

## 0.5.0 — 2026-09-02

The release the European paste fix has been waiting in. Eleven user-facing
changes since 0.4.0; the two worth reading first are that a paste out of a
Danish, German or Nordic Excel is finally read correctly, and that a chart this
PowerPoint cannot draw now arrives as a picture rather than as a gap.

### Charts stop drawing text over text

A sweep of every chart kind under twenty-four options and ten data shapes — at
eight frame sizes, two fonts and both orientations — counted **2,148 places
where this engine drew one piece of text through another**. What is left is one
open question about where a unit label belongs, plus a small tail, and the sweep
runs on every build so the number can only go down.

**Three figures appeared while this was in progress and only one of them was a
change to the engine**, so none of them should be read against another without
saying which sweep produced it: 2,148 → 467 was the fixes below; 467 → 4,010 was
the sweep itself widening to cross options with data shapes, which it had never
done; and 4,010 → 1,327 was the small-multiples bug in the next entry. A fourth
and fifth, 1,327 → 1,014 → **785**, are the unit label:

- **The value-axis unit label is clipped** to at most 40% of the chart's width.
  It is a unit — "€m", "%", "$m (log)" — and it was drawn with no width bound at
  all, so a long one ran clear across the totals row and the legend. A short
  unit is untouched; a long one is truncated with its start kept, the way
  category and gantt names already are. Put the explanation in the title or the
  footnote.
- **And it yields to the chart title** instead of being drawn through it. On a
  chart too short to carry both, the unit used to overprint the title and you
  lost the reading of both. It now steps aside on exactly the charts where that
  would happen — measured, that is a 300x60 banner at 18pt and nothing anyone
  presents at; every chart 480x300 and larger keeps its unit at every font size.
  This is the same rule the category names, the axis strip and the legend have
  always followed: on a chart that cannot hold everything, the title stays.

What that looked like on a real chart:

- **A pie or doughnut with many slices** drew its outside labels through each
  other. They now shrink to the room the neighbour leaves and are dropped when
  even that is too small — the wedge is still drawn, so a dropped label loses a
  name, not a number.
- **A radar** did the same with its spoke names. On a web this matters more than
  anywhere else: the chart *is* the mapping from name to axis, so a name nudged
  onto its neighbour's spoke does not look untidy, it lies. Nothing is moved.
- **A combo with a label on every point** ran the numbers together at twenty-odd
  categories, and a combo with several line series stacked their labels on one
  category. Both now yield to their neighbours.
- **A scatter or bubble** printed point labels across the axis numbers. The
  engine had already decided that a point's label is data and an axis number is
  chrome; it just never acted on it. The chrome yields now, and the placer tries
  to dodge a number before overwriting it, so the axis keeps most of its scale.
- **A dual-axis or pareto chart's second axis** had no fit at all: five tick
  numbers, each placed at its own tick and never measured against the next. On a
  short plot they were simply drawn on top of one another.
- **A gantt's date row** thinned by a fixed gap that could not know how wide a
  date is, so "December 2024" ran into the next one.
- **A gauge** crowded its slice labels and printed them through the big total in
  the middle — and drew that total wider than the arc it sits in.
- **A bubble chart's size key** centred each reference number in a box the width
  of its own circle, so the smallest number spilled out over its neighbours.

### Small multiples no longer scatter their labels off the slide

Asking for a grid of panels that could not fit produced a chart whose text ran
hundreds of points below the bottom of it — on the slide, under whatever came
next, and nowhere near the chart it belonged to. Ten series in two columns on a
short chart is the case: five rows, and after the title and the gaps there was
nothing left per panel.

The engine was computing a negative panel height and handing it on, where a
guard meant for malformed input from outside — a width of `NaN` pasted from
somewhere — quietly replaced it with a default. Each panel was then laid out as
a full-size chart, and ten full-size charts were stacked nine points apart
inside a box sixty points tall.

A grid whose panels have no room is no longer drawn: the chart renders whole
instead. Nothing that fits today changes, because only a size of zero or less
was ever being rewritten.

### Editing a chart is two to four times faster

An edit that changes one thing used to send the host everything about every
shape it touched — twenty separate instructions to change a single word of a
title. It now sends only what actually differs.

Measured on the real thing, not in a simulator: retitling sends two instructions
where it sent twenty, recolouring a series 44 where it sent 152, and a deck-wide
rescale 180 where it sent 272. On PowerPoint on the web that is a rescale across
eight charts falling from around 150 seconds to 103, and the smaller edits
falling further in proportion.

### Inserting a chart no longer pays a four-second pause first

Every insert asked PowerPoint for the slide's size, and on a document that had
been sitting a moment that question went unanswered for a flat four seconds
before the pane gave up and got the answer another way. The wait was not buying
anything: when the question is answered at all it is answered in about a quarter
of a second, and the fallback costs about the same again.

The pane now waits a second and a half rather than four, so a cold document
costs roughly two and a half seconds less per insert. Nothing else changed about
how the size is found.

### The pane says when an insert will be slow

Adding a chart to a slide that already holds content costs several times what
the same chart costs on an empty one, and the pane used to say nothing — a
loaded slide simply looked like it had hung. It now estimates the wait from
2,917 timed inserts, and where a slide of its own would at least halve it,
offers one. Both real waits are quoted; neither is called instant.

### It tells you when a release lands mid-session

If a new version is published while your pane is open, the pane is holding an
older page and asks the server for files that have been replaced. That used to
surface as a browser error naming a URL. It now says SSF Charts has been
updated, that closing and reopening the pane fixes it, and that your slides are
untouched.

### A paste from a Danish, German or Nordic Excel is read correctly

Continental Excel writes `1.234` for a thousand two hundred and thirty-four, and
`987,5` for nine hundred and eighty-seven and a half. Pasting that gave you
`1.234` read as one-and-a-bit, `2.500` read as two-and-a-half, and `987,5`
refused outright — two cells silently wrong by a factor of a thousand and one
visibly empty, out of a single ordinary paste.

The convention is now inferred once per paste and written **into the sheet**, so
you watch `1.234` become `1234` in the cell and can correct it if the guess is
ever wrong. It fires only when nothing in the block contradicts it: a US-style
`1,234` anywhere, or a decimal that cannot be a thousands group, and the paste is
left exactly as it came. The pane says how many cells it rewrote.

### A chart this PowerPoint cannot draw arrives as a picture, not as a gap

Below PowerPoint API 1.10 — most often desktop Windows and Mac — a wedge cannot
be built, so pies, doughnuts and sunbursts inserted with no slices at all: a
legend and a title around an empty space. Such a chart now arrives as a complete
picture, with a message naming what would otherwise have been missing. Where no
picture is possible it still draws and still says what is absent, and Explode
refuses rather than handing back the version that cannot be drawn.

### An empty cell is no longer reported as a zero

A blank in a funnel, waffle or cascade was drawn and labelled `0`, and cascade
went further and computed a 100% drop from it — a slide asserting something
untrue about your business from a cell you had simply not filled in. A blank is
now left out, the way it always was in clustered and line charts.

### Stop means stop

Pressing **Stop** during a slow insert and then touching any other control used
to clear the stop, letting the cancelled insert finish and write its chart onto
the slide. The stop now survives whatever you click next.

### Labels in Chinese, Japanese and Korean are measured at their real width

Every CJK character was measured at roughly half its true width, so labels in
those scripts were laid out as though they needed half the room they do — which
is how text ends up drawn over other text.

## 0.4.0 — 2026-08-27

### Renamed to SSF Charts — **this breaks existing installs**

The add-in is now **SSF Charts**, hosted at
`ssf-chart.struktureretsundfornuft.dk`.

**Everyone must re-install it.** An Office add-in manifest pins the pane to a
host, GitHub Pages serves one custom domain per repository, and the old address
no longer answers. An add-in sideloaded from a previous release will open a pane
that cannot load. There is no way to migrate this from our side — the manifest
lives in your PowerPoint, not in ours.

**What to do:** remove the old add-in, then sideload the new
[`manifest-prod.xml`][manifest]. Nothing in your decks changes: every chart you
have already inserted stays editable, because the tags and shape names written
into your slides were deliberately left on their old values. See "Not renamed"
below.

Also renamed: the repository (`dannbleeker/SSF-Charts`, old links redirect), the
npm package, and the Claude Agent Skill — which uploads as a **new** skill
rather than replacing the old one, so delete the `powerchart-charts` entry after
installing `ssf-charts.zip`.

### New visual identity

The pane wears the SSF design system: navy header and headings, blue for chrome,
and a single orange accent — the tick above the content, which is the system's
signature. Ribbon icons are redrawn to match. Both light and dark themes were
checked for contrast; every foreground/background pair clears WCAG AA and most
clear AAA.

### Fixes

- **Fewer full redraws when updating a chart in place.** A single refused group
  read used to disable in-place updates for the rest of a run, so every
  remaining chart was redrawn whole — the expensive path. The refusal is now
  scoped to the batch that saw it. Measured across ten rounds: redraw rate
  **21.4% → 14.3%**, and in-place updates after a refusal went from 0 to 1 per
  round.
- **Deck style is stored in the deck**, so a shared deck keeps its branding for
  whoever opens it.
- **Chart output**: fourteen fixes across options, data shapes and decorations
  where a chart could be left wrong; the text-overlap gate now runs against
  every font, and the value axis no longer climbs into the title.
- **Stability**: the per-sync shape budget is measured rather than guessed —
  earlier values crashed PowerPoint on the web.

### Security

`npm audit` reports **0 vulnerabilities**, down from four. `qs` was pinned past
its advisory range. `image-size` has no patched release — every published
version is covered by two HIGH advisories — but nothing imports it, so it is
replaced by a stub that throws if anything ever does. See
[`vendor/image-size-stub/README.md`][stub].

### Not renamed, deliberately

These are written **into your decks** and read back to recognise a chart as
ours. Renaming them would orphan every chart inserted by an earlier build:

    POWERCHART_CONFIG / _PARTS / _ORIGIN / _SCENE / _DEMO_SLOT   shape tags
    PowerChart                                                   group/shape name
    PowerChart:not-complete                                      banner name
    <powerchartStyle>                                            deck style element

The manifest's `<Id>` is also unchanged: a new GUID would make this a different
add-in rather than an update. Two archive format markers
(`powerchart-host-answers`, `powerchart-crash-log`) are read under both
spellings so 257 archived test rounds stay readable.

[releases]: https://github.com/dannbleeker/SSF-Charts/releases
[manifest]: https://github.com/dannbleeker/SSF-Charts/blob/main/manifest-prod.xml
[stub]: https://github.com/dannbleeker/SSF-Charts/blob/main/vendor/image-size-stub/README.md
