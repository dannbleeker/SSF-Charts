# SSF Charts User Manual

SSF Charts makes think-cell-style charts in PowerPoint as **native, editable
shapes** — every bar, label, and line is a real PowerPoint object you can
tweak after insertion. This manual covers the task pane; for driving
SSF Charts from JSON or from Claude, see the [automation](#automation-json)
section and `skill/reference.md`.

## Getting started

1. Sideload the add-in: in PowerPoint, **Home ▸ Add-ins ▸ More add-ins ▸
   My Add-ins ▸ Upload My Add-in** → pick `manifest-prod.xml` from the release. (Developing
   locally, pick `manifest.xml` instead: the dev server must be running, `npm run dev`, and serve HTTPS; the certificate step is in the
   README's [Sideload into PowerPoint](../README.md#sideload-into-powerpoint).) The **SSF Charts** ribbon group has an **Insert chart**
   button and menu (direct entries for the most common chart types) plus an
   **Insert element** menu (Harvey ball, checkbox, process flow, KPI tile,
   table) that opens the pane on the Elements tab with that element highlighted.
2. Requirements: PowerPoint with the **PowerPointApi 1.10+** requirement set —
   Microsoft 365 on Windows from **Version 2601**, **Mac 16.105** or later, or
   PowerPoint on the web. The manifest asks for 1.10, so PowerPoint only offers
   the add-in on a host that has it. **Volume-licensed/LTSC Office and iPad
   cannot run it** (Microsoft lists 1.6 and later as *not available* there, so
   no update brings them into range), and neither can Windows builds before
   2601 or Macs before 16.105: update PowerPoint, or use PowerPoint on the web.

   1.10 is the floor because it is where every chart arrives whole. Grouping
   needs 1.8 (below it a chart is about forty loose shapes), chart re-editing
   (tags) 1.3, and shape rotation 1.10: pie, doughnut, sunburst, gauge, radial
   bars and CAGR arrows are built from rotated shapes and cannot be drawn
   without it. Deck-theme colours need 1.10 too. Every host the add-in installs
   on has all of these, so nothing is skipped or swapped for a picture on
   account of the host's version.
3. No host? The pane also runs as a plain web page (`npm run dev` →
   `localhost:3000`) with everything except insertion, plus a demo gallery.

## Inserting and editing a chart

The pane is organised into four **tabs** — **Chart** (the main flow), **Elements**,
**Agenda**, and **Automation** — and the **Insert into slide** button (**Update chart** while a chart is being edited) is pinned to a
bar at the bottom so it's always reachable. Within the Chart tab, *Chart type*,
*Decorations* and *Preview & size* are collapsible sections (click the header);
picking a type auto-collapses the gallery to a compact "current type" summary.

1. **Pick a chart type** from the gallery — the types are grouped by family
   (columns & bars, line & area, parts of a whole, distribution, correlation,
   matrix & spatial), with a search box to filter by name, also by the other names of a type (bar, bridge, donut) and by what it can draw (Pareto, gauge) (Escape in the box clears it and shows every type again);
   thumbnails are live previews.
2. **Type or paste your data** into the datasheet — row 1 is categories,
   column A is series names. Pasting a range from Excel (Ctrl+V) works:
   a whole table with its headings goes in at the top-left corner cell.
   Text with no tabs that is really CSV — lines that all split into the same
   number of fields, at least two, on `;` or on `,` (a field in double quotes keeps
   its commas) — fills the cells as a table. One line is one value (`1,234` stays
   `1,234`), and so do a column of numbers (also with a unit or currency beside
   them: `3,5 kg`, `4,5 m²`, `DKK 1.234,50`, `1,234 units`), a column of `Last, First` names and
   lines of uneven length. A first line is read as one heading over such a column when its commas stand inside brackets
   (`Cost (DKK, excl. VAT)`) or it ends on a unit or currency after the last comma and a space (`Sales, USD`, `Omsætning, mio. kr.`, `Andel, pct.`,
   `Sales, DKKm`, `Sales, tDKK`, `Stock, Units`, `Time, Hours`, `Emissions, t CO2e`);
   `Month, Sales` over the same lines is two columns. A tab-separated paste is never reinterpreted.
   A clipboard that holds HTML and no plain text (some web pages, Teams and Outlook) is read from its first table; one with
   no table in it pastes nothing and says so (*Nothing was pasted — the clipboard holds no text and no table the sheet can read …*).

   Numbers are read the way Excel shows them: `(1,234)` is minus 1,234, so is
   `1,234-` (the trailing minus ERP exports write), a currency sign (`$`, `€`,
   `£`, `kr.`, one with letters in front such as `R$` and `US$`, the words Excel prints for a country with no symbol of its
   own (`zł`, `Kč`, `лв.`, `ден.`, `Ksh`, `ر.س.` in any case, and `Ft`, `Br`, `Bs`, `RM`, `Fr` and a few more only as spelt here, since `ft`, `RS-232`
   and `Rm 101` are a unit, a port and a room; a hyphen and a digit straight after such a word, as in `RM-101`, make it a part code and the cell text; not `R`, `K`, `Q`, `KM` or `kn`, which are also a row, a
   thousand, a quarter, kilometres and knots), or an ISO code in capitals such
   as `DKK 1.234,50` and `1,234 USD`) on either
   side of the number is ignored, a percent sign in front (`%50`, as Turkish Excel writes it) counts as one behind, `−20` with a true minus sign, `–20` with an en dash and `‒20` with a figure dash are minus 20, a dash beside a currency (` $ -   `) or
   with the blanks those styles put around their numbers (` -   ` between ` 1,200.00 ` and ` 900.00 `) is the zero Excel's accounting and comma styles print (without decimals, ` - `, only when copied from the sheet and not from a CSV), while a dash alone stays a gap, and a
   space, no-break space or apostrophe can group thousands (`1 234`,
   `1'234.50`). Indian grouping (`12,34,567.89`) and native digits of any
   script (Arabic-Indic `٢٥` and `٣٫٥`, Bengali `১২`, Devanagari `१२`, Burmese `၁၂`, and
   every other Unicode decimal digit) are read too. A paste written the European way
   (`1.234,50`, `987,5`) is converted when the whole block says so, and the pane
   tells you how many cells it rewrote. A cell with two or more dot groups (`1.234.567`, `Rp 1.234.568`) can only be a grouped number, so it says so too, in a table of whole numbers and for a single typed cell; one group (`1.234`) does not, and a date (`01.02.2024`) or an address (`192.168.100.200`) is no evidence. Only data cells are converted: a category in
   row 1 or a series name in column A is a label and stays as pasted (`0,5` as a bin
   name stays `0,5`), and labels do not count towards deciding whether the block
   is European. A decimal comma with no digit before it (`,5`) is 0.5, in a paste, a typed cell and an Excel selection alike. The same reading applies to a decimal comma you TYPE into a data cell: when you
   leave a cell holding `12,5`, `0,75` or `1.234,5` it becomes `12.5`, `0.75` or `1234.5` and the pane says
   "Read as European numbers ... Rewrote 1 cell; edit it if it is wrong" (a count of two or more says "cells"), as it does after a paste; Ctrl+Z puts back what
   you had before typing. `1,234` is still read as 1234, and a formula (`=SUM(1,5)`) or a label (row 1, column A) is never
   rewritten. If you meant `1,2` as one thousand two hundred, the note is your cue to retype it. A cell that is not a number stays a
   gap, and is never taken for a date unless it is spelled like one (see
   *Dates* below); a paste, or a cell you leave, says how many value cells held text ("2 data cells hold no number ... and were read as empty"), as the Excel page does for a selection, and counts no blank, label, formula or date. A line break inside a pasted cell (Alt+Enter in Excel) shows as `↵` in
   the grid and stays a line break in the label; delete the `↵` to remove it.
   Copying or cutting a grid cell with such a break, a tab or a double quote puts it on the clipboard as one quoted cell (Excel's own
   way), which pastes back as one cell with its break, in the grid or in a text box; the title, axis-title, suffix
   and footnote boxes copy the bare text with its real line break, never the `↵`. Pasting text with line breaks
   into one of those single-line boxes shows each as `↵`.
   Every cell is a Tab stop, as in PowerPoint's own tables. From the keyboard, **Skip the grid**, which appears just before the grid when
   Tab reaches it, jumps past the cells to the grid's own buttons (+ Row, + Column and the rest).
3. Adjust options; the preview updates live.
4. **Insert into slide.** If a placeholder or shape is selected, the chart
   fills its bounds (not a chart, nor a group of yours that holds one). On a slide with an **empty body or content placeholder**
   (a fresh "Title and Content" slide) and nothing selected, the chart fills
   that placeholder; an empty title placeholder is left alone, and a placeholder
   with text, a table or a picture in it counts as occupied. A placeholder is
   used only if it is at least 110 pt on both sides and lies on the slide; a
   content placeholder is preferred over a text one, and the largest wins (a
   short "key message" text box above two content boxes is passed over).
   Otherwise it is
   placed clear of whatever is already on the slide — **beside** it or
   **below** it, whichever leaves the bigger chart, scaled down to fit the
   space left if it will not go at full size. Where neither has room it goes over what is
   there, made small enough to stay on the slide. The pane says which it did.
   Elements (Harvey ball, checkbox, process flow, KPI tile, table) are placed
   the same way, so two inserts never land on exactly the same spot; they keep
   their own size (a long table is made to fit the slide first) and are never poured into a placeholder. An element is never scaled
   to fit: when nothing beside or below the starting point is free at full size, the
   nearest free spot of its size anywhere on the slide is used, and when there is none
   it goes on top of what is there and the note says so (*No free room on the slide,
   so the table was placed over what is there. Drag it where you want it.*). If PowerPoint will
   not say what a placeholder holds, it counts as occupied, as before.

   Beside usually wins on a 16:9 deck and usually loses on 4:3, and the
   difference is bigger than it sounds: a second default 480×300 chart gets a
   390×244 slot next to the first on 16:9, against 192×120 underneath it. On a
   4:3 deck there is only 150pt of width spare, which would squeeze the chart
   below the point of being readable, so it goes underneath instead. Your
   deck's real slide size is read from PowerPoint on every insert, not assumed,
   so both cases come out right — including after you change the slide size
   with the pane still open.

   A slide with room in neither direction falls back to a small cascading
   offset, so the chart lands somewhere you can see and drag rather than off
   the edge.

   **If the slide is already busy, the pane may offer the chart a slide of its
   own.** Adding to a loaded slide is several times slower than adding to an
   empty one — the cost is PowerPoint's, and it grows with what is already
   there — so when the wait looks long the pane says how many shapes the slide
   holds and that a new slide would be quicker, and lets you choose. It names no
   number of seconds, and does not call the new slide instant: a big chart takes
   a while wherever it goes.

   The chart is drawn a few shapes at a time: the first few, and then as many as
   the slide is seen to take. On a busy slide you see the shapes arrive in
   twos and threes, and the progress note counts them; on a quiet one it goes
   up to ten at a time. Nothing to set: the point is that a busy slide does
   not stop answering on the first step.

   You only see the offer when moving the chart would at least halve the wait.
   A chart that is slow because it is *large* is just as slow on an empty
   slide, and there is no point offering a slide that would not help. If you
   take the offer and PowerPoint fails to add the slide, the chart goes where
   you originally asked and the pane says so — you never lose a chart to a
   slide that did not appear.
5. **Re-edit later**: select the chart on the slide — the pane shows an
   "Edit it" banner. Or click **Edit selected chart** to load its data and
   options back into the pane, change anything, and **Update chart** to
   replace it in place. Charts remember their configuration in the file. The
   banner appears for every chart except the one already open in the pane —
   including its copy on another slide after **Duplicate Slide**. With several
   charts selected there is no banner, and **Edit selected chart** and **Explode**
   change nothing and ask you to select one chart. Don't ungroup a chart you want
   to edit again: the group holds its settings, and they go with it. **Update chart**
   then says that loose shapes are left; delete them before you insert the chart
   again.
   **Insert as new** (first entry of the **⋯** menu, shown only while a chart is being edited) puts what the pane now holds on the slide as a second
   chart and leaves the one you were editing as it was; the pane then lets go of that chart, so the next **Insert into slide** does not overwrite it. Ctrl+Z in the pane can bring the pane back to it.

   An update keeps the chart's place in front of and behind your other shapes: a
   callout you put over the chart stays over it, and a shape behind it stays
   behind, even when the edit redraws the chart. (If PowerPoint refuses the move, the redrawn chart lands in
   front of everything, as it used to. The same goes for a slide of more than 5000
   shapes, which is not worth reading twice.)

   If you resized the chart on the slide by hand, an edit that leaves every bar
   and label where it is (a new title, new colours, a restyled outline) keeps
   your size exactly. An edit that has to move or resize a bar or label redraws
   the chart laid out afresh at the size you made it, and the pane's Width and
   Height fields change to match — the alternative was a chart with some bars
   stretched and the edited ones not, reading the wrong value. It is a fresh
   layout and not a stretch, so text keeps its size and the chart can differ
   from your stretched one by a few points. A Width or Height you type in the
   pane wins over a hand resize. A chart resized unevenly, one bar at a time, is
   redrawn at the size in the pane's settings, and so is one whose stacking order
   inside the chart's group you changed (Bring to Front on a single bar or label).
   A chart that stands on the slide as a picture keeps the size you gave it too,
   when an update draws a new picture and when you explode it. Same scale and
   "Insert as picture" keep it as well.
   A chart an earlier version laid out another way keeps your size when it has a title, which is what the size is read from.
   If PowerPoint will not report the sizes of the bars and labels themselves, the
   chart's own outline stands in for them: a resize of more than about 5% is still
   kept, and a smaller one is not noticed. An edit that draws the chart anew, such as another category, makes a new object:
   an animation, a link, an alt text of your own and a rotation or flip you gave the chart are not carried over. A chart drawn with diagonal lines, pie
   slices or arrowheads has no outline to go by, because it cannot be worked out
   from the chart alone — stacked columns with arrows, combo and line charts are
   among them. For such a chart an edit that can be written shape by shape (a new
   value, a moved bar) is written at the size the chart was drawn at, beside bars
   at the size you made it: the half-stretched chart described above. Only an edit
   that cannot be written that way (a new category, a different chart type) is
   redrawn at the size in the pane's settings.

   On PowerPoint for the web a chart that could not be grouped straight after it
   was drawn is grouped a moment later, once its settings are on it; you will not
   see a difference except that the note does not mention loose shapes.

   A chart PowerPoint would not group stays a loose set of shapes, and a copy of
   one made on the same slide (Ctrl+D) carries the original's list of shapes.
   The pane works out which of the two is the original — the one whose shapes sit
   where its own drawing puts them, the copy having been moved — and edits that
   one as usual. When it cannot tell (a copy pasted exactly over its original), it
   edits neither's old shapes. The copy is redrawn without touching the
   original, which leaves the copy's old shapes behind under the new drawing;
   delete them, or insert the copy afresh. The original is never edited by
   accident. The first edit of the original after such a copy also leaves
   its old shapes behind under the new drawing (the copy holds the same
   draw mark, so they cannot be proven the original's); delete them once.
   The next edit is clean.

   Very occasionally PowerPoint draws the chart and then refuses to save its
   settings back onto it. The chart is on the slide and looks right; it just
   cannot be re-opened from the pane. **The pane now says so** instead of
   reporting Done — insert it again if you need to keep editing it, or undo
   (Ctrl+Z) to get back the version that was editable. If PowerPoint would not
   group the chart either, it is loose shapes on the slide, and the note says
   how many: delete them before inserting it again, or select them all and
   group them by hand.
6. **Auto-update chart** pushes every pane edit to the slide live (debounced). On a chart past 100,000 cells (for example 256 series of 4,096 categories) a datasheet edit does not redraw the preview or push it: the pane says *Preview paused for a chart this large; Insert or Update draws it.*; the note goes when the preview draws again, and Update writes the whole, current chart.
   Opening a chart is not an edit: **Edit selected chart**, the banner's **Edit
   it** and **Explode** read the chart off the slide and push nothing back until
   you change something. Writes to the slide take turns: a push, an **Update
   chart** click, **Same scale** and **Explode** never run on the same chart at
   once — the later one waits for the earlier to finish, and the note says so (*Waiting
   for the action before this one to finish.*). A write always goes to
   the chart it started from, even if you open another chart in the pane while
   it runs or waits, and **Explode** and **Same scale (selection)** go to the charts selected when you pressed them. If one of those is gone when its turn comes, nothing is changed and the pane says so. An insert goes to the slide that is
   selected when its turn comes. If the earlier one failed, its error is said again at the
   end of the later one's note, after *The action before it:*. **Explode** on the chart the pane is holding leaves the pane as it
   is, so a change you type while it runs is still there afterwards; the slide
   shows the chart as it was read, so the note says the change has not been
   applied yet, and **Auto-update** or the next **Update chart** puts it on the
   slide. **Explode** of another chart opens the exploded chart in the pane, unless
   you opened another chart, typed into the pane or switched **Insert as
   picture** after pressing it: then the pane stays as you left it. An **Update chart** click that waited behind a push which
   lost the chart (the note says why) does nothing more: it never turns into an
   **Insert**, which would leave a second copy beside the first.
7. Ctrl+Z / Ctrl+Y (or Ctrl+Shift+Z, with Caps Lock on or off) undo and redo datasheet edits (on a Mac the pane's notes say Cmd+Z and Cmd-click where this manual says Ctrl+Z and Ctrl-click), including the rows, columns
   and series colours that go with them; typing in one cell is one step (it ends when you leave the cell, edit the structure or paste), so Ctrl+Z after typing "Revenue" restores the old value in one go; picking a series colour is a step of
   its own (one drag of the picker is one step). Undo keeps the last 100 steps, fewer for a very large chart: every step holds the whole sheet, and a swap of the whole chart (a type pick, a template) holds the chart on both sides of it, so the undo and redo history together are capped at about 64 MB and the oldest steps go first (the latest step always stays). Inside any other text box — the chart
   title, the Agenda box, the Automation JSON box — they undo that box's own
   typing and leave the datasheet alone. On the Elements, Agenda and Automation tabs the
   shortcuts do nothing to the datasheet at all, so they cannot revert data you are not looking at.
   Replacing the whole chart is a step too: picking another chart type, applying a
   template, loading a JSON, pasting a chart link into a tab that already shows the pane and **Edit selected chart** each take the data and options
   in the pane away, and Ctrl+Z puts the previous chart back as it was (type, data,
   options and, for a chart opened from a slide, which slide chart it edits), Ctrl+Y
   the new one as it stood when you pressed Ctrl+Z, with the title, options and boxes you set on it after the
   replacement (and Ctrl+Z again brings back the earlier chart with what you changed on it meanwhile). **Explode** of a chart
   the pane did not hold is such a replacement too. Only one replacement starts a fresh history, because there is nothing
   to go back to: a chart opened from a link when the pane starts.

## Chart types

| Type | Use for | Notes |
|---|---|---|
| Stacked | composition over categories | one unified engine — a simple column chart is a stacked chart with one series |
| Clustered | side-by-side comparison | bar styles: plain bars, lollipop (stem + dot), dot plot, or a two-series dumbbell range |
| 100% | share of total | `100%=` row lets columns fall short of 100% |
| Waterfall | bridges (EBITDA, headcount) | values are deltas; type `e` in a cell for a computed total (a total with nothing before it has nothing to sum, so a value there is the opening level, drawn as a total column of that value; the pane keeps it as one while you edit the value, but not while the cell is blank or a column before it holds a number, nor after a paste that brings another first category; a bare `e` is an empty total); multiple series stack, gains up and losses down from where the column starts |
| Mekko | two-dimensional composition | width ∝ column total; `X extent` row for explicit widths (a column whose width is blank or 0 is not drawn); only positive cells are drawn: a negative or blank cell draws no segment, and the column totals, percentages and widths are of the positive cells only |
| Line | trends | date categories ("2025-01", "Jan 2025", Excel's "Jan-25") space proportionally to time while they run oldest to newest (a list that does not — newest first, out of order, a year-less "28 Dec" then "4 Jan" — is spaced evenly in the order given); forecast periods draw dashed with hollow markers; `decorations.slope: true` turns two-period data into a slope chart (end rails, "Name value" labels both ends, no axis) |
| Area | stacked trends | |
| Butterfly | two-sided comparison (pyramids) | first two series, back to back, one scale (`butterfly.split` stacks more of them on each side); a negative value is a bar of its size on its own side, labelled with its sign |
| Scatter | correlation | `X`/`Y` rows; `Group` colours points; `X line`/`Y line` partitions; `Trend` fits an OLS line labelled with R² and p (the note goes where no point, line or name is, if there is such a spot; a point's name keeps off the trend and the partition lines in the same way, and never stands over a quadrant's name), or a **polynomial** curve (`scatter.trendDegree` 2–4, quadratic/cubic/quartic, at most two fewer than the points and than the different X values, so three X values get the straight line; its R² stands in the first corner of the plot the curve and the points leave free); quadrants shade a 2×2 matrix, and a quadrant's name takes the first corner of its zone that no mark or point's name covers (the top corner it has, the zone's other top corner, then its bottom corners) |
| Bubble | scatter + size | add a `Size` row (the smallest sizes are drawn as a dot that can still be seen); a size legend with reference circles appears automatically, top right unless a bubble, the trendline, the group legend, the colour ramp or a quadrant's name is under it there, then the first of top left, bottom right and bottom left that is clear (the one with least under it if none is), and left out where its circles are too small for their numbers or these could only stand on a quadrant's name; a negative `Size` is drawn as an outline (pale body, solid ring) at the size of its magnitude |
| Gantt | project plans | `Start`/`End`/`Milestone` rows; see [Gantt](#gantt) |
| Combo | columns + line | mark a series with type "line" (with none marked, the last series is the line); secondary axis optional (on the right, or over horizontal bars in a row of its own under the legend); columns can be stacked, clustered, or 100% |
| Pie / Doughnut | simple shares | slices from 12 o'clock, clockwise; only positive cells are slices (a negative or blank cell draws nothing, and the shares and a doughnut hole's total are of the positive cells only); a doughnut is a real ring, so the slide behind its centre shows through; explode slices to highlight; `pie.breakout: [indices]` collapses categories into an "Other" slice detailed in a bar beside the pie (bar-of-pie); a label inside a slice always lies wholly inside it (it is moved within the slice, drawn smaller, or put outside; a name too long for the room is cut with an ellipsis, never the number); an outside label is never printed over a slice (beside an exploded slice it hangs out to the exploded edge, and a name that still cannot be put clear is left out); where outside labels crowd, the largest share keeps its label, a label with no room slides a little along its side with its leader line (never past a neighbour; the line never crosses a label or another line), the labels of such a crowd share one size (no larger than the names inside the slices), labels are dropped only when they still collide, usually the smallest first, and none is drawn under the minimum size |
| Boxplot | distributions | all five `Min`/`Q1`/`Median`/`Q3`/`Max` rows, or raw samples → automatic Tukey whiskers and outliers; suffix rows with `\| group` for side-by-side grouped boxes |
| Radar | multi-dimension profiles | categories = spokes, series = translucent polygons (fills degrade to outline in the live add-in, here and in the stacked and banded forms); keep ≤ 3 series; with no fixed scale the rings follow the data, from zero (or the lowest negative value) up; a blank cell has no point, and the outline goes straight past it. A stacked radar and radial bars stack the positive values only: a blank or negative cell adds nothing, and the rings start at zero |
| Heatmap | value matrices | series = rows, categories = columns, one global colour scale (diverging when data spans zero); marginal row/column totals optional; a blank cell is grey, with a "no data" key beside the colour scale |
| Tile map | values by geography | categories = region codes (US postal / ISO-2 / world regions; `EL` reads as GR, and `UK` as GB, which has a tile on the Europe layout only); the US, EU and Europe layouts are auto-detected when at least 90 % of the codes are on one, World needs `map: "world"` (and a `map` that matches fewer than half of the codes gives way to the layout they name). Of a region listed twice the last number counts, and the pane says which. A category that names no tile is not drawn, and the pane says so under the preview, naming the first few and how many |
| Cascade | stage-by-stage breakdown of a total | categories `"Stage \| Drop label \| Group"`; each bar is a subset of the previous, remainders hang as labelled boxes; a bar too low for text has its name and number over it |
| Funnel | pipeline / conversion stages | centred bands, width ∝ value, conversion % between stages; order values ascending for a pyramid |
| Waffle | one dominant share ("68% of…") | 10×10 unit grid, 1 cell = 1%, filled from the bottom-left; a single category ≤ 100 reads as a literal % with a big-number legend; `100%=` overrides the denominator |
| Treemap | part-to-whole with many items | squarified rectangles, area ∝ value (in two levels, within each group: a group's header and margins take their room first); categories named `"Group \| Item"` nest into two levels (group headers + child tiles); names without a bar beside such ones share one group with no name; a name too long for its tile is made smaller, then cut with an ellipsis, and left out where the tile is too narrow for that |
| Sunburst | a hierarchy as nested rings | `"Group \| Item"` categories → groups on the inner ring, items on the outer ring; names without a bar share one group with no name; a slice too thin for its name is named where the names beside it leave room |
| Violin | full distribution per category | raw samples per column form a mirrored kernel-density shape with a median tick (fills degrade to outline in the live add-in) |
| Candlestick | financial OHLC / price action | datasheet rows `Open`/`High`/`Low`/`Close`, by those names (without them the pane says that nothing is drawn); green when the period rose, red when it fell |

Nine kinds rotate into **horizontal** bars/rows with the "Horizontal (bar)"
toggle: the column family (stacked/clustered/100%), combo, waterfall, Mekko,
boxplot, and line/area (the profile chart, under Options and decorations). The
axes, the labels, the totals, the value bands and the Error/Target marks all
turn with them.

The analytical overlays — CAGR and difference arrows, value lines, callouts,
the grand total and the IBCS variance tier — are drawn only on an upright
chart: they are built around a vertical value axis. The pane offers the toggle on
those nine kinds only; on the other sixteen a `"horizontal": true` in the JSON
does nothing at all, and leaves the chart exactly as it was.

**Axis break** and **Log scale** are ignored on a sideways chart too: its value axis is never broken and
never logarithmic. With Horizontal on, the pane greys out every control a sideways chart ignores (Grand total, CAGR arrow,
Difference arrow, Value line, Axis break and Log scale) and says why in one line under each group that holds one, as well as
on hover; what was set stays in the boxes and applies again when Horizontal is off. In the JSON, those options (and `callouts`
and the `variance` tier) on a `"horizontal": true` chart do nothing.

## The datasheet

- **Row 1** = category headers; **column A** = series names; the corner cell
  shows the heading of a pasted table and cannot be typed in.
- **A wide sheet scrolls inside its own box.** From five data columns on (six with the label column), every column keeps a
  readable width (about 80 px) and the grid scrolls sideways in a box of its own, so the pane itself never does. The row
  labels (column A) and the category row stay in view while you scroll, and the cell you Tab, arrow or paste into scrolls into view.
  Up to four data columns share the width as before.
- **Navigation**: Enter/↓, ↑, and ←/→ at the text edges move between cells,
  Excel-style. Shift+Enter goes up; Ctrl, Alt or Meta with a key, and Shift with an arrow, stay in the cell (caret and selection). **+ Row / + Column** insert at the cursor; **− Row / −
  Column** delete at the cursor: the cell you last clicked, typed in or moved to with Enter or an arrow (Tab only passes through, on the way to the buttons); **⇄ Transpose** swaps rows and columns.
  A transpose that would make more series than a chart holds (256) or more categories
  than it holds (4,096) is refused: the sheet stays as it is and a note says so.
  The CAGR and difference arrow boxes follow the sheet as well: with an arrow unticked, its
  "to category" box names the last category after a column is added or removed or the sheet is
  transposed; with it ticked your chosen categories stay and only the largest number the box
  accepts changes.
  The chart settings that point at a column or a row follow it: a CAGR or
  difference arrow, a callout, a band over categories, the forecast start, a
  waterfall spacer or *of which* group, an exploded or broken-out pie slice, a
  variance pair and a fill-between pair. **+ Column** in front of a column moves
  them along; **− Column** / **− Row** on the very column or row a setting
  points at removes that setting (an arrow cannot lose an end and stay an arrow;
  a callout keeps its text and drops back to the column top when only its
  series goes), and Ctrl+Z puts them back with the sheet — moved by the
  inverse of the edit, so a setting you changed in the panel after it stays. The
  panel's own boxes (the arrows' from and to, the exploded slices) show the moved
  numbers. Label nudges (`labelOffsets`, keyed `label-<series>-<category>` and so
  on) and a butterfly chart's `split` (a count of series on the left flank) follow
  the same edits. A nudge and a fill-between pair count the series the chart draws, so an `Error`, `Target` or
  `Band` row above the data rows (not a series, see the table below) does not move them; a callout, an arrow or a
  variance pair count every row of the sheet. In small multiples each panel draws one series,
  so `label-0-2` is the third label of every panel. The category in a nudge's name is its place as drawn, so a sort or a Pareto ranking renumbers it,
  and an `otherBucket` does the same to the series, by which of them it folds:
  look the nudged labels over after switching one on or off, after adding or removing a row under an `otherBucket`, and after changing a value that ranks them otherwise. **⇄ Transpose** does
  not carry them: they stay as typed, so after a transpose each one names the label or column at the same position, which is
  now a different thing. A label nudge or a callout left behind then sits on another label (when the new chart has that
  position): look the labels over after a transpose, and move the nudge back or clear the setting (a callout in the JSON).
  What the grid cannot hold does survive a transpose: per-point colours and a
  Gantt bar's half days swap with their cells, and a series' own colour, combo
  type, pattern, scenario and remembered stack are parked and come back when you transpose again,
  so there and back leaves the chart as it was (only while the pane holds the chart: not after an export or a re-open).
- **Formulas** (a chart keeps their values and not their text, so a chart opened again from a slide shows numbers): cells starting with `=` evaluate A1-style references,
  `+ - * /` (a leading `+`, as in `=+B2` or `=B2*+C2`, is allowed), exponent literals (`=B2*1e3`, `1E-3`, `2.5e+2`), percent literals (`=B2*10%` is B2 times 0.1; `%` binds tighter
  than `*`), and `SUM`/`AVG`/`MIN`/`MAX` over ranges (`=SUM(B2:E2)`; `AVERAGE` is read as `AVG`); arguments are told apart by commas (not `;`), none left empty, and the decimal sign is a point (`=B2*1.05`, not `1,05`). A formula that gives no number (unreadable, a division by zero, a text cell in it) is a gap in the chart, and a paste or a typed cell that holds one says so. Absolute
  references (`$B$2`, `B$2`, `$B2`) read the cell they name — an index row such
  as `=C2/$B$2*100` works — and **⇄ Transpose** keeps each `$` on the row or
  column it was written on. A
  reference reads a cell exactly as the chart does, so a percent-formatted
  cell (`35%`) counts as 35 and a date cell counts as its day — `=B3-B2`
  over two dates is a duration in days. A range may run past the end of the
  sheet (`=SUM(B2:B999)` totals the whole column), and **⇄ Transpose rewrites
  every reference** so formula cells keep the numbers they had. A formula that
  cannot be answered — a reference to text, a circular reference, a division by zero anywhere in it (`=B2/(C2/D2)` with D2 = 0, `=MIN(5,1/0)`) or a number too large to hold, two values with
  no operator between them (`=1 2`, `=B2 3`: a space separates, it never joins), a
  parenthesis left open or closed twice, or one nested
  500 or more levels deep (parentheses, functions and cells that name cells
  count together) — reads as empty, and the cells beside it are unaffected.
  **+ Row / + Column / − Row / − Column rewrite every formula's references** the way
  a spreadsheet does, so a formula keeps adding the cells it added: after **+ Column**
  in front of C, `=B2+C2` reads `=B2+D2`, and removing an unrelated column no longer
  turns `=D2*2` into a reference to its own cell. `$` anchors move too (they only
  matter when you copy). A range grows when a row or column is inserted inside it and
  shrinks when one of its own is removed. A reference to a row or column that was
  removed becomes `#REF!` (a range with nothing left, likewise), which reads as empty
  until you correct it. The rewrite is part of the same undo step as the row or column
  itself: Ctrl+Z puts back the cells and the formula text together.
  Formulas have a work limit as well: a formula longer than 1,000 characters
  reads as empty, and one pass over the sheet has a work budget of about three
  million units: a cell read for the first time, a range's cells and the length
  and depth of a long formula's text all count (an ordinary formula, such as a
  total or a share, costs next to nothing; ten thousand cells of a thousand
  characters of `+-+-` or `((((` cannot use more than the budget). Once a pass
  has used it up, the formulas after that point read as empty. A datasheet's own row and column totals stay far inside it; a chart
  from outside (a template, a link, an imported file) cannot freeze the pane
  with a few hundred large ranges.
- **Blank rows split stacks**: in a stacked chart, series separated by a
  blank row form side-by-side sub-stacks (clustered-stacked). On such a chart the mean line, the CAGR and difference arrows, error bars and a callout without a series all speak of the tallest sub-stack of each category (the one the axis is scaled to), and a callout naming a series points at that series' own sub-stack. On a clustered chart the mean line and the two arrows read the tallest bar of each category, also when the column totals (the sum) are printed over the columns.
  A chart from JSON whose series are listed another way (by product, with the
  stack by region) opens in its own order with no blank rows, and the pane remembers which series stack together; a blank row you put between two series
  takes over from that. A 100% chart is one column per category whatever the blank rows say.
  Only a row that is blank all the way across is a separator. A series that has
  no name and no values in range is written as a row whose name cell is `""`
  (two double quotes), which reads back as that unnamed, empty series and keeps
  its place and colour; type `""` in the name cell to make one yourself. After **⇄ Transpose** that
  cell is in the header row, where `""` reads as an unnamed category.
- **Dates**: ISO (`2026-01-15`), the year-first dotted form of Korean, Hungarian and Japanese Excel, only as Excel writes it (`2026.01.15`, `2026. 1. 15.`, `2026.1.15.`, with a time of day and an offset after it if you like: `2026. 01. 15. 08:00 +02:00`); `2022.3.20` is a version number and a label, and `2026.01` a number; `2026 01 15` is a date too, `15.01.2026`, and `Jan 2026` parse as
  calendar dates for Gantt timelines and time axes (a weekday followed only by numbers, `Mon 1`, `Mon-1`, `Mon 1, 2`, `Mon 100`, is a label, not a date; `Mon 15.01.2026` and `Mon, 2026-01-15` are dates). A date written as three numbers with
  slashes, hyphens, dots or spaces, optionally followed by a time of day
  (`15/01/2026`, `15-01-2026`, `15.01.2026 08:00`, `15 01 2026`), is read by one
  rule:
  - **One possible reading**: that one. `15-01-2026` and `01-15-2026` are both
    15 January, because 15 cannot be a month, and `03/03/2026` is 3 March
    whichever way round it is read.
  - **A dot puts the day first**: `03.01.2026` is 3 January, with or without a
    time after it, in every locale.
  - **Both numbers could be a month**: `03-01-2026` is 3 January in Europe and
    1 March in the US. It is read day first only when the chart's locale writes
    the day first (`numberFormat.locale` of `da-DK`, `de-DE`, `en-GB` and the
    like), which settles the dates in a Gantt row of a JSON config and dates
    used as categories. Otherwise it
    is refused rather than guessed at: a data cell reads as empty, and a category
    is a plain name. A month-first
    locale such as `en-US` does not settle it, and no locale settles a data cell
    typed in the datasheet. Write `2026-01-03` or `03.01.2026` to say which
    you meant.
  - **A two-digit year** (`03-01-26`) follows the same rule, except that a
    day-first reading is never "the only one": `15/01/26` could also be 26
    January 2015, so it needs the locale too. The century comes from a pivot:
    `00`-`49` are 2000-2049 and `50`-`99` are 1950-1999 (`03-01-49` is 2049, `03-01-50` is
    1950). A month-and-year label such as `Jan-24` or `Jan/24` pivots at 30 instead, as
    Excel does: `00`-`29` are 20xx and `30`-`99` are 19xx (`Jan-29` is 2029, `Jan-30` is 1930).
  - **A dotted date with a two-digit year** (`15.01.26`) is never read as a date: that
    shape is a version number (`1.2.26`). Write the year in full, `15.01.2026`.

  A year first (`2026/01/15`, `2026-1-5`) has one reading and is always fine. A year written with four digits is read as written, so `0001-01-01` is year 1 and not 1901; only a two-digit year follows the pivots above. A
  day that does not exist in its month (`04/31/2026`, `2026-02-30`, `2026-2-30`,
  `Feb 29 2023`) reads as empty rather than being moved into the next month. Digits alone are a date only when they start with a year in full or have all
  three parts, and with spaces for separators the year must be in full: `1/2`, `1:100`, `5 12` and `10 20 30` are not dates, and read as empty.

  A month in words (`Jan 2026`, `5 March 2026`, `Mon, 5 Jan 2026`, `5-Jan-2026`) is read by the add-in
  itself, with English month names only (`5. marts 2026` is text and the pane says so: write `05.03.2026`), so it is the same date on Windows, Mac and the web; only a spelling too odd to list (`Jan.5.2026`,
  `Jan 5 0001`) is left to the browser.

  **A date with no year** (`15 Dec`, `Mar 1`) is placed in 2001, the year the browser's
  date reader assumes. Several of them compare correctly inside one calendar year, but
  across New Year they do not: `10 Jan` reads as 11 months BEFORE `15 Dec`, so a Gantt
  or a line spanning December to January is drawn in the wrong order. Write the year
  (`15 Dec 2025`, `10 Jan 2026`) whenever the data crosses one.

### Special rows (magic series names)

| Row name | Effect |
|---|---|
| `100%=` | per-category denominators for 100% charts. The `=` is part of the name: a series called just `100%` (or `100 %`) is an ordinary series, so a row labelled `100%` pasted from Excel is a series, not the denominator |
| `X extent` | Mekko-with-units column widths |
| `X`, `Y`, `Size`, `Group`, `Color` | scatter/bubble coordinates, bubble area, point groups, a value that colours each point on a scale |
| `Radius` | pie (not a doughnut, nor a pie with a breakout): how far out each slice reaches |
| `Open`, `High`, `Low`, `Close` | candlestick: the four prices of each category |
| `X line`, `Y line` | scatter partition lines |
| `Trend` | OLS trend line with R² and p-value |
| `Error`, `Error+`, `Error-` | read by the stacked, clustered, line and area charts (in any other kind, a waterfall included, the row is an ordinary series): error bars at the column total / line point (clustered: the tallest bar; clustered-stacked: the tallest sub-stack) (symmetric or asymmetric); the axis widens to the ends of the whiskers and a total or point label stands above a whisker's upper cap, not struck by it. Not a series: a stack of OK / Warning / Error counts loses its Error row, so the pane says so under the preview (*The row "Error" is drawn as error bars, not as a series. Rename it to draw it as a series.*) and lists no colour picker for it. A bump chart takes these rows out and draws nothing for them, its axis counting ranks, and the pane says so under the preview. A chart whose only rows are Error / Target draws them as ordinary series |
| `Target` | read by the stacked, clustered, line, area and waterfall charts (a bump chart draws no target marks or error bars; in any other kind the row is an ordinary series); the pane names it under the preview the same way, as target marks. Each value is a bullet tick across each column — or across each bar with **Horizontal** on, which is how a bullet graph is usually drawn; a total or point label the tick would strike stands above it (beyond it, sideways), as above a whisker; a bar's own number moves off the tick, into the longer part of its bar or past the end of a short one; on waterfalls also a gap-to-target segment (hatched in the preview, grey with an edge in PowerPoint), with "Gap" and its size over or under it, or beside its bar on a horizontal chart (the size alone where there is little room); a bar's number moves out from under the hatching |
| `Band low`, `Band high` | plain line charts (no slope, bump or sparkline), when both rows are there: shaded confidence/uncertainty ribbon. On an area, slope or bump chart, a sparkline, or with only one of them, the row is taken out and draws nothing (nor does a second row of the same name), and the pane says so under the preview, as for Error and Target (*The row "Band low" is not drawn: …*) |
| `Min`, `Q1`, `Median`, `Q3`, `Max`, `Mean` | boxplot five-number summary (+ mean marker) |
| `Outlier <n>` | extra boxplot outlier dots |
| `Start`, `End`, `Milestone`, `After`, `Today`, `Holiday`, `Bracket <label>` | Gantt — see below |
| `% Complete`, `Baseline start`, `Baseline end` | Gantt progress fill and plan-vs-actual ghost bars; a task with only a baseline is planned and not started |
| `Column <label>` | Gantt: a numeric table column beside the task labels (cost, FTE, days) |

### Gantt

`Start`/`End` values (numbers or dates) become bars; `Milestone` circles;
`After` (or `Dep`, `Dependency`: 1-based row number, not of a section header) draws dependency arrows (insert or remove a task column in the pane and those numbers follow their tasks); `Today` a dashed red
line; `Holiday` shades dates; `Bracket <label>` spans an annotation. A chart too low for all its bracket rows leaves some out: they take at most a third of its height, though one row is always drawn.
Category cells support `Activity | Owner | Remark` columns, a leading `>`
for indenting, and section-header rows (no Start/End). Calendar timelines
pick weeks (with weekend shading), months, quarters or years automatically.

A config whose dates are epoch days with a fraction (`19723.5` for noon on 1 January 2024) opens in the datasheet as its day (`2024-01-01`), because the grid
only writes whole days. The pane remembers the fraction and writes it back unchanged on Insert or Update chart, so opening a chart and applying it does
not move its bars. The fraction is kept only while the cell still shows that day: type another date and the cell is read as typed (retyping the same day cannot be told from leaving it).

`% Complete` is read in one unit per row. If any value in the row is above 1
the whole row is percent, so a typed `1%` fills 1% of its bar. If every value
is between 0 and 1 the row is fractions (0.4 is 40%). The `%` sign is dropped
when the cell is read, so a row that holds only `1%` — or only values at or
below 1 — cannot be told from fractions and reads 1 as complete; put one value
above 1 in the row, or write it as fractions, if that is not what you mean.

**Waterfall "of which" columns** (`waterfall.detailGroups: [{ of, indices }]`):
break one step of a bridge into its parts, in line with the rest. The detail
columns decompose that step's delta starting from its own base, and sit OFF the
chain — they carry no running total, so every later total and the final one are
unaffected no matter what the parts add up to — while the dashed connector
steps over the whole group to the next real column, and a detail's number
stands on the side of it where it is not struck. Name the parent (`of`), a
column before its details; the engine never guesses it, and a member whose
parent is no such column is an ordinary step. If the parts don't sum to the parent, you get exactly
the bars you typed — nothing is reconciled behind your back.

**Combo marker series** (`type: "marker"` on a combo series): draws the points
without a connecting line — a benchmark, target or consensus that belongs to
each category rather than to a trend. Keep it on the columns' own scale: on a
`secondaryAxis`, or under `combo.lineAxes: "independent"`, the marks would be
measured against a different axis than the columns they benchmark, which is
the one thing the mark is for. `pareto` keeps only the first bar series and its cumulative
line, so a marker series does not survive it.

**Overlap relief** (`scatter.spread: "x" | "y"` on scatter/bubble): when markers
cover each other, SSF Charts can nudge them along ONE axis you name — the other
stays exact. The shift is hard-capped (`scatter.spreadLimit`, in that axis's
own units; 2% of the range by default) and the cap is printed in the footnote,
so the chart discloses its own approximation. It is ignored under `quadrants`:
a nudge must never move a point across a quadrant line. Both axes carry data,
so SSF Charts will not move a marker freely in 2D — that would corrupt two
readings at once.

**Marker symbols** (`scatter.markers` on scatter/bubble): give each `Group` a
point shape — `["circle", "diamond", "triangle"]` makes group 1 circles, group
2 diamonds, group 3 triangles, cycling if there are more groups than shapes.
Shape carries what colour cannot: a printed deck is often greyscale, and ~8% of
men cannot separate red from green, either of which flattens a palette back to
one group. The legend draws the shapes, so the channel is always explained —
including alongside a `Color` row, where colour means something else. Shapes are
area-matched to the circle they replace, so a bubble's "area tracks Size"
survives: without that a group drawn as stars would read as a quarter the
magnitude of the same value drawn as squares. Available: `circle`, `square`,
`diamond`, `triangle`, `plus` — all PowerPoint preset geometry, so they stay
filled and editable in the deck, and each reproduces its
preset exactly, so the preview and the deck agree on the ink. (A five-point
star and an X are deliberately absent: their presets reshape themselves in
ways the preview cannot reproduce, which would make the preview disagree with
the deck and quietly break the area match.)

**Heatmap sign marks** (`heatmap.symbols: "sign"`): draw a `+` or `−` in each
cell. A diverging heatmap states its direction in hue alone, and hue is what a
greyscale printer takes away: on the default palette the strongest positive
and the strongest negative land about 1.1:1 apart in grey, which is to say
the same tone. A palette chosen for contrasting lightness fares better, but
the two ends of a diverging ramp are the same distance from white by
construction, so the collapse is the rule rather than the exception. Marks are drawn only where the cell has no value label,
since the label already prints the minus sign; that makes them matter most
under `sizeEncode`, which suppresses labels entirely and leaves colour as the
only sign carrier — and on calendar heatmaps, which never draw labels at all.
A cell of exactly zero gets no mark: the scale already paints it the neutral
midpoint, and zero has no sign to state. The option is inert on one-signed
data, where every mark would say the same thing. Not up/down arrows: an arrow on a matrix of KPIs
reads as movement against last period, a claim SSF Charts does not check.

**Marginal histograms** (`decorations.marginals: "x" | "y" | "both"` on
scatter/bubble): distribution bars in a gutter along the top and/or right
margin — where the points bunch up, beside the chart that shows how they
relate. The bins subdivide the axis's own ticks, so every tick is a bin edge
and a bar can be read straight against the scale next to it. The gutter takes
real space, so the plot shrinks; on a chart too small to give any away, the
marginals are dropped instead.

Set `gantt.lanes: "owner"` to regroup the tasks under one header per owner
(the middle part of an `Activity | Owner | Remark` category). It is opt-in
because a plan's row order IS the plan — nothing regroups behind your back —
and it groups rather than sorts: inside a lane your rows keep the order you
wrote them, unowned tasks stay together at the end under a header of their
own ("Other", or an owner of that name, who then comes last), so they never read as the last owner's work or count toward
that owner's summary bar, and `After` dependencies are renumbered so the
arrows still join the same tasks. To control the
grouping yourself, leave `lanes` out, type a section-header row and indent its tasks with `>`
(with `lanes` on, a typed header is an unowned row and goes to the end with the others).

**Resource capacity vs load** is a different chart, not a Gantt option: make a
stacked column chart with the weeks as categories and one series per task, and
add a `Target` row for the capacity line. A load histogram needs a value axis,
which a timeline does not have.

Set `gantt.workdays` to make a bar's LENGTH mean working days rather than
elapsed days: a Mon→Mon task reads as 5 units, not 7, and weekends stop
inflating every bar. `true` is Mon–Fri; pass ISO weekday numbers for a custom
week (`[7,1,2,3,4]` = Sun–Thu). `Holiday` rows come out of the scale as well,
and weekend/holiday shading switches off — those days have no width left to
shade. Calendar timelines only.

`Column <label>` adds a numeric table column between the task labels and the
plan — the MS-Project look — right-aligned under `<label>` as its heading. Use
one row per column (`Column Cost €k`, `Column FTE`): each resolves its own
precision from its own values, so money and headcount don't share decimals. Put
the unit in the label. Section-header rows show whatever value you type in
them; nothing is summed for you. Unlike `Remark`, these align and format. A column
is never cut: its figures shrink to fit, and a column that cannot hold them at a
readable size, or no longer fits beside the plan, is left out.

## Options and decorations

The *Decorations* section organises these into five collapsible groups — **Labels**,
**Axes & scale**, **Analysis**, **Layout**, and **Colours & style** — each with a
count of how many of its options are currently on. **A control is shown only on the
kinds that read it**: a box that would change nothing on the chart in front of you
(Gridlines on a pie, Axis break on a line, Axis scale on a scatter, Column totals on
a 100% column) is not in the panel, and a group none of whose controls apply is not
shown. The same fields in JSON are accepted and kept, and are ignored by those
kinds. A combo's column controls (totals, connector lines, value line, segment order, axis break) follow what its
columns are drawn as. Controls that need the right data to show a difference stay: the number
formats on a violin or candlestick (they print numbers once the value axis is on), a
grouped box plot's Series labels, a glyph tile map's, a stacked waterfall's, a clustered combo's log scale. So do Value axis, Datamark axis and
Gridlines on the four charts only the JSON box can ask for that draw no value axis: a line drawn as a slope, a bump or a sparkline, and a combo on
Marimekko columns.

- **Toggles**: Segment labels (a column or bar segment too small for its label
  hides it; a line's point labels are never hidden for size (except on a sideways line
  chart, where they shrink to the pitch of the rows, are left out below a readable size, and with date categories
  one that would print over a close date's number is left out): they keep their size and
  move out of each other's way where the frame has room (the lower line's number goes under its own point, and
  above the stack only where there is no room below; so does a number that would stand on another line's marker;
  a pack of close lines is numbered under the pack, in the order of the lines; where the points of a line chart stand closer than a
  number is wide, a number steps under its point or over its neighbours where a clear spot is near, as does one at a dip
  that its own line would strike; a combo's numbers of close lines are kept
  apart the same way, one that no clear spot holds is left out, and one at a dip goes under its point where the place there is
  clear),
  and one is left out only where it would stand outside
  the chart; in a very small frame, such as 120x90, they can still overlap), Series labels, Column totals, **Grand total** (one label at the top-right of
  a stacked/clustered column chart summing every category total — think-cell 14;
  independent of the per-column totals), Category labels, Value axis, Gridlines,
  **Connector lines** (joins stacked-segment boundaries between columns),
  **100% = note**, **Datamark axis (ticks only)** — Tufte-style tick dashes
  with no axis line, under the plot on a sideways chart and under both halves of a butterfly. A Marimekko draws no value axis, so Value axis, Datamark axis and
  Gridlines are not offered for a Marimekko.
  **Category labels** switches off the category names of every kind that
  prints them on an axis, gutter or perimeter: the column kinds, line, area,
  waterfall, Marimekko, butterfly, combo, radar (and radial bars), box plot,
  heatmap, cascade, funnel, violin and candlestick. Kinds whose names ARE the
  marks (pie, doughnut, scatter, bubble, Gantt, tile map, waffle, treemap,
  sunburst) ignore it, and the pane does not offer the box there; pie, doughnut, scatter and bubble leave the names out through
  **Label content**. A sunburst whose categories are grouped (`Group | Item`) prints names and no values, so its **Decimals**, **Suffix** and **Thousands separator** are greyed out with the reason while it is grouped; what you typed in them is kept and works again on flat categories or another kind. **Series
  labels** switches off the series names, headers and legends: the column
  kinds, line, area, Marimekko, butterfly (headers and split legend), combo,
  radar, waffle, a grouped box plot's group legend, a stacked waterfall's series legend (the total bars have no entry) and a tile map's glyph
  legend; a series with no data at all is named nowhere — not in the gutter, not in a
  legend; kinds that show one series, or none by name, ignore it, and the pane
  does not offer the box there. A series name too long for the margin at the right is drawn on two lines where that keeps it larger. Beside clustered columns, and stacks side by side, each name has a chip of its series' colour. **Segment
  labels** is honoured by the waterfall and the cascade as well (the waterfall's
  total bars follow **Column totals** where it is set, and **Segment labels**
  otherwise; the pane's **Column totals** box on a waterfall shows which of the
  two the chart is drawing, so one click always changes it).
  **Column totals** and **Grand total** take room above the plot only on a kind
  that prints them: the stacked, clustered and combo columns (the grand total
  upright only) and the Marimekko, whose totals are always on. A 100% column,
  line, area, box plot, violin or candlestick prints neither, so
  ticking the box there changes nothing about the chart, not even its margins. A
  CAGR or difference arrow still takes its own room on every kind that draws one.
- **CAGR arrow** and **Difference arrow** between two categories (the
  difference arrow can compare totals, one series' level, or start from a
  value line).
  The difference arrow reads in the direction you set: *from* 2 *to* 1 is the
  change from category 2 to category 1 (50 → 100 prints "+100%"), and the head
  points the way the number went. From a start of zero or less the change is printed as an amount, as there is no percentage of it. Otherwise it is in whole percent, with as many more decimals (to three) as a small one needs
  not to read "0%": 1000 → 1004 prints "+0.4%". The arrow itself always stands beside the
  later of the two categories; when it points back at an earlier one, a dashed
  level line runs from its tip to that column as well. On 100% stacked charts
  (column heights are shares) and Marimekko charts, only the caption is drawn,
  and the growth arrow lies level. Where a series is named (`series`), both read
  that series' own numbers (the difference arrow on stacked, clustered, 100%, Marimekko, line, area and combo
  charts; elsewhere it reads the totals). On a clustered chart the arrows read the tallest bar of each category, also when the column totals (the sum) are printed over the columns.
  The caption stands right of the arrow; where the next column, candle or text is there it takes the first clear place: right of the arrow at other heights, then left of it at each height, then past its head or its tail. On a combo with a second axis it may then take the place of one of that axis's numbers, which is left out. It stays put where none is clear.
  On a line or area chart with series names at the right, an arrow at the last category pushes the names out past the arrow and its caption (on a small chart, where the caption would take over a quarter of the plot, only the arrow's own width, and the caption then stands over or under the arrow's end). Beside columns the names come after the arrow. With no arrow drawn the caption stands over the later column, above its total.
  Where a column between the CAGR arrow's two ends stands taller than they do, the plot gives up the room the arrow needs to pass
  over it (at most a fifth of the chart's height). A chart whose axis maximum is set, by you or by Same scale, keeps its plot, so its columns still compare
  with the others'; the row over the plot that the arrow stands in is kept there even when no arrow can be drawn. The arrow passes over the axis title as well;
  on a chart whose maximum is set the title stands over the arrow's row, or, on a chart too low for that, where it does without an arrow.
  The CAGR arrow's caption takes the nearest free place along the arrow, clear of other text, the columns and the value lines.
  Its "p.a." is per year. When every category is a plain calendar
  year (1800 to 2200, rising: 2018, 2020, 2025) it divides by the difference of
  the two years. On a line chart whose categories are dates it divides by the
  calendar time between them (2019-01-01 to 2020-01-01 is exactly one year) when
  that is at least a year; a shorter span is not annualised by date, because a
  week's growth taken to the 52nd power is not a rate. Any other chart, and any
  shorter span, counts the categories between the two ends. A label such as
  "1500" is not a year, and a rate that is not a finite number prints "CAGR
  n/a". The arrow reads from the earlier category to the later whichever way
  *from* and *to* were set, and a category sort (or a Pareto ranking) moves where
  it stands, not what it says: the number of periods is counted between the
  categories as you authored them, so sorting by value never changes a growth
  rate (the difference arrow keeps the direction you set, sorted or not).
- **Value line**: at the mean (drawn as "Ø") and/or fixed values. Only the stacked, clustered, waterfall, line,
  area, combo, boxplot, violin and candlestick charts draw one; the 100% stacked, Marimekko, scatter and the other kinds
  draw nothing for it. The value axis grows to hold a
  fixed value past the data, unless you set that end of the axis yourself (**Axis scale**) to a value the chart can use: then the line stands at the axis' end. Its number stands at
  the left end of the line; where a column is under it there, it takes the first gap between two columns, or the space
  past the last, and with none wide enough it stays on a plate in the chart's background. A line with others close above and below it,
  or one of two close together at the top of the chart, has its number on the line itself, which it breaks. A fixed value
  shows the decimals you typed, up to three (more where a very small one needs them to show a digit), unless you set the
  decimals. The mean is
  of one number per category that has data: a stacked column's or area's total, the tallest bar of a cluster, the first
  line's value, a combo's columns (its lines do not count, and a combo with none has no mean line), a waterfall's running level (not of a spacer, an empty step or an "of which" column), a candlestick's close, a violin's or box plot's median (with groups, the highest of the category's): an empty cell is left out of it, not averaged
  in as a zero. The arrows above follow the same rule — one is not drawn to or
  from a category with no data, because an empty cell is not a zero to compare
  against.
- **Segment order**: sheet / reversed / ascending / descending. Read by every
  kind that stacks series: the stacked, clustered and 100% columns, the combo's
  columns, the Marimekko (its column segments) and the stacked area (its bands).
  Ascending and descending rank the series by their value in EACH category, so
  the order can differ from one category to the next; the legend and series names
  stay in datasheet order.
- **Log scale** (upright clustered columns, lines, and a combo over clustered columns; a Pareto only with `combo.columns: "clustered"` in its JSON, or split into small multiples, which draw no Pareto): each step of the value axis is ten times
  the one before, and it runs from one whole step to another, also where a minimum or maximum typed into **Axis scale** lies between two. It has no zero, so a value of zero or less has no height on it: a line has a gap there, a dot, lollipop or range chart draws no point, number or arrow there, and a target or value line is not drawn. A chart with
  nothing over zero keeps an ordinary axis (a combo chart goes by its columns).
- **Axis scale** min/max pinning (an end set alone that no value fits in, a minimum at or over the highest value or a maximum at or under
  the foot of the axis, is not used, nor a minimum equal to the maximum, nor zero or less on a log scale, and a line under the preview says so when no end is left) and **Axis break** (compresses an
  out-of-scale range, clearly marked; a logarithmic axis is never broken, and the boxes are greyed while the axis is
  logarithmic; a column's total and a bar's number stand clear of the break's
  lines, and a label a bar has no height for beside the break is left out). The numbers typed into these two and into
  the Value line box (a comma list, `50, 100`) are read in the *Labels* locale:
  with a decimal-comma locale (da-DK, de-DE, fr-FR) `3.000` is three thousand
  and the Value line list is separated by semicolons (`1,5; 2,5`); in en-US
  `3.000` is three, and the axis boxes read `1,500` as fifteen hundred. The
  Value line box is different: it is a LIST, and in en-US a comma separates
  entries, so `1,500` there is two lines, at 1 and at 500 (and `50,100` is two
  lines, not fifty thousand one hundred). Type `1500`, or separate with a
  semicolon, to mean one line at fifteen hundred. A number with only one
  reading (`0,5`, `1.25`, `1.234,5`) is read the same in any locale in the axis boxes.
  A locale that groups other than by threes is read in its own grouping: with *Labels*
  set to en-IN or hi-IN, `1,00,000` is one lakh (100000), where in any other locale it is
  refused as not a number. That reading applies to the Axis scale and Axis break boxes only: in the
  Value line box a comma still separates entries (a lakh `1,00,000` is three lines, at 1, 0 and 0), so type
  `100000`, or separate the entries with semicolons, to mean one line at a lakh.
- **Axis title** (`valueAxisTitle`) — a *short* unit at the top of the value
  axis: "€m", "%", "$m (log)". It stands on a line of its own over the top
  number, which the plot makes room for while it keeps half the chart's height. It is drawn at no more than 40% of
  the chart's width and anything longer is clipped. Put the explanation in the
  title or the footnote; this is a unit, not a subtitle. On a chart too short to
  hold both it yields to the title — see *Chrome yields to the title* below.
- **Labels**: decimals / suffix ("€m") / locale (1.234,5 for de-DE — it sets how
  the numbers are written; month names and words such as "Today" stay English;
  a chart that carries another locale, `en-GB` or `de_DE` say, shows it in the
  box — `de_DE` as de-DE, `en-GB` as an entry of its own — and keeps what it
  says until you change the box). A decimals count you set is also the finest
  step a value axis takes: with 0 decimals the gridlines fall on whole numbers,
  so two of them never carry the same label (on "auto" the axis adds decimals
  instead). On "auto", a chart whose values are all whole shows no decimals (a number under ten worked out from them, such as a median of 2.5, keeps its fraction), one with a fraction shows one where its largest value is under ten and none from ten up, values under 1 widen the decimals until the largest shows two
  significant digits, down to twelve decimals (1e-12), so a value of 3e-9 reads
  0.0000000030 rather than a plain 0, matching the axis (on a **Log scale** a value under 10 that is not whole keeps two digits of its own, also beside values in the hundreds); a percent label of a
  drawn part widens the same way and never reads 0%,
  **Thousands separator** (`numberFormat.grouping`, ticked unless the chart says
  `false`: untick it for numbers that are not quantities, so a scatter whose X
  values are years reads 2015 … 2018 on its axis and beside its points, not
  2,015 — it covers axis ticks, value labels, totals and point labels, and
  every chart that is not unticked is unchanged),
  and **label content** — any combination of value, %, series, category. A
  line's points (plain, sideways or a combo's) read it too; a share belongs to a
  column, not to a point, so a line whose content has nothing else to print (just
  `%`) keeps its value.
  A scatter or bubble point's value label is its `(x, y)` pair, joined with a comma
  (`(12.0, 30.0)`) and with a semicolon where the locale's decimal mark is itself a
  comma (`(12,0; 30,0)` in `de-DE`), so the pair cannot be misread as four numbers.
  A column's `%` is the share of its positive total; where a category holds several stacks side by side, of the segment's own stack.
  Label content is read by the column kinds, line, combo, Marimekko, pie,
  doughnut, scatter, bubble, **waterfall** (`%` is the share of the opening
  bar; each label keeps its own sign where that bar is a loss), **butterfly** (`%` is the share of the row over both flanks) and
  **funnel** (`%` is the share of the first stage); area, Gantt, box plot,
  radar, heat map, tile map, cascade, waffle, treemap, sunburst, violin and
  candlestick have no per-cell value label to rewrite and ignore it, and the
  pane does not show the **Label content** control for them.
- **Footnote / source** — every good chart cites its source; renders
  bottom-left.
- **Explode slices** (pie/doughnut, not a semi-circle gauge, whose arc stays whole): the slices' numbers, counted from 1, separated by commas, semicolons or spaces (`1, 3`).
- **Stepped line/area** (`decorations.stepped`: `"before"`, `"after"` or `"center"`): draws a
  staircase instead of sloped segments — good for rates that hold then jump. In an
  area the last value (`"before"`: the first) is held for half a category, so every value has its place.
- **Area with negatives**: area charts stack positives above the zero
  line and negatives below it, so P&L-style series that go negative dip
  under the baseline instead of being clamped to zero.
- **Scatter trajectory** (`decorations.trajectory`): connects scatter/bubble points in
  row order with a direction trail (Gapminder-style path over time). A point's name goes to a side the trail
  does not cross where there is one.
- **Continuous colour** (`Color` row): colours scatter/bubble points on a
  sequential ramp by a numeric value, with a gradient legend — a third
  variable beyond X/Y (and Size). The ramp starts at a tint that still shows on
  the slide, a light or a dark one.
- **Smoothed lines** (`decorations.smooth`): draws line charts as smooth curves instead
  of straight segments.
- **Waterfall spacers** (`waterfall.spacerIndices`): blank grouping gaps that split a
  long bridge into sections; the running total and connector bridge across. A step of
  zero or a blank draws no bar, and the connector runs across it too.
- **Gantt summary bars** (`decorations.summaryBars`): a capped summary bar on each
  section-header row spanning its child activities' min start → max end.
- **Notched boxplots** (`boxplot.notch`): pinch each box at the median confidence
  interval — non-overlapping notches flag a significant median difference. The live add-in draws
  a notched box as its outline.
- **Radar band** (`decorations.radarBand`): shade the peer min–max envelope and draw the
  last series on top — a "peer range + us" competitive profile.
- **Other bucket** (`otherBucket`): collapse a long tail of stack segments
  into one "Other" series, keeping the largest few. A series called "Other" already
  goes into it, as a category of that name goes into a pie's "Other" slice. Each stack of a
  clustered-stacked chart is folded by itself; small multiples ignore it.
- **Calendar heatmap** (`heatmap.calendar`): lay a daily date series out as a
  weekday × week grid with month labels (contributions view), each year's first with the year where there are several. Only the first
  series is drawn, and the colour scale follows it alone. Of a day listed more than once
  the last value is drawn, and the pane says so.
- **Butterfly stacked flanks** (`butterfly.split`): stack more than one
  series on each side of a butterfly chart. The series legend above them wraps
  onto more rows when the names do not fit one, and is left out when the room
  for it would leave the bars no plot.
- **Radar per-spoke scales** (`radar.perSpoke`): normalise each spoke to its
  own maximum so mixed-unit KPIs compare by shape. A spoke with a negative value
  starts at its lowest value, not at 0. **Axis scale** is not offered there.
  Radar bars and a stacked radar ignore per-spoke scales and share one scale, so
  **Axis scale** is offered for them.
- **Missing-data bridge** (`decorations.bridgeGaps`): connect a line (also a bump chart's or a combo chart's line series, not a slope chart's or a sparkline's)
  straight across missing (null) points instead of breaking it; a smooth line breaks.
- **Floating segments**: a stacked-column series with `color: "transparent"`
  reserves its space without drawing, floating the bars above it.
- **Combo base modes** (`combo.columns`): put the lines over a waterfall
  bridge or a Mekko as well as stacked / clustered / 100% columns.
- **Combo independent line axes** (`combo.lineAxes: "independent"`): give each
  line series its own scale so unlike-unit KPIs share one chart.
- **Combo label priority on a tight frame**
  (`decorations.tightLabelPriority: "columns" | "line"`): a short chart can be
  too small to carry both the column totals and the line's point labels — the
  two collide when a column total and a line value fall at the same height, and
  on a 60pt-tall frame neither has anywhere to move. `"columns"` (the default)
  keeps the totals; `"line"` keeps the point labels. Only labels still
  overlapping after the de-collision pass are dropped, so a chart with room
  keeps both and nothing changes at ordinary sizes. A column total the line (or its marker) runs
  through is lifted above the line and above the line's own number when that is within about three font sizes of
  its column (four where the line runs through its digits) and clear of the title and the legend; otherwise it stays. Sideways the total moves to the right, past the line, the marker and the line's number, up to 6 font sizes and inside the frame.
- **Hex tile maps** (`tilemap.shape: "hex"`): draw the cartogram with
  hexagonal tiles instead of squares.
- **Tilemap mini-glyphs** (`tilemap.glyph: "bars"`): a mini bar chart per
  region from a multi-series datasheet. The series legend under the grid wraps
  onto more rows when the names do not fit one, and is left out when the room
  for it would cost the tiles their bars. A chart too small for the bars is drawn
  as a plain map of the first series.
- **100% charts with negatives**: `stacked100` shows negative segments
  below the zero line instead of clamping them away.
- **Semi-circle gauge** (`doughnut` + `pie.semi`): a half-doughnut scorecard. When
  it has slice labels, the arc starts below a band tall enough for a full-size
  label, so a label for a slice near the top never sits on the arc and two labels
  on one side are never drawn onto each other. A gauge with no slice labels, or
  one too short to pay for the band, keeps the old tighter layout. A name is
  shrunk to the room between its arc and the frame's edge, to 8pt at the least; below that the name is
  cut with an ellipsis and its percentage kept (a breakout bar's names too, from 5pt), and the label is dropped only if not even that fits; the centre total wins where they meet. A name that is
  dropped takes its leader line with it. On a gauge names do not move: where two on one side stand too close, the
  smaller share's is left out.
- **Small slices** (pie, doughnut, gauge, breakout): a drawn slice whose share is
  positive but under 0.5% is labelled with one decimal ("0.3%"), as the waffle
  does, instead of "0%"; a share too small even for that ("0.03%", "0.001%") gets
  decimals added until a nonzero digit shows, up to three (a share under 0.0005% still prints "0.000%"). A share just under the whole gets them too, so it does not read "100%" beside another (past 99.9995% it still does). A true zero draws no
  slice and no label. A tiny slice's label is left out when it would collide with a
  neighbour's. On a pie or doughnut two names that stand too close slide a little along the side first, with a leader to
  each, also where they would fit but too small to read (under 8pt).
- **Pareto** (`pareto`): sorted bars + a cumulative-% line (80/20 view). The line and
  its axis read as percent whatever unit the bars carry; its name, "Cumulative %", can
  be replaced with `labels.cumulative` (as `labels.other` does for the "Other" bucket).
  The bars' axis ends at their total, so the line starts at the top of the first bar and its 100% is all of them together
  (not on a sideways chart, with a negative bar, a value line above the total, a log scale with `combo.columns: "clustered"` or an axis break, or where you set the axis yourself).
  Small multiples (`multiples`) draw their panels without it: no line, and the bars in the order typed.
- **Bump chart** (`decorations.bump`): rank-over-time on an inverted axis. A value line outside the ranks is not drawn. A difference arrow names the two ranks ("1 → 3"), and a growth arrow says n/a.
- **Names in a series colour**: the end names of a bump or slope chart, a butterfly's flank headings, a sparkline's last value and a waffle's big percentage keep the series colour where it stands out from the background (a contrast of 2:1 or more, which the built-in palette has on white), and use the chart's text colour where it does not, as for a deep purple on a dark slide or a bright yellow on a white one. In the same way, a label over a band or a quadrant, and a caption in the style's red (a trend's R², a gantt's "Today"), takes the text colour, or black or white, where its own does not stand out from what is behind it. So do a value line, a target mark and the growth and difference arrows over one.
- **Horizontal profile chart** (`horizontal` on line/area): rotates the chart
  so categories run down the left and values extend to the right. Every line
  decoration rotates with it — forecast styling, stepped, smooth, the
  plan-vs-actual ribbon, gap bridging and per-point highlights — and so do the
  `Band low`/`Band high` confidence ribbon and the date-proportional category
  spacing. (`logScale` is ignored sideways, as on horizontal columns.) Where two
  lines' values are closer than their numbers are wide, a number goes to the other
  side of its mark, and is left out where neither side is clear. A number its own line runs through, as at a low point,
  goes to the other side too where that is free, and else a little higher or lower.
- **Critical path** (`decorations.criticalPath` on Gantt): red-outlines the
  chain of `After`-dependent tasks that ends last — the tasks that drive the finish
  date; of two that end together, the longer — and draws its dependency arrows thicker in red.
- **Box plot from raw samples**: in the JSON box `boxplot` also takes `whiskers: "minmax"`,
  `quartileMethod: "inclusive"`, `showMean` and `iqrMultiplier`.
- **Mean±SD box** (`boxplot.meanSd`): draws each box as mean ± 1 SD with the
  centre line at the mean and whiskers to mean ± 2 SD (raw-sample mode) — the
  scientific summary rather than the quartile one.
- **Sparklines** (`decorations.sparkline` on line/area; with `multiples.columns: 1` a table whose rows share their columns): compact, axis-less
  word-sized trend lines with min/max/last dots; pair with small multiples
  (`columns: 1`) for a KPI dashboard table, one row per series. Each row scales
  to its own values, so rows of unlike units read side by side; pin `scale` to
  put them all on one. One too small for a difference arrow beside its last value is drawn without the arrow, and so is one too low for a growth arrow to pass over its line.
- **Radial bar chart** (`radar.bars`): a circular bar chart / Nightingale rose —
  each category is an equal-angle wedge whose radius encodes its value; multiple
  series stack outward. The bars start at zero, so of **Axis scale** only the maximum counts. A ring's number stands beside 12 o'clock, on the side no bar covers; where bars cover both sides it has a plate.
- **Stacked radar** (`radar.stacked`): series stack cumulatively along each
  spoke as nested filled bands (part-to-whole across dimensions), each closed all the way round.
- **Variable-radius pie** (`pie.variableRadius`, or a `Radius` datasheet row):
  slice angle encodes the first series while radius encodes a second metric: the largest value draws the full radius, zero or a blank half of it.
  The labels hang from the outer edge of the largest slice, with a leader line
  back to each slice, so a small slice's name is never printed over a larger one.
- **Cell-size heatmap** (`heatmap.sizeEncode`): each cell's area encodes the
  value's magnitude (colour still encodes the signed value) — the corrplot view
  for correlation / signed matrices. A blank cell is a full-size grey square. A calendar
  takes no notice of it, nor of `totals` and `cluster`.
- **Heatmap clustering** (`heatmap.cluster`): reorder rows by average-linkage
  similarity so similar rows sit together, with a dendrogram in a left gutter. Needs 3 to 64 rows and at least 2 columns; otherwise the rows stay in input order. Rows that are all alike get no tree.
  Two rows are compared over the columns both have a number in; a blank is not a zero.
- **Combo area base** (`combo.columns: "area"`): put the line series over a
  stacked-area base instead of columns — trend-of-mix plus a KPI line.
- **Boxplot jitter** (`boxplot.jitter`): overlays the raw observations as jittered
  dots over each box (raw-sample mode).
- **Gap width & overlap** (`gapWidth`, `overlap`): Excel's two column-spacing
  controls. Gap width (0–500%) sets how wide the columns are — 0 makes them
  touch for a histogram look, and a waterfall and a Mekko keep their own; overlap (−100…100) sets how much clustered bars
  within a category overlap or gap.
- **Same scale** (deck-wide or selection) re-renders charts on a common axis: stacked, clustered, line, area,
  waterfall and box plot charts, and combos whose lines share the columns' axis. Pareto, bump, radar, violin and candlestick charts,
  combos whose lines have their own axis, and tables of sparklines, take no part, and the
  note says how many kept their own scale.
  The shared maximum is the largest of every chart's data and every **Axis scale** maximum you set (an end the chart itself does not use does not count), so a
  score chart pinned at 100 stays at 100 beside a chart whose data reach only 80; when a maximum you set
  is what decided the axis, the note names that chart and says to clear its **Axis scale** max to let the
  axis follow the data. A maximum that Same scale itself wrote is remembered as its own and follows the data
  on the next run. A maximum written by an older build carries no such mark and is kept as yours, so clear
  the **Axis scale** max on those charts once. The shared maximum and minimum
  are round numbers past the data, as on a chart of its own. The minimum is automatic (zero for
  columns; box plots, slope charts and sparklines that all lie over zero share one just under the lowest of them) unless it goes below zero, or a chart in the set has an **Axis scale** minimum of
  its own that is the lowest bound: then every chart gets that minimum, so a truncated axis
  you set on purpose survives. When another chart in the set reaches lower than a minimum
  you set, or the chart's own numbers go below zero under a minimum you set over zero, the shared
  axis cannot start there and the minimum goes back to automatic.
  A minimum that Same scale itself wrote (because another chart went below zero) is remembered as
  its own, not yours: when you run it again after the data no longer needs it, it goes back to
  automatic. Typing a minimum into **Axis scale** makes it yours. Charts with a **Log scale** share a minimum of their
  own, the power of ten that shows the smallest value of them all.
  It will refuse rather than half-do the job: if PowerPoint would not describe
  every slide, or some of the charts it was asked to redraw are gone from the
  slide or would not answer, or a chart sits inside a group you made yourself (say, grouped with
  its source note — the pane names the slide and asks you to ungroup it;
  Same scale on a selection, **Edit** and **Explode** ask you to ungroup it too when such a group is selected), the
  pane says which and changes nothing rather than reporting a shared scale the
  deck does not have. If the chart open in the pane is one of
  them, the pane follows it to its redrawn shape and takes over the shared
  axis scale, so the next **Update chart** does not undo it — also when the
  run reached only some of the charts, however many others share its slide. If
  the run did not reach the open chart (it is no longer on the slide, PowerPoint would not answer for it, or
  you pressed Stop first) the pane stays on it as it was, with the scale it
  still has. A chart whose stored settings cannot be read — a tag that is not
  JSON or is nested past any chart, or one with no chart data in it, such as an agenda slide an older skill
  deck marked as a chart — is left out and named in the note, and the rest are
  rescaled.
- **Download SVG / Download PNG** (overflow menu) save the preview as a vector
  or a 2× raster image (a chart over 2,000 pt on its longer side is rastered smaller, so the
  picture's longer side stays within 4,000 px, as in image mode) — handy for email or chat, where the native-shape output
  can't go. The real deliverable is still **Insert into slide** (editable shapes).
- **Copy chart link** (overflow menu) copies a URL that reopens the exact chart
  in the pane, in any browser — the config rides in the link's `#c=` hash (never a
  server log). Good for support or sharing a config without a file. The link holds the chart only: nothing of the address the pane was opened with (host, version, language, tab) goes into it. A chart too large for a link a browser
  can open (2 million characters) gets a note saying to use Export current instead. A link that
  does not hold a chart (no `data` with categories and series) is refused with a
  note that says so, and the pane is left as it was. A link damaged on the way is read after the characters a chat or
  mail client sticks to its end (a full stop, a line break, a bracket, a quote) are dropped; one that still cannot be read
  (cut short when it was copied) says *That link could not be read. It may have been cut short when it was copied.* and
  the pane keeps its own chart. An empty `#c=` is no link and says nothing. A config, from a link, the JSON box or a
  template, whose `kind` is not one of the chart types ("`notakind`" is not a chart type SSF Charts
  knows) is refused too: the engine would draw it as a plain column chart, so it is not stored as that kind. A config
  with no `kind` is still accepted, from a link as from the JSON box, and opens as a stacked column chart. **Edit it** on a
  slide chart whose `kind` this version lacks (a deck from a newer one) refuses in words and leaves the pane as it was.
  **Insert batch** applies the same checks to each config in its list: one that is not a chart, or whose `kind` is
  not a chart type, is skipped and the note says why (`chart 2: "notakind" is not a chart type SSF Charts knows`), and the
  rest go in; the `style` of each is repaired and cut to 64 palette colours before it is stored on the slide.
  A `style` inside the chart a link (or the JSON box, or a saved template) carries is read like a style stored in your
  browser (see Export style / Import style): repaired, with no note, and cut to 64 palette colours.
  A saved template holds the colours and fonts the chart had when you saved it, those of an imported or deck style included.
- **Small multiples** (`multiples: {columns?}`, or `true`, JSON): splits a multi-series
  chart into a grid of single-series panels titled by series name, on one
  shared value scale and one automatic decimals count (stacked,
  clustered, line, area, waterfall and radar, not 100%; a table of sparklines is the exception — each
  row scales to itself, unless the JSON sets a `scale`). A radar polygon (not bars or stacked) with per-spoke scales or a radar band is drawn as one
  chart, since both compare the series. A callout or an arrow that names a `series` is drawn on that
  series' panel only; one that names none is on every panel. The variance tier compares two series and is left out.
- **IBCS scenario notation** (`series.scenario`, JSON, column family): encodes
  the data's nature in the fill so actual vs plan vs forecast reads without a
  legend — **AC** solid, **PY** lighter, **PL** / **BU** outlined/hollow, **FC**
  hatched (a tint with an edge in the live add-in and in the skill's .pptx). The two-letter code is appended to the
  legend/label; give each scenario series the same `color` for the single-hue
  IBCS look. The dot, lollipop and range styles draw solid dots, so there only the
  code after the name tells the scenarios apart.
- **IBCS variance tier** (`decorations.variance`, JSON, column family): a strip
  below the columns showing an `actual` series' deviation from a `reference`
  (plan / previous year) per category, as signed bars from a zero line — absolute
  Δ (default) or relative `mode:"percent"`, written in the chart's number format
  (its locale, and its decimals; whole percent when none are set), with more
  decimals where a small deviation would read as zero. `goodIsUp`
  (default true) colours the sign green (favourable) / red (not); set it false
  for cost-like metrics.
- Advanced (JSON-only, survive re-editing): callouts (speech bubbles; which charts draw them is in `skill/reference.md`),
  background bands, per-cell highlight colours, pattern fills (solid in PowerPoint), log scale
  presets — see `skill/reference.md` for the full schema.

## Colours & style

- **Numbers written as strings** (JSON): a string that spells a finite number in
  plain decimal or exponent syntax (`"10"`, `" 2.5 "`, `"1e2"`) is read as that number,
  in a cell and in every other setting that takes a number. Any other string (hex, `Infinity`,
  `1,5`, empty) is no number: a blank cell, or a setting that was not given. A `color` or `colors` entry that is no readable colour is dropped
  and the kind draws its palette colour.
- **Options that are a word or a switch** (JSON): capitals and spaces around them do not matter (`"Tukey"`), and `"true"` and
  `"false"` written as text are yes and no. The words in a list (`labelContent`, `scatter.markers`) are read the same way. Any other text is an option that was not given. A `kind` is the exception: it is spelled
  exactly.
- **Per-series `color` and per-cell `colors`** (JSON) are drawn by some kinds and
  not by others, because a kind only honours them where a mark maps to a cell
  or a series:

  | Field | Drawn by | Not drawn by |
  | --- | --- | --- |
  | `series.color` | stacked, clustered, 100% stacked, line, area, combo, Mekko, butterfly, boxplot, violin, radar, tilemap (hue of the ramp), waterfall (the increase colour; stacked waterfall per series) | pie, doughnut, funnel, cascade, waffle, treemap, sunburst (colour by category: use `colors`), heatmap (`heatmap.color`), scatter and bubble (`Group`, `Color` row), Gantt, candlestick |
  | `series.colors` (per cell, first series where there is one mark per category) | stacked, clustered, 100% stacked, line (and an area drawn as a sparkline), combo (not its `area` or `waterfall` columns), pie, doughnut, cascade, funnel, waffle, Mekko, butterfly, boxplot (ungrouped), violin, tilemap (tile fill), radar (only as `radar.bars` with one series), treemap and sunburst (flat, not grouped with `Group \| Item`) | area (but see line), the radar polygon, waterfall, scatter, bubble, Gantt, heatmap, candlestick |

  A broken-out pie slice keeps the colour its category has in the plain pie.
- **Palette** presets (the box says "Custom" for a chart in colours of its own; pick another entry to replace them), per-series colour pickers, and **Use deck theme** —
  reads the presentation's Accent 1–6 theme colours (PowerPointApi 1.10). There
  is one picker per series in the datasheet, named for it, on the kinds that
  colour by series (the "Drawn by" row of the table above), none for an Error, Target or Band row, which is no series; the list follows rows
  you add, delete, rename or undo, and shows the palette's colour for a series
  you have not picked one for. A kind that colours by something else lists no
  series pickers: scatter, bubble, Gantt, heatmap and candlestick, and the kinds
  that colour by category (pie, doughnut, funnel, cascade, waffle, treemap,
  sunburst: use `colors`). The tile map lists its one ramp colour, or a picker
  per series in glyph mode, and the butterfly its two sides,
  or every series stacked on them.
  The violin lists one picker per violin (the categories), each colouring that violin
  alone, over the first series' `color` that colours them all; the box plot one per
  box, or per group when its rows are grouped (`Min | A`), a group taking the first
  colour any of its rows names. Radial bars of one series (`radar.bars`) have one picker per bar.
- **Export style / Import style**: a corporate style file (JSON: palette,
  font size, negative/total colours) applied to every chart you make. Export gives you
  the style the pane is currently drawing with — which is not always your own
  (see below). A style whose `"palette"` is null or not a list is
  refused with a message and not stored; leave the key out to say "no palette". Of a list with a colour that cannot be
  read, the whole palette is left out and named, and the other fields are kept.
  A file with no usable style field in it (an empty object, or only keys that are not one of the ten style fields) is
  refused and says so, instead of reporting "Style imported" over nothing. The empty object `{}` is what Export writes for
  the default style, so it gets its own sentence: *Nothing to import — {} is the default style, which every chart already uses …*.
  A `"fontFamily"` in the file is kept as it is, but charts are always drawn in Segoe UI (their labels are measured with it, and another font would break every fit): the import says so when the file names another font.
  A colour the charts cannot read (`oklch()`, `lab()`, `hwb()`, `color()`, `currentcolor`,
  `none`) is refused and named in the message. An imported palette keeps its
  first 64 colours; the note says when it was cut. A style stored in the
  presentation keeps at most 48, so a longer one is cut when it is saved into the deck, and the note says so.
  A style stored in your browser is re-checked each time the pane loads, because an
  older version may have stored it unchecked. It is **repaired**, not refused: a palette
  entry that is not a colour is replaced by the default colour for its place (a palette
  with no colour at all is dropped), a font size is brought into 2–2,000 pt, and a
  palette is cut to 64 colours. A font size that is not a positive number, a colour
  the charts cannot read, and any key that is not one of the ten style
  fields are **dropped**. Nothing is said about it, since there is no file to point at.
  The same repair is applied to a style written inside a chart's own settings (pasted JSON,
  a shared link, a saved template, a list given to Insert batch). A chart opened from a slide keeps its own palette
  whole up to 4,096 colours, so an existing chart is not recoloured, and the note names what it keeps when you import, use or remove a style while it is open.
  **Remove style** (beside **Import style**, shown only while your browser holds an imported style) forgets that
  style: it is deleted from the browser, the preview is redrawn, and the note says what is in force now (this
  deck's own style when the deck carries one, else the defaults). The deck's own style is never touched. A browser
  that will not delete the stored copy (site data blocked) still lets the pane drop it for the session; the note
  then says the stored copy comes back when the pane reloads.
- **Save style to deck / Use deck style**: the same style file, stored **in the
  presentation** instead of in your browser. Your imported style follows the
  browser, so a branded deck sent to a colleague used to arrive with none of it
  and every chart they added drifted further; a style saved into the deck
  travels with the file.
  - The **deck's style wins** when it has one, so a colleague opening your deck
    draws your brand without doing anything. **Import style**, **Remove style**
    and **Use deck style** say which style charts use after them.
  - **Importing** a style in the pane overrides the deck for the rest of the
    session — it is an explicit act, and the deck should not silently undo it.
    **Use deck style** switches back. On a PowerPoint older than API 1.7, which cannot read a deck style, it says so
    instead of claiming the deck carries none.
  - With no style in force (none imported, and none read from the deck) there is
    nothing to save, and **Save style to deck** says so. It never clears a
    style the deck already carries.
  - A deck style holds the palette, the font size and the negative and neutral
    colours, and nothing else (a font name is kept in it, but charts are drawn in Segoe UI). Saving one that also sets, say, a background
    says which keys were left out, and the pane draws without them from then
    on, as it will after a reload. A style with none of those keys is not saved.
  - Chart *data* is unaffected: each chart's config stays in its own shape tag,
    which is what lets a chart survive copy/paste into another deck.
- **Templates** — the dropdown groups built-in **Starters** (polished, ready-to-
  edit presets: revenue bridge, growth columns + CAGR, channel mix, market
  share, KPI trend, bullet vs target, programme Gantt) with **My templates**.
  **Save as template** stores the whole current chart (data + options) locally
  under *My templates* and says so (*Saved template “…”*); saving under a name already in use replaces that template and
  says so (*Replaced template “…”*); **Delete** removes a saved one (starters stay) and says which one it removed
  (*Deleted template “…”*); pressed with none of your own selected, it says why nothing happened
  instead of staying silent. **Delete** acts at once, and the note offers **Undo delete**, a button under the picker that
  puts the template back (selected, *Restored template “…”*) until your next action: any other click, pick or edit takes the offer away.
  Picking a starter with the mouse puts the dropdown back on its placeholder, so the same starter can be applied
  again after you have changed the chart (one reached with the arrow keys shows until you leave the box); a saved template stays selected until you pick a chart
  type, because **Delete** acts on the selection.

## Small charts and big fonts

A chart's size and its font size are both numbers you type, and the two together
decide how much room the chart has for anything that is not a mark. SSF Charts
adapts rather than spilling, and it does so in a fixed order — so it is worth
knowing what you will see when you shrink a chart onto a busy slide or raise the
font for a poster.

**Nothing a chart draws leaves its own box.** Neither PowerPoint renderer wraps
or clips a text box, so a label wider than its frame would be drawn across
whatever sits next to the chart on the slide. That cannot happen: every kind is
swept against **8 frame sizes × 7 font sizes** (80x60 through 960x540, with a 60x300 sidebar among them; 6pt
through 32pt) in CI, and nothing may put ink outside its own frame.

That sweep covers the decorations too — every annotation on the Decorations tab,
switched on one at a time, across every kind, frame and orientation. A callout
whose text is wider than the chart, a band label on a chart with no room below
the plot, a quadrant label in a narrow zone: each is fitted or dropped by the
same rules as any other label, rather than drawn over the slide.

A band's name gives way to the totals, the growth arrows and their text, and to the data: the totals stand where they would without the band, and a name an arrow, a text or a data mark (a column, an area slice, a violin, a box, a marker, a line) meets takes the first clear place in its own band (along the top, over the gap above a low column, then a quarter of a line lower, and so on down). A name a text or an arrow meets everywhere is shrunk, and left out below the label floor, as before. Where the data leaves no clear place for it in the band (a 100% stack, a Mekko, columns closer together than the name is wide) the name is drawn in front of the data at the top left of its band, clear of other text, on a small plate in the band's own colour (a shape named `band-plate-<n>`). A name wider than its band may spill over the band's edge, but it stays whole: it starts at the band's left edge if it fits there inside the canvas, else it ends at the band's right edge, else it is made smaller, else it is left out; where data covers any of it the plate is as wide as the name. A band's colour with transparency is judged, and its plate drawn, as it looks over the chart's background. A treemap and a sunburst have no axis, so they draw no band. A name that is clear does not move. Every band's stripe is drawn before any band's name, so a later stripe never covers an earlier name.

The options that change a chart's shape are swept the same way — a broken axis, a
calendar heatmap, a semi-circle gauge, an exploded slice, a Pareto's second axis, and small multiples,
which divide the frame into one chart per series and can leave each of them very
little. A panel too short to carry its own title or category names draws neither
and keeps its marks.

The data is swept too, because a chart's own numbers change what it has to draw:
long category names, twenty-four of them, ten series, values in the billions, and
values that are all negative. A funnel with more stages than the frame has points
draws every stage thinner rather than dropping the last ones off the chart.

**Labels shrink to the room they have, then are dropped.** A name is fitted to
the mark it sits on — the column's slot, the row's pitch, the wedge's chord, the
gap between two rings — and below about 5pt it is not drawn at all. A label too
small to read is not a small label, it is ink; the marks it named are still
there, and the chart still says what it says.

**A pie's inside labels are at least 8pt, or they go outside.** The names inside the slices of a pie are drawn at one size, and that size is never under 8pt (or under the chart's own label size, where that is smaller). A label that would have to be drawn smaller to fit its slice hangs outside it instead, with a leader line, where the ring leaves it room; where more than half of the labels that have a slice to go in do not fit at 8pt, they all go outside, so that the names are not split between the two places by whether each happens to fit. Only a label with no room outside goes back inside under 8pt, down to the 5pt floor, and then the old last resorts apply: the name is cut and the number kept, and a name that still does not fit is left out, usually the smallest share first. A pie whose inside labels were 8pt or more is drawn as it was; doughnuts, gauges and variable-radius pies are unchanged (their labels are all outside already), and no pie shows fewer names, or a smaller smallest label, than before.

**A number is never drawn cut in half.** A category name can be clipped to its
room with an ellipsis and still be recognisable; "100,0…" for 100,000 is not, it
reads as a different number. So numbers get the room instead: the value axis's
column widens to its widest tick label (the plot gives up the width, up to 40% of
the chart), a combo's second axis takes a gutter of its own where its numbers
would be cut, the strip beside a sideways bar and a heatmap's row-total strip
widen for the longest total, and the last tick of a sideways axis or of a
scatter's x axis moves onto the chart by exactly the part that hung off it.
Where even that cannot hold the number it shrinks toward 5pt, and below that it
is not drawn. In a waterfall whose bars are narrower than their numbers, the numbers
stand over the bars, or are set smaller inside a bar where that is the only or the larger fit; a stacked bar's segments print theirs smaller. A chart whose numbers already fit keeps the plot it had.

**A number is never cut with an ellipsis, wherever it is clipped.** The walk that
shortens a label to its room (`ellipsize` in `scene.ts`, behind `clipToWidth` and
the frame clip) will not stop inside a figure: "1,000,000,000…" for a trillion
and "140…" for 140 billion each read as a different number. When the cut would
land in the middle of one (digits, grouping and decimal marks, sign, `%`, a
currency symbol or a unit letter against the digits) the whole figure is taken off
instead. A label that is only a number comes back empty and is not drawn; a mixed
label such as "Series A 40,000" keeps its words and loses the figure. There is no
compact-notation fallback ("1.0T"): the format is the author's.

**Text is never drawn on top of other text.** The same sweep runs a second way,
comparing every label's ink against every other label's, across **7 frames × 7
fonts in both orientations**, and it is zero, with no exception. A scatter or
bubble point label that would touch an axis tick does not share the space: a
point's label is data and a tick label is chrome, so the tick number is dropped
(its gridline stays). The alternatives were measured — moving the point label
drops point labels on charts as roomy as 480x300, which is the worse trade.

**Chrome yields to the title.** On a chart too small to carry a title, an axis
and a legend at the font you have chosen, the axis strip, the legend or the
colour key is dropped, and so is a line's number that would stand on the title; the title stays: it is the one label that says what
the reader is looking at. A 300x60 banner at 24pt therefore shows its title and
its bars, and no category names — give it more height, or a smaller font, and
they come back.

**A crowded axis names every so many columns.** When the names under the columns or
points are all dates, or more than six and alike but for their numbers ("Q1 22", "W1" to "W40"), and there is no room for each at a readable size, the first one
and then every so many is written out whole, evenly spaced. Names of any other kind
(regions, products) are made smaller and shortened, and thinned out in the
same way only where shortening would leave most of them alike or empty.

The **axis title** now follows the same rule, and until 2026-08-29 it was the one
thing in that band that did not: on a chart with no room for both it was drawn
straight through the title, so the reader lost the title as well as the unit.
It is dropped only where its text would land in the title's — measured, that is
small frames with a large font (80x60 and 300x60 from 13pt, 120x90 from 20pt),
and at very large fonts on bigger ones (a clustered or line chart at 480x300
from 41pt). A chart at 480x300 and above keeps its unit at every font size up
to 40pt. As with the category names: more height, or a smaller font, and it
comes back.

**Marks stay inside the chart too.** A marker is drawn *around* its position, so
a bubble at the very edge of the plot would put half its circle outside the
chart. Scatter and bubble hold a mark far enough in for its whole glyph to fit,
which moves it by a point or two only when it would otherwise overflow.

None of this is triggered by a setting, and none of it changes an ordinary
chart: at the default font on a slide-sized frame every fit is the identity.

## Elements

- **Harvey ball** — fraction-filled circle; a Fill slider sets how much is filled, and the ball is always 24pt, in the text colour of the style you use, so that on a dark slide the full part is the bright one.
- **Checkbox** — ✓ / ✗ / − status marks.
- **Process flow** — chevron step bar with a highlighted step. It holds at most 12 steps (past that
  the labels cannot be read); the rest are not drawn, and the note after Insert says how many were left out,
  or have their names cut short.
- **KPI tile** — big number (a long one is drawn smaller, down to 5 pt, and never cut; one too long even for that is left out) + delta arrow + caption; the arrow takes
  semantic colours from the delta's sign (`+`, a minus before or after the number, a dash before the number, with or without a currency, a number in brackets, or an arrow; a dash with no number after it is no change), and **↓ good** flips them for
  metrics where falling is better (costs, churn).
- **Table from datasheet** — rule-based table (lines top/header/bottom only,
  never side borders, a gap every 5 rows, optional bold **Total row**).
  Cells accept effect tokens: `[hb:0.75]` or `[hb:75%]` mini harvey ball (a number is a share of 1, so `[hb:75]` is full), `[up]` `[down]`
  `[flat]` trend arrows, `[good]` `[bad]` semantic colours. A formula
  (`=SUM(B2:B3)`) and a waterfall's computed total (`e`) print as the number the
  chart shows, not as typed; every other cell prints exactly as typed. The table is 480 pt wide, or as wide as a narrower slide allows (so is a process flow): a cell its
  column is too narrow for is cut short, and the note after Insert counts those. A table of so many columns that
  none could be read is not inserted. A table of many rows is drawn smaller until it fits the slide, down to 6 pt text (on a slide 7.5 inches high, 39 rows under the header);
  a longer one runs off the slide and the note says so. It takes the text colours the pane's charts are using, so on a dark deck,
  with a dark style imported or loaded, it is drawn light on dark.
- An element with nothing to show is not inserted: an empty process-flow box, a KPI tile with
  no label, value or delta (spaces count as empty), or a table whose every cell is blank gets
  *Nothing inserted — the … is empty, so there is nothing to draw.* in place of a green "Done.".
- **Agenda** — inserts one chapter slide per line, made to the deck's slide size, each highlighting its own
  chapter, in the text, muted-text, gridline and palette colours the pane's charts are using (so on a dark deck, with a dark style imported or loaded, it is drawn light on dark; the preview shows that background, always on a 16:9 slide; the skill's agenda config takes the same `style`). If the host refuses part-way, the pane takes back the slides that run
  had already added and leaves yours alone; when some cannot be removed the note
  says how many slides were already added, so a retry does not double them. A Stop part-way does the same and
  says the slides it had added were removed, or how many may still be in the deck. An agenda holds
  at most 16 chapters (the list is one slide tall, and at 16 rows its font is down to about 9pt);
  lines past the 16th are left out of the preview and the deck, and the note says how many.
  A deck of several slide masters is fine: the slides are built on the master of the deck's last
  slide, on its Blank layout when it has one and otherwise on the layout it already uses (an
  added slide with no layout inherits it), with the empty placeholders that brings removed (one that holds text is never removed).
  When PowerPoint did not keep everything it was sent, the note names the agenda slides that are missing some of their
  shapes (a slide's own date, footer and number placeholders are not counted as drawn) and asks you to delete them and insert the agenda again.

## Automation (JSON)

**Export current** writes the chart's `ChartConfig` JSON into the box; **Import** loads
one; **Insert batch** inserts an array of configs at once, each on a new slide
of its own and fitted to it (a chart wider than the slide is scaled down, as a
single Insert would). A config that cannot be drawn is skipped, and the note
names which one and why while the rest still go in. The same JSON
drives the CLI (`npm run render`) and the **Claude Agent Skill**
(`skill-dist/ssf-charts.zip` — upload at claude.ai → Customize →
Skills, then ask Claude for "a waterfall of …" on any
surface, including Claude for PowerPoint).

**`render` (per config, optional):** `"shapes"` (default) inserts native,
editable PowerPoint shapes — the think-cell pattern this add-in is built for.
`"image"` rasterises the whole chart into one picture object. In the pane it is
the **Insert as picture** checkbox beside Auto-update; in JSON it is the
`render` key, honoured by Insert, Update chart, Insert batch (per config),
Same scale and the skill CLI alike. The tick is remembered in the browser and
starts every new chart (a chart type, a template) ticked; a chart you open from
a slide or a JSON config keeps its own `render`. Ticking or clearing it while a
chart from a slide is open changes that chart only (Auto-update pushes it like any
other edit) and leaves the remembered default alone; the default changes when you
tick it with no slide chart open.

Reach for it only on the densest kinds (area, violin, sunburst, tile-map,
waffle) when a shapes-mode render would push the deck past the PowerPoint-web
dense-shape wall — one picture always lands, where 250 shapes may not. The
costs are real and worth reading before you tick it:

- The chart is **not editable** in PowerPoint. **Explode to native shapes**
  (⋯ menu) turns it back — it reads the config off the picture and re-draws the
  real shapes in place, so nothing is lost, but it is a manual step. PowerPoint on the web cannot draw a chart of
  more than 105 shapes, so there such a chart stays a picture: explode it in the desktop app.
  If PowerPoint will not say whether the selected chart is a picture, Explode changes nothing and asks you to try again
  (guessing wrong on a native chart would draw a second copy beside it).
- It blurs when it is made larger (it is rasterised at 2×).

If the browser can't rasterise, the chart still lands as native shapes and the
pane says so rather than failing.

### Testing

> **The shipped pane hides this section.** It is for the project's own test runs and appears only when the
> pane is opened with `?harness=1` in its address, which is what `manifest-harness.xml` sideloads
> (`manifest.xml` and `manifest-prod.xml` do not carry it). Nothing below is part of the product you use.

**Insert demo deck** appends a fresh slide for every chart kind plus a set of
feature and element highlights — a fast way to eyeball how everything renders
as native shapes in your PowerPoint. Each chart stays editable (click it and
**Edit selected chart**); delete the slides when you're done. The deck opens
with a title slide stamping the build and host, and closes with a results slide
summarising what rendered, what the host skipped or failed, and how long the run
took — so an exported PDF is a self-contained regression record.

**Path** chooses how the deck is drawn.

- **One file insert** (the default) builds the whole deck as a .pptx in the
  pane and hands it to PowerPoint in a single call, instead of drawing it shape
  by shape through hundreds of round trips. Charts arrive already grouped and
  already tagged, so they are editable exactly as before. The file is built at
  *your* deck's slide size — a generated deck that declared a different size
  was one PowerPoint rescaled on insert, which moved every chart on every
  slide, and 4:3 decks got that every time.
- **Shape by shape** draws it through Office.js, one chart per slide.
- **Both, one after the other** takes each path in turn into the same deck. The
  two fail in completely different ways, and comparing them used to mean two
  separate runs with a deploy in between; this is one session, one host, one
  downloaded log holding both runs. Each carries its own identity token, so
  nothing confuses one run's slides for the other's.

Whichever you pick, the add-in falls back to the shape-by-shape path on its own
if the host cannot take a generated deck, or if the attempt landed nothing.
Once any slide has landed it will not fall back — that would insert the deck
twice. ("Both" drawing the deck a second time is the one case where that is the
intent.)

Every run ends by reading the deck back and repairing it. This matters on
PowerPoint for the web, where a `context.sync()` can commit minutes after the
add-in has given up waiting for it — so the chart is on the slide, but the
"NOT COMPLETE" banner stamped while it still looked empty says otherwise. The
closing pass compares each slide against the item it was drawn for, deletes
duplicate slides, clears banners that contradict the shapes underneath them,
and restores the config tag on charts that lost it — re-grouping the ones that
landed as loose shapes, and re-tagging the ones that are already a single
object — so every chart is editable again. A chart the host would not let it
measure is reported rather than repaired: acting on a read that came back
empty once rewrote fourteen charts whose config was already correct. The run's
summary is written from what the deck actually holds, not from what the add-in
believed while the host was still catching up.

It only ever touches slides from the run that just finished. Every slide a run
adds carries a token identifying that run, so inserting the demo deck a second
time cannot make the second run's slides look like duplicates of the first's —
and a slide you added yourself, or copied from a demo slide with PowerPoint's
Duplicate Slide, is reported and left alone.

*Which selection call wedges the host* used to be one of them and is now part of
an ordinary run. It asks the host, one call at a time, which selection call it
stops answering, and it needs to be the first thing in the run that selects a
*shape* — so it sits before the two others that do, *a selected shape survives an insert*
and *edit the chart the user selected*. If it finds a wedge, the last of them says
so and skips rather than spending another wait to learn less. It reports *ok*
whatever it finds, because it is a measurement rather than a check.

**Clean up the last round** deletes the slides the last round added, and only
those. It works from the list of slide ids the round watched appear, cut to the
slides that still carry the round's own slot tag, so a slide a co-author added
while the round ran stays, and so does a slide pasted in from an earlier round (its
tag names that round's run, not this one's). It never works from a rule about which slides look
like a test — a rule could match a slide you made. A host that will not read the
tags leaves the list empty, and the button greyed out.
It stays greyed out until a round has produced such a list, and if the host
refuses a delete it says how many it actually removed rather than claiming a
clean sweep.

**Probe, then self-test** does all of it on one click — the host probe, then the
self-test, then a look at what actually landed — and saves the lot as one JSON
file. That file is the whole upload. It carries every shape on every slide (name,
id, position), which is what questions like *did the old chart's shapes get left
behind* are really about, and it carries the host's own picture of the slides the
round added, so there is nothing to screenshot. If the host will not describe its
deck, the round still writes the file: you lose the pictures and keep the
verdicts.

**A round leaves its slides in the deck, and most of them look empty.** That is
deliberate — the scenarios' working slides are the evidence, and the deck is
meant to be something you can open and scroll. But there are a lot of them and
they are mostly blank: one real round added 43 slides of which 36 read back with
nothing on them. The round now says so when it finishes, and **Clean up the last
round** removes the slides it added that still carry the round's mark, so nothing of yours is
touched. Nothing is lost by clearing them once the file is saved — the file
carries the shape list and the pictures.

If you want to look at them first, do that before pressing it: the button works
from the id list the round recorded, and reloading the pane drops that list.

**Picture every slide** is **on by default**, and it is what makes the pictures
worth having. Without it the first twelve added slides are photographed and the
rest are recorded as never asked about — and that limit decides what a round can
settle, because a slide that reads back with no shapes is only *probably* empty:
this host will report a shape collection short without saying so, and the
picture is what turns a readback into a fact. Untick it for a struggling host or
a smaller file; the pictures are the heaviest thing the add-in does and they run
at the end of a round.

**Verbose trace** records every step the add-in takes — each drawing batch, each
slide the host loses, each call it stops waiting for, each repair action, and
every pane action including ordinary inserts and updates. It is on by default
while the add-in is being validated against real hosts, and it rides along
inside the run log rather than in a separate file. Nothing is written while it
is off.

**Scenario** picks what **Run host self-test** actually runs. Left on *All* it
runs the whole battery; pick one and it runs that scenario plus the two inserts
every scenario needs to have probe charts to work on. A full round takes several
minutes and leaves slides in the deck, so when you are chasing one failure, pick
it — seconds instead of minutes, and far less to clean up afterwards.

Two entries in that menu are **only** reachable that way.

*Edit the chart YOU click* waits for you. Pick it and the pane asks you to click
an SSF chart, counting down for 30 seconds; click one and it does exactly what
pressing *Edit it* does — reads the chart back from your selection, edits it,
and checks the result is still editable — then reports what happened. It is left
out of a full run because it blocks on a person, and if nobody clicks it reports
*skipped* rather than failing. It exists because asking Office.js to select a
chart and clicking one yourself are not the same thing on PowerPoint on the web,
and only the second one is what you actually do.

*What makes a long run slow down* is a measurement, not a check. Long runs on
PowerPoint on the web get slower and eventually stop answering, and three things
could be causing it: the request context accumulating, the deck growing, or the
browser tab simply having been open a while. An ordinary run varies all three at
once, so no amount of reading a run log can separate them. This draws the same
shapes onto two slides — one slide inside a single long-lived request context,
the other with a fresh context per batch — and reports both timing curves. If
only the long-context curve climbs, the context is the culprit and shorter
contexts would fix it; if both climb together, the host itself is slowing and
they would not. It takes a minute or so and leaves two slides of small
rectangles behind. It reports *ok* only when neither curve climbs.

**One experiment** asks PowerPoint a single question: pick it in the menu and press **Ask it**. The answer
comes in seconds, in the pane; it uses a scratch slide and removes it again.

**Run host self-test** runs the host checks the demo deck does not cover, among
them inserting on top of an earlier run, two slides claiming one slot, editing a
chart on the slide you are looking at, adding charts to a slide that already
has content, a deck-wide rescale, turning a degraded picture back into native
shapes, which selection call the host stops answering, whether a shape you had
selected survives an insert, editing the chart you have *selected*,
stopping a run part-way, whether a chart is actually visible, and whether a
rasterise poisons the draw that follows it; the Scenario menu lists them all.
They run in that order on
purpose: the longest-standing checks first, the newest last, so that if a run
does not survive to the end you still have the verdicts for everything with a
track record. Each reports what was
actually observed; one that your host cannot run is reported as skipped rather
than failed. It leaves its slides in the deck so you can look at them — delete
them when you are done, exactly like the demo deck.

One of them — **whether a chart is actually visible** — was out of the
full run for a while, and the reason is worth knowing because it shapes what the
battery does. It killed the browser tab in five consecutive rounds on PowerPoint
on the web without once returning a verdict, and because the report is written
when the battery finishes, a scenario that ends the run takes every other
verdict's *report* with it even when it runs last.

Running it on its own is what identified the cause. It used to borrow a
brand-new slide and immediately ask PowerPoint to render it as an image, and on
the web that call kills the tab. It compares before and after on a slide the run
already added now, so it never makes that call — and it passes. Rendering a
slide is fine; rendering one created moments earlier is not.

The same turned out to be true of **adding** a slide: a second `slides.add()`
four tenths of a second after the first killed the tab twice in the degradation
experiment. Nothing in the battery takes a scratch slide any more.

Some of those are newer, and are the ones worth understanding. **Editing the
chart you selected** goes through the same read the pane uses when you click a
chart and press *Edit it* — a different code path from every other scenario,
and the one an actual user travels on. On PowerPoint **on the web** it reports
*skipped*, and that is the correct answer rather than a gap: asking the host to
select a shape from code makes it stop answering selection questions
altogether, so the scenario waits ten seconds, names the limitation and moves
on. It is a bug in the host and it does not touch you — the pane only ever
reads the selection *you* made with a click, which works normally. **Whether a chart is visible** — part of the full
run, unlike the two picked-only scenarios above (*Edit the chart YOU click* and
*What makes a long run slow down*) — asks the
host to render a slide before and after drawing, and compares: every other
check in the add-in counts shapes and reads tags, all of which pass happily for
a chart drawn in white, at zero size, or off the edge of the slide. It draws on a slide
the run already added. While it still borrowed a new one, PowerPoint **on the web**
refused to rasterise that in three different ways across three rounds — a `GeneralException`, a
call that returned nothing, and once by never answering at all — and each round
ended with the tab gone. It gives up after twenty seconds rather than the
ninety a deck read gets, since a rasterise that is going to answer answers in
about a second, and the long wait once cost a whole round while the tab died
waiting. Note this is the only check of its kind that needs a host at all:
every chart shipped here is rasterised in a real browser on every CI run, and a
chart that draws but is not visible fails the build. **Stopping part-way**
confirms a stopped run adds nothing
and leaves nothing behind claiming to be a chart.

**Live steps** is the list at the top of the Testing section, above the
buttons. Every step of a run appears there as it happens, **newest at the top**
— which scenario started, which one finished and how, which slides were read
back, and the phase of anything that went wrong.

Both of those orderings are deliberate, and both are the opposite of how a log
usually reads. When PowerPoint dies you get whatever pixels were on screen: no
scrolling, no clicking, often a dialog over half the pane. A list that grows
downwards puts the last thing that happened at the bottom of a small scrolled
box, which is exactly where it cannot be relied on to be visible; growing
upwards puts it in a fixed place, one line under the header. And a box sitting
below nine controls and a paragraph is a box you have to scroll to before you
can photograph it — which is why it now comes first, and the buttons that start
a run come after it. The list is also scrolled into view once when a run
starts, so it cannot begin somewhere off-screen.

It is not a prettier version of the run log; it is the record that survives
things the log does not. The log can only be downloaded once a run **ends**, and
the runs worth explaining are the ones that do not end: a host that stops
answering, or a PowerPoint that puts up *"Sorry, we ran into a problem"* and
takes the pane's memory with it. Both have happened. What is already on screen
survives both. **Copy** puts the whole list on the clipboard, with a header line saying the
order so nobody reads the run backwards; failing that, screenshot it before you
reload. **Clear** empties it.

**Run host probe** asks this PowerPoint a fixed list of questions — does a
proxy survive a sync, does writing the same tag twice overwrite it, does a
deleted shape report itself gone — and saves what it answered. It works on
scratch slides it appends and deletes again, so it does not touch anything you
made.

It tries to leave the deck as it found it, and it now **says whether it
managed**. On PowerPoint on the web it sometimes cannot: a run on 6 August 2026
left 21 blank slides behind, an earlier one left 14, and neither answer sheet
mentioned it — the deletes were attempted, the failures were discarded. The
sheet carries a `scratch-slides-returned` row for exactly that, so a run that
littered says so instead of leaving you to find out by scrolling. Blank
leftovers are safe to delete by hand; nothing else in the deck depends on them.

It exists because of something worth being blunt about. Every automated test in
this project runs against a *fake* PowerPoint, and nobody has ever checked
whether that fake tells the truth. The faults it models are things a real host
taught us the hard way; everything else about it is an assumption. Where an
assumption is wrong, the tests resting on it are confidently wrong too, and a
green suite says nothing about that.

So: run it once on each host you care about, send the file, and
`npm run host-diff` lines it up against what the fake claims. Every
disagreement is either a fake that lies — in which case some tests are worth
less than they look — or something PowerPoint does that we did not know. Both
are worth the click.

**Download the crashed run** appears only when there is one to download. Every
step is written to your browser's storage as it happens, and the record stays on
offer until its file has actually been saved. Two runs qualify, and the banner
says which one you have:

- **A run that never reported finishing** — it crashed, or you closed the tab on
  it. This is the case a screenshot cannot cover: the pane is gone, you already
  reloaded, and you want the whole run rather than the twenty lines that
  happened to be visible.
- **A run that finished, but whose file was never saved.** Completing and
  handing you the file are different things, and the second one can fail on its
  own: a task pane is a nested frame, and a browser can refuse a download from
  one exactly as it already refuses the clipboard. A host that dies moments
  after the round ends takes an in-flight download with it too. This used to
  lose the run — the pane marked it finished, which retired the record, and then
  attempted the save.

The file is what to send; `npm run triage` reads it without needing the deck.

It keeps the last 2000 steps, so a very long run loses its beginning and never
its end, and it lives in browser storage — clearing site data clears it too.
Saving it, or pressing **Download run log**, dismisses the offer. If a round
says it saved a file and nothing appears in your downloads, press
**Download run log** — the run is still in the pane until you reload, and still
in storage after you do.

**Download run log** saves the last run as JSON. A demo insert's holds the run's identity token,
per-item timings, statuses, what the host did to each slide, and the repair
pass's verdicts; a round's or a self-test's holds the verdict of each scenario, and a round's an inventory of the open deck (every slide's shapes by name and place). Each has the trace, which opens with a tally of every step and
every failure reason, so a long run can be read without reading all of it.
Attach it to a bug report instead of retyping the summary line, and attach the
deck with it: the token joins the two, and `npm run triage` reads them together
to say where the run's account and the file disagree.

### Very dense charts on the web

At the default 480x300, a tile map is 122 native shapes and an area chart 112,
where a waffle is 103, a sunburst 101 and a violin 84. PowerPoint on the web
will not draw the larger ones reliably — it is the one host with no
resource limits of its own, so an add-in that asks too much takes the whole tab
down rather than being throttled. On the web only, and only past 105 shapes,
**Insert into slide** asks before it puts such a chart on the slide you are on: **Put it on its own slide**, as
editable shapes, or **Insert as picture**, here. Everywhere else (a batch, **Update chart**, a PowerPoint that takes no
slides from an add-in) it goes in as a picture and the pane says so. (A waffle, a sunburst
and a violin at the default size stay native; a tile map and an area chart do
not. A larger frame means more shapes, so the same kind can cross the line.) The picture still carries its
configuration, so **Edit selected chart** works as usual and **Explode to native
shapes** turns it back into shapes on a host that can take them. Ticking
**Insert as picture** yourself always wins; this never overrides your choice.

### When PowerPoint won't redraw a chart

Updating a chart in place is the heaviest thing the add-in does on the web: every
shape is replaced, on the one slide guaranteed to be on screen — and the live
canvas is where PowerPoint gives up first. A redraw draws the new chart beside the old one and deletes the old one only once the new one is whole, so a
redraw that fails leaves the chart you had. (A change that fits the chart's shapes, such as new numbers or a new colour, is written onto the shapes that are
there and is not a redraw; that is also the fast way, even when most shapes change.) If a redraw stalls, the pane works down
three fallbacks on its own, least disruptive first:

1. **It looks away.** Another slide is selected so yours is off-screen, and
   your selection is put back afterwards. Every redraw sends the shapes ten at a
   time, on screen or not: a bigger batch made PowerPoint stop answering. Nothing is lost. If the deck has no other slide to look
   at — a one-slide deck, the commonest case when you are building your first
   chart — a blank slide is added at the end for the duration and removed again
   when the redraw finishes. You may see it appear briefly. On the rare host
   that refuses to remove it, the pane says so; it is the last slide and safe to
   delete. Closing the pane while a redraw runs leaves that slide too, and
   sometimes the new chart beside the old one: delete the one you do not want.
2. **It rebuilds the slide.** The chart is generated as a one-slide file and
   swapped in — no drawing at all. Only when the pane has read the slide again
   and found on it neither your old chart nor a whole new one, because the
   replacement is a new slide and does not carry the old one's speaker notes or
   transitions. While your old chart is still whole nothing is replaced: the
   note says *Nothing was changed: the chart on the slide is as it was. Try again.* (*The chart on the slide is as it was* where shapes of the failed draw stayed beside it)
   A redraw that landed whole before something later failed counts as done. A
   rebuilt slide keeps the chart's left and top, and a chart that is a picture is
   never rebuilt as shapes. The pane tells you when a rebuild happens; select the
   chart again to keep editing.
3. **It draws a picture.** Never stalls, and the chart stays re-editable from the
   pane (**Explode to native shapes** turns it back), but what is on the slide is
   a raster.

Before the old chart is deleted, the pane reads the slide afresh. If the slide shows that the new chart arrived without its group or
without its settings, the settings are written once more; if that does not help either, the new shapes are cleared, the old chart stays, and
the note says that nothing was changed.

If all three fail you get PowerPoint's own message, followed by what the failure left. Usually that is *Nothing was changed: the chart on the slide is as it was.*, because the old chart goes only once the new one is whole. If the pane could not clear the shapes it had drawn beside the old chart, it says only *The chart on the slide is as it was.* and adds *The partly drawn chart remains on the slide (n of its shapes could not be removed)* or *Up to n shapes from the failed draw may remain on the slide ...*. **Explode to native shapes** has no ladder (it was asked for shapes): one refused redraw ends it the same way.
A **Same scale** run in which a redraw fails says which charts were not rescaled and are unchanged (*It was not rescaled and is unchanged.*, or *They were not rescaled and are unchanged.*, with the names where only some of the charts in the note were left as they were), adds the same leftovers sentences, and names a chart that may no longer match its data when it was only rescaled part-way, by a failure or by a Stop.

When PowerPoint stops answering **part-way through updating a chart in place**, the pane reads the chart back before it says anything about it. If every shape is new, the update is done; if every shape is old, the chart is unchanged. If some are old and some new, the pane carries the update on, or writes the old chart back, and reads again. If that cannot be proven, the note says *The chart on the slide may no longer match its data ... Don't use it as it is. Press Update chart again (or Undo).* (Same scale names the chart and says *Press Same scale again*). If you have gone on to another chart in the pane by then, the note starts with *About the chart you edited before* and says *Select it on the slide and press Edit it, then Update chart (or Undo).* An automatic update of another chart leaves that note standing. A chart left like that is repaired in place by its next Update or Same scale, whatever that one changes: the pane marks the chart before it writes to it, and takes the mark away when all is written. It stays where it is on the slide, or where you have dragged it since.

### Stopping a long operation

While the pane is working, a **Stop** button appears next to the progress bar.
Inserting a whole demo deck, or applying **Same scale** across many charts, can
run for minutes on the web; Stop is the way out.

An Insert onto a slide that already holds a crowded chart stops to ask whether to use a slide of its own, and waits for your answer in the box under the
progress bar for as long as it takes: the strip reads *Waiting for your choice below.* and the silence count stays at zero until you answer. **Stop** closes that question, inserts nothing and says *Stopped*; the question's buttons then do nothing.

If you choose a slide of its own, the pane adds the slide and waits for the deck to list it (every half second, for up to six seconds) before it draws on it. If the slide never shows up, or is deleted before the chart is finished, the chart goes on the slide you had selected, beside or below what stands there where there is room, and the note says so: *The slide added for the chart is not in the deck, so the chart went on the slide you had selected. If the added slide is there, it is empty — delete it.* If the draw onto the added slide fails, the pane takes that slide out again when it is the one it added and it is empty, and says *The slide that was added for the chart was empty and has been removed.*; when the slide could not be taken out it says *An empty slide was added for the chart and is still in the deck — delete it.* If the draw fails or you press Stop after the added slide was deleted, it says *The slide added for the chart is not in the deck, so anything drawn is on the slide you had selected. If the added slide is there, it is empty — delete it.*

The chart goes where you are when you answer. If you move to another slide while the question is open, "here" means the slide you are looking at then: the place, the size and the note are worked out for that slide, a picture goes onto it, and a slide of its own is still added at the end of the deck. The question is not asked again for the slide you moved to, even if it is crowded too.

The chart has the data from when you pressed Insert. If you change the chart in the pane while the question is open (type in the datasheet, import other JSON, pick another type), those edits are not in the chart that goes onto the slide: its data, settings and size are what the pane held when you pressed the button. When the pane's chart has changed by the time the insert finishes, the note ends with *The chart has the data from when you pressed Insert, not the edits made since.* Press Insert again for a chart with the edits.

It stops at the next safe point rather than instantly. PowerPoint cannot abort
a round trip already in flight, so the batch being drawn finishes first — the
button reads *Stopping…* and the note says it is stopping until it does. If PowerPoint says nothing about that batch for
about ten seconds, the pane stops waiting for it. What that safe point is depends on the
operation:

- **Inserting a deck** stops between slides. Every slide already finished is
  complete, grouped and tagged, and is kept.
- **Same scale** stops between charts. Charts already rescaled keep the new
  scale; the rest are untouched, so the deck is left on two scales — re-run it
  to finish the job. A chart a Stop catches mid-redraw is handled as a
  single-chart redraw is (below), and the pane says so.
- **Redrawing one chart** stops between batches. The new chart is drawn beside the old one and the old one is deleted last, so a Stop during the
  drawing leaves the old chart as it was: *Stopped — nothing was changed: the chart on the slide is as it was.* If the pane could not clear what it had
  drawn beside the old chart, the note says *Stopped — the chart on the slide is as it was.* and how many shapes may remain on the slide. A Stop during an in-place write reads the chart back; if it
  cannot prove the shapes whole, the note says *Stopped part-way through the update: the chart on the slide may no longer match its data ...
  Press Update chart again (or Undo).* A Stop that lands after the redraw had finished leaves the chart as drawn and says *Stopped — anything already
  drawn was kept.* The Stop is said once: a second action queued behind a long Update that ends on the same Stop adds nothing to a note that
  already says it.
- **Inserting one chart** that PowerPoint refuses part-way takes back the shapes
  it had already drawn, so the next **Insert** does not land beside them. If
  PowerPoint will not let them go either, the *Failed* note says the partly drawn
  chart remains on the slide. A Stop keeps what was drawn, as above.

Stop never falls back to rebuilding the slide or drawing a picture. Those exist
to get a stalled chart drawn some other way, which is the opposite of what you
asked for.

## Excel companion

Sideload `manifest-excel-prod.xml` (from the release; `manifest-excel.xml` is for a local dev server) in Excel, select a range, and **Generate**
turns it into SSF Charts JSON to paste into the pane's Automation box — the
practical substitute for live data links. Its **Chart type** list holds ten of
the types (stacked, clustered, 100%, waterfall, Mekko, line, area, combo, pie and
Gantt); for another one, pick any here and change the word after `"kind"` in the
JSON before you press Import. Picking a type in the PowerPoint pane instead would replace your data with that type's sample.

It reads the range the way pasting it into the datasheet would, not the raw
numbers Excel stores:

- **Labels** (the first row and first column) come through as Excel shows
  them — `Jan-26`, `10%`, `2024`. A date header whose shown text the pane would
  read as a different day than the cell holds, or a full date in numbers (or a day and month round a slash) it would not read at all — `05-01-2026` in a
  day-first workbook, which could be 5 January or 1 May and so reads as empty —
  comes through as its ISO date instead (`2026-01-05`, or `2026-01-05 10:30`
  where the header shows the hour), and the other dates of that row or column in
  the same format do too, so one axis has one spelling. The same goes for a date
  header in a column too narrow to show it (`####`). A month in words of another language
  (`5. marts 2026`) stays as shown, a name and not a date. A month and a two-digit year get a hyphen (`maj 26` arrives as `maj-26`).
- **Percent-formatted cells** arrive as percentage points: a cell showing
  `3.5%` is `3.5`, not `0.035`, so a `%` number-format suffix labels it `3.5%`.
- **Cells shown in thousands or millions** (a number format such as `#,##0,` or `0.0,,"M"`) arrive as the full number the cell
  holds, not the shortened one it shows: 1,234,567 shown as `1,235` is `1234567`. The note under the JSON says how many there are
  (*3 data cells are shown in thousands in Excel; the chart uses their full numbers.*).
- **Times and durations** (`h:mm`, `[h]:mm`, `mm:ss`) arrive as Excel holds them, as parts of a day: 6:00 is 0.25. Multiply by 24 in
  the sheet to chart hours.
- **Dates** in the data become calendar days, which is what a Gantt needs, and
  follow the workbook's date system (1900 or 1904). A date-formatted cell that
  holds a number which is no date (a Unix timestamp, `20260105` — Excel shows
  `########`) stays that number. So does serial 60, which is Excel's
  fictitious 29 February 1900 and has no calendar date; serials 1 to 59 are
  1 January to 28 February 1900 as Excel shows them.
  A date-formatted cell holding 0, a time of day with no date (`=TIME(9,0,0)`),
  or a negative number is no day either — Excel shows 0 as "1/0/1900" and the
  time as "1/0/1900 9:00" — so it is a gap, not a date, and a `0` from
  `=IF(done, date, 0)` no longer turns the chart's other dates into numbers. On the
  1904 system only a negative number is no day.
- **Text cells** stay text. A text cell that starts with `=` (typed as `'=1+1`) is
  never evaluated as a formula; it is a gap. A bare `=` (typed as `'=`) is a waterfall's mark for a total, as `e` is. A text cell written the European way
  (`1.234,5`, `12,5`) is read as the number it says, by the same rule a paste uses:
  the text cells of the data block must agree on the convention, and a real number in the
  selection takes no part in that vote.
- **A data cell that holds no number** (text such as "n/a", "tbd" or "-", an error such as `#N/A` or `#DIV/0!`, or `TRUE`/`FALSE`) is a gap in the chart, and the note under the JSON says how many
  there were: *1 data cell holds no number (text, an error such as #N/A, or TRUE/FALSE) and was read as empty.* / *3 data cells hold no number (text, errors such as #N/A, or TRUE/FALSE) and were read as empty.* Not counted: blank cells, labels, percents, dates, the `100%=` and `X extent` rows, and the marks a waterfall takes as a total (`e`, `=`, `Σ`);
  nor a text cell that starts with `=` (above), which is a gap by design.
- **Hidden and filtered-out rows and columns** are left out, as in Excel's own
  charts, and the note under the JSON says how many. (Excel builds that predate
  ExcelApi 1.2 cannot report them; the note says so and every row is kept.)
- **A merged cell** counts as its first cell only, so a header merged over two columns leaves the second without a name.
- **Whole columns** (A:D) read like the same cells selected as a block. A blank first column stays the empty name column of a table whose
  rows have no names, so the series are called "Series 1", "Series 2" and no column of numbers is taken for names.
- **A selection with no header row** — only data rows (Nord 1 2 / Syd 3 4), or only numbers — is still read
  with its first row as the labels and its first column as the series names. When every cell of that first row
  past the corner is a number a header would not hold, the note says so and names the row that was used
  (*The selection has no header row: its first row (1, 2) was used as the category labels …*); the list leaves the corner cell out. Years
  such as 2023, dates and times of day (`h:mm`, `hh:mm AM/PM`, `[h]:mm`) are headers and get no such word, nor does any selection whose first row holds text.
  Transposed, the same is said of the first column. When the first row you selected is hidden, the note says so and to unhide it (the first visible row was used). The same test is asked of the first column, which becomes the series names (*The selection has no names column: its first column (…) was used as the series names*; where the header row is said too, it is not said twice): said only when every cell past the corner is such a number, never for years, dates, words or an empty column. A first row of plain numbers shown as percent (10%, 20%, 30%: the steps
  of a sensitivity table) is read as a header too and gets no such word, unless the percents add up to 100%, which is a row of shares.
- **Several separate ranges selected** (Ctrl-click) cannot be read together: Excel refuses to hand them over as one range. The note
  says that Generate needs one block of cells and how to get one — hide the columns or rows between them, or copy the ranges side by
  side into one block and select that — and gives Excel's own message in brackets. With a chart or a shape selected the note says
  instead that no cells are selected, and to click a cell or drag across the data (an Excel older than ExcelApi 1.9 cannot tell the two
  apart and says several ranges). Any other failure shows Excel's message alone.
- **A selection with nothing to chart** — one cell, blank cells, a header row with
  no numbers under it — says so (*There is nothing to chart in …*) and leaves the
  JSON box empty, as does any other failure: the box never holds the previous
  chart's JSON under a *Failed* note.
- **Blank rows and columns around a table are ignored**, at the start of the
  selection as well as the end: `A1:Z20` around a 3 × 4 table, or a selection that
  begins one row above and one column left of it, charts the table. A blank row or
  column inside the table is your own gap and stays. The exception is a blank first
  column in front of numbers that have a header above them (a table with no series
  names): it is the name column and is kept, so the first data column is still data.
  If the header cell above those numbers is blank too (years or dates down the side,
  empty corner cell), the numbers are row labels and the blank column is padding.
  A selection with more than 256 series or 4,096 categories (after the transpose
  box) is read only from its top-left, as far as a chart holds (the first row and
  column are labels, so 257 rows by 4,097 columns), and the note says how many of
  its rows and columns were read. Hidden rows and columns and blank rows or
  columns at the top and left do not use up that room: the read widens past them,
  as far as the hidden rows and columns say it must (a table filtered to every
  17th row still fills the chart). The read asks Excel for at most about 2.1
  million cells in all, and a wide selection whose data starts well below or right of a
  blank stretch does not spend it on that stretch: Excel is asked where the data
  lies and only that part is read. If hidden or blank cells ahead of the data are so many that
  this stops it short of what a chart holds, the note says *Stopped reading early*
  and how many series and categories were read, instead of blaming the chart's
  limits; select just the cells that hold the data.
- **Whole-column or whole-row selections** such as `A:D` chart the cells in them
  that hold data: the read starts at the first used cell, wherever it is, and the
  note's "of N rows" is the data's size, not the sheet's.

## Limits

- **Text length** — every text on a chart (title, footnote, value-axis title,
  callout and band text, quadrant
  corners) and on an element (a table cell, a flow step, a KPI tile, an agenda's title and
  chapters) holds at most **2,000 characters**. A category or series name and the "Other" and
  "Cumulative %" labels hold **300**, and the number suffix 60. No text holds more than **40 lines**. Text past that is cut and ends in `…`. Nothing a person writes
  for a slide comes near it; it exists so that a pasted document in a cell
  cannot make a chart take seconds to draw. A tab in a text is drawn as a space.
- **Line breaks in a title or footnote** — an Alt+Enter line break in the
  title or footnote is kept, and the chart makes room for every line: the plot
  starts below the last title line and ends above the first footnote line.
- **Frame size** — a width or height above **7,199pt** is clamped to 7,199 (a
  slide is 960pt wide, or 720pt in the 4:3 format); a size that is not a positive number falls back to the
  default.
- **Font size** — a chart's own font size is clamped to **2 to 2,000pt**.
- **Smallest text** — a label is never drawn smaller than 5pt (a label inside a pie's slice, never under 8pt where it can hang outside the pie instead: see "A pie's inside labels" above). A label that
  would have to shrink below that to fit is left out (a footnote is clipped
  with `…` instead). A chart whose own font size is set below 6pt is
  taken at its word and keeps its labels, but the text a kind draws below that size can be left out: the numbers of a value axis or a
  radar's rings, the names in a sunburst, the date strip and range labels of a Gantt, the rates of a funnel, the numbers of a heatmap's
  or tile map's colour key and of a bubble chart's size key.
- **Number length** — a cell, or a number in the JSON box's settings, written as text is read
  up to **400 characters** (more than any double needs); a longer one is no number, so the
  cell is blank and the setting is as if left out.
- **Data cell length** — a data cell (not a label) longer than **1,024
  characters** is read as a gap, in the datasheet and in the Excel companion;
  no number, date or percent is that long. The grid keeps the text as pasted,
  a formula is read to 1,000 characters, and a name keeps the 300 above.
- **Grid size** — at most 4,096 categories and 256 series per chart; the rest
  are ignored.
- **Pasting into the datasheet** — a paste brings at most what a chart holds,
  counted from the sheet's own edge, not from the cell you paste into: the sheet
  may not grow past 256 series down and 4,096 categories across, plus the header
  row and the name column (a sheet that is already larger keeps its size), so a
  paste at row 100 brings at most 157 rows. A bigger block is read only as far as that
  (so a huge paste is quick), the first rows and columns go in, and a note says
  "Pasted the first N rows and M columns".
- **Cells the datasheet shows** — the grid is one box per cell, so it shows at most **20,000 cells**
  (for example 3 series of the full 4,096 categories, or 48 series of 400: the header row and the name column are cells too). That limits what the grid
  *shows*, not the chart: a chart of up to 256 series and 4,096 categories keeps all of its data, and a chart
  with more cells than the grid shows (12 series of 2,000 categories, say) opens with the sheet showing its
  first rows and columns and a note, "The sheet shows the first N series and M categories of S × C; the chart
  keeps all of its data". The preview, **Update**, the JSON export and undo all use the whole chart, so
  changing the title, a colour or an option never drops what the sheet does not show. A cell you edit in the
  window changes that same cell of the chart. **+ Row**, **+ Column** and **⇄ Transpose** need the whole sheet
  in view, so on a chart like this they change nothing and say "This chart has more data than the sheet can
  show; edit its structure in Excel or reduce it first". **− Row** and **− Column** work on the whole sheet,
  at the cell you are in, the one you last clicked, typed in or moved to with Enter or an arrow (with none in view, as after opening a new chart, they change nothing and say "Click a cell in the row to remove first" or "Click a cell in the column to remove first"; on the header row, the series-name column or a sheet at its smallest they say why nothing was removed),
  and a paste goes in as far as the sheet already reaches (it never grows it, and the note says the sheet can't grow while only part of the chart is shown). Only a config past the
  chart's own limits (256 series, 4,096 categories) from the JSON box, a share link, a slide's tag, a
  template or an **Insert batch** list is cut, to its first series and categories, and a note says "Opened the first N series and M
  categories of S × C" (an Insert batch says it once, "N charts were cut to what a chart holds"). A paste that would take an ordinary sheet past 20,000 cells goes in as far as it fits
  (the cells already there are never cut) and a note says "Pasted the first 12 rows and 4 columns; a chart holds at most ... series and ... categories" (with the counts that went in); **+ Row**
  and **+ Column** at the limit add nothing and say so.
- **Lists you write by hand** — at most **256** entries each of value lines,
  callouts, bands, waterfall "of which" groups (and the indices in each group),
  waterfall total and spacer indices, and the pie's explode and breakout
  indices; the rest are ignored. A chart that needs more than that is not a
  chart a slide can carry. They count toward the shapes-per-chart estimate below.
- **Label nudges** (`labelOffsets`) — the first **10,000** entries are read. A distance that is not a
  number, or is longer than 10,000 points, is ignored. They add no shapes. What belongs to a label moves with it: a callout's box, the plate
  behind a value line's, a band's or a ring's text, a legend's colour, and the label's end of a callout's tail or a slice's leader.
- **Shapes per chart** — a chart that would need more than **131,072**
  shapes on the slide is refused, before anything is drawn or deleted, with
  the line "This chart is too large to draw". The chart already on the slide
  stays as it is. A 4,096 x 256 line chart is about 3.1 million, and no slide
  holds that; a 100 x 100 heatmap is 10,000 and is fine. Use fewer categories
  or series. A chart whose saved settings ask for a grid that large (a deck
  from someone else can carry one) is sized from its category and series
  counts first and refused the same way, without being worked out; Explode
  refuses it with the same line, and Same Scale leaves it out of the run and names it in its note
  ("Skipped 1 chart it could not draw — …"), rescaling the rest. The live preview, Download SVG/PNG and
  the batch box refuse it the same way. Only a grid that is clearly
  past the limit is turned away on counts alone; a borderline one is drawn
  out and counted exactly.
- **Chart settings read at once** — a deck-wide read (Same Scale, the deck scan behind it) keeps at
  most **64 MiB** of saved chart settings (and part lists) in memory. A deck from someone else can carry a chart
  whose settings run to tens of megabytes; ordinary charts are a few kilobytes, so thousands fit.
  Charts are read in deck order until one would pass the budget; that one and every chart after it are left out of the read and named in its note ("1 chart is too large to read with the others" or "N charts are too large to read with the others"), and the run does not call itself complete. Shrink or
  delete the oversized charts, or run the command on fewer slides. Saved part lists count towards the 64 MiB, and Same Scale on a
  selection keeps the same budget: past it, it names how many selected charts are too large and changes nothing.
- **Shapes in one Same scale** — Same scale builds every chart in the run before it redraws any, so the charts together may
  hold at most about 2.1 million estimated shapes (the estimate runs 4 to 12 times over what a chart draws; a few hundred
  ordinary charts, or twelve 1000 x 20 ones). Past that it says "Too many chart shapes for one Same scale — select fewer
  charts and try again" and changes nothing: select some of the charts, or run it on fewer slides.
  A chart too large to be drawn at all (a forged or damaged setting of thousands of categories and series) does not count
  towards it: Same scale skips that chart, as it always did, and the others still share one scale. The check stops reading
  at the chart that passes the limit, so a refusal does not wait for the whole deck to be read.

## Troubleshooting

- **The add-in does not appear under My Add-ins, or the upload is refused** —
  PowerPoint is below PowerPointApi 1.10: Windows before Version 2601, Mac
  before 16.105, volume-licensed/LTSC Office, or iPad. Nothing in the pane can
  change that; update PowerPoint or use PowerPoint on the web (see
  *Requirements* under Getting started).
- **Chart not recognised for editing** — it must carry the SSF Charts tag;
  charts inserted before tagging existed can't be re-opened.
- **"Part of SSF Charts … could not be loaded"** — either the connection
  dropped, or a new version was published while your pane was open, so the pane
  is holding a page whose files have been replaced. The browser gives the same
  error for both, so the message names both. Close the pane and open it again.
  Your slides are untouched; nothing was lost, and the chart you were working on
  is still on the slide.
- **Other languages** — the pane is translation-ready and localises itself from
  `Office.context.displayLanguage`, but **no dictionary ships today**: every
  string is English. Adding one is a single entry in `DICTS` in
  `src/taskpane/i18n.ts`, and it reaches the pane's status and error messages,
  and the static labels whose text is a catalogue key. It does not reach
  everything: the labels of the controls the pane builds in code (Axis scale
  min, Segment order, Labels: decimals …), the offer of a new slide when a crowded one is slow, and its `title`/`aria-label`
  attributes stay English, and so does what a chart prints beyond its numbers —
  month names on a Gantt or heatmap, "Today", "Less"/"More", "no data",
  "CAGR n/a", "Gap", and the alt text. A chart set to da-DK writes its numbers
  the Danish way (1.234,5) and the rest in English. This line used to promise
  German, which the repo's own test asserts the pane does not have.
