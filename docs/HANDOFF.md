# Handoff, 2027-01-02

Where the work on SSF Charts stands, how the live tests are run, and what exists only on the computer they were run on. What the product
does is in `MANUAL.md`, what was measured in `WHAT-WE-KNOW.md`, and what is open in `BACKLOG.md`; this page only points at them.

## Branch

Rounds 53 to 147, four backlog items and the refactor are on `main` (pull requests #729, #730, #733, #734, #735, #736, #737, #738, #739, #740, #741, #742, #743, #744, #745, #746, #747, #748, #749, #750, #751, #752, #753, #754, #755, #756, #757, #758, #759, #760, #761, #762, #763, #764, #765, #766, #767, #768, #769, #770, #771, #772, #773, #774, #775, #776, #777, #778, #779, #780, #781, #782, #783, #784, #785, #786, #787, #788, #789, #790, #791, #792, #793, #794, #795, #796, #797, #798, #799, #800, #801, #802, #803, #804, #805, #806, #807, #808, #809, #810, #811, #812, #813, #814, #815, #816, #817, #818, #819, #820, #821, #822, #823, #824, #825, #826 and #827; this page came on #731). Rounds 148 (`claude/hunt-148`, #828), 149 (`claude/hunt-149`, #829), 150 (`claude/hunt-150`, #830), 151 (`claude/hunt-151`, #831), 152 (`claude/hunt-152`, #832), 153 (`claude/hunt-153`, #833), 154 (`claude/hunt-154`, #834), 155 (`claude/hunt-155`, #835), 156 (`claude/hunt-156`, #836), 157 (`claude/hunt-157`, #837), 158 (`claude/hunt-158`, #838), 159 (`claude/hunt-159`, #839), 160 (`claude/hunt-160`, #840), 161 (`claude/hunt-161`, #841), 162 (`claude/hunt-162`, #842), 163 (`claude/hunt-163`, #843), 164 (`claude/hunt-164`, #844), 165 (`claude/hunt-165`, #845), 166 (`claude/hunt-166`, #846), 167 (`claude/hunt-167`, #847), 168 (`claude/hunt-168`, #848), 169 (`claude/hunt-169`, #849), 170 to 172 (`claude/hunt-172`, one pull request, #851), 173 (`claude/hunt-173`, #852), 174 (`claude/hunt-174`, #853), 175 (`claude/hunt-175`, #854), 176 (`claude/hunt-176`, #855), 177 (`claude/hunt-177`, #856), 178 (`claude/hunt-178`, #858), 179 (`claude/hunt-179`, #859), 180 (`claude/hunt-180`, #860), 181 (`claude/hunt-181`, #861), 182 (`claude/hunt-182`, #862), 183 (`claude/hunt-183`, #863), 184 (`claude/hunt-184`, #864), 185 (`claude/hunt-185`, #865), 186 (`claude/hunt-186`, #866), 187 (`claude/hunt-187`, #867), 188 (`claude/hunt-188`, #868), 189 (`claude/hunt-189`, #869), 190 (`claude/hunt-190`, #870), 191 (`claude/hunt-191`, #871), 192 (`claude/hunt-192`, #872), 193 (`claude/hunt-193`, #873), 194 (`claude/hunt-194`, #874), 195 (`claude/hunt-195`, #875), 196 (`claude/hunt-196`, #876), 197 (`claude/hunt-197`, #877), 198 (`claude/hunt-198`, #878), 199 (`claude/hunt-199`, #879), 200 (`claude/hunt-200`, #880), 201 (`claude/hunt-201`, #881), 202 (`claude/hunt-202`, #882), 203 (`claude/hunt-203`, #883), 204 (`claude/hunt-204`, #884), 205 (`claude/hunt-205`, #885), 206 (`claude/hunt-206`, #886), 207 (`claude/hunt-207`, #887), 208 (`claude/hunt-208`, #888), 209 (`claude/hunt-209`, #889), 210 (`claude/hunt-210`, #890), 211 (`claude/hunt-211`, #891), 212 (`claude/hunt-212`, #892), 213 (`claude/hunt-213`, #893), 214 (`claude/hunt-214`, #894), 215 (`claude/hunt-215`, #895), 216 (`claude/hunt-216`, #896) and 217 (`claude/hunt-217`, #897) follow: each mends a fault in the one before. Each is a bug hunt and security review. How each round's findings are counted is in `HUNT-ROUNDS.md`. Those up to 217 are merged to `main`, as is the backlog work of #898. Backlog item 50 (#899) and round 218 (`claude/hunt-218`, on top of it) are in pull requests, as are rounds 219 (`claude/hunt-219`), 220 (`claude/hunt-220`) and 221 (`claude/hunt-221`), each on top of the one before.

## Done

- **Round 53:** Update, picture Update, Explode and Same Scale in PowerPoint for the web. The new chart is drawn and checked before the old one
  is deleted, and a change that stops halfway is read back and finished, undone or said.
- **Round 54:** the agenda in a deck with two slide masters, placement of the small elements, draws on crowded slides, legacy charts whose
  anchor was dragged, shape bindings as an extra proof, notes in the Excel companion, pasting a table from HTML, and issue #723 (16 of 29
  mutants killed, 13 recorded as equivalent).

- **Round 55:** Edit selected chart and Explode refuse a selection of several charts; the Excel page says when cells are shown in thousands or millions.
- **Round 56:** a bug hunt and security review, 11 bugs, 11 security findings and 36 nits fixed or deferred; the counts and the four deferred items are in `HUNT-ROUNDS.md`.
- **Round 57:** the same again, 19 bugs, 1 security finding and 31 nits. The largest: an update now reads the new chart off the slide before it deletes the old one (`src/render/new-chart-proof.ts`).
- **Round 58:** 19 bugs, 2 security findings and 13 nits, merged in #737. The largest: an ungrouped chart whose settings PowerPoint lost no longer doubles at the next Update; the skill refuses a preview or picture that is too big, naming the chart.
- **Round 59:** 12 bugs, 4 security findings and 13 nits, merged in #738. The largest: a chart that PowerPoint grouped after the pane stopped waiting can be found and edited; a callout moves to a place that covers no label.
- **Round 60:** 9 bugs, no security findings and 10 nits, merged in #739. The largest: a group a person made around a loose chart is never taken for the chart itself.
- **Round 61:** 10 bugs, no security findings and 13 nits, merged in #740. The largest: on a clustered chart a callout points at the bar it names and an error bar stands on the bar it measures; the skill refuses a chart kind it does not know and names the nearest.
- **Round 62:** 18 bugs, no security findings and 11 nits, merged in #741. The largest: where stacks stand side by side, growth arrows, the mean line, error bars and callouts follow the tallest stack; a slide somebody else adds while the pane adds its own keeps its title and text.
- **Round 63:** 9 bugs, 1 security finding and 7 nits, merged in #742. The largest: a bridge whose first column is a total keeps it from open to update; a title or chart type out of a deck is cut where a note repeats it, so a made-up deck cannot freeze the pane.
- **Round 64:** 11 bugs, no security findings and 15 nits, merged in #743. The largest: a chart ungrouped in PowerPoint is recognised at the next Update instead of being drawn twice; moved labels of a scatter chart follow their points when a column comes or goes.
- **Round 65:** 10 bugs, no security findings and 14 nits, merged in #744. The largest: a tile map names the categories it cannot place; one long name no longer shrinks a radar or gauge to a dot; a moved scatter label follows its point while the sheet is typed in.
- **Round 66:** 9 bugs, 1 low security finding and 11 nits, merged in #745. The largest: the numbers of close lines no longer read as each other's; the line of a combo chart no longer runs through the column totals; a division by zero inside a formula is an error.
- **Round 67:** 4 bugs, 2 low security findings and 14 nits, merged in #746. The largest: an output file name with a colon no longer ends as an empty file on Windows, and a copied chart link no longer carries the sender's Office version and language.
- **Round 68:** 6 bugs, no security finding and 8 nits, merged in #747. The largest: a band's name is no longer hidden under the data, and a damaged chart link says so.
- **Round 69:** 4 bugs, no security finding and 28 nits, merged in #748. The largest: a band's name longer than its band is whole, and a formula that gives no number says so.
- **Round 70:** 9 small bugs, no security finding and 20 nits, merged in #749. The most visible: a difference arrow's caption no longer stands on the next column.
- **Round 71:** 9 small bugs, no security finding and 19 nits, merged in #750. The most visible: the difference arrow no longer runs through a series' name on a line chart, and amounts in złoty, koruna, lei and other currencies written as a word are read.
- **Round 72:** 14 small bugs, no security finding and 14 nits, merged in #751. The most visible: the growth arrow on a waterfall stands over the bars between its ends, and undo of a change of chart type keeps the series colours.
- **Round 73:** 6 small bugs, no security finding and 13 nits, merged in #752. The most visible: a whole-number table written 1.234.567 is read right, and a growth arrow no longer runs through a peak's number.
- **Round 74:** 12 small bugs, no security finding and 18 nits, merged in #753. The most visible: every ending of Same scale and of a stopped Insert batch says what it left on the slide.
- **Round 75:** 8 small bugs, no security finding and 12 nits, merged in #754. The most visible: a version number such as 2022.3.20 is a label again, and the published site carries the licence notices of the libraries it bundles.
- **Round 76:** 3 small bugs, no security finding and 6 nits, merged in #755. The most visible: the growth arrow of a waterfall stands over the bars.
- **Round 77:** 4 small bugs, 1 low security finding and 10 nits, merged in #756. The most visible: the chart makes room for its growth arrow, so the arrow passes over every column between its ends.
- **Round 78:** 5 small bugs, 2 low security findings and 8 nits, merged in #757. The most visible: a short stage of a cascade says its number.
- **Round 79:** 5 small bugs, 1 low security finding and 5 nits, merged in #758. The most visible: the growth arrow no longer runs through the marks at its own ends.
- **Round 80:** 3 small bugs, no security finding and 4 nits, merged in #759. The growth arrow now follows one rule (`src/core/growth-arrow.ts`): it passes over everything drawn between its ends.
- **Round 81:** 10 small bugs, no security finding and 12 nits, merged in #760. The growth arrow is placed after the labels have settled, and the gap labels of a waterfall with a target stand clear (`src/core/target-gap.ts`).
- **Round 82:** 7 small bugs, 1 low security finding and 6 nits, merged in #761. The most visible: the axis title stands on a line of its own over the top number.
- **Round 83:** 11 bugs, 1 low security finding and 12 nits, merged in #762. The most visible: a waterfall's number wider than its bar stands over the bar (`segmentLabelNode`).
- **Round 84:** 13 bugs, 2 low security findings and 8 nits, merged in #763. The most visible: sideways line numbers no longer run together (`separateSidewaysLabels`), and a crowded date axis keeps whole dates (`spacedNames`).
- **Round 85:** 8 bugs, 1 low security finding and 8 nits, merged in #764. The most visible: a crowded axis names every so many columns whatever its names are (`thinsOut`), and a stacked waterfall has a legend (`waterfallFrame`).
- **Round 86:** 9 bugs, 1 low security finding and 13 nits, merged in #765. The most visible: a value line's number leaves a column that is under it (`settleValueLineLabels`), and a quadrant's name a bubble (`settleQuadrantNames`).
- **Round 87:** 7 bugs, 1 low security finding and 10 nits, merged in #766. The most visible: Same scale on clustered-stacked charts (`dataExtent`), and a field of the wrong kind in stored settings is left out (`knownStyle`, `singleValues`).
- **Round 88:** 6 bugs, 2 low security findings and 10 nits, merged in #767. An object of settings is read to its first 200 fields (`fewFields` in `chart.ts`); the deck script fits a chart to the slide (`fitToSlide`) and does not write over a file that is no `.pptx`.
- **Round 89:** 8 bugs, 1 low security finding and 10 nits, merged in #768. The most visible: a value line past the data was drawn at the axis' last mark; the axis now grows to hold it (`scaleForValueLines`).
- **Round 90:** 9 bugs, 3 low security findings and 4 nits, merged in #769. The most visible: a value line typed as 99.5 was labelled "100".
- **Round 91:** 8 bugs, 1 low security finding and 7 nits, merged in #770. The most visible: in a plan with overlapping tasks the dependency arrows ran through the bars and their dates.
- **Round 92:** 9 bugs, 2 low security findings and 6 nits, merged in #771. The most visible: on a line chart with many points, neighbouring numbers ran together as one.
- **Round 93:** 6 bugs, no security finding and 9 nits, merged in #772. The most visible: Ctrl+Z after Same scale brought a chart back without the shared scale.
- **Round 94:** 10 bugs, no security finding and 7 nits, merged in #773. The most visible: the ring numbers of radial bars were half hidden behind the first bar.
- **Round 95:** 8 bugs, no security finding and 5 nits, merged in #774. The most visible: a scatter chart's names were struck by the trend and the partition lines.
- **Round 96:** 4 bugs, 2 low security findings and 7 nits, merged in #775. The most visible: a table of more than about 25 rows ran off the slide.
- **Round 97:** 6 bugs, 3 low security findings (in the project's own scripts) and 5 nits, merged in #776. The most visible: a KPI tile did not draw a number such as "12.345.678".
- **Round 98:** 6 bugs, 2 low security findings (in the project's own scripts) and 9 nits, merged in #777. The most visible: a waterfall that opens on a loss showed its gains as negative percents.
- **Round 99:** 8 bugs, 2 low security findings (in the project's own scripts) and 11 nits, merged in #778. The most visible: the lowest values of a scatter with a colour scale could not be seen on the slide.
- **Round 100:** 9 bugs, 1 low security finding (in the project's own scripts) and 6 nits, merged in #779. The most visible: agenda slides hung off a deck that is not 16:9.
- **Round 101:** 5 bugs, 1 low security finding (in the project's own scripts) and 13 nits, merged in #780. The most visible: a chart put over a full slide was reported as "Done.".
- **Round 102:** 12 bugs, 3 low security findings (in scripts) and 13 nits, merged in #781. The most visible: every name beside a combo was set at 5 pt when its line had the longest one.
- **Round 103:** 6 bugs, 2 low security findings (in scripts) and 9 nits, merged in #782. The most visible: a sideways line ran through its own numbers.
- **Round 104:** 8 bugs, 1 low security finding (in scripts) and 10 nits, merged in #783. The most visible: a scatter's trajectory ran through the names of its own points.
- **Round 105:** 5 bugs, 1 low security finding and 7 nits, merged in #784. The most visible: a bubble chart's size key printed over the colour ramp's numbers or a quadrant's name.
- **Round 106:** 5 bugs, no security finding and 9 nits, merged in #785. The most visible: a sideways combo's line name printed over the row totals, after round 105.
- **Round 107:** 4 bugs, no security finding and 11 nits, merged in #786. The most visible: in a combo with two or more lines, a number at a low point was struck by its own line.
- **Round 108:** 10 bugs, 1 low security item and 12 nits, merged in #787. The most visible: a Target mark ran through the number of the bar it crosses.
- **Round 109:** 5 bugs, no security item and 5 nits, merged in #788. The most visible: in a small combo a line's number stood on its own marker.
- **Round 110:** 6 bugs, no security item and 11 nits, merged in #789. The most visible: the chart-type search found nothing for "bar", "column" or "donut".
- **Round 111:** 6 bugs, 1 low security item and 6 nits, merged in #790. The most visible: an error bar ran through the number of its own bar.
- **Round 112:** 9 bugs, no security item and 7 nits, merged in #791. The most visible: in small multiples a callout for one series stood on every panel.
- **Round 113:** 7 bugs, no security item and 8 nits, merged in #792. The most visible: in small multiples the panel with a growth arrow drew shorter bars than the others.
- **Round 114:** 3 bugs, no security item and 6 nits, merged in #793. The most visible: a Gantt's critical path was not always the chain that ends last.
- **Round 115:** 7 bugs, no security item and 5 nits, merged in #794. The most visible: a line chart of ratios ("1:100", "1:200") was spaced as if they were years.
- **Round 116:** 7 bugs, 2 low security items and 12 nits, merged in #795. The most visible: an error bar stood on the baseline of a period with no value.
- **Round 117:** 9 bugs, 1 low security item and 16 nits, merged in #796. The most visible: weekend stripes, phase bands and quadrants all but vanished on a light grey or cream slide.
- **Round 118:** 5 bugs, 2 low security items and 9 nits, merged in #797. The most visible: the cells with no data and the default gridlines had the colour of a light grey slide.
- **Round 119:** 4 bugs, 1 low security item and 15 nits, merged in #798. The most visible: a radar with a scale for each spoke drew every negative value on the centre.
- **Round 120:** 6 bugs, 1 low security item and 29 nits, merged in #799. The most visible: a table inserted on a dark slide was black on dark.
- **Round 121:** 14 bugs, 2 security items and 17 nits, merged in #800, with the causes of round 120's findings. The most visible: a text of several lines was measured as one line, so the growth caption stood on a title's second line.
- **Round 122:** 6 bugs, 1 security item and 7 nits, merged in #801. The most visible: a series named "Start" or "Today" with its numbers written as text was drawn blank.
- **Round 123:** 2 bugs, 1 security item and 11 nits, merged in #802. The most visible: a tab in a text jumped to a tab stop on the slide.
- **Round 124:** 4 bugs, no security item and 11 nits, merged in #803. The most visible: error bars ran through a callout's sentence.
- **Round 125:** 8 bugs, 1 low security item and 10 nits, merged in #804. The most visible: with columns of one height the grand total stood over the last column as if it were its own total.
- **Round 126:** 9 bugs and 12 nits, merged in #805. The most visible: a grouped box plot's mean line and arrows spoke of the first group alone.
- **Round 127:** 6 bugs and 11 nits, merged in #806. The most visible: a chart inserted as a picture could leave the pane on "Working…" for ever.
- **Round 128:** 3 bugs and 8 nits, merged in #807. The most visible: a callout on a line below zero pointed at the zero line.
- **Round 129:** 9 bugs and 12 nits, merged in #808. The most visible: an element inserted while a chart was being drawn wrote to the slide at the same time.
- **Round 130:** 10 bugs and 13 nits, merged in #809. The most visible: with an error bar or a target, a bar's number could disappear in the axis break.
- **Round 131:** 8 bugs, 2 small security items and 12 nits, merged in #810. The most serious: an Update that waited for another action wrote to whatever chart the pane then held.
- **Round 132:** 9 bugs, 1 small security item and 12 nits, merged in #811. The most serious: Explode and Same scale that waited for another action changed the charts selected afterwards, and two quick saves of a deck style could lose it.
- **Round 133:** 4 bugs, no security item and 16 nits, merged in #812. The most serious: Update of a deleted chart could tell the person to delete the shapes of an ungrouped KPI tile or table.
- **Round 134:** 6 bugs, 1 small security item and 7 nits, merged in #813. The most serious: a Gantt task that is planned and not started lost its plan.
- **Round 135:** 6 bugs, no security item and 8 nits, merged in #815. The most visible: a median of 2.5 was printed as 3.
- **Round 136:** 10 bugs, no security item and 7 nits, merged in #816. The most visible: a chart whose title was deleted by hand moved down at the next update.
- **Round 137:** 11 bugs, no security item and 6 nits, merged in #817. The most visible: an untitled pie chart moved at every update (from round 136).
- **Round 138:** 9 bugs, no security item and 10 nits, merged in #818. The worst: Update of a pie or doughnut stalled PowerPoint for the web. The most visible: the names beside clustered columns said nothing of which column was which.
- **Round 139:** 7 bugs, no security item and 9 nits, merged in #819. The most serious: with Auto-update on, the warning that a chart may no longer match its data went away when another chart was drawn.
- **Round 140:** 10 bugs, no security item and 8 nits, on `claude/hunt-140`. The most serious: a recolour that stopped half-way left a chart in two colours, which the next Update called done.
- **Round 141:** 9 bugs, no security item and 9 nits, on `claude/hunt-141`. The most serious: after an update that stopped half-way, the next one could draw the chart smaller and call it done.
- **Round 142:** 9 bugs, no security item and 6 nits, on `claude/hunt-142`. The most serious: after an update that stopped half-way, the next one moved the chart, up to 80 points.
- **Round 143:** 8 bugs, 1 security item and 3 nits, on `claude/hunt-143`. The most serious: a chart from JSON with its stacks listed alternately changed when it was opened, and its callouts and arrows went to another series.
- **Round 144:** 8 bugs, no security item and 5 nits, on `claude/hunt-144`. The most serious: a chart whose place on the slide was not on record was torn apart by its next edit.
- **Round 145:** 10 bugs, 1 security item and 6 nits, on `claude/hunt-145`. The most serious: a chart PowerPoint refused the settings of at first moved, by up to 290 points, at its next edit.
- **Round 146:** 5 bugs, no security item and 6 nits, on `claude/hunt-146`. The most serious: pasted numbers with a space in them and a unit (1 234,5 kg) were split in two columns, over the data to the right.
- **Round 147:** 10 bugs, no security item and 7 nits, on `claude/hunt-147`. The most serious: a chart whose update stopped part-way moved by up to 69 points at its next update when it was drawn as a picture or had one shape made larger by hand.
- **Round 148:** 4 bugs, no security item and 8 nits, on `claude/hunt-148`. The most visible: the Datamark axis box did nothing on a sideways chart or a butterfly.
- **Round 149:** 5 bugs, no security item and 9 nits, on `claude/hunt-149`. The most serious: a slide added or deleted while a chart was being drawn on a slide of its own sent the rest of the chart to a neighbouring slide.
- **Round 150:** 7 bugs, no security item and 8 nits, on `claude/hunt-150`. The most serious: a slide of its own deleted while its chart was being grouped was reported as a successful insert.
- **Round 151:** 7 bugs, no security item and 8 nits, on `claude/hunt-151`. The most serious: a stacked radar left out the sector between its last spoke and its first. It also corrects the tests that still expected the way of finding a slide from before round 149.
- **Round 152:** 4 bugs, no security item and 6 nits, on `claude/hunt-152`. The most visible: in PowerPoint a stacked radar and a radar's peer range had lines the preview does not show.
- **Round 153:** 3 bugs, no security item and 13 nits, on `claude/hunt-153`. It also corrects two slips of round 151 and a test, which make CI fail on #831 and #832.
- **Round 154:** 2 bugs, no security item and 9 nits, on `claude/hunt-154`.
- **Round 155:** 3 bugs, no security item and 13 nits, on `claude/hunt-155`.
- **Round 156:** 7 bugs, no security item and 6 nits, on `claude/hunt-156`.
- **Round 157:** 4 bugs, no security item and 10 nits, on `claude/hunt-157`.
- **Round 158:** 4 bugs, no security item and 7 nits, on `claude/hunt-158`.
- **Round 159:** 4 bugs, no security item and 10 nits, on `claude/hunt-159`.
- **Round 160:** 6 bugs, no security item and 3 nits, on `claude/hunt-160`. The manifests carry version 1.0.2.0.
- **Round 161:** 3 bugs, no security item and 5 nits, on `claude/hunt-161`.
- **Round 162:** 7 bugs, no security item and 4 nits, on `claude/hunt-162`.
- **Round 163:** 4 bugs, no security item and 6 nits, on `claude/hunt-163`.
- **Round 164:** 6 bugs, 1 security item and 7 nits, on `claude/hunt-164`.
- **Round 165:** 5 bugs, 1 security item and 4 nits, on `claude/hunt-165`.
- **Round 166:** 7 bugs, 1 security item and 11 nits, on `claude/hunt-166`.
- **Round 167:** 6 bugs, 1 security item and 7 nits, on `claude/hunt-167`.
- **Round 168:** 5 bugs, 1 security item and 11 nits, on `claude/hunt-168`.
- **Round 169:** 7 bugs, no security item and 10 nits, on `claude/hunt-169`.
- **Round 170:** 7 bugs, no security item and 9 nits, on `claude/hunt-172`.
- **Round 171:** 12 bugs, no security item and 10 nits, on `claude/hunt-172`.
- **Round 172:** 22 bugs, no security item and 10 nits, on `claude/hunt-172`. Nine of the bugs and three of the nits came from the chart sweep (#850).
- **Round 173:** 11 bugs, no security item and 12 nits, on `claude/hunt-173`, which builds on #851. Fixed in the cloud; the live try in PowerPoint and Excel is still to do, above all the ring slices.
- **Round 174:** 6 bugs, 1 security item and 14 nits, on `claude/hunt-174`, which builds on round 173. Fixed in the cloud; the live try is still to do: a combo's two close line labels, dot charts and, for two sightings not reproduced offline (a radar's ring number beside its first bar, a sunburst name on its rim), a close look.
- **Round 175:** 3 bugs, 1 security item and 10 nits, on `claude/hunt-175`, which builds on round 174. Fixed in the cloud; the live try is shared with 173 and 174.
- **Round 176:** 10 bugs, 3 security items and 9 nits, on `claude/hunt-176` (#855), which builds on round 175. Fixed in the cloud.
- **Round 177:** 6 bugs, 2 security items and 10 nits, on `claude/hunt-177`, which builds on round 176. Fixed in the cloud; the live try is shared with 176 and 178.
- **Round 178:** 6 bugs and 9 nits, no security items, on `claude/hunt-178`, which builds on round 177. Fixed in the cloud; the live try is shared with 176 and 177.
- **Round 179:** 10 bugs and 8 nits, no security items, on `claude/hunt-179`, which builds on round 178. Fixed in the cloud; not yet tried in real PowerPoint.
- **Round 180:** 12 bugs and 13 nits, no security items, on `claude/hunt-180`, which builds on round 179. Fixed in the cloud; not yet tried in real PowerPoint.
- **Round 181:** 11 bugs, 1 low security item and 13 nits, on `claude/hunt-181`, which builds on round 180. Fixed in the cloud; not yet tried in real PowerPoint.
- **Round 182:** 4 bugs, 1 low security item and 13 nits, on `claude/hunt-182`, which builds on round 181. Fixed in the cloud; not yet tried in real PowerPoint.
- **Round 183:** 4 bugs, no security items and 11 nits, on `claude/hunt-183`, which builds on round 182. Fixed in the cloud; the pale specks came from a try in real PowerPoint and are to be looked at there again.
- **Round 184:** 7 bugs, no security items and 13 nits, on `claude/hunt-184`, which builds on round 183. Fixed in the cloud, not yet tried in PowerPoint; the sideways line chart's new zero line and the moved numbers are the things to look at.
- **Round 185:** 7 bugs, no security items and 10 nits, on `claude/hunt-185`, which builds on round 184. Fixed in the cloud, not yet tried in PowerPoint; where line and combo numbers now sit near the zero line deserves a look there.
- **Round 186:** 6 bugs, no security items and 5 nits, on `claude/hunt-186`, which builds on round 185. Fixed in the cloud, not yet tried in PowerPoint; line and combo numbers near the zero line deserve a look there.
- **Round 187:** 6 bugs, no security items and 4 nits, on `claude/hunt-187`, which builds on round 186. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 188:** 4 bugs, no security items and 4 nits, on `claude/hunt-188`, which builds on round 187. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 189:** 4 bugs, no security items and 4 nits, on `claude/hunt-189`, which builds on round 188. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 190:** 4 bugs, no security items and 4 nits, on `claude/hunt-190`, which builds on round 189. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 191:** 3 bugs, no security items and 3 nits, on `claude/hunt-191`, which builds on round 190. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 192:** 3 bugs, 1 low security item and 2 nits, on `claude/hunt-192`, which builds on round 191. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 193:** 4 bugs and 2 nits, on `claude/hunt-193`, which builds on round 192. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 194:** 2 bugs, 1 low security item and 4 nits, on `claude/hunt-194`, from `main` after round 193. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 195:** 3 bugs and 6 nits, on `claude/hunt-195`, on top of 194. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 196:** 4 bugs and 4 nits, on `claude/hunt-196`, on top of 195. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 197:** 5 bugs and 7 nits, on `claude/hunt-197`, on top of 196. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 198:** 8 bugs and 7 nits, on `claude/hunt-198`, on top of 197. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 199:** 5 bugs and 6 nits, on `claude/hunt-199`, on top of 198. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 200:** 2 bugs and 3 nits, on `claude/hunt-200`, on top of 199. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 201:** 2 bugs and 4 nits, on `claude/hunt-201`, on top of 200. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 202:** 2 bugs and 5 nits, on `claude/hunt-202`, on top of 201. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 203:** 3 bugs and 4 nits, on `claude/hunt-203`, on top of 202. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 204:** 1 bug, 1 security issue and 1 nit, on `claude/hunt-204`, on top of 203. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 205:** 1 bug and 8 nits, on `claude/hunt-205`, on top of 204. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 206:** 5 bugs and 6 nits, on `claude/hunt-206`, on top of 205. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 207:** 9 bugs, 1 security and 3 nits, on `claude/hunt-207`, on top of 206; 206 should merge only with it. Fixed in the cloud, not yet tried in PowerPoint or Excel.
- **Round 208:** 4 bugs and 2 nits, on `claude/hunt-208`, on top of 207; 886 and 887 should merge only with it. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 209:** 2 bugs and 4 nits, on `claude/hunt-209`, on top of 208. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 210:** 2 bugs and 3 nits, on `claude/hunt-210`, on top of 209. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 211:** 2 bugs, 1 security and 5 nits, on `claude/hunt-211`, on top of 210. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 212:** 3 bugs, 1 security and 4 nits, on `claude/hunt-212`, on top of 211. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 213:** 3 bugs, 1 security and 5 nits, on `claude/hunt-213`, on top of 212. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 214:** 2 bugs, no security and 2 nits, on `claude/hunt-214`, on top of 213. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 215:** 2 bugs, no security and 4 nits, on `claude/hunt-215`, on top of 214. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 216:** 6 bugs, no security and 4 nits, on `claude/hunt-216`, on top of 215. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 217:** 5 bugs, 1 low security item and 4 nits (one more nit recorded in the backlog, not fixed), on `claude/hunt-217`, on top of 216. Fixed in the cloud, not yet tried in PowerPoint. The last round before the owner's pause on 2026-12-31; the hunt resumed on 2027-01-02.
- **Round 218:** 7 bugs, no security and 3 nits, on `claude/hunt-218`, on top of backlog item 50. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 219:** 11 bugs, no security and 7 nits, on `claude/hunt-219`, on top of 218. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 220:** 9 bugs, no security and 4 nits, on `claude/hunt-220`, on top of 219. Fixed in the cloud, not yet tried in PowerPoint.
- **Round 221:** 8 bugs, no security and 5 nits, on `claude/hunt-221`, on top of 220. Fixed in the cloud, not yet tried in PowerPoint.
- **Four items from the backlog** the hunt had left (whole numbers, the Pareto's axis, long series names, combos in Same scale), merged in #814.
- **The refactor:** `app.ts`, `datasheet.ts` and `update-chart.ts` were split into the modules `CLAUDE.md` lists under "Where things live" (the new-chart insert is in `insert-new-chart.ts`, the grid's logic in `cell-number.ts`, `sheet-formula.ts`, `clipboard-grid.ts` and `sheet-model.ts`), and the long functions were cut into named steps.

## Open

- `BACKLOG.md`, §1: the whole open list, with what was left open after rounds 53 and 54 in items 32 and 36 to 38. The findings of rounds 56 on are in the CHANGELOG's Unreleased section.
- The three questions for the owner were answered on 2026-12-24. Round 55 did two of them (several charts selected, Excel cells in
  thousands); the Excel page's other chart kinds wait until after launch.
- Not seen on a real host: the read-back after a write that stalls, the sweep of dead bindings, the Update of a Ctrl+D copy of a legacy chart.
  Desktop PowerPoint and co-authoring were not tried.
- Issue #723 is still open on GitHub; closing it is the owner's.

## Next step

Read §1 of `BACKLOG.md` with the owner and pick the next items. Then try Update, Explode and Same Scale by hand in an ordinary browser:
every live result so far comes from one signed-in test browser, one account and one test deck.

## How the live PowerPoint tests are run

They drive a real, signed-in PowerPoint for the web in Chrome through the Playwright command line. They are not the `scripts/cycle.mjs` rounds.
Sign-in is the owner's alone: if a page asks for it, stop.

All scripts are in `.pw-session/` in the main checkout, which git ignores. Run them from there, in Git Bash.

1. **Open the browser**, if it is closed, from inside `.pw-session` (from the repository's own folder a settings file there fixes the page at 512 by 900, and the scripts miss): `playwright-cli -s=ms open --browser=chrome --headed --persistent --profile=C:/devtools/pw-profile`
   with the OneDrive "My files" address. A first try may fail; try once more. `bash r.sh big2.js 30` gives the window
   the size the scripts were tried in. "no item" means the add-in's button was not found: look at the ribbon with `shot.js`.
2. `bash r.sh route-only.js 40` sends the add-in's requests for its own site to the local build in `.pw-session/dist`. Needed after every opening. When it does not come back, close the browser (`playwright-cli -s=ms close`) and start from step 1.
3. `bash r.sh od.js 80` opens the test deck "Presentation.pptx". Then `bash r.sh open.js 100`, twice, and `bash r.sh esc.js 30` open the pane.
4. `bash load.sh <commit>` builds that commit in the `SSF-Charts-live` worktree with tracing on, reloads the deck and opens the pane. The pane shows
   the commit it runs. Reload only when PowerPoint says it has saved.
5. The tests:
   - `bash final.sh <commit>` is the whole round: insert, update, a chart damaged on purpose, Same Scale twice, Explode, update. About 12 minutes.
     Its picture step ends in a click timeout from the script; the trace shows that the picture was drawn.
   - `bash crowd.sh <commit>` inserts elements until the slide is crowded.
   - `bash bindlive.sh` makes a legacy chart and drags its anchor (it builds the commit written in the script).
   - `ins.sh <title>`, `upd.sh <value>`, `upd2.sh <value>` (the pane already holds the chart), `picupd.sh <title> <value>` and `ss.sh` are single steps.
   - `bash go.sh '<operations as JSON>' <seconds>` runs any sequence; `op.js` lists the operations.
6. `bash tr.sh <name>.txt` saves the pane's trace to `.pw-session/live`. Read it after every run: "Done." alone does not say how it went.
7. Read the slide itself too. `binds.js` lists the bindings and `ratio.sh` compares the bars of the chart on slide 1 with its data.

Excel: `xl1.js` makes a workbook, `xl2.js` loads the companion from `xl-manifest.xml`, `xl3.js` opens it and `xl4.js` runs the cases.

Things that cost time: a long session gets slow, so reload between rounds; heavy tests on the same machine slow PowerPoint down; an open
ribbon menu blocks clicks (`esc.js`); a script that prints nothing has tested nothing.

## Only on this computer

- `C:\devtools\pw-profile`: the browser profile that holds the sign-in. Do not copy it anywhere.
- `C:\devtools\SSF-Charts\.pw-session`: the scripts above, `live/` (all traces of 2026-12-23) and `notes/`.
- `C:\devtools\SSF-Charts\crashes\`: seven untracked reports from 2026-12-15. They are the owner's to judge; leave them.
- `C:\devtools\SSF-Charts-backup-2026-12-22.bundle`: the history before it was rewritten.
- `C:\devtools\SSF-Charts-main`: holds the `node_modules` the other worktrees link to. Remove it last, and remove a link only from PowerShell with
  `cmd /c rmdir`, never with `rm -rf`.
- In the test account's OneDrive: "Presentation.pptx" and "Book.xlsx", both made for these tests.
