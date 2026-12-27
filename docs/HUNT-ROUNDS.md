# Counting the review rounds

How many issues each review round found, counted the same way every time. Sources: pull requests #724 to #727, #735, #736, #737, #738, #739, #740, #741, #742, #743, #744, #745, #746, #747, #748, #749, #750, #751, #752, #753, #754, #755, #756, #757, #758, #759, #760, #761, #762, #763, #764, #765, #766, #767, #768, #769, #770, #771, #772, #773, #774, #775, #776, #777, #778, #779, #780, #781, #782, #783, #784, #785, #786, #787, #788, #789, #790, #791, #792, #793, #794, #795, #796, #797, #798 and #799.

## Rules

- **BUG**: the product does something wrong or tells the user something untrue.
- **SECURITY**: something an outsider could use, or a missing protection, whatever its severity.
- **NIT**: wording, cosmetics, stale documents and comments, or a fault in the harness only.
- Findings with one cause count once.
- A finding the reviewers disproved is not counted in the three above. It has its own column.
- Found means counted whether it was fixed or deferred. Deferred has its own column.

## Rounds

| Round | Bugs | Security | Nits | Disproved | Deferred | Note |
| --- | --- | --- | --- | --- | --- | --- |
| 1 to 49 | about 440 together | not counted | not counted | not counted | not counted | Not kept per round. |
| 50 | 13 | not counted | not counted | not counted | not counted | |
| 51 | 5 | not counted | not counted | not counted | not counted | |
| 52 | 7 | not counted | not counted | not counted | not counted | |
| 53 | not counted | not counted | not counted | not counted | not counted | |
| 54 | not counted | not counted | not counted | not counted | not counted | |
| 55 | none | none | none | none | none | No hunt: two product changes. |
| 56 | 11 | 11 | 36 | not recorded | 4 | Deferred: `BACKLOG.md` item 27's Pareto note, and items 42, 43 and 44. |
| 57 | 19 | 1 | 31 | 62 | 1 | Deferred: `BACKLOG.md` item 45 (a nit). |
| 58 | 19 | 2 | 13 | 36 | 1 | Deferred: drawing with a font of the person's own; the promise of one is gone. The owner has since decided against it. |
| 59 | 12 | 4 | 13 | 26 | 1 | Deferred: "Enforce HTTPS", a repository setting. The owner has since said yes, and it is on. |
| 60 | 9 | none | 10 | 30 | none | Four of the bugs were made by round 59. |
| 61 | 10 | none | 13 | 30 | none | |
| 62 | 18 | none | 11 | 41 | 2 | Deferred: two nits, in `BACKLOG.md` items 33 and 34. |
| 63 | 9 | 1 | 7 | 32 | none | Four of the bugs were made by round 62. |
| 64 | 11 | none | 15 | 44 | none | Four of the bugs were made by round 63. |
| 65 | 10 | none | 14 | 22 | none | Two of the bugs were in round 64's own fixes and were mended before they shipped. |
| 66 | 9 | 1 low | 11 | 24 | none | Two of the bugs were made by round 65: the parked labels of scatter points. |
| 67 | 4 | 2 low | 14 | 29 | none | The fewest bugs since the count began; one was made by round 66: a combo's number left out. |
| 68 | 6 | none | 8 | 23 | none | Two of the bugs were made by rounds 66 and 67. The hidden band name was there from the start. |
| 69 | 4 | none | 28 | 42 | none | One bug was partly made by round 68: the plate of a long band name. Most nits were in the documents and in code nothing reached. |
| 70 | 9 | none | 20 | 37 | none | All small. Two were left by round 69: a formula note that stayed too long, and an Update that did not say a picture was refused. |
| 71 | 9 | none | 19 | 49 | none | Every action was run against every fault of the pretend host and against a Stop at twelve moments, which found three. Two came from round 70's note about a refused picture. |
| 72 | 14 | none | 14 | 52 | none | Every decoration was tried with every other on all 25 kinds for the first time, which found four of the seven drawing bugs. Four bugs of the round came from round 71's fixes; one of them, part codes read as numbers, was fixed before round 71 went out. |
| 73 | 6 | none | 13 | 53 | none | Four of the six bugs came from round 72's fixes, three of them in drawing. The drawing fixes were counted against round 71's engine on 2,240 charts before they were taken. |
| 74 | 12 | none | 18 | 54 | none | Four of the bugs came from round 73's fixes; the two in drawing were corrected in #752 before it was merged. |
| 75 | 8 | none | 12 | 52 | none | Three of the bugs came from the fixes of rounds 73 and 74. No bug in the code that writes to the slide. A slow pattern in this round's own date fix was caught by CodeQL and corrected before the merge. |
| 76 | 3 | none | 6 | 45 | none | Two of the bugs came from the fixes of rounds 74 and 75. The pane and the security review came back empty. |
| 77 | 4 | 1 low | 10 | 49 | none | The growth arrow, found again in rounds 72 to 76, got a fix at its root: the plot makes room for it. The security item is a pane frozen for seconds by a config at the size caps. |
| 78 | 5 | 2 low | 8 | 81 | 1 | Deferred: a measured zero in a column or a waterfall prints no number, kept as a judgement call in `BACKLOG.md` §3. One bug, room made for an arrow that is not drawn, came from round 77's fix. Both security items are work without a bound at the size caps. |
| 79 | 5 | 1 low | 5 | 40 | none | One bug, a pasted table that starts on a date read as one column, came from round 78's fix. The security item is a chart of 25,000 shapes with 256 callouts, or many panels of one, that froze the pane for 7 to 25 seconds. |
| 80 | 3 | none | 4 | 64 | none | Two bugs were the growth arrow again, so its placement became one rule in a file of its own. The security review came back empty. The third bug: Excel headers that are hours of one day all got the same name. |
| 81 | 10 | none | 12 | 88 | none | Three were the growth arrow and its text, which labels moved onto after it was placed; it is now placed last. Two were Excel hours, one a chart grouped by a call PowerPoint answered too late. |
| 82 | 7 | 1 low | 6 | 75 | 1 | Six bugs were a text standing on another text, a line or a column, the axis title on its top number the most visible. The security item is reading a very large deck whole for its slide size. Deferred: a waterfall's hatched gap covers the bar under it, a judgement call in `BACKLOG.md` §3. |
| 83 | 11 | 1 low | 12 | 82 | 0 | The most visible bug: in a waterfall with many bars, white numbers wider than their bars ran out over the white slide. Six more were captions and labels on top of something, three were in what the pane says or does. The security item is a number suffix of thousands of characters. |
| 84 | 13 | 2 low | 8 | 67 | 0 | Ten bugs were a name or number on top of something, cut off, missing or too faint; two were undo and Same scale notes in the pane, one a formula reference. The security items are in the skill's scripts: a deck check that a hostile slide could keep busy for a minute, and a wrong key printed at full length. |
| 85 | 8 | 1 low | 8 | 49 | 0 | Every bug was in a drawing: axis names missing or too small, a line through a number or a name, a month skipped, a missing colour key, a blank drawn as zero, and an agenda in black on a dark slide. The security item was a chart file that could keep the skill's scripts busy. |
| 86 | 9 | 1 low | 13 | 59 | 0 | Six bugs were in drawings: numbers run together, a number or name on a column or bubble, names too small, a year missing. Two were wrong values (a histogram's edge, a share rounded up to 100%), one the agenda preview by keyboard. The security item was a deck that could freeze the pane. Nearly all nits were stale sentences in the documents. |
| 87 | 7 | 1 low | 10 | 47 | 0 | Four bugs were wrong values or a wrong scale (Same scale on clustered-stacked charts, shares near 100% in two more places, a working week in words), three were numbers or names that touched. The security item was chart settings with a huge list where one value belongs. Six of the nits were in the documents and a script. |
| 88 | 6 | 2 low | 10 | 66 | 0 | Two bugs were names or numbers on each other (three close value lines, a bump chart's shared ranks), two were in the skill's deck script (a chart larger than the slide, a config file written over), one an untrue note about styles, one a crash on two wrong settings at once. Both security items were a hostile deck's settings: stray fields by the million, and long text where a word, a colour or a number belongs. |
| 89 | 8 | 1 low | 10 | 54 | 0 | Four bugs were value lines, a grand total and a comment's line that read wrong; the worst, a value line past the data at the axis' last mark, was found while checking another fix. Three were in the skill's scripts (tile map notes, an agenda's slide size), one an error note that turned green. The security item was the pane's half of round 88's stray fields. |
| 90 | 9 | 3 low | 4 | 52 | 0 | The review of the pane, the PowerPoint drawing code and the Excel page came back empty. Five bugs were value lines: a number rounded, a number hidden, two totals struck, a line at the wrong place on a logarithmic axis. One was a band over the quadrants' names, one an untrue description for screen readers, two in the skill's scripts. The security items were a hostile deck's value lines: hundreds of thousands of them, stray fields inside one, and many over thousands of columns. |
| 91 | 8 | 1 low | 7 | 57 | 0 | The review of the pane, the PowerPoint drawing code and the Excel page found one wrong comment. Three bugs were project plans, two were logarithmic axes, one a value line's number far from its line, two the skill: a guide that named rows a config does not have, and a config in the Windows code page. The security item was a chart in a deck nested so deep that nothing could write it back. |
| 92 | 9 | 2 low | 6 | 59 | 0 | Four bugs were drawings: the numbers of close points on one line ran together, a plan's arrows struck dates, a phase name was struck by its bar, a value line's number was struck by a difference line. Three were axes and value lines in the engine, one a leftover minimum in the pane, one an unhelpful refusal in the skill. The security items were deeply nested settings read by paths that had no check of their own, and install scripts in the build. |
| 93 | 6 | 0 | 9 | 53 | 0 | Three bugs came with round 92's own fixes: the pass that keeps a line's numbers apart took half a minute in a tiny crowded chart and could not use the spot under a point, and a chart nested too deep was passed over in silence. The others: a scale lost on undo, a bump chart's name at an edge its line does not reach, and a wrong refusal in the skill. The security review found no way in for an outsider. |
| 94 | 10 | 0 | 7 | 57 | 0 | Eight bugs were drawings with a number or label that a line, a bar or an edge spoiled: two in the pass that keeps a line's numbers apart, a trend's note, a waterfall's detail columns, radial bars, a gantt date on a dark theme, a funnel label and a pie's breakout. The others: a combo's scale that cut a waterfall step, and an Excel setting changed while Generate ran. The security review found no way in for an outsider. |
| 95 | 8 | 0 | 5 | 44 | 0 | Seven bugs were drawings: numbers and names struck by a line, two numbers run together, a pie's label behind its breakout bar and weekday names on each other. One of them came with round 94's own fix. The eighth: a very wide table was inserted with blank cells. The security review found no way in for an outsider. |
| 96 | 4 | 2 | 7 | 54 | 0 | A long table ran off the slide under a green note, a breakout pie's dashed line crossed the label beside "Other", round 95's trend rule cost small scatters some axis numbers, and a sorted Marimekko with a negative cell was out of order. Both security items are in the script that checks a deck: a slide built to hang it, and terminal codes in a title. |
| 97 | 6 | 3 low | 5 | 61 | 0 | One bug was a wrong value: a clustered-stacked segment's percent was of the whole category, not of its own stack. The others were drawings: a pie's line through a name, a point's name on a quadrant's name, a KPI number that vanished, a chapter number too dark to read and a table hung off the slide. The security items are all in the project's own checking scripts: terminal codes from a file, a deck and a crash report built to hang them. |
| 98 | 6 | 2 low | 9 | 52 | 0 | One bug was a wrong sign: a waterfall that opens on a loss showed its gains as negative percents. The others were a KPI change typed with a dash and read as no change, value labels cut by an axis break, the bubble size key on a quadrant's name, a table and a process flow wider than a portrait slide, and a table of 39 or 40 rows hung off a slide it fits. Both security items are in the project's own checking scripts. |
| 99 | 8 | 2 low | 11 | 53 | 0 | Two bugs were at an axis break: its line through a column's total, and a label with no height for it. The others were a scatter's palest points in all but the slide's colour, the percent of a waterfall's total after an opening loss, KPI changes in brackets, with arrows and with other minus signs, the spoken description of a tile map and a Marimekko, a chart three times as wide as tall hung off a portrait slide, and step names cut without a word. Both security items are in the project's own checking scripts. |
| 100 | 9 | 1 low | 6 | 49 | 0 | The most visible were agenda slides that hung off a deck that is not 16:9, a gantt that froze the pane on a date cell with an enormous number, and labels lost on a pale band on a dark slide. The others were a red caption lost on a grey slide, axis numbers on a waterfall's last bar, KPI falls with a currency or text round them, and three overlaps in scatter and bubble charts. The security item is in the project's own scripts. |
| 101 | 5 | 1 low | 13 | 61 | 0 | One bug was an untrue note: a chart put over a full slide was reported as "Done.". The others were a cascade's number cut in half by a long unit, a combo's number struck by its own line at a dip, words and target marks half lost on a coloured band on a dark slide, and a KPI change of zero read as a rise when a year stood after it. The security item is in the project's own scripts. |
| 102 | 12 | 3 low | 13 | 67 | 0 | Six bugs were names or numbers beside or in a chart that were shrunk to almost nothing, cut or left out: all the names beside a combo when its line had the longest one, a cascade's numbers with a long unit, a Marimekko with an empty column. The security items are in scripts, one of them in the skill's: text nobody can see was printed as it stood. |
| 103 | 6 | 2 low | 9 | 62 | 0 | Three bugs were numbers of a sideways line or combo, struck by a line or by one another. The security items are in scripts: both are the rest of what round 102 fixed. |
| 104 | 8 | 1 low | 10 | 51 | 0 | Seven bugs were drawings where text and marks met, or a weak grey. The security item is in scripts, and came with round 103's own fix. |
| 105 | 5 | 1 low | 7 | 44 | 0 | Five small drawing bugs, four of them older than round 104. The security item (a slow drawing) and one bug came with round 104's own fixes. |
| 106 | 5 | 0 | 9 | 44 | 0 | Five small bugs: four came with round 105's own fixes, and one is an older sentence in Same scale that left the combos out without a word. |
| 107 | 4 | 0 | 11 | 59 | 0 | Four small bugs: two came with round 106's own fixes. The other two are older: a number struck at a combo's low point, and Same scale taking small multiples for a stack. |
| 108 | 10 | 1 low | 12 | 50 | 0 | Mostly older faults in corners not looked at before: Target marks over numbers, small multiples with a blank series, numbers written as text. One came with round 107. The security item: many Error rows in small multiples could hold the pane for 20 seconds or more. |
| 109 | 5 | 0 | 5 | 48 | 0 | All five bugs are older than round 108 and small: numbers on marks in small combos, a mark on the edge of a band, band rows on a line chart. |
| 110 | 6 | 0 | 11 | 54 | 0 | Two of the six bugs came with round 109 (a moved number on an error bar, the old sparkline pin in the pane); the others are older and small. |
| 111 | 6 | 1 low | 6 | 34 | 0 | Three of the bugs and the security item came with rounds 109 and 110; the error bar through its bar's own number is the oldest and most visible. |
| 112 | 9 | 0 | 7 | 47 | 0 | Two of the nine bugs came with round 111 (the pin a passing second row lost, the search while it is typed) and one was left over from it (error bars in small charts); the others are older and small. |
| 113 | 7 | 0 | 8 | 59 | 0 | Two of the seven bugs came with round 112 (a panel with an arrow drew shorter bars, a held pin landed on the next chart); the others are older and small. |
| 114 | 3 | 0 | 6 | 54 | 0 | All three bugs are older and small, two of them in the Gantt. The security review and the review of the pane, PowerPoint and Excel found nothing. |
| 115 | 7 | 0 | 5 | 59 | 0 | All seven bugs are small and older, except that round 114's rule for the critical path could start at a section header. The security review found nothing. |
| 116 | 7 | 2 low | 12 | 74 | 0 | One bug came with round 115's date rule (a time zone written "+02"); the others are older. Both security items cost a hostile file some seconds. |
| 117 | 9 | 1 low | 16 | 46 | 0 | Four of the bugs finish what round 116 fixed in one place only; the drawing ones are older. The security item costs a hostile file some seconds. |
| 118 | 5 | 2 low | 9 | 57 | 0 | Three of the bugs and one security item finish or come with what round 117 changed; the others are older. Both security items cost a hostile file some seconds. |
| 119 | 4 | 1 low | 15 | 60 | 0 | All older. Two of the bugs are colours on grey slides; the security item is a sibling of round 118's. |
| 120 | 6 | 1 low | 29 | 53 | 0 | All older. Two of the bugs are elements on a dark or grey slide. |
