# What we know now

`ROUND-LOOP-JOURNAL.md` is the reasoning record: eight thousand lines of how each
thing was learned, including the wrong turns, in the order they happened. It is
the right file to read when you want to know *why*.

It is the wrong file to read when you want to know *what is currently true*, and
that has cost this project real work — findings have been rediscovered because
nobody could locate them, and a fixed problem went on being quoted as broken for
an unknown number of rounds.

**This file is the short answer.** Lines marked ✓ carry a claim id and are
re-checked against the archive on every `npm run rounds` — see
`scripts/claims.mjs`. If one prints STALE, the world moved and this file is
wrong. Unmarked lines are believed but unchecked, which is a weaker thing.

**A ✓ line does not carry its own count, deliberately.** Five of them did until
2026-08-26 and every one had drifted — `36 of 36` was 112 of 114, `105 of 105`
was 118 of 118, `15 of 18` was 128 of 152. A frozen number in the file whose job
is to be current is the decay described two paragraphs up, reproduced inside the
cure. The claim id prints the live figure; a number written here only ages.

Numbers that ARE history — "it was 1 of 74 on 2026-08-15" — stay, and say so.

---

## The host

- **✓ A chart on a freshly added slide groups and keeps its config.**
  `fresh-slides-group`
  It was 1 of 74 on 2026-08-15. That figure is history and must not be quoted as
  current; it still appears, marked, in six places.
- **✓ The first chart of a multi-chart update costs ~2.2x a later chart of the
  same size.** `first-chart-costs-more`
  Position is now demonstrated with load measured (round 239). Load's independent
  effect is still open.
- **✓ The write syncs carry that 2.2x; the tag sync does not.**
  `tag-sync-is-not-the-writes`
  A within-call asymmetry, so it does not pay the between-round floor.
- **✓ The slowdown is entirely host-side** — our idle between calls is 1ms in the
  fastest round and the slowest alike. `our-idle-is-negligible`
  If this ever climbs, every timing conclusion in the journal needs re-reading.
- **✓ An id this host named still resolves through a slide handle a sync old.**
  `id-through-aged-slide-handle-reads`
  `shapes.getItemOrNullObject(<id>)` on a slide handle acquired a sync earlier
  reads the shape back — which is what `deleteShapesById`,
  `setShapeSelection` and the selection path all depend on, and what nothing had
  ever measured. The question answered `no-scratch-shape` in 216 of 216 rounds
  because it minted a scratch shape and this host will not name one; it becomes
  askable with an id from a chart the self-test has drawn and tagged.
  **The five `unreadable` answers in rounds 241-247 say nothing about
  PowerPoint.** Each was our own stale id, and round 247 proved it by listing the
  slide: `the id is NOT among the slide's 11 listed shapes`. Do not quote them.
  The claim counts only rounds whose detail says the shape WAS in the listing.
- **✓ Dropping the selection is what stops the stall** — draws made with a shape
  still selected stall; the same draw with it dropped has **never once** stalled.
  `dropping-the-selection-stops-the-stall`
  So `dropShapeSelection` is not a precaution, it is the fix, and there is now a
  number behind it. The scenario's own note concluded "over the whole history
  they do not separate" from seventeen ROUNDS; counting DRAWS over 235 rounds
  they separate cleanly, and the zero is the load-bearing half.
- **✓ When the probe DOES buy a replacement slide, the question usually answers
  on it.** `buying-a-replacement-slide-rescues-the-question`
  Including 9 of 12 where a SHAPE refusal prompted the buy, which the code's own
  comment called "a weaker reason to suspect the slide". It is a weaker reason
  and it pays. Recorded because 18 slide adds a round looks like pure waste from
  the outside, and that is how a correct behaviour gets optimised away.
- **✓ The probe gets its scratch slide back by asking the deck, not by adding
  another.** `scratch-slides-are-re-acquired-not-rebought`
  The id `addScratchSlide` captures is real when captured and names nothing
  later — the run held `4123571114#123571113` while the deck listed the same
  slide as `256#2587447327`. Two id spaces, not a renumbered neighbour. Round
  254 against 252/253: slides bought **63 to 16**, deck peak **110 to 38**, probe
  phase **133s to 73s**, and delete-by-id returned **21 where the whole archive
  before it returned 0**. A STALE here means the run is silently buying a slide
  per question again — silent because the replacement path still works, which is
  how the cost hid for 250 rounds.
- **✓ A by-id lookup that refuses is always rescued by re-reading the slide**, and
  not one re-read has ever thrown.
  `the-re-read-always-rescues-a-refused-lookup`
  This host refuses `shapes.getItemOrNullObject(<id>)` often enough to matter,
  and the refusal poisons the whole SYNC — unguarded it took every chart in the
  batch down and the caller saw a null target, which is a silent no-op on a
  chart the user is looking at. The report has always counted the refusals
  (`idRefusals`, 380 in `explode a degraded picture` alone) and never the
  recoveries, so the rate could not be formed and the recovery's worth was
  assumed. It is now watched: a STALE here means updates have started dying
  wholesale again.
- **A slide tag lands, and a second write overwrites** — measured directly on a
  REAL slide 2026-08-26, three runs, `overwrites` every time. `DEMO_SLOT_TAG` is
  sound. The probe's `tags-add-same-key-twice` has answered the uninformative
  `other` in 224 rounds because it asks on the SCRATCH slide, which this host
  treats differently — the same slide whose shape collection reads `unreadable`
  in 92% of rounds. **Do not quote that probe answer as a fact about tags.**
- **A grouped chart's children are not addressable by id off the slide** —
  measured directly 2026-08-26, three runs: `no-such-shape`, the child read back
  as `undefined`. Grouping takes the shapes OUT of the slide's collection, so a
  parts tag of child ids cannot work.
  **But the OTHER route does work.** `shape.group.shapes`, loaded for
  `items/id`, enumerates and names children on a real slide — `yes` both fresh
  and re-resolved by id. The probe's `group-children-via-getcount` says
  `unreadable` in 34 of 40 rounds because it asks on the SCRATCH slide.
  I wrote here that a grouped chart therefore MUST redraw. That was wrong, and
  it cost the fix below a morning. See `docs/BACKLOG.md`.
- **✓ One group refusal no longer ends the round.**
  `a-group-refusal-no-longer-ends-the-round`
  `groupReadRefused` latched for the SESSION, and since the parts list is never
  consumed, `queueGroupMembers` is the only route an in-place update has — so one
  refusal turned every remaining chart into a redraw. In-place updates after the
  first refusal: **0 across rounds 254-261, 1 in each of 262-264**. Redraw rate
  **21.4% to 14.3%**, seven identical rounds against three.
- **✓ NO RUNTIME CODE READS A PROBE ANSWER — checked 2026-08-26.** The obvious
  question after "the sheet measures a slide the product never uses" is what else
  was built on it. The answer is: no shipped decision. `src/render/powerpoint.ts` and the modules behind it
  do not import from `host-probe.ts` at all, and the only files referencing
  `hostAnswers` are the probe itself and `app.ts`/`crashlog.ts`, which serialise
  the sheet into the run log and never branch on it.
  So the contamination reached this project through PROSE and through human
  reasoning — including the hand-written premise of the `groupReadRefused` latch,
  which quoted two scratch-slide answers and is now fixed. It did not reach it
  through code consulting the sheet at runtime. That is the blast radius, and it
  is smaller than it looked.
- **A group refused inside a batch cannot be re-asked inside that batch.**
  Settled 2026-08-26 over rounds 265-267, after a retry that never once produced
  an in-place update. Both routes into the group are shut, for different reasons:
  the recovered proxy's `.group.shapes` ANSWERS and then its sync throws (round
  267, `viaCollection: 1` with `got: 0`); a fresh by-id proxy fails because the
  by-id LOOKUP is what poisons these syncs, and a by-id refusal is what sent the
  chart down this path to begin with. There is no third route.
  So the redraw at the end of that sequence is CORRECT, not wasteful — the shape
  really did come back, its group did not, and nothing in that context can fetch
  it. What rescues the group is the NEXT batch, via the per-batch reset above.
  The retry was deleted rather than iterated a fourth time.
  **The reason it survived three rounds is worth more than the finding**: `got`
  counted queued proxies with `filter(Boolean)`, and a proxy is truthy the
  instant it is queued. The trace read "got", the test asserted `got > 0` under
  the message "the retry asked nothing", and both were satisfied by the act of
  asking. A count taken before the sync cannot report what the sync returned.
- **"Group children are unreachable" — 548 throws, 0 answers — is measured on the
  SCRATCH slide.** office-js#3014 is closed upstream. Do not read it as a
  statement about real slides: see the line above.
- **The host is unversioned** (`0.0.0.0`) — but probe answers are a behavioural
  fingerprint, and it has been flat across the whole archive.

## Running the loop

- **✓ Rest 45+ minutes between rounds.** `rested-rounds-rarely-skip`
  Rest buys COMPLETENESS, not speed. The driver warns from session position 5.
  - Rounds 230-238: nine rested, zero skips. Rounds 216-225: ten back-to-back,
    ten skips, starting at the fifth.
  - **Not "never skips".** Round 226 was rested, did not crash, and skipped the
    rescale anyway — 1 in 12. The first version of this claim said *zero* and its
    own checker refuted it within minutes, because the window had been
    hand-picked. It is a large difference in rate, not an absolute.
  - The 10-in-10 half cannot be machine-checked: those rounds predate
    `sessionIndex`, so the claim reads `?` until enough deeper rounds carry it.
- **The noise floor:** two identical rounds differ by **14% (IQR)** typically,
  **73%** at worst. Under 14% is noise. A pair sees a 2x effect and cannot see a
  30% one.
- **Never move HEAD while a round runs** — the driver refuses as `site-behind`.
- **Never run the gate while a round is starting** — spawn starvation killed
  round 197.

## The probe sheet measures a slide the product never uses

**Added 2026-08-26, after four separate conclusions built on it turned out to be
wrong in one day.**

All but six of the sheet's questions run on a SCRATCH slide the probe adds and
takes back (when this was written, 33 of 39; the six that declare
`noSlideNeeded` are the ones that do not). That slide is not a
neutral place to ask a question: this host treats it differently from the slides
the product actually runs on, and the sheet has been the project's main source of
"what this host does".

**Four conclusions were reversed in one day** by re-asking on a real slide with
`scripts/experiment.mjs`:

| the sheet says | on a real slide |
| --- | --- |
| `tags-add-same-key-twice: other` (224 rounds) | `overwrites` — a slide tag lands and a second write replaces it |
| `group-children-via-getcount: unreadable` (34/40) | `yes` — a group lists and names its children |
| `grouped-child-by-id`: never once answered in 125 rounds | `no-such-shape` — decisive, and it killed a week of planned work |
| `shapes-items-count-honest: unreadable` (92%) | production reads collections constantly — 2,135 charts grouped by id-match |

The third is the only one where the scratch slide and the real slide agree. The
other three were each used to justify something: the tag answer read as
"`DEMO_SLOT_TAG` is broken", and the group answer was the stated premise of the
`groupReadRefused` latch, which was costing every in-place update after the first
refusal in a round.

**Two more were re-asked on a real slide the same evening, and both reversed:**

| the sheet says | on a real slide, measured |
| --- | --- |
| `addgroup-returns-usable: unreadable` | `yes` — the group named itself AND took a tag (1469ms) |
| `tags-on-fresh-shape: threw` | `yes` — a freshly drawn shape kept its tag (1122ms) |

Both took under two seconds. `addgroup-returns-usable` is the one that matters:
the product depends on the shape `addGroup` hands back being nameable and
taggable, and the sheet has called that `unreadable` while charts grouped 110 of
112 times in the same rounds. The experiment asks for BOTH halves — a group that
names itself but will not take a tag is not usable for re-editability — and the
host gave both.

**One remains, and it does not need an experiment:**

    shape-proxy-survives-one-sync unreadable   id-through-aged-slide-handle-reads: yes, 18/18

Six of the sheet's weak answers have now been measured on a real slide and six
came back different. The one above is contradicted by a green claim rather than
by a re-ask, which is weaker evidence but points the same way.

### What this does NOT mean

The sheet is not useless and its questions are not wrong. What it measures is
real: **the scratch slide behaves this way**, and that matters, because the probe
and the self-test both use one. `shapes-items-count-honest` reading `unreadable`
on a slide the run just added is a genuine fact about freshly added slides.

What it is not is a statement about the slides a user's charts live on. It has
been read as one, by this project's own documentation and by production code.

### The rule

**Do not quote a scratch-slide answer as a fact about the host without checking
it on a real slide.** `scripts/experiment.mjs` puts one question to a real slide
in seconds and cleans up after itself; that is what it is for.

Where an answer is load-bearing — a latch, a fallback, a decision not to build
something — it needs the real-slide version before it is relied on.

## An agenda insert is one add, attributed once

`insertAgendaSlides` adds all its slides in ONE `addSlides` and lists the deck once before and once after
(`addAgendaSlides`, `insert-chart.ts`). Exactly as many new ids as landed are this run's: they are drawn on, and
a refusal later takes back those and no others. Any other number (a co-author's slide appeared between the
listings) names nothing: nothing is drawn, nothing is deleted, and the error says the slides could not be told
apart. The thunks are positions, so each is also shown to resolve to one of the new ids before a draw. A deck listing
that fails is asked once more. An add whose sync was refused may have landed anyway: exactly as many new slides as were asked for, each read back as blank, are taken for the add's and taken back with the rest; any other number is named in the error and left (residual: a co-author's blank slide appended while a one-slide add was refused). After the draws one count read per slide says whether it holds fewer shapes than were drawn on it plus what it held before the draw (read in the sync that confirms the thunks, so its own date, footer and number placeholders are not counted as drawn); the pane then names those slides ("missing some of its shapes") and asks for the agenda to be deleted and inserted again. A short count counts only when every read on the draw's schedule said short. Cost (fake host): 1, 4 and 16 chapters (the most the pane takes) = 12, 18 and 86 syncs as measured 2026-12-24 (the draw of each slide, ten shapes a sync since 2026-12-23, is nearly all of it); one add per chapter had made 10 and 31 for the first two. The function itself is not capped, so 25 and 40 chapters cost 119 and 185 (against 203 and 363 before the one add), but no pane reaches them.

## A layout must belong to the last slide's master, whatever master is sent with it (2026-12-23)

Real PowerPoint for the web, a deck of two masters: master 0 "Office Theme" (11 layouts, one Blank) used by slide 1, master 1 "Office Theme" (1 layout, "DEFAULT",
type Custom, no Blank) used by the last slide. `slides.add` with master 0 plus its own Blank layout, with that layout alone, and with that layout plus the last slide's
master were all refused ("InvalidParam passed to Add(options): layoutId must belong to the slide master used for the new slide"); master 0 alone was taken (it gave "Title
Slide"); master 1 plus its layout, that layout alone, master 1 alone, the last slide's own layout plus its master, and `add()` with nothing were all taken, on master 1. So a
layout of any master but the last slide's is refused even with its own master named, which corrects the earlier reading in `blankLayoutTarget` ("the pair resolves where the layout alone did not"):
the add-in now takes a Blank layout only from the last slide's master (the first master's when the deck has no slides), adds with nothing when that master has none, and adds with
nothing once more when the host refuses the options for any reason (counting what the refused batch already added, so nothing is added twice). The slide an add with nothing makes inherits the
last slide's layout, so its empty placeholders are cleared (not the date, footer and slide-number ones, which the web cannot be asked about, and never one that holds text: the slides are named by position, so a slide a co-author added between the count and the add can be what a position names; nothing is cleared at all when the deck grew by other than the slides added; the text is read first, one more round trip only on a deck with no Blank layout). A chart's own slide on such a deck is the FIRST blank one of the new slides, the one at the position the add was made at; a populated slide appended after it is never claimed or deleted. The agenda that failed on that deck ran with
`masters 2, fromMaster 0, matchedTheDeck false`. **Not measured:** what the inherited layout of such a deck holds (placeholders or not), and whether a refused batch of several adds keeps the first ones; both are handled either way.

## The parts tag is forgeable, and what holds anyway

Update deletes the shapes listed in a chart's `POWERCHART_PARTS` tag, and a deck
we did not write can carry any tag. The guards, in the order they act
(`update-resolve.ts`, `update-redraw.ts`, `part-evidence.ts`, `chart-tags.ts`):

- **Size first.** A raw parts tag over 2 Mi characters (`MAX_PARTS_TAG_CHARS`) is refused
  before `JSON.parse`, and so must be a flat array of strings (one bracket, no
  brace), so 2 MiB of nested brackets never reaches the parser; a list over
  131,072 ids is cut. The origin tag over 256 bytes is refused unparsed. The
  config tag is read through one reader (`configTagValue`) capped at 32 MiB, which
  is 4096 x 256 numbers at their longest (25 bytes each, 26.2 MB) plus margin.
  A scene whose native shape count passes 131,072 is refused before anything is
  drawn or deleted (`scene-limit.ts`; the engine can emit 3.1 million nodes), so
  a hostile config cannot make a slide draw 196,216 shapes. A list that is cut
  or refused leaves its chart redrawn alone, its parts where they are.
- **Only what is on the slide.** The list is intersected with the ids on its
  slide before any host lookup, so an update's lookups are bounded by the slide,
  not by the tag; the lists of one slide's charts together may not name more than
  twice the shapes it holds.
- **Every neighbour's tag is read, once.** Whatever a list names, every other
  shape's parts tag is read into ONE inverted index per slide
  (`parts-claims.ts`), so the cost is the lists and not shapes x charts x list
  (120 charts and 3,120 shapes, every shape listing every id: 25 s before, about
  the clean slide's time after). Parsing is budgeted at 262,144 ids and 8 MiB of
  tag text a slide (300 decoy tags of 2 MiB naming one id each cost about 5 s
  before the byte budget); a slide past either is not read to the end and rules
  out nothing, so its charts keep their parts. The read fails CLOSED: a refused
  sync, the batch deadline or a slide the host will not list marks the charts
  concerned foreign (parts kept, anchor redrawn alone), where it once answered
  "nobody names them" and let A's update rewrite or delete B's parts. A list that names another chart's anchor id used to keep that
  chart's tag from being read. The shared ids are never deleted, and a listed
  anchor never is.
- **Every part says which chart drew it, and that is what Update trusts.** When
  an ungrouped chart is drawn (insert, redraw, update that redraws, same-scale,
  explode, demo: every path goes through `groupAndTagAll`), each part gets a tag
  `POWERCHART_OWNER` whose value is `<anchor id>:<nonce>`: the id of the anchor that
  drew it and the anchor's per-draw random nonce, which the anchor holds in
  `POWERCHART_DRAW` (`owner-tags.ts`, written by id through a fresh slide handle, 40
  a sync, after the config tag commits; the nonce itself is written on the anchor in the
  config tag's own sync, so the parts are tagged only for a chart whose config landed, and the second by-id
  lookup is not needed to know it; a nonce a caller did not write is minted and goes first in its own
  sync; a refused write is traced and leaves that chart's parts on the legacy
  rules below, and never another chart's). On Update a listed part is deleted only
  if its owner tag is the updating chart's anchor id AND the nonce its anchor holds
  now (read in the claims sync, before the redraw replaces the anchor). The id alone
  is not unique over time: delete the original of a Ctrl+D copy and a chart that
  lands on the freed id (a pasted shape keeps its file's id when it is free) used to own
  the copy's parts; it now holds a different nonce, or none, and owns nothing. A bare-id
  owner (the build before nonces) on an anchor that holds no nonce is "mine" when it names
  that anchor, as it always was, so a Ctrl+D of such a chart does not block the original's
  update; beside a nonce it is no proof and is judged as an untagged part. Residual, the old
  one: a freed id plus a bare owner can be taken by a chart landing on that id. Another chart's id means never deleted: a Ctrl+D
  copy has a new anchor and verbatim tags, so the copy's parts and list still name
  the original, the original deletes its own and the copy deletes none of them,
  in either order, and a cut and paste (new ids) finds an owner that matches
  nothing and leaves strays rather than deleting a wrong shape. A forger can write
  tags only on shapes it owns, so it cannot make a victim's part name the forger,
  and a victim whose anchor was nudged, a list that is not identical, a stripped
  neighbour, 17 copies or a bare pie no longer matter: no geometry is read.
  Cost: one extra sync per 40 parts at draw time; the owner reads ride the claims
  sync that already runs on Update (the same syncs as the parts tags; none added for them).
  A read that fails or a shape the host will not list is "unknown" and keeps the part.
  The old proof of ownership for an identical list (`partsFitScene`,
  `ownsIdenticalList`, the peers' config reads, the 16-peer cap) is gone.
  **Legacy parts** (no owner tag: an older build, a refused owner write, a shape
  added later): judged as before by the claims index and the name grammar, except
  that an IDENTICAL list shared with any peer, or an id that overlaps another list,
  deletes nothing. Round 48: so does a list whose parts sit one shift away from its own anchor
  (`list-fit.ts`), which is every forged list over another chart's parts unless the forger also
  puts its anchor where the old config would draw them. Residual, exactly: a forged list over a legacy chart's untagged
  parts that no other chart names, for shapes with engine names, from an anchor placed so the parts fit it, is still honoured;
  a user shape named like an engine part never has an owner tag, so a forged list
  that names it is judged by the name grammar alone and is NOT closed. What the owner
  tag closes is the other direction: a part this build drew can no longer be deleted
  by a chart that did not draw it, whatever the list says. The nonce also closes the cross-slide paste that left a
  part's owner id equal to an unrelated anchor's id. Residual: the nonce stops id reuse and a
  forger who has not seen the victim's file; it is not a secret from whoever can read the
  deck's tags, and a Ctrl+D copy's anchor carries the original's nonce (its id differs, so it
  owns nothing). **A nonce another shape holds proves nothing:** a hostile shape could take the
  freed id of a deleted original, copy the nonce off the copy's anchor and list the copy's
  parts, and own them. The claims read therefore also reads `POWERCHART_DRAW` on every shape of
  the slide (each tag read once and the nonces counted in one map, so the check is
  linear in the slide's shapes). **Placeholders are counted too:** every other sweep skips them
  (office-js#6237: the web's date placeholder rejects any call addressed to it, a tag read
  included, and the whole sync with it), but a deck can put a chart's nonce on one, so their
  draw tags are read in a sync of their own after the claims sync (one for every slide's, and
  if that is rejected, bisected to find the refusers inside one batch deadline (one refuser costs about log2(n)+2 syncs; the last suspect is asked alone before it is judged, so a rejection with no refuser in it, a read too big for the host, hides nothing; the searches of the whole read are bounded by 300 syncs (`MAX_BISECT_SYNCS`; every group is asked whatever an earlier group's search cost, so a slide in a group that answered is read whatever refusers cost elsewhere, and a rejected group is searched at once so the names it finds spare every later group: one layout of three unknown furniture names (a German or French web deck) costs the same ~45 syncs at 1,500 slides, where a budget of 40 shared out afterwards failed every slide past the first group; the search probes at the average gap between refusers found, so one uniquely named refuser on each of 50 slides costs 249 syncs and none fails; 200 refusers named one each cost 1,390 syncs and 45 s before any bound, 352 for 50 such slides now; what the budget leaves unread fails its slide closed, like the deadline); in syncs of at most 200, so a crowded photo-grid slide is read in full and not counted as silent), and a placeholder that will not
  answer even ALONE (the date and footer placeholders on the web) counts as holding NO nonce.
  **The known refusers are not asked at all:** a placeholder named date, footer, slide number or
  header (English, or Danish "Pladsholder til dato/sidefod/diasnummer"; the name comes with the
  listing, no call is addressed to the shape) counts as holding no nonce without a read, so a
  Header & Footer deck costs 4 syncs at 1 and 2 slides, 5 at 12 and 6 at 50 (the owner and anchor text is read in batches under the claims budget, below; 4 at every size before that, 3 before the claims read asked for keys first, below; it was 8 and 9 for one and two
  slides, and every chart of 2+ slides failed closed: a shared 6-sync bisect budget was spent finding the
  three refusers of the first slides). A refuser with another name is bisected to, and its name
  spares the same-named ones of the other slides (12 slides of one unrecognised refuser: 12 syncs after the batched text read, 11 before it, 10 before the keys-first sync).
  **The claims read asks for keys first, and reads text under the slide's character budget.** It used to transfer the draw tag and the parts tag of EVERY shape of the slide (and the config tag of every listed one) and count them against `MAX_CLAIM_CHARS_PER_SLIDE` afterwards, and a 32 MiB tag of repeated bytes is ~32 KB in a .pptx. The first sync after the listing now loads only keys (config, owner, draw, parts); a config tag is asked for no text at all (the read only asks whether it is there), and the text of the rest follows: the updated anchors' tags, then the owners of the listed parts, then every other shape's parts and draw tags, in batches of `CLAIM_SHAPES_PER_SYNC` (8) shapes that grow fourfold (to `CLAIM_SHAPES_PER_SYNC_MAX`, 64) while the tags come back ordinary and fall back to 8 at the first that does not (the others have a ramp of their own, so ordinary owners earn a hostile decoy nothing). **ONE budget for the whole read:** a slide is held to `MAX_CLAIM_CHARS_PER_SLIDE` and the read to `MAX_CLAIM_CHARS_PER_RUN` (32 MiB) and `MAX_CLAIM_VALUE_SYNCS` (40) syncs plus one for every `CLAIM_SHAPES_PER_SYNC_MAX` (64) updated anchors and listed parts' owners (those are ordinary ~40-character tags, and a flat 40 left 578 old parts on the slides of fifty ungrouped charts of 60 parts and 2,352 of twelve of 401: `test/claims-read-finishes-a-large-ordinary-deck.test.ts`; the other shapes stay under the flat 40, the bytes under the budget), where the budget was per slide and owner and anchor tags were asked whole in the first sync (twelve slides of 32 MiB decoys: 6,144 MiB; 200 owner tags of 32 MiB: 6,400 MiB). An owner or draw tag past `MAX_NONCE_TAG_CHARS` (256; a real owner is `<anchor id>:<nonce>`) is unusable, and what a budget or the sync cap leaves unasked is not "no claim": its parts tag counts as exhausted, its draw tag as one that would not answer and its owner as unknown, so the slide fails closed and its charts keep their parts (an update reports what it kept). What a read transfers is the budget plus one batch; the residual is a deck that puts ordinary shapes first and then 64 shapes of 32 MiB tags (one ramped batch: 2 GiB for owners after ordinary anchors, 4 GiB for twelve slides of others; the ceiling of 64 cannot be lowered without breaking the committed sync-count tests, 48 and 32 were tried and a 400-shape slide then needs 12 and 16 syncs where the test allows 10, so it was left). A slide of 400 other tagged shapes: 52 syncs before, at most 10 now. Costs a sync on a slide with more than 8 anchors and owners. Residual, named: the placeholders' draw tags (`readPlaceholderDraws`, the bisect whose syncs `MAX_BISECT_SYNCS` counts) are still read whole, in the syncs they were (`test/claims-read-charges-every-tag-under-one-budget.test.ts`, `test/parts-named-reads-tag-keys-before-values.test.ts`).
  Only the WHOLE default name counts (`Date|Footer|Slide Number|Header Placeholder <n>`, Danish `Pladsholder til
  dato|sidefod|diasnummer <n>`); it was a prefix match, so a readable placeholder named "Footer notes", "Header
  image" or "Date picker" that held the chart's nonce was never read and the chart's old parts were deleted
  (`test/furniture-placeholder-exact-names.test.ts`); such a name is read, and bisected to if it refuses.
  Residual: a readable placeholder a deck gives exactly a default furniture name is not read. A placeholder left
  unread because the batch deadline ran out is unknown, not silent: its slide FAILS CLOSED
  (recorded as a failed read, parts left, possibly as strays; padding a slide with placeholders cannot hide a nonce holder). Failing closed for the lone refuser:
  failing closed would leave strays on every ungrouped-chart update of any web deck with
  Header & Footer. Residual: a placeholder the host will not let us read can hold a copied nonce
  unseen, the same class as the cross-slide copy; a readable placeholder is counted. When
  any OTHER shape holds the updating anchor's nonce, or a
  neighbour's tag read FAILS (an empty or absent draw tag is an answer: no nonce held, so one
  hostile shape with `POWERCHART_DRAW=""` poisons nothing), the chart's nonce-owned parts are left alone like any part of
  unknown owner (strays), and a title-only edit is no longer taken in place because the parts it
  would rewrite are not proven. A redraw mints a fresh nonce, so the cost is exactly one update:
  the first redraw after a Ctrl+D of an ungrouped chart leaves the original's old parts behind,
  the second is clean. Residual: only the updating chart's own slide is read, so a copy pasted
  onto ANOTHER slide still shares the nonce unseen. Grouped charts
  carry no owner tags; a chart is legacy until its next redraw. Shape ids are
  assumed stable across save and reopen (the parts tag already stores ids and is
  read in later sessions; the file keeps `cNvPr id`; **measured 2026-12-22: a deleted shape's id IS handed out again after a reopen**, see "A call straight after a view or selection move"); if PowerPoint renumbers on
  paste or duplicate, the owner stops matching, which is the safe direction.
  A parts list is only ever the shapes the chart drew or a re-read named BY ID: when the host
  reads no id back and the pre-grouping re-read falls to "the last N shapes of the slide", that
  guess may still be grouped but is never written into the parts tag (so never owner-tagged or
  deleted): on a slide where one batch drew two charts it names the second chart's shapes for both.
- **A chart's anchor as a shape binding is an extra proof, never a replacement (round 54, `anchor-binding.ts`).** Measured on PowerPoint for the web, 2026-12-23
  (`docs/evidence/bindings-2026-12-23.md`): a binding survives a reopen (3 of 3 shapes, 3 of 3 chart bindings); a Ctrl+D copy on the same slide gets a new shape
  id and the binding stays on the original; a copied slide keeps the original's shape ids and the binding stays on the original while it exists; once the original
  is deleted it resolves to the twin on the other slide (2 of 2); a deleted shape's binding throws `GeneralException`, also after a reopen; and when the freed id
  was handed out again after a reopen the binding did not resolve to the stranger, it still threw (1 of 1). Not tried: a copy into another deck, undo,
  co-authoring, PowerPoint for the desktop, a reopen that renumbers slides. So a binding names the shape itself, and the id the add-in mints says which chart and
  which slide: `powerchart-a.<slide>.n<draw nonce>` for a chart this build draws (taken in the draw's own batch, no sync added) and `powerchart-a.<slide>.s<shape id>` for a
  chart with no nonce, bound at its first proven touch (an in-place Update that landed, at the end of that update's own run, so no context is added; one short sync, no note if the host
  refuses or is silent; the question "does the binding name this anchor" is asked only of a legacy chart that looks dragged, in a context of its own that is given up on after 5 s). A binding proves an anchor only when it resolves AND the shape it names has the anchor's own id; absent, refused, silent and "names another
  shape" prove nothing, and none of them is read as proof that the anchor is a copy. **What it adds:** for a legacy chart (no nonce, no owner tags) whose anchor alone
  was dragged away from its parts, geometry cannot tell it from a Ctrl+D copy (`list-fit.ts`); the binding can (a copy has its own shape id, a twin its own slide id).
  With it, the Update's redraw deletes the parts the scene vouches for one for one (name, size and the one shift: `provenByPlace`) and leaves the rest, and the
  chart is redrawn, never written in place. **What it does not add:** nothing for a chart with owner tags (the nonce and owners decide, as before); nothing for a
  chart never bound (no earlier touch, a host that refused, a deck copied to another file, where slide ids differ): judged as before, the old shapes stay and the note says so;
  no protection of PARTS (they are not bound: a chart of 100 shapes would add 100 bindings). A listed part id that now names a stranger after a reopen is protected by the
  owner tag and nonce (a chart this build drew), and for a legacy chart by the name grammar and, for the dragged anchor, by the name, size and shift every deleted part must
  have. Unprotected, as before: a stranger on a reused id that carries the exact engine name of that list position, and for a part that is not a box (a wedge, a line) no size
  to compare. **No pile-up:** a redraw deletes the replaced anchor's binding (listed first, so nothing absent is asked for), and a run that finds more than
  `PILE_LIMIT` (48) bindings of ours asks, `SWEEP_PER_RUN` (2) at a time, whether an old one's shape is still there and deletes it only after two failed reads while the
  host answered another. Bindings of the older scheme (`powerchart-<n>-<ms>`) cannot be derived from a chart and are only ever swept that way; an id that does not start
  with `powerchart-` is never read or deleted. Not seen on the real host: the in-place bind, the release and the sweep, how long they take.
- **An update touches the shape under a remembered id only when it still carries the chart's config tag AND the draw
  nonce the target remembers.** A target is a snapshot (slide id, shape id, and the anchor's `POWERCHART_DRAW` nonce, `EditTarget.nonce`):
  the chart can be deleted and PowerPoint can hand its id to another shape before the update lands, and the redraw's
  delete would take it. Every shape the update resolved is therefore read for its `POWERCHART_CONFIG` and `POWERCHART_DRAW`
  tags. The resolve sync already carries both reads, and they are VALUE reads (the config text is transferred on every
  update; it was never a key-only read, and moving it to one is not free: the in-place path needs the text from the same
  sync). A shape the slide's own listing gave back after a refused lookup, or one whose `.tags` would not queue, is asked
  in one sync of its own, only then. A shape with no config tag (a logo that took the id) is not touched, and neither is
  one whose nonce ANSWERS as another (another real chart that took the id: a paste, a Ctrl+D copy after the original was
  deleted; before this it was deleted, or, grouped, overwritten in place with the other chart's config). The chart is
  reported as gone, as a deleted one is, and nothing is drawn in its place. A shape the host could not be ASKED about
  (the read would not queue, or the confirmation sync failed) is a third answer, **unconfirmed**: it is not touched, and
  it is not reported as gone either, because nothing says it is. The update hands it back on `UpdatedTargets.unconfirmed`
  (nothing is thrown: the pane's recovery ladder rebuilds the slide on a throw), and the pane says it could not confirm
  the chart and to try again, keeping the target, where it used to say "no longer on the slide — insert it again" over a
  chart nothing had touched. Every caller of `updateChartInSlide` that tells a person or a harness that a chart is gone reads it:
  the pane's Update (and its recovery ladder, which stops at it), Explode (says PowerPoint would not confirm the chart,
  nothing changed, try again, and keeps the pane's target), and the self-test's scenarios (an inconclusive skip, never a
  loss). Same Scale reads `UpdatedTargets` directly: an unconfirmed chart is one of the charts "PowerPoint would not
  answer for" in its note and the pane keeps its target. The same holds for a slide or a shape the host never ANSWERED for (the by-id lookup and the
  slide's own listing both refused, or the slide itself would not say): that is not "gone" either, it is unconfirmed.
  A placeholder that took the id is not the chart and is never asked a tag read (it carries
  none of ours, and a read addressed to the date placeholder rejects the whole sync on the web host, office-js#6237,
  which used to cost the charts beside it their proof) (`src/render/anchor-proof.ts`,
  `test/update-never-deletes-a-shape-that-took-a-reused-id.test.ts`, `test/anchor-draw-nonce.test.ts`, `test/anchor-proof-unconfirmed.test.ts`, `test/anchor-proof-placeholder.test.ts`, `test/update-unanswered-shape-is-not-gone.test.ts`). The nonce is
  written for EVERY chart now, in the config tag's own sync (no extra sync; an ungrouped chart's parts are then tagged with it by
  `owner-tags.ts`). It reaches the target from Insert, the deck scan, the selection read and an
  Update's result (a redraw's new anchor has a new nonce, also on a host that refuses by-id lookups and for a redraw grouping was refused for or a
  picture; an in-place edit keeps the anchor and its nonce: `test/returned-target-carries-the-draw-nonce.test.ts`). A chart whose config sync did not land has no nonce to carry. **A chart the settle pass repairs gets one too:**
  the pass that writes the config tag a refused drawing context lost (`settleUntaggedCharts`, by id or by the slide's own
  read) queues a fresh nonce on the same shape in the same sync, and the target the Insert or Update hands back names it
  (an Update whose tag write was refused twice used to leave a re-editable chart whose target had no nonce: round 33,
  `test/fix-r33-nonceless-target-takes-the-id.test.ts`). **A target with no nonce** (a chart drawn by an older build, a scan that
  refused an over-long nonce) is proved by the config tag AND the shape holding NO draw tag, asked by key in the same
  sync as the config read (nothing transferred, no sync added): every chart this build draws holds one, so another real chart
  that took the id fails the proof and is left alone, as it is for a target with a nonce. Before this, presence alone passed it:
  grouped, its config was overwritten in place; ungrouped or a picture, one of its shapes was deleted, with no "gone" note.
  An older build's chart has no draw tag and is proved by presence, as before. Residual: a chart whose config landed while
  its nonce write was refused (the nonce rides the config's sync on this build, so only another route) and a user shape that
  copied the config tag onto a recycled id both have no draw tag and pass as an older build's. A target that has a nonce is
  stricter still: a shape that
  carries a config tag and no nonce (a user shape that copied the tag) is not the anchor the target was read from, and
  is left alone like another chart. A Ctrl+D copy holds the original's nonce under another id:
  an update of the original never reaches it, but if the original is deleted and the copy takes its id, the copy IS an
  identical chart and is updated. A chart whose config write was refused (`lost: "no-config"`) is not editable anyway and
  the settle pass that repairs it never deletes by id. Residual: the proof is as old as the sync that read it, so an id
  taken over in the few round trips between that read and the delete is still deleted. Residual, separate: the wreckage
  sweep of a failed redraw (`deleteShapesById`, `run-state.ts` `wreck()`, `failed-draw.ts`) deletes the ids the failed
  redraw itself drew with no ownership check, because the sweep resolves ids by a null check only and a tag proof would be a
  read the stalled context cannot be trusted with; the window is the stall's length, so a user shape that takes one of
  those freed ids meanwhile is deleted. **The slide swap** (the recovery ladder's second rung, which replaces the slide by
  one holding the chart) is offered on a slide with one chart left only when that chart IS the target (its shape id and
  draw nonce, or, for a target with none, no draw tag at all): with charts A and B and A deleted by a co-author, a failed first sync of A's update used to take B for A,
  replace the slide with one holding only A, destroy B and resurrect A (`slideHoldsOnlyChart`,
  `test/slide-swap-needs-the-target.test.ts`). The nonce is read off the listing's own item (`slideShapeList` with
  `withLoneDraw`, a second sync only for a lone `PowerChart` whose id IS the target's (`onlyIfId`, taken from the same listing; another id answers no with no draw read, so a co-author's lone chart with a huge draw value costs no transfer, not one per gate and recheck): the nonce's value for a target that holds one, only the draw tag's key for one that does not), never by id: the web host
  refuses a by-id lookup, and the gate used to answer no there, so the rebuild rung was dead on the host it exists for
  (`test/slide-swap-gate-reads-no-shape-by-id.test.ts`). **The swap looks again before it deletes the old slide**
  (`replaceSlideWithDeck`, `test/slide-swap-rechecks-before-deleting.test.ts`): the gate is asked before the deck is built,
  inserted and settled, which takes seconds, so the same gate (`slideHoldsOnlyChart`, with the same target) is asked once
  more right before the delete (a no is asked a second time before it is believed, since one refused read is not the slide
  having changed), so the swap path pays the gate's syncs again and nothing else does. A slide that now holds anything but nothing or the
  target chart, or a recheck the host would not answer, keeps both slides (the gate and the recheck read through `slideShapeList` with a deadline, `BATCH_TIMEOUT_MS` (45s, what the other whole-slide listings use: a three-sync listing of every shape is not the 4s single-shape selection read, and an idle host stalls a first call for 4s), so a host that never answers is a no and not a hang with both slides on the deck: `test/slide-swap-recheck-has-a-deadline.test.ts`) and the swap answers `duplicated`; the pane says
  the original was kept and names all three causes (PowerPoint would not remove it, did not answer in time, or someone changed it meanwhile). A Stop pressed before the delete is its own answer, `stopped` (`test/slide-swap-stop-outcome-is-its-own-answer.test.ts`), and the note says the Stop kept the original ("Stopped before the original was removed — both slides are kept; delete the one you don't want.") without those three causes and without the generic Stop sentence after it (`test/slide-swap-stop-keeps-the-original-says-stopped.test.ts`). Residual, named: an EMPTY slide passes the gate with no proof
  that it is the target's (an empty slide has no shape to prove; accepted, see the gate's docstring), and whatever lands on
  the slide between the recheck and the delete is still deleted.
- **An update asks for the draw tag value only of a target that holds a nonce** (`resolveChartsToUpdate`,
  `test/update-skips-the-draw-value-of-a-target-without-a-nonce.test.ts`). A target without one is a chart whose scan
  refused an over-long value, one an older build drew, one the deck writer made (a swapped slide, a deck insert), or one
  whose settle could not write a nonce; asking for the value again re-transferred a hostile value on every update, auto-update and Same
  Scale. It is asked the draw tag's KEY instead (`load("key")`, no value), so a shape that took the id can still be told
  from the older build's chart the target names. Residual: a target WITH a nonce is read once per target (and once per swap gate, only when the lone chart carries the target's id), and a shape that took its id may
  hold a long value there; a tag value has no length-first form to ask for, so that read is bounded by the target count,
  not capped.
- **Shape names are loaded for every shape of a slide, with no byte budget (residual).** The claims listing and the
  slide re-read ask for `items/name` of every shape, and there is no key-only form to ask first (a name has no key). The
  claims listing needs names for placeholders alone, but a name asked of a placeholder one by one is a call addressed to
  it, which the web host rejects for the date placeholder and which would poison the sync, so the listing keeps loading
  all of them. A deck that gives its shapes enormous names is paid for in transfer.
- **An ungrouped chart whose parts tag never landed is said so, at both ends, and never
  "cleaned up" by guessing.** The draw writes the config, parts and scene tags in ONE sync; when
  that sync is refused (`strictTags`, `refuseTagWrites` 1 or 2 in the fake) the settle writes the
  CONFIG alone by id, so the chart comes back re-editable with an anchor that carries no
  `POWERCHART_PARTS`. Its next Update then deleted the anchor and nothing else (a shape nobody
  listed could be the user's, and is never taken) and drew a new chart beside the other 66 old
  shapes: 134 shapes for one chart, "Done." over it. Now (`parts-list-kept.ts`): **at Insert and
  at an Update that redraws**, once the settle has written the config, the parts list the draw
  built is written by id in a context of its own, once more (`keepPartsListed`); a host that
  refuses that too returns the target with `partsUnlisted`, and the pane's status says the chart
  is on the slide and that an Update will leave its old shapes (single insert, batch insert and
  Update). **At an Update** of an ungrouped chart (anchor type not group, picture or unread, and not a picture chart: an anchor whose own `fill.type` reads PictureAndTexture is one shape, whatever the stored `render` says (the web auto-picture path leaves it unset); the stored `render` cannot stand in when the fill read is unanswered, it is wrong both ways, so a chart that would have other shapes is `leftBehindUnknown` then) whose
  target carries no parts list, the redraw cannot name the old chart's other shapes; they are
  left, and the result target carries `leftBehind` (an estimate: the old config's scene, built
  and counted, minus the anchor) for the pane to say "the old chart's other N shapes could not be
  identified and were left on the slide". The config is a TAG, deck content: a hostile one built 145,676 shapes (past `MAX_PART_IDS`) in ~1.1 s for a number nothing backed, so a config whose grid estimates past `LEFT_BEHIND_ESTIMATE_LIMIT` (40,000 nodes) is not built, and one that builds past `MAX_PART_IDS` is not believed: the target carries `leftBehindUnknown` instead and the pane says "the old chart's other shapes could not be counted, and some may still be on the slide" with no number (`test/unlisted-old-shapes-estimate-bounded.test.ts`). The same answer is given when the count cannot be built from what was read: the fill type was not answered (`test/unlisted-old-shapes-unread-fill.test.ts`), or the anchor was recovered from the slide's collection after a refused by-id resolve, which lists a shape without its tags, so its config tag was never answered (`test/unlisted-old-shapes-unread-config.test.ts`; only a config the host ANSWERED as absent is "nothing to say"). The recovery re-read is not widened to fetch the config, because it deliberately keeps the original tag proxies (`withTrueAnchor`). Not repaired: the owner tags (`POWERCHART_OWNER`) are
  not rewritten by the retry, so a chart saved this way updates by the legacy rules above. The fields are worked out once for every answer (`leftoversOf`), so a redraw whose new shape's id PowerPoint would not return (the answer is `lost`, "would not say where the new chart landed") still carries them: that note used to be the only thing said over 35 left shapes (`test/update-unreadable-new-ids-still-names-the-leftover.test.ts`). Same Scale says it
  too (`shapesLeftSentences`, counted over every chart); Explode says them too (`partsUnlisted`,
  `oldNotRemoved`, `looseShapes`, `leftKept`; never the `leftBehind` estimate, which counts the OLD chart's scene while
  Explode replaces a picture). Explode's refusal "That chart is already native shapes." knows a chart by its group or its saved list of
  parts, and an UNGROUPED chart whose list was not saved has neither: it was taken for a picture and drawn a second time beside itself
  (23 shapes became 46) under "edits now update them in place". The anchor's own fill type decides (`anchorIsPicture`, the signal
  `unlistedOldShapes` reads): not a picture means native and refused. A host that does not answer the fill is not guessed at, and since round 23 not gone ahead on either: Explode
  REFUSES ("PowerPoint would not say whether that chart is a picture, so nothing was changed. Try again; if it keeps happening, this PowerPoint can't tell, and the chart can be redrawn from the pane instead.") unless another
  answered signal decides (a group, a saved parts list, or an anchor whose type reads image/picture or group, `anchorIsPicture`). It used
  to go ahead and end with "the old chart's other shapes could not be counted" (`leftBehindUnknown`), which on a NATIVE chart was a
  full second copy beside the old one; a duplicate chart is worse than a refusal, and a real picture on such a host is only asked to retry
  (`test/explode-ungrouped-chart-without-a-list-refused.test.ts`). Same Scale also says what the sweep of
  its stalled redraws could not remove or name ("Up to N shapes ... remain", `sweepAllWreckage`) instead of only
  logging it (`test/same-scale-explode-debris-message.test.ts`).
- **The settle writes a chart's config onto a shape it found by NAME only if that shape is provably the chart.**
  A table or any element is also a group named `PowerChart` with no config. A caller that holds an id and does not
  find it in the read takes no name match (the Insert, round 19). An Update whose new shapes were never read back has
  no id, and with its own group ungrouped the table was the only candidate: the chart's config was written onto it
  (`refuseIdLeftTopLoads` 2 + `refuseGroups` 3, a table on the slide). Such an Update hands the settle the box its
  group takes, and the settle loads the candidate's left/top/width/height. A group's box is its INK, not the frame
  (an untitled clustered chart's starts ~42 pt inside it, a mekko's 2 pt before it, a scatter's overhangs it by 16 pt,
  a combo under ~213 pt wide starts 10.65 pt before it), so the candidate must be one of two boxes. The FRAME's: a
  picture-mode chart is one rectangle on exactly the frame (round 25 compared the ink and refused every picture chart).
  Or the group's: where the scene can say its ink exactly (`sceneInkOffset` + `sceneDrawnExtent`, via `drawnChartBox`)
  the corner within 3 pt and each side within 15%. `sceneDrawnExtent` abstains on any scene with a node the host turns
  (pie, ring, sunburst, radar) AND on any with a diagonal line or a polygon (stacked, line, combo, violin), so those
  kinds have no ink box, though every kind has a near corner (`ChartBox.edge`, from `sceneInkOffset`). Such a scene's
  candidate must lie inside the frame from that corner (slack the larger of 5 pt and 15%: a stacked chart's rotated CAGR
  line hangs 13-19 pt past the left of a 150x450 or 200x600 frame), be at least a fifth of the frame's SHORT side on each
  side (a 2x2 or 10x10 decoy at the centre is refused; the smallest real group measured was 32% of the short side. A fifth
  of each side's OWN length refused an untitled pie in an 800x250 frame, 159x218 = 19.9% of the width, and one in 800x200),
  and be centred within 30% of a side (`boxMatchesFrame`; the fake's groups are within 18%). The first version compared the
  group to the FRAME's corner within 3 pt and refused every chart that was not titled and unturned. A caller with no id
  and no box is refused, and the chart is reported lost, which is true (`test/settle-name-needs-frame.test.ts`;
  every kind x titled x frames from 120x120 to 1000x300, aspect ratios 5:1 to 1:3, x native/picture in `test/settle-box-every-kind-size-mode.test.ts`). A settle by NAME
  that lands answers `lost: "unknown-shape"`, not nothing: the config is back, the target is not.
  NO NON-GEOMETRIC DISCRIMINATOR WAS FOUND, which is why a heuristic stays. The table and the chart's lost group both
  carry no tags (the chart's owner and draw tags are written only after its config commits, and its config is what was
  lost), the host reads ids back short or not at all (the reason for the name search), and a "listed before the draw"
  set would have to come from a read that is itself short on this host and costs a sync on every edit. Still a
  heuristic: a bystander the size of the chart that sits where it was drawn would match, and for a scene with no ink
  box so would anything inside the frame of that size, and with two groups named `PowerChart` on the slide the settle does not choose between them.
  RESIDUAL, not fixed: a decoy that carries a COPY of the new config, in the redrawn box, settles the chart while the real
  redraw stays untagged (`ownConfig` cannot tell a copy from the chart's own tag). It needs three things at once: the id
  read-back refused, the tag write lost, and a shape in the box carrying the exact config the Update is writing. It is the
  same class as a bystander the size of the chart drawn over the redrawn one: nothing in the geometry or the tags tells
  them apart. The chart is then reported settled and is not editable until it is inserted again. A candidate that already carries a config is refused (it is somebody else's, I1) EXCEPT when that config is byte-for-byte the one being
  written and its box is the draw's (`ownConfig`): that is the chart's own group, whose tag landed while the id/left/top read-back was
  refused (`refuseIdLeftTopLoads` 2), so it is settled with no second write. Refusing it reported `lost: "no-config"`, and the pane said
  "no longer editable ... Undo" over a chart that was fine (Update; Same Scale: "N chart(s) were rescaled, but PowerPoint would not save their
  settings"). With several groups named `PowerChart` (two charts redrawn on one slide) the settle still writes onto none of them, but one
  that holds exactly this config in this box settles the chart (`anyHoldsOwnConfig`: two syncs however many charts there are, one for the four box numbers of every shape plus whether it holds a config tag at all (its key, never its value), and then the config value of those that do and are in the box, in batches of 1, 2, 4, 4 ... (one sync each, stopping at the first that equals this config). **Values are read once per settle RUN, not per pending chart** (`SettleRun`, `holdsOwnValue`): each slide's candidate values are remembered by slide and shape id and compared from memory against every later pending chart, and the whole run may read at most 512 KiB plus twice the pending configs' total length of config text (a match must equal a pending config, so a legitimate several-MB config is settled; decoys cost in proportion to it) and 32 values plus 4 for each pending chart (`MAX_VALUE_LOADS`, `VALUE_LOADS_PER_CHART`; a flat 32 reported the 33rd of 40 charts, each on its own slide and already carrying its config, lost: `test/settle-load-cap-scales-with-pending-charts.test.ts`) (12 charts redrawn over four 32 MiB decoys used to ask for 1.5 GB: each chart re-read the same decoys; `test/settle-values-loaded-once-per-run.test.ts`). A value's size is unknown until it is read, so loading stops once the budget is spent: the first batch is one value and no sync asks for more than four, so a hostile slide costs a run the budget plus at most four 32 MiB values (128 MiB) before it stops, where it was 1.5 GB. Past the budget the remaining charts are reported lost, which is true, not settled on a guess; above 400 shapes (named groups, or loose shapes for the ungrouped look: one constant, `MAX_SHAPES_TO_MEASURE`) it does not look, and the chart is reported BLIND, not lost: the settle could not see it, so nothing says its config is missing, and the Update answers `unknown-shape` ("click the chart and Edit it"), not `no-config`. Two more cases are blind for the same reason: the box read of the one shape found by name failed (a candidate whose box or tags would not be read is not shown to be someone else's), and a loose shape whose box the host would not give (an unmeasured box, with no shape id to ask by). The named look stopped at 24, so a slide of 25 charts, one holding exactly this config, reported it lost (`test/settle-many-named-groups.test.ts`); the measure is four numbers and a key per shape, and the values are capped apart, per run. It used to read each group's value before its geometry, one sync apiece: 12 charts cost 78 syncs, 400 groups 402 syncs and 1.68 GB asked for; `test/settle-several-named-bounded-syncs.test.ts`). **An UNGROUPED chart is found the same way, among the loose shapes.** With grouping refused (`refuseGroups`) and the id/left/top read-back refused, the config tag lands on the chart's anchor (its first loose shape, named like any shape, so the name search cannot see it) and the deck scan finds it, yet the settle found nothing and the pane said "no longer editable ... Undo" (Update; Same Scale) over a fine chart. When the name search takes nothing, a no-id caller now looks at every shape not named `PowerChart` (up to 400) with the same two syncs and `insideDrawnFrame` (the part lies inside the drawn frame, with `insideTheFrame`'s slack, no size floor: the anchor is a title or a bar, not the chart's extent); one holding exactly this config settles the chart with no write, and the Update answers `unknown-shape`, the honest "click the chart and Edit it" (`test/settle-ungrouped-anchor-carrying-own-config.test.ts`). Reading the first four shapes in the frame was tried and found the WRONG ones: with two ungrouped charts overlapping, the neighbour's parts come first in z-order. A shape with a different config is never taken (I1), and nothing is ever written onto one found this way. **The collection read loads `items/type` and drops every placeholder before either look queues a tag read** (`isPlaceholderShape`): on the web a tag read addressed to a date or footer placeholder rejects the whole sync (office-js#6237), which the settle swallowed as "lost", so any slide with Header & Footer "Apply to All" reported its chart "no longer editable" (`test/settle-skips-placeholders.test.ts`). **A chart's identity is proven by its shape id or its draw nonce, NEVER by its name (rounds 42-44).** PowerPoint does not keep the name `PowerChart` unique, and geometry cannot tell the chart's own group from a neighbour's: an overlapping chart whose config write was refused is a group named `PowerChart` with no config inside the same frame. Three rounds in a row wrote a config onto the wrong chart's group by trusting a name match, each time with a new guard on top of the last (the slide's listing from before the redraw, then that listing counted against the slide's shape count, then the other charts redrawn in the same batch), and each guard had a hole a host fault could open (a listing under ids that match nothing, a listing and a count both short by the same amount). So the settle no longer writes by name at all. A group found by name is not written onto, however well its box fits; the chart is reported unidentified (`blind`, `unknown-shape`: "click the chart and press Edit it"), and an Update, Explode or Same Scale says "no longer editable" (`no-config`) only when a config write was refused or never queued, so that no config is on any shape; a chart whose write was accepted and could not be confirmed, or whose look could not see the slide, answers `unknown-shape` instead (see "The Update's answer follows the write that was refused" below). A group that already carries exactly this chart's config in the drawn box is settled with no write (`test/settle-overlapping-orphan-group-by-name.test.ts`, `test/settle-by-name.test.ts`); one carrying a different config, or sitting outside the frame, is not this chart's and the chart is lost, as before. What is NOT changed: the by-id write (the chart's own id is read back from the re-read, so the caller's id picks its own shape out) and the write that carries a draw nonce stay as they were. The redraw no longer keeps a pre-delete shape count for this (the per-chart listing handed to the settle, its ownership check and the rival list of `chartsToSettle` are gone; the redraw's own listing stays, `identifyDrawDebris` reads it), and no sync was added or removed. The cost, as the fault matrix found it, is the case where a chart's config write was refused AND its id could not be read back by any route: the id loads refused (`refuseIdLeftTopLoads`), or the binding read refused (`refuseBindings` = `sync`, the config refused and the binding read refused together). A single such chart whose group the host would name only as `PowerChart` was settled by name; it is now reported `no-config` (the refused write keeps `no-config`, see `afterSettle`) or `unknown-shape`; with two or more overlapping charts it was already refused. KNOWN LIMIT: a same-slide copy that holds the identical config (Ctrl+D) can make the settle report `unknown-shape` ("click it and press Edit") where it would have said `no-config`: the copy is a group in the box that carries exactly this chart's config, so it is taken as the chart's own and nothing is written. Nothing is ever written and nothing says Done; it was the same before this change. Update and Same Scale with no fault, and with any single fault, give the same outcome as before (`test/settle-never-writes-by-name.test.ts`). **The Update's answer follows the write that was refused.** A chart whose config add was accepted and whose read-back was then refused (unconfirmed) answers `unknown-shape` when the look was blind; a chart whose config add was refused or never queued keeps `no-config` however blind the look was, because no config is on any shape: that is the true statement, and it is what the pane says ("no longer editable ... Undo"), not `unknown-shape`. **One exception, documented and not an oversight: `retagSlideChart`.** The repair pass (`reconcile`'s `retag` action, `applyReconcilePlan`) is the "make these charts editable again" tool of the demo deck, the harness and the self-test (`demo-deck.ts`, `harness-ui.ts`, `selftest.ts`); the pane's normal actions never reach it. It chooses the slide by INDEX, from a readback taken some round-trips earlier, so **every index-addressed step (`retag`, `regroup`, `unstamp`, as `delete` always did) first proves in the same `PowerPoint.run` that the slide at that index is still the one it planned** (`proveSlide` in `slide-proof.ts`: the slide id, the slot tag's item and run, and the top-level shape count, with no sync added): a slide inserted, moved or deleted since the readback made `regroup` group and tag every shape on a user's own slide, and `retag` write this slot's config onto another slide's lone group (`test/reconcile-index-writes-prove-their-slide.test.ts`). A mismatch, a read the host did not answer, or a step with no snapshot to prove against writes nothing and counts as refused. The proof allows for the pass's own work (an unstamp leaves one top-level shape fewer, or the same count when the banner sat inside the group; a regroup replaces the count). It writes the config onto the shape named `PowerChart`, and only when the slide holds exactly ONE such shape: with two or more it writes nothing and the repair counts the chart as refused, i.e. unidentified (`test/retag-writes-only-onto-the-one-named-shape.test.ts`). That one shape must also carry no config tag already (another chart's, or a copy's, is never overwritten) and must be a kind a chart can have: a group, an image or a picture, a picture-filled rectangle, or an UNFILLED text box or geometric shape (`mayBeRetagged`; two raw syncs, the second reading the shape's tag, and its fill type when it is a rectangle or a text box). The unfilled text shape is what `tagFirstShape` (`ooxml.ts`) names `PowerChart` for a chart with no data to draw (a pie, funnel, treemap or violin with no categories), and commit cc6932d6 refused it by mistake (`test/retag-accepts-an-empty-data-chart-text-shape.test.ts`). A filled rectangle that holds no picture, a table, a line, a placeholder and every other type are refused the same way (`test/retag-never-writes-onto-a-shape-that-is-not-a-lost-config-chart.test.ts`). **What is proven, then, is the run's own slide, not the shape**: the slide is identified by its slot tag and run (and its slide id and shape count, in the same run, `proveSlide`), it holds exactly one shape named `PowerChart`, that shape carries no config, and it is a kind a chart can have. The slide proof is what makes the unfilled text box safe to accept, because on a slide that is the run's own the only shape named `PowerChart` is the run's chart; on an unproven slide it would be a user's text box. The planner (`core/reconcile.ts`) emits `retag` only for a slide whose chart is one grouped object that carries no config tag. There is no id and no nonce to prove anything with on a chart whose tag never landed, and the alternative is a chart the user can never make editable. It runs only when the user starts the repair, never inside an insert, update, Explode, Same Scale, paste, template or batch. The owner decides whether it stays.
- **A settle that could not SEE the slide does not call the config unsaved.** Updating a grouped chart with `refuseIdLeftTopLoads` armed twice plus
  one more refusal (`readsMissing`, `slideReadsEmpty`, `hollowNameReads`, or `groupSilentWidth` with two charts on the slide) answered
  `lost: "no-config"` and the pane said "no longer editable ... Undo", while the deck scan showed the NEW config on the slide: the drawing context reports
  its tag write failed when the readback of the shape is refused, and the tag lands anyway, and the settle then found no chart in a listing that could not
  have shown one (16 of 56 combinations in the round-29 matrix). The settle's one listing now says whether it was whole (`listSlideToSettle`: empty, short against
  the slide's own `getCount` queued in the same sync, or a shape with no name), and a look at shapes whose box the host would not give is not a look either.
  A settle that finds nothing on such a look answers `"blind"`, and the Update maps that to `unknown-shape` (`afterSettle`), which Same Scale counts in its note (`unconfirmedSentence`: "N chart(s) were rescaled, but PowerPoint would not confirm their settings were kept. Click one and press Edit it to check."; it counted only `no-config`, so such charts were in no sentence), the honest "click the chart and
  Edit it"; a whole look that finds the config missing is still `no-config`. **A blind look downgrades only a write that was not refused.** The drawing context's `writeChartTags` knows which of the two it had: a chart whose config add was accepted (queued without throwing) and whose readback queue was then refused is UNCONFIRMED (`GroupingRun.unconfirmed`, `tagUnconfirmed` on the result), and a blind look is `unknown-shape` for it; a chart whose add threw (`refuseTagWrites`, or tags undefined) or whose carrying sync was rejected was REFUSED, no config is on any shape, and `afterSettle` (`refused`) keeps `no-config` however blind the look was: the pane said "click the chart and press Edit it" over a chart Edit could not open (`test/update-refused-tag-write-is-not-unknown-shape.test.ts`). Same Scale's "could not confirm" note is a hint, not an error: it is composed apart from the setbacks (`sameScaleNote`'s `unconfirmed`), never turns a note red and never says Undo (`test/fix-k5-pane-writes.test.ts`). No sync was added (the count rides the listing's) and nothing is written onto a
  shape found this way (I1). Insert and Same Scale: Same Scale's batch settle is the Update's (`afterSettle`); Insert settles by id and did not show the
  defect in a 60-combination sweep, so it is unchanged (`test/settle-blind-look-is-not-no-config.test.ts`).
- **An Update that KEPT part of the old chart says how many, from what it was asked, not from what a read showed.**
  A listed part of an ungrouped chart is deleted only on proof (owner tag, engine-style name), and a read that comes back
  short or hollow withholds the proof (`hollowNameReads`: 133 shapes for a 67-shape chart; `readsMissingFirst`: 39
  to 44 for 38), so the part stays, which is safe and was said by nothing. Now: (1) the first listing, which cuts a
  parts list down to the ids on the slide, is asked once more when a listed id is missing from it (`withListsOnTheSlide`;
  one sync, only on a slide where an id is missing, so a short read that heals costs nothing but the sync and the old chart
  goes); (2) after the redraw, the ids the list named when the chart was asked about, less what was deleted and what
  PROVABLY belongs to another chart (an anchor, a part whose owner tag names another anchor or draw: `PartsVerdict.another`),
  that the slide's own listing (the one queued with the delete) still shows are counted by `shapesKeptOnTheSlide` and
  returned as `leftKept` (a count from the slide; when it is above zero the `leftBehind` estimate is NOT returned, because both count the same shapes and the pane sums them: 46 said over 23 left, `test/update-left-shapes-not-counted-twice.test.ts`; when that listing was not answered, the ids confirmed at resolve stand in, an upper bound).
  The pane says "the old chart's other N shapes could not be identified and were left on the slide"; nothing extra is
  deleted (`test/update-short-claims-read-reports-leftovers.test.ts`). RESIDUAL: a listing short on EVERY read
  (`readsMissing`, permanent) hides the part from the count too.
- **A group that holds only part of the chart says so.** The matcher groups the majority subset the host names (a
  strict majority; the owner's call of 2026-08-19: an editable chart beats a whole chart that lost its config) and
  the rest stay loose beside the group. They cannot be written into the parts list: the only ids held for them are the
  ones the host will not read back, and a delete by an unconfirmed id is how a cleanup becomes a data loss. They were
  said by nothing (`readsMissing` 3: "grouped", no flag). `groupAndTagAll` now returns `loose` (the chart's shapes
  minus the group's members), and Insert, an Update's redraw and so Explode and Same Scale carry `looseShapes: N` on
  the target; the pane says "N shapes could not be grouped with the chart and sit loose beside it", the batch insert
  counts it. The pre-grouping re-read already asks `REREAD_ATTEMPTS` times, so a short answer that is still short is not
  asked again. The target the pane keeps carries `looseShapes` into the next Update of the same session, which says the
  old chart's loose shapes were left (`leftKept`) when they were a subset group's leftovers; an ungrouped chart's loose
  shapes are on its parts list and the delete took them, so the target says `looseUngrouped` and that Update counts none (`unlistedLoose`). RESIDUAL: nothing on the slide records the loose shapes, so an Update
  of a chart found again by a deck scan cannot know (`test/insert-group-loose-members.test.ts`).
  A chart no group holds at all counts the same way: when `addGroup` throws for it, the grouping sync fails, or the host names no member handle to group with, `loose` is all of its shapes but the anchor, so the redraw that finished and then failed to group says it on Insert, Update, Same Scale and Explode alike (`test/loose-shapes-after-a-failed-grouping-are-said.test.ts`, and the walk in `test/update-picture-fallback-after-ignored-delete.test.ts`).
- **A selected shape the host gives no tags for fails in words.** `loadChartFromSelection` and the selection
  sweep read each selected shape's tags through a key-first tag read; a shape whose `tags` is undefined
  (`tagsUndefinedOn`) threw the engine's TypeError at Explode and Edit selected chart. `selectedKeys` now says "Could
  not read the selected chart's settings: PowerPoint would not give the tags of a selected shape. Try again."
  (`test/selection-read-missing-tags.test.ts`).
- **A failed draw's debris is found by the slide's listing, not by the ids the draw read back.**
  `renderShapesChunked` reads each batch's ids on that batch's own sync; a host that commits
  the shapes and answers `InvalidParam passed to GetItem(id)` (5010) to that read left the
  sweep with nothing to name, so the first batch stayed and an Update's wreckage said
  `strayIds: []`. The draw now has the slide's ids from before its first shape (`draw-debris.ts`;
  an Insert asks in a sync of its own, an Update rides its delete's sync), and after a failure the
  ids on the slide that were not there are CANDIDATES, and a candidate is swept only on positive evidence the
  draw made it: its id was read back, or it carries an engine part name AND the exact box (0.05 pt) of a part the
  draw queued (`recordQueuedBoxes` remembers each box handed to `addGeometricShape`/`addTextBox`/`addLine`;
  one box proves one shape, so a copy at the same name and box proves neither it nor the original). A box counts only once its batch's own sync RESOLVED, or was refused with `InvalidParam passed to GetItem(id)`, which says the shapes committed and cannot be named; a batch refused any other way, or never answered, created nothing, and a co-author's shape with a part's name at that box was "proven" and swept (`test/failed-draw-sweep-resolved-batches-only.test.ts`). It was a
  count (new ids no more than the draw queued, and `drawn` counts what was QUEUED), which deleted a co-author's
  shape added mid-draw (`test/failed-draw-sweep-needs-evidence.test.ts`). A new shape without evidence is left
  and counted in `unidentified`. A listing that shows LESS than the draw committed (empty beside an empty baseline,
  `slideReadsEmpty`; or short) cannot clear the rest: the shapes of batches that resolved (or were refused with the
  unnameable answer) and whose ids never came back, less what the listing accounts for, are added to `unidentified`
  (`test/failed-draw-empty-baseline-reported.test.ts`). When the listing cannot help the error says "Up to N shapes from the failed draw remain on the slide" (the pane's Update
  note does too, from `UpdateWreckage.unidentified`). A failure whose ids were never read back
  costs one slide read; `office-render.test.ts` carries the sync index it moved.
  The same wreckage carries what the failed redraw left of the OLD chart (`UpdateWreckage.leftBehind` / `leftBehindUnknown`: the
  `unlistedOldShapes` estimate for an ungrouped chart with no list, else the listed ids the delete did not take). An ungrouped chart's
  failed Update deletes only its anchor, so "The chart was removed and not redrawn" is followed by "The old chart's other N shapes
  ... were left on the slide" (`sayChartRemoved(err, wreckage)`, `test/failed-update-says-what-stays.test.ts`). Same Scale's deck-wide
  sweep does not say it yet. A host that IGNORES the delete (`faults.refuseShapeDelete`) throws nothing, so "removed" is only true when the
  slide's listing, queued behind the delete and answered by its sync (`verify` in `redrawChart`, held for the catch), no longer holds the
  deleted ids: otherwise `wreck()` carries `oldNotRemoved` (and `oldNoneRemoved` when every one stayed) and `chartGoneSentence`
  (`failed-draw.ts`, used by `stopNote` and `sayChartRemoved`) says the old chart is still on the slide, or that only part of it went
  (`test/stop-after-an-ignored-delete-does-not-say-removed.test.ts`). Same Scale's non-Stop note says it too: `failedChartsSentences` (`failed-draw.ts`) words each failed chart from its own wreckage, so "now empty" is said only of charts whose old shapes all went, "not redrawn and unchanged" of those the host ignored the delete of, and a count of what stays for those it took in part, on both the batch-throws path and the partial path; a chart that failed before its delete has no wreckage and still counts as empty (`test/same-scale-failed-redraw-after-an-ignored-delete-does-not-say-empty.test.ts`). A chart counted as empty that was an ungrouped chart with no parts list lost only its anchor, so the sentence is followed by the old chart's other shapes that stay, from the summed `leftBehind` (or "could not be counted" from `leftBehindUnknown`) of those charts only, never of the "unchanged" or partly-removed ones, whose own sentences already say shapes are still on the slide (`test/same-scale-failed-redraw-says-the-shapes-it-left-behind.test.ts`). The sweep sentence (`sweepAllWreckage`) only counts the half-drawn shapes it could not clear and is unaffected. The count includes the old group's `looseShapes` when it was a subset group (never in the group the delete took; an ungrouped chart's are on its parts list, `looseUngrouped`, and are not counted a second time; "unknown"
  stays unknown) and it is said on EVERY way out of a failed in-place redraw: when the picture fallback replaces the chart,
  `updateChartResilient` carries `leftBehind`/`leftBehindUnknown` out beside `recovered` and the pane's note says the old shapes
  stay under the picture (`test/failed-redraw-says-old-shapes-left.test.ts`). On a host that ignores deletes it also carries out
  `oldNotRemoved` and the sweep's own sentences (`remainsOf(stall)`, which the discarded stall error held), and the note says the old chart is
  still on the slide and what half-drawn shapes stay, instead of "redrawn from scratch" over both
  (`test/update-picture-fallback-after-ignored-delete.test.ts`); a Stop after the delete says it too (`stopNote` appends the
  same sentences from `wreckageOf(err)`; Explode's Stop goes this route, and a picture is one shape, so it adds none there;
  `test/stop-after-delete-says-old-shapes-left.test.ts`). A Stop prints `stopNote`, not the error's message, so the sweep's own "remains on the slide" / "Up to N" sentences (written into the
  message by `sweepWreckage`) were never printed on that path (30 half-drawn shapes stayed under "the chart was removed"): `sayRemains` also
  records them by error and `stopNote` ends with `remainsOf(err)`; Update, Explode and Same Scale (`sweepAllWreckage`'s string) share it
  (`test/stop-note-says-what-the-sweep-left.test.ts`).
  A Stop noticed only when the action ends (pressed after the last batch) used to have `guard` replace the Update's own note, which said
  the old chart's other N shapes stay, with the bare Stop note; when the action posted a settled note, `guard` now appends the Stop
  sentence to it (`appendToNote`, `test/late-stop-keeps-the-update-note.test.ts`). A busy note is still replaced. A Stop is said once: `stopSaid`
  (status.ts, cleared by every `note()`) marks a note that already says it, so a second action queued behind a long Update that returns early on
  the same flag no longer appends "anything already drawn was kept" to the first action's "the chart was removed" (`test/action-guard-says-a-stop-once.test.ts`).
- **A sweep of a failed draw checks its own deletes.** `deleteShapesById` queues `delete()` per stray and, on a host that ignores it
  (`faults.refuseShapeDelete`), used to count every one as gone, so a failed Insert said nothing over a slide still holding the partly
  drawn chart. The slide's listing is queued behind the deletes (same sync, none added) and what it still lists is taken off the
  count; the error then says "The partly drawn chart remains on the slide (N of its shapes could not be removed)"
  (`test/failed-insert-sweep-verifies-delete.test.ts`). A listing that answers is not a listing that is true: it can be short (24 shapes on the slide, 3 listed), empty, hollow, stale, or list every shape under ids that match nothing we hold, and each of those showed none of the ids and counted shapes gone that all stayed. The slide's shape count is queued before the deletes (the sync that resolves them) and behind them (with the listing), and the listing decides only when it is complete (every id read, as many items as the count behind the delete); otherwise the counts decide (`before - after` shapes went) and the larger of the two verdicts on what stayed stands (`idsStillOnSlide`, `test/delete-shapes-by-id-checks-listing-against-count.test.ts`). A host that answers no count leaves the listing standing as it was; a listing the after-count contradicts, with no before-count, vouches for none. A listing the host did not answer leaves the count as it was. Shapes ADDED between the two counts (a co-author) made `before - after` smaller than the number removed and read as ours staying (3 added, all of ours gone: "3 stayed"), so the slide's listing is also taken in the first sync and the count-derived answer is bounded by how many after-listed ids it held, less the shapes that were not ours; a first listing that is not whole, or one the after-listing cannot be reconciled with, leaves the old answer (`test/delete-shapes-by-id-counts-shapes-added-during-the-sweep.test.ts`). Not distinguishable: a host that lists one shape under different ids in two reads looks like one that gained shapes, which on a slide holding only our chart lets the sweep say "gone".
- **An Update whose delete the host ignored says so.** `Shape.delete()` on a host that ignores it does not
  throw (`faults.refuseShapeDelete`), so "deleting the chart being replaced" syncs clean and the old chart sat
  under the new one beneath a green "Done." (72 shapes where there were 41). The redraw queues a slide
  listing behind its delete, so the delete's own sync answers it (no sync added; since round 23 it is no longer queued ahead of the first
  draw batch, which a Stop or a stall can come before), and counts the
  shapes it deleted that are still listed (`countListedIds`; ids the listing cannot read count as gone, a
  listing the host did not answer says nothing). The target it returns carries `oldNotRemoved: N`, and Update,
  Same Scale and Explode say "Redrawn, but the old chart could not be removed (N shapes) — delete it by hand."
  as an error (`test/update-old-chart-not-removed-says-so.test.ts`). Nothing is deleted on that evidence.
- **A deck-wide Same Scale has a bound of its own.** It builds every chart's scene up front and keeps them all, synchronously (Stop cannot act inside it). Each chart was bounded alone (`MAX_PART_IDS`) and the read by `DECK_SCAN_CONFIG_BUDGET` (64 MiB), not their product: 400 legal 1000 x 20 charts (26 MB of settings) ran 49.7 s and held 2 GB. `sameScaleTooLarge` sums core's `estimateNodeCount` over the charts and refuses past `SAME_SCALE_NODE_BUDGET` (16 x `MAX_PART_IDS` = 2,097,152, before any scene is built, nothing changed): "Too many chart shapes for one Same scale — select fewer charts and try again." Building costs about 1 microsecond per estimated node; measured at the budget, 12 clustered, 10 waterfall or 12 line charts of 1000 x 20, or 350 clustered of 100 x 5, build in 0.9 to 1.4 s (`test/same-scale-refuses-a-deck-past-its-node-budget.test.ts`). The build is still one synchronous run, so Stop cannot act inside it; the budget is what keeps that to about a second and a half. Only charts `isBuildable` (scene-limit.ts, the predicate `assertBuildable` refuses by) accepts are charged: a forged 4096 x 256 tag that `buildStoredScene` would refuse alone is skipped as "could not draw" and no longer makes the whole deck refuse (`test/same-scale-skips-a-chart-it-could-never-build.test.ts`). `readChartsToRescale` sizes each chart right after `JSON.parse`, before `valueExtent`, and stops reading at the chart that passes the budget (31 charts of 2.1 MB of settings were ~16 s of reading before the refusal; `test/same-scale-stops-reading-past-the-budget.test.ts` counts `valueExtent` calls). **The node budget cannot see padding, so there is a second budget.** `normalizeData` pads every series to the category count, so a 16 KB tag of 4,096 blank categories and 256 series is 1,048,576 cells of work in `valueExtent` (0.2 s) and in the build (0.9 s) while a chart with no value axis added nothing to the node total and a clustered chart with one value was priced at 52,832 nodes (39 of them fit, and took 45 s; ~4,200 valueless ones fit the 64 MiB scan: 14 minutes). `paddedGridCells` (core, `node-estimate.ts`) is categories x series cut at the grid caps, and `readChartsToRescale` charges it for EVERY chart it examines, before `valueExtent` is asked of it, whatever `valueExtent` would answer; the run is refused (the same "Too many chart shapes" note, nothing changed) at the chart that takes the total past `SAME_SCALE_CELL_BUDGET` (8 x `MAX_PART_IDS` = 1,048,576: one full-size grid, about a second) (`test/same-scale-charges-the-padded-grid-before-reading.test.ts`). The estimate itself stays an upper bound on what is DRAWN. `unlistedOldShapes` (the count of an unlisted chart's other shapes) applies the same measure against `LEFT_BEHIND_ESTIMATE_LIMIT` (`test/unlisted-old-shapes-padded-grid.test.ts`). Single-chart reads (Explode, an update's rebuild) build one chart at a time, so one padded grid (about a second at the caps) is their bound. `DECK_SCAN_CONFIG_BUDGET` charges EVERY tag value a read transferred (config, parts list, origin and draw nonce; `readChartTagValues` does it, for the deck scan and both selection reads), not the config text alone: it charged the config and a parts list under 2 MiB only, so 60 shapes with a tiny config and 32 MiB parts and origin tags moved 3,840 MiB for a 64 MiB budget, and a shape with an EMPTY config was never charged at all (Ctrl+A over 40 of them: 2,560 MiB). A host moves a whole tag before the length is known, so a tag the reader then refuses (a parts list past 2 MiB, an origin past 256 bytes) cost as much as one it kept. The shape that does not fit closes the budget and is counted in `overBudget`, never called absent; `loadChartFromSelection` (batch 1, its own budget) throws "The selected chart is too large to read" when the budget closes before it found a chart, and both selection reads return before any value read when the selected slide has no usable id (30 charts were 30 value syncs for an answer of nothing) (`test/tag-budget-charges-every-tag-transferred.test.ts`). The parts list is also parsed and kept by the scan (a 131,072-id list is 1.3 MB and ~106 ms) (`test/deck-scan-charges-the-parts-list-to-its-budget.test.ts`). **The selection read is under the same budget.** `listChartsInSelection` (Same Scale on a selection) held and parsed every selected shape's config and parts list with no total (six 31 MiB configs: 9.6 s and 946 MB; two hundred 2 MB parts lists: 13 s and 1.3 GB, where the deck scan refused at once). It now charges them through the same budget in `readChartTagValues` (chart-tags.ts, one function for both reads) and answers `{ charts, overBudget }`, and it reads the KEYS first: a tag's text is transferred only for a selected shape that carries a config, `TAG_VALUE_BATCH` (4) shapes per sync to start with and then the deck scan's ramp (4, 16, then `TAG_VALUE_BATCH_MAX`, 20, while the shapes come back ordinary and back to 4 at the first that does not), in order, and no more once the budget has closed (what it transfers is the budget plus one batch, where it used to transfer all three tags of every selected shape before charging any); Same Scale on a selection with any chart over budget says "N of the selected charts are too large to read with the others" and changes nothing, never rescaling the subset that fit (`test/selection-read-config-budget.test.ts`). `loadChartFromSelection` (the pane's selection watch, Explode, Edit) returns the first chart it finds and parses only that one, so it loads the config tag's KEY of every selected shape (one sync, no text) and then the text of the first shape that carries a config, one shape per sync, going on to the next only when that one is unusable: Ctrl+A on a slide of hundreds of shapes with 31 MiB configs transfers keys and one config, and the chart is found wherever it sits in the selection (`test/selection-reads-tag-keys-before-values.test.ts`). It was capped at the first 8 shapes in round 27, which made Edit, Explode and the banner blind to a chart after them on a busy slide, and the sentence here saying that was "the answer a multi-shape selection already gave" was false: a selection of several shapes still answers with the first chart in it. **The deck scan reads keys first too.** The budget used to be charged AFTER a page's config, parts and origin values had been transferred for every shape of it, and every later page transferred its tags after the budget had closed (a 32 MiB tag of repeated bytes is ~32 KB in a .pptx, so a small deck made the pane receive gigabytes to say "too large"). Each page now loads the config tag's KEY of every shape (one sync), then the four values (config, parts, origin and draw) of the shapes that carry a config only, `TAG_VALUE_BATCH` (4) shapes in the first sync, then a batch four times larger (to at most `TAG_VALUE_BATCH_MAX`, 20) for as long as the last batch came back ordinary (at most 128 KiB a shape) and 4 again at the first that did not, the ramp carried across pages in the scan's budget, in order, and no more once the budget has closed (an ordinary deck of 100 one-chart slides scans in 17 syncs, where a fixed batch of 4 took 36; a hostile mix of ordinary shapes first and then 20 shapes of 32 MiB tags can still pull one ramped batch, and the first batch of 4 shapes can move 4 x 4 x 32 MiB = 512 MiB past the budget, the four tags being config, parts, origin and draw): what a scan transfers is the budget plus one batch, a later page asks for nothing, and a chart whose text was never asked for is counted in `overBudget`, which is what it is (`test/deck-scan-reads-tag-keys-before-values.test.ts`, counted by `tagValueLoads`). The price is one sync a page that holds a chart (a deck of charts: 4 syncs for the scan where it was 3), and the self-test's stall tests arm `faults.stallNextDrawBatch` rather than counting syncs to the draw. **Nested charts are charged too.** `chartsInsideUserGroups` parsed every chart found inside a group the user made for its title with no total (twenty groups of 31 MiB: 36.8 s, then the scan refused anyway). Each nested config is now charged to the scan's budget, its text is asked for only while that budget is open (the member's key first), and its title is read only while it fits and the config is under 64 KiB; a nested chart past that is still counted in `DeckScan.nested`, just unnamed (`test/deck-scan-nested-title-budget.test.ts`). **The repair pass reads presence, not text.** `markTaggedSlides` (deck-reconcile.ts) only asks whether a slide holds a config tag, so it loads the tag's key and tests `isNullObject`, not the value (a tag may be 32 MiB and a hostile deck can carry one on every shape). The fake host records every tag load that asked for the value in `tagValueLoads` (`test/deck-reconcile-reads-tag-presence-not-text.test.ts`). A tag stored as the empty string now counts as present; nothing in this repo writes one (every writer is guarded by a non-empty `tagData`).
- **A read asks a tag for no more than it needs.** A tag may hold 32 MiB and a host sends the whole value before its length can be seen, so a read that wants presence asks the KEY and one that wants a short string is bounded by a budget and a cap. The update asked for the scene fingerprint tag (`CHART_SCENE_TAG`, a 32-bit hash in base 36: seven characters) of every chart it rewrites in the sync that resolved the shapes: twenty charts carrying 32 MiB of it asked for 640 MiB. That sync now asks the key of every chart and the text of the first `SCENE_FIRST_BATCH` (2) (`sceneKeyOf`), and `readSceneTags` (scene-tags.ts, through `readChartTagValues`) charges those and reads the text of the rest that carry one in batches that start at `SCENE_BATCH_MAX` (4) when the first were as short as a fingerprint and never grow past it (the ramp's ordinary threshold is the fingerprint's own 16 characters, not the deck scan's 128 KiB a shape, and its ceiling is 4, not 20: fifty charts, thirty ordinary and twenty with a 32 MiB tag, asked for 640 MiB and now ask for 128 MiB, `test/scene-read-ramp-stays-within-its-budget-at-real-scale.test.ts`), under `SCENE_READ_BUDGET` (64 KiB); a tag past `MAX_SCENE_TAG_CHARS` (16), and any chart the budget closed on, reads as carrying no fingerprint, so it is redrawn (the path that was always correct), never skipped. An update of one or two charts costs no sync for it; more cost one or two (`reading the charts' scene fingerprints`). `newShapesCarryConfig` (unnamed-insert.ts) only asks whether the config tag is there on up to 500 new shapes and now loads its key, not its value. `emptyBodyPlaceholders` (free-placeholders.ts) asked the text of every body placeholder the host reported empty or `unsupported` (2,000 of 1 MiB: 2,000 MiB); it asks at most `MAX_BODY_TEXT_READS` (64) and a placeholder past them is not offered as free, and of those it now asks only the length and the first `FREE_TEXT_PROBE` (256) characters (`getSubstring`), never the whole `text` (64 of 32 MiB: 2,048 MiB before, 16 KiB now); free means blank and no longer than the probe (`test/tag-reads-ask-for-no-more-than-they-need.test.ts` for the scene tag, `test/key-only-and-capped-text-reads.test.ts` for the other two).
- **"Clean up the last round" claims a slide by its slot tag AND its run.** The id diff across a round also holds a slide a co-author added, so `slotTaggedSlideIds` cuts it to the slides carrying `DEMO_SLOT_TAG`; but a slide pasted in from an earlier round mid-round carries the same tag, and was deleted. The tag's value is `{i, title, run}` and `run` is a token from `newRunId`, which now records what it mints (`runIdMark` / `runIdsSince`). The round takes a mark when it starts and passes `runIdsSince(mark)`: a slide is claimed only if its tag's `run` is one the round minted; a tag with no readable `run` is not claimed. Called without the set (no round to compare against) the function still claims any slide with the tag (`test/slot-tagged-slide-ids-by-round.test.ts`).
- **An Insert that returns `null` has a chart on the slide, and the pane says which kind.** When
  the host will not read where the new shape landed (`refuseIdLeftTopLoads` 2 in the fake: the
  read inside the tag sync and the read-back after it) there is no id to name the chart by, and
  `insertSceneIntoSlide` returns `null`; the pane printed "Done." (green) either way. That is true
  when the config tag landed (the chart can be selected and edited; `tagged` cannot say, because
  the write can land on a later sync than the one it was queued in) and false when it did not: the
  chart is not an SSF chart, and with no id the settle has nothing to write the tag onto. The
  renderer now asks the slide (`unnamed-insert.ts`: the shapes it gained since the draw, and
  whether any carries `POWERCHART_CONFIG`) and records a three-valued verdict
  (`takeUnnamedUntaggedInsert`): `untagged` for a clear "none does", `tagged`, and `unknown` when the
  tag read itself would not answer (it threw: the new shapes have no `tags`, `tagsUndefinedOn` >= 2 in
  the fake; or one tag load went unanswered, `unansweredTagLoads`, with no other tag present; or more
  than 500 shapes were gained and none of the first 500 carried it). `untagged` needs at least as many new shapes listed as the draw created and every
  one read as untagged; a listing that shows none gained (`slideReadsEmpty`), or fewer than were drawn
  (`refuseIdLeftTopLoads=2` with `readsMissing=1..3` leaves out the config-carrying shape), is `unknown`,
  since the draw made shapes the listing did not list. (A chart that did group lists as one shape, so
  that case is `unknown` too: the safe side.) `untagged` makes the pane's Insert and the batch insert say the chart "would not save its
  settings" exactly as they do for a target marked `lost`; `unknown` says, in red, that PowerPoint
  "would not confirm its settings were saved" and to Undo and insert again if the pane cannot reopen it
  (a per-chart clause, singular and plural, in the batch). `unknown` was once folded into `tagged`,
  which printed "Done." over a chart that carried no config. Module state, not a field, because `null`
  has nowhere to carry it; reset by every Insert.
- **A stored config is sized before it is built.** `assertBuildable` (in
  `scene-limit.ts`) asks an estimator about a config read out of a deck before
  `buildChart`, at every site that builds one (`buildStoredScene`: frame-origin,
  in-place x3, explode, same-scale, guarded-build). The estimator has a real default, core's
  `estimateNodeCount` divided by the kind's `PREBUILD_SLACK`; a test may swap it
  with `useNodeEstimator`, and an unlisted kind is not scaled. The estimate is loose on purpose
  (`PREBUILD_SLACK`), so a grid it admits can still pass `MAX_PART_IDS` once built, and building it
  whole before `assertDrawable` refused it cost up to 22 s with +-1e300 values. `buildStoredScene`
  therefore builds under `withNodeBudget(MAX_PART_IDS, ...)` (core, `node-budget.ts`): the layouts
  that can grow past it (columns, waterfall, mekko, line and area, heat map, boxplot, radar, and a
  combo's overlay lines) call `checkNodeBudget` with their node count once per category, heat map cell,
  box, radar spoke or marker, and the build stops with the same `SceneTooLargeError` at the bound plus
  one step. **What is counted is what the scene will still hold.** The scene `assertDrawable` counts is
  the one `buildChart` returns, after its end has taken nodes out (`end-pass.ts`: nodes that are not
  finite, labels under the font floor, labels with no text or no room in the frame, the combo drop, band
  names and tick numbers a point label covers, labels a `labelOffsets` entry moves), and a count of what
  a layout had built refused scenes that fit: clustered 3202 x 40 builds 131,324 nodes (3,202 category
  names cut to "") and returns 128,122, and line 2151 x 20 with segment labels returns 129,073; they
  were stopped at 131,083 and 131,074. A layout hands `checkNodeBudget` the array it is filling with
  its count, the nodes in it the end may remove are set aside (the question is asked once per node, by
  the functions the end uses), and the build stops only when what is certain to stay already passes the
  bound. A check is O(1) until the raw count passes the bound. **The ledger has a ceiling.** What the end may remove is a superset of what it removes (a node with a
  coordinate that is not finite is one), so a grid of +-1e300 values has every node "removable" and the
  ledger alone never stops it: a 4096 x 16 line chart with segment labels and a difference held 200,691
  nodes (1.53 times the bound) and its collision pass ran 274 s. A build that holds more than 4 times the
  bound (`RAW_CEILING_FACTOR`) is therefore stopped whatever the ledger says, and the count it reports is
  the nodes held, not the ones certain to stay. It is 4 because 2 would refuse scenes that fit: a line chart
  at width 1 with every label on holds 2.31 times what it returns (raw 1,401 for 606; the most found over
  every instrumented kind, widths 1 to 48, fonts 6 to 48, moved labels and small multiples), and more than
  twice the bound at a size whose scene fits (`test/node-budget-raw-ceiling.test.ts`). The collision pass is
  bounded on its own: `climbIntoGap` gives up on a label with more than 64 settled boxes that INTERSECT its
  search area (each counted once), which is the answer it gives when no gap is clear. It used to count every item
  the spatial hash returned, which is every resident of the hash cells the area touches (an item spanning cells,
  once per cell) and the cells are as wide as the title, so a 20 x 3 stacked chart at 480 x 300 with totals, CAGR
  and a mean line tripped it and lost the gap beside its title (12 of 25,000 dense scenes differed from before
  the cap). Over 28,500 charts (stacked, clustered, combo, line, area, scatter, bubble, 320 x 200 to 960 x 540,
  up to 80 categories x 10 series) the most boxes touching one search area was 50 (the cap is 64) and the most
  the hash handed back was 780 (a later sweep found 65 touching in a 320 x 400 line of 80 x 6 at 36 pt, which trips
  the cap and still places every label where the uncapped pass did); a second bound at 4,096 handed back stops a cell sized by one very wide box from
  making the search walk the whole chart. The pass is linear in a pile of labels and the same chart takes
  4 s (`test/collide-gap-search-is-bounded-per-label.test.ts` counts the queries; `test/collide-gap-neighbour-cap-counts-boxes-that-touch.test.ts` holds the count to boxes that touch). **The spatial hash is not sized by the widest box.** Its overlap tests run in cells the size of a typical box (`gridCellRobust`: the 90th percentile, never under 1/48 of the widest), so a 7,000 px title no longer puts every label in one bucket (`test/grid-cell-is-not-sized-by-one-wide-box.test.ts` counts the tests run); the cell only prunes, so no scene changes, and `climbIntoGap` still looks at the cells of the widest box (`BoxHash.nearby`), which its candidate spots have always come from. **A combo line's point label finds the fill under it from an index** (`FillIndex`, `combo-fill-index.ts`), not by walking every node: 175 / 350 / 700 lines of 32 points at 7199 square took 5.8 / 13.4 / 34 s and take 0.8 / 0.8 / 1.1 s (`test/combo-point-label-ink-does-not-scan-the-scene.test.ts` counts the name tests). The line chart's slope, bump and
  sparkline variants are instrumented too (they were not: line + slope 1490 x 64 completed with 190,858
  nodes, area + sparkline 285,889). **Small multiples are counted across panels**: `buildMultiples`
  builds each panel with `withNodesHeld` (the nodes the panels before it will leave, after the canvas
  passes have run on each), and the panel being built counts neither labels nor rectangles, which those
  passes may still remove (750 x 100 line multiples built 140,751 nodes before `assertDrawable` refused
  them; a radar multiples of 700 x 4 completed under a 2,000 budget with 6,322). A panel is a config spread from the
  composition's, so `labelOffsets` is the same object in every panel: `cleanOffsets` remembers what it
  returned (a `WeakSet`) and `endPassContext` the set of names an object nudges (a `WeakMap`), so the entries
  are gone over once and not once a panel (64 panels of 200,000 entries took 72 s, now 0.24 s;
  `test/small-multiples-clean-label-offsets-once.test.ts` counts the entries visited). The kinds this was
  checked for are in `test/node-budget-never-stops-a-scene-that-fits.test.ts` (at sizes either side of
  the bound the budget stops a build only when the scene it returns does not fit, and a scene well past
  it is stopped) and `test/small-multiples-node-budget-counts-every-panel.test.ts`.
  **A build the budget stops held at most 1,200 over it**: the step is one category of 256
  series (measured at most 770: a lollipop column with labels, 769; a combo column and its lines, 511),
  one box of 256 observations (262) or one line, radar or heat-map cell (5 at most), because every loop
  checks per iteration, not per series or row. The nodes held can be more than the count the stop reports
  (the ones the end may remove are kept until the build stops), and a stopped build's count is the nodes
  certain to stay (or, past the ceiling, the nodes held). That was not true before round 38: a line series was checked once, so one 4096-category series
  (a segment, a marker and a label a category) went 8,193 to 16,375 over, a heat-map row 8,200, an area
  series 3,500, a combo overlay line was not checked at all (128 lines over 559 categories built
  214,000 nodes first), and a radar was not instrumented (1.05 million nodes at the caps). The kinds
  whose `PREBUILD_SLACK` is `Infinity` cannot reach the bound at the caps (measured at 4096 x 256: butterfly
  8,197, violin 8,193, cascade 4,384, pie 4,097, the rest fewer) and are not instrumented. Tails after a
  loop (totals strips, legends, a heat map's column totals, which add up to a few thousand) are not
  checks: a build that ends inside one is refused by `assertDrawable` as before.
  **Error and Target rows are counted.** `errorBarNodes` and `targetTickNodes` (chart.ts) add up to four nodes a
  category after the layout and were not checked: 3202 x 40 clustered is 128,122 nodes and the two rows add 9,606, and
  it built whole and was refused afterwards. They push into the scene's array and check once a category, with the end
  passes in view like a layout (`test/node-budget-covers-every-node-accumulating-layout.test.ts`, and the same kinds
  in `test/node-budget-never-stops-a-scene-that-fits.test.ts`). **The 1,200 is for one chart. A stopped
  small-multiples build holds at most the bound plus the larger of 1,200 and one panel.** A panel's labels and
  rectangles are not counted while it is built (the composition's canvas passes may still cut them) but are when it
  is placed, and the check after each panel stops the build there: so a build the bound stops inside a panel is
  within 1,200 as before, and one the end of a panel stops holds the nodes of the panel that crossed it, up to a
  panel of 4,096 categories. Two panels of 700 categories ended at 1,406 under a bound of 1,000, and the last panel of a
  build was never stopped at all (`test/small-multiples-node-budget-counts-every-panel.test.ts`).
  `test/node-budget.test.ts` and `test/node-budget-covers-every-node-accumulating-layout.test.ts` count
  the nodes held at the stop, and `test/combo-overlay-stops-at-the-node-budget.test.ts` does it for the overlay. `assertDrawable` still counts the scene that does come back (a
  radar's shapes, for one, are not its nodes), and a budget is never installed by `buildChart` itself.
- **The shape has to say it is the chart's.** `isEngineName` accepts a closed
  list of shapes (`ENGINE_NAME_SHAPES`), not a stem plus anything, and never a
  slide placeholder (its type is read: this add-in draws and tags none). It is the
  test for a part with no owner tag only. Residual: such a shape named exactly like
  an engine shape (`title`, `x-axis`, `row-1`, `step-2`, `bar-3`, `line-1-2`...) that a
  forged tag lists can still be deleted; `header-bar`, `line-1`, `body-text` and
  `p2-notes` cannot.

**The list must not fall behind the engine.** A name the grammar misses is an
orphan on the next Update, which is worse than a refused delete, and it was
missed three rounds running by patching one name at a time. The grammar is built
from an audit of every hole in a name template in `src/core`: an index is digits
(`#`), a value read from the data (a tick, a gridline, a scatter group, a day)
is anything `String(n)` prints for a finite number (`%`: `gridline-0.2`,
`legend-1e+22`, `tick--3-l`). The checks that keep it complete: a sweep of every
kind x every option in `types.ts` x the special data rows x eight data scales
(1e-9 to 1e22, negative, signed, fractional); a seeded random mix of options,
scales and sizes (1,800 configs); a scan of every kebab-case literal and every
name template in `src/core`, which fails on a hole nobody has classified; and the
names older builds drew. Add an option to the engine and the overlays in
`test/helpers/engine-node-names.ts` must turn it on.

- **A number format past Excel's 255 characters reads as General, unparsed.** A format code comes from the workbook, and
  `formatPattern` took a 32,767-character one apart on every cell (it was only not cached): ~1.4 ms a cell, minutes over a big
  table. A longer code is no format Excel would hold, so it is General (`test/excel-format-over-limit-is-general.test.ts`).
- **A data cell's text past 1,024 characters is a gap.** Only labels went through `capText`; the text of a data cell (up to 32,767 characters, `=REPT("x",32767)`) flowed whole into the European vote and the datasheet reader at ~0.27 microseconds a character, so a thousand such cells were 6.6 to 14 seconds in a window that allows 257 x 4,097 cells. No number, date or percent is that long, so `cellText` answers "" for a non-label string past `MAX_DATA_CELL_CHARS` (before the formula test, so the `'` prefix of a short text starting with `=` is unchanged) (`test/excel-data-cell-text-bounded.test.ts`).

## A look that could not see is not a finding (round 46)

Three notes said something false for the same reason: a look that saw nothing was read as a look that saw the answer.

- **The settle's re-read of the slide threw, and the chart was reported lost.** `listSlideToSettle` called `shapes.load` unguarded, so
  a host that threw there reached `settleByCollectionRead`'s outer catch, which answered `false` (lost), and `afterSettle` kept
  `no-config` over a chart whose config had landed. Now a throw before the write is queued answers `"blind"` (`unknown-shape`, click
  the chart and press Edit it), and one after it answers `false`: that is a write the host refused, and no config is on the
  slide. The several-candidates read (`anyHoldsOwnConfig`) used to turn its own refusal into "not found" and says `"blind"` too
  (`test/settle-look-refused.test.ts`).
- **A slide id that answers null is not a slide that is gone.** `resolveChartsToUpdate` dropped such charts and returned nothing,
  which the pane says as "no longer on the slide", though the host's resolution of a slide added this session comes and goes
  (the 2026-08-12 rounds) and the deck still listed it. On a null answer only, `slideIdsListed` reads the deck's slide list: a
  listed slide, or a list that was not read, makes the chart unconfirmed; a slide the whole list does not name is gone. No sync is
  added when every slide resolves (`test/update-null-slide-answer-is-not-gone.test.ts`). The other readers of a slide id are the
  deck scan and selection, which list their slides, Explode and Update, which take `unconfirmed` from this, and Same Scale,
  which counts a chart the update dropped as not reached and never says it is gone.
- **A Ctrl+D copy of an ungrouped chart has the original's parts list.** Its own other shapes are on no list; the redraw rightly
  deletes none of the original's, and `shapesKeptOnTheSlide` counts nothing that is another chart's, so the Update was silent.
  `listIsAnothers` (every listed id provably another chart's) now sets `leftBehindUnknown`, in the words an uncounted leftover
  always had. The shapes are not deleted and no number is claimed: a count would be an estimate nothing on the slide backs
  (`test/update-copy-of-ungrouped-chart-says-what-stays.test.ts`).
- **An empty listing behind a delete is not "all removed" (D4).** `redrawChart` counted the old shapes its verifying listing still
  showed, and a listing that showed none counted as zero left. A host that ignored the delete and read the slide empty
  (`slideReadsEmpty`) got a silent "Done." over the old chart. `listingIsShort` (`draw-debris.ts`) judges the listing against what
  the batch already read before its first delete for the z-order (`ZOrderPlan.anchorSeenBefore`: no new sync): the chart's anchor was
  resolved moments ago, so a pre-read without it is a host showing less than the slide holds, and the delete is unverified. Said
  as the existing "could not be counted, and some may still be on the slide — check the slide", on a landed redraw and a failed one.
  An empty listing alone is never judged short: a slide that held only the chart lists nothing behind an honoured delete, and the
  fake's group lists its members, which die with it. A host below 1.8 has no pre-read and proves nothing. `idsStillOnSlide` (the
  sweep's own count, with before/after counts) is a separate reader and was not changed
  (`test/update-empty-verifying-listing-clears-nothing.test.ts`).

## A write that never answered is not a write that was refused (round 47)

Three facts must never share an answer: the host refused the write (the config is not there), the host never answered (the write
may have landed: office-js#1650, `withTimeoutOrVerify`), and the look saw nothing. Round 47 found four places that read one as another.

| Site | A refusal does | A timeout did, and now does |
| --- | --- | --- |
| `settleByCollectionRead` write (`settle.ts`) | `false`: `no-config`, "no longer editable" | was `false`; now `"blind"` (`unknown-shape`) and the chart is in `unanswered` |
| `settleAndTagChart` by-id write | falls to the collection read | same, and remembers `run.unanswered`: whatever the later write or look says, the chart is blind, because the first may have landed |
| `groupAndTagAll` config sync (`group-tag.ts`) | clears `unconfirmed`: refused, `no-config` stands | was the same; now stays `unconfirmed`, so a blind settle gives `unknown-shape` |
| `writePartsTag` (`parts-list-kept.ts`) | `partsUnlisted`: "would not save ... will leave the old shapes" | was the same; now `partsUnlistedUnknown`: "did not confirm ... may leave the old shapes" |
| `writeOps` nonce and owner tags (`owner-tags.ts`) | chart skipped, "older rules" (trace only) | thrown and traced; the target has no nonce and is proven by its config alone. No sentence |
| `tryInPlaceUpdate` (`in-place.ts`) | "redrawing instead" | the same: the redraw replaces what a landed write touched. No claim |
| `retagSlideChart` (repair, harness only) | counted `refused` | counted `refused` (a count, no sentence, and the repair is idempotent) |

- **Insert passes the settle a `blind` set.** It used to pass none, so an empty or refused look after the draw ended as `no-config` over
  a chart whose tag sync had timed out and landed. Insert now applies Update's `afterSettle` rule; a chart that is `unknown-shape` is said
  with the unnamed-insert words, and the batch note counts it as unconfirmed (`test/insert-blind-settle-is-not-no-config.test.ts`; it
  is reached by stalling the draw's tag sync while the settle's by-id write is refused and its re-read is empty).
- **One statement about an unverified delete.** When the listing behind an Update's delete was short, `leftoversOf` gave a count (the
  estimate, or the kept ids less the deleted ones) and "could not be counted" together. A number that assumes the delete worked is not
  known when the delete is not, and the old chart itself may still be there: the target now carries `oldUnconfirmed` and no such
  count, and the pane says "did not confirm the old chart was removed". One chart with a count and `leftBehindUnknown` (a Ctrl+D copy
  with loose shapes) says it once, "at least N ... may be more". Pairs checked over every combination of `leftBehind`, `leftKept`,
  `leftBehindUnknown`, `oldUnconfirmed`, `oldNotRemoved`, `partsUnlisted`, `partsUnlistedUnknown`, `looseShapes`: the others never
  contradict or repeat; `oldNotRemoved` (a whole listing) and `oldUnconfirmed` (a short one) are never set together. Not changed: the
  failed-redraw path, which the next bullet covers (`test/left-behind-sentences-do-not-contradict.test.ts`).
- **A failed redraw after a short or unanswered listing no longer says "removed".** `wreck()` read "none of the old shapes are listed" off
  the listing behind the delete, and a listing that cannot be the whole slide (the anchor was not in the listing from before the
  delete, or it never answered) says nothing of the kind. The wreckage now carries `oldUnconfirmed` and the note has three states:
  removed (whole listing, none left: "removed and not redrawn. Undo restores it"), not removed (`oldNoneRemoved` or `oldNotRemoved`, wording
  unchanged), and not confirmed ("did not confirm the old chart was removed, so it may still be on the slide ... if it was removed, Undo
  restores it"). Undo is offered as a promise only in the first state, as "the part that was removed" in the partial one, and as a
  condition in the third. Not confirmed carries no `leftBehind`: a count that assumes the delete worked. Readers: the Update note and the
  Stop note (`chartGoneSentence`), the picture rung of the Update ladder (carries `oldUnconfirmed` out, and does not say "redrawn from
  scratch" over it), Same Scale's "now empty" count (`failedChartsSentences`: its own third sentence, not counted as empty), Explode (same
  sentence). The sweep takes `strayIds` only (what the failed redraw drew), so nothing is deleted on the strength of the flag; the slide
  swap rung replaces the slide whole, so its own note is true. A delete whose OWN sync timed out never reaches the sentence: `deleted` is
  set after that sync, so no wreckage is attached and the timeout's own message is what is shown
  (`test/failed-redraw-unverified-delete-is-not-removed.test.ts`, `test/update-picture-fallback-after-an-unverified-delete.test.ts`).
- **A short slide list proves nothing about a slide.** `slideIdsListed` queues `slides.getCount()` in its own sync (asked only after a null
  answer) and answers undefined when the list is shorter than the count or the count is unanswered (`test/slide-list-short-is-not-gone.test.ts`).
- **`topLevelElements` and `parseSlideSizeEmu` are linear.** They rescanned to the end of the text from every failed `<`; they now remember
  what a scan from a position finds (`test/ooxml-scan-is-linear.test.ts`, which compares their output with the regexes they replaced).
- **What an update left is one type, carried whole.** `UpdateLeft` (`render-types.ts`) declares the nine fields once (`partsUnlisted`,
  `partsUnlistedUnknown`, `looseShapes`, `looseUngrouped`, `leftBehind`, `leftKept`, `leftBehindUnknown`, `oldUnconfirmed`, `oldNotRemoved`);
  `EditTarget` extends it, `UPDATE_LEFT_KEYS` lists them and the compiler holds the list to the interface, and every layer that
  reports them takes the whole target (`updateLeftOf`) instead of naming fields: the answers a stripped target drops
  (`hasUpdateAnswer`, `withoutUpdateAnswer`; `looseShapes` and `looseUngrouped` stay, the next update reads them), the deck-wide
  totals (`shapesLeftIn`, summed over every field), the Stop note and the thrown error (`chartGoneSentences`), the picture rung of the
  Update ladder (`stayed`), and Explode. Explode's note named five of the eight fields (not `oldUnconfirmed`, not `leftBehindUnknown`,
  not `leftBehind`) and so printed "Exploded to native shapes" in green over a picture whose delete nobody had verified
  (`test/explode-unverified-delete-is-not-a-clean-success.test.ts`). Two fields are NOT said after an Explode, and the reason is the
  point: `leftBehind` and `leftBehindUnknown` count the old chart's OTHER shapes, and what Explode replaces is a picture, one shape.
  `test/update-left-is-carried-whole.test.ts` runs every field through every layer and fails when one is added and not carried.
  Left as it was: Insert's note (`insertOutcome`) and the batch clause say the first of the fields Insert can set, by priority, one
  cause per note; a chart with `partsUnlisted` and `looseShapes` says the first.
- **"Untagged" is said only of shapes proven to be this draw's, all of them seen.** `newShapesCarryConfig` (`unnamed-insert.ts`) diffed the
  slide's listing before the draw against the one after and took both to be whole. A listing that was short BEFORE the draw makes
  every shape it hid look gained: an old user shape has no config, so the verdict was "untagged" ("can't be reopened") over a chart
  that carried its config, and an old CHART among the hidden shapes would have answered "carries the config" for a chart the host
  never tagged. Every listing `slideShapeIds` takes now queues the slide's shape count in its own sync (no sync is added; `listing-whole.ts`
  records whether the two matched) and the verdict is a clear "tagged" or "untagged" only when the BEFORE listing was proven whole;
  "untagged" also needs the AFTER listing not proven short (a count that never answered does not block it). Otherwise it is
  "unknown" ("could not confirm"). Requiring this draw's own tag or nonce on the shape was not used: when the tag
  sync is what the host refused, the shapes carry none, and every true "untagged" would become "unknown". A true refusal under whole
  listings still says "untagged" (`test/unnamed-insert-short-before-listing-is-unknown.test.ts`). A host whose listing is
  permanently short now says "unknown" for an unnamed Insert, never the other two.
- **THE RULE for a delete: "it is gone" only from a listing that ANSWERED and is PROVEN WHOLE.** Anything else is "not confirmed" and is said
  (`oldUnconfirmed`). Closed as a class in four commits (C, A, B, D of the round-47 trace). **C:** the success path of `redrawChart` read
  a verifying listing that never answered (`verify` undefined, or its items never came back) as "none of ours listed" and added nothing
  to `unverified`; it now does. The failure path's `stays` uses the same test (`still === undefined`). A delete is always queued on
  this path and the listing is the baseline API of every host the add-in runs on (manifests admit hosts from 1.8), so an old host has
  no listing to distrust: this fires only for a host that refused the read (`test/update-unanswered-verifying-listing-is-unconfirmed.test.ts`).
  **A:** the anchor-seen test only judged a verifying listing short when the order read before it had NOT seen the anchor, so a host
  that went blind in between (an empty or short answer over a slide that held the user's shapes) cleared an ignored delete. The
  slide's shape count is now queued in the SAME sync as the verifying listing (no sync added; `getCount` is the same API level as the
  listing and the sweep already queues it beside its deletes) and a listing is "proven whole" only when it answered, the count
  answered, and they agree (`listingIsProvenWhole`). A slide that held only the chart reads 0 and 0 and is believed. The sweep of
  wreckage (`idsStillOnSlide`) read "nothing answered" as `0` stayed, so it counted every shape swept; it now reports them as
  unconfirmed (`deleteShapesById`'s optional `report`), and the pane says they MAY remain (never "could not be removed", which
  is the host refusing and is a different fact). THE FAKE WAS WRONG: `getCount` counted a group's members that its listing hid
  (`groupHidesChildren`), so the two described different slides and any comparison broke; both now count top-level shapes as a
  host does. That also makes the slide-swap gate (which compares the two) believe a chart-only slide, so
  `update-picture-fallback-after-ignored-delete` measures "the old chart stays" as "its slide is still in the deck" (a swap
  replaces the slide, taking an anchor the host never deleted with it). `group-tag.ts` (`members.length < it.created.length`) is NOT
  this class: it only ever says shapes ARE loose, from what it queued, and says nothing from absence, so no "gone" is concluded
  there; a null-object member would fail the grouping sync rather than group fewer.
  **B:** `renderPictureShape`'s catch deleted the rectangle of a refused picture (created, but its id read refused), ignored whether the
  delete took, and returned `[]`: a rectangle outside the new group sat on the slide and no answer counted it. The slide's listing and
  count now ride that cleanup's own sync (only a refused picture pays; a picture that works costs nothing) and are kept against the
  draw's sink (`pictureLeftover`). The caller counts what the listing holds beyond the slide as the delete left it (`pictureLeft`) when
  that listing and its baseline are proven whole, and says the rectangle MAY be there (`pictureLeftUnknown`) when any of that is missing.
  Update and Insert both carry the two fields; an Insert whose chart could not be named (`explainUnnamedInsert`) has no answer to carry
  them on, and its own note is unchanged.
  **D:** `unnamed-insert.ts` let an after-listing whose count never answered through to "untagged" (my own compromise in 0765044d: only a
  listing PROVEN short blocked it). That is the same mistake: "none of the new shapes carries the config" is concluded only from a
  listing that answered and is proven whole, so an unanswered count is "unknown" too, and so is a set no listing recorded (a
  hand-built one is "not asked", which production never produces: `slideShapeIds` always notes it). The four existing tests that
  mock `slideShapeIds` now hand back sets that carry a count (`insert-unanswered-tag-read-is-unknown`, `key-only-and-capped-text-reads`,
  `unnamed-insert-empty-listing-is-unknown`, `unnamed-insert-short-listing`): their stand-ins changed, not their assertions.
  **THE OTHER HALF OF THE RULE: a named id is proof it is there.** A listing that cannot show something is GONE can still show it is
  THERE. An old id the listing answered and NAMES stayed, whether or not the listing is proven whole, so it is counted
  (`oldNotRemoved`) on the success path, the failure path (`wreck`), the sweep (`idsStillOnSlide`) and the picture's rectangle
  (`pictureLeftover`). Four states, said apart: named + whole (N stayed), named + unproven (AT LEAST N stayed; `oldNotRemoved` and
  `oldUnconfirmed` together, and of the rest nothing is known, so no note says or implies the rest was removed and Undo is offered only as
  "if any of it was removed", never for "the part that was removed"), none + whole (gone) and none + unproven (not confirmed). A
  listing that names EVERY id the delete was queued for is whole for that purpose, so it never carries the minimum. In the sweep the rest
  of a minimum is reported through `report.unconfirmed` ("may remain"); the Insert sweep reads the same report. Without a count to check
  it against a listing is not whole (the sweep used to trust it): the old reading of a host with no `getCount` is gone, as
  `getCount` is baseline API. **Can a lagging listing still name a shape already removed?** It cannot be ruled out, and has never been
  seen: the listing is queued BEHIND the delete in the same sync, so it describes the slide as the batch stood after the delete, and the
  round-084 lag was a count taken in a LATER sync than an `addGroup`. If it happened, it would read as an ignored delete (the host's own
  listing still names the shape), and one read cannot tell the two apart; we would say what we say now ("could not be removed — delete
  it by hand"), and the user would find nothing to delete. We do not guess the other way: a shape the host names is reported.
  **MEASURED once on PowerPoint for the web (2026-12-22, `docs/evidence/same-sync-listing-after-delete-2026-12-22.json`):** in 8 of 8 deletes
  (4 loose shapes, 4 groups) the listing and the count queued behind the delete agreed with each other, no longer held the shape, and
  matched a fresh read afterwards; the same two reads queued before the delete still held it. A count queued behind an `addGroup` in the
  same sync was stale 4 of 4 times, so a count is never to be trusted there. In 6 delete-and-add rounds no shape id was handed out twice. One
  small deck in one session: it says nothing about a busy or a large one. **Ids after a reopen are NOT stable: a deleted shape's id was handed out again (see "A call straight after a view or selection move" below).**

## Evidence taken before a timeout is stale (round 48)

**Seen on PowerPoint for the web, 2026-12-22, twice in two tries (a stalled redraw of a picture chart).** The pane said the chart was
"removed ... Undo (Ctrl+Z) restores it". Every read after that listed the picture with its ORIGINAL shape id, and after Refresh the saved
file still had it. So the note was false: the delete had been queued and the host stopped answering, and the delete never took effect.
This was seen through the pane's note and the later listings, not through a probe; we do not know why the host stalled.

- **What the old code looked at.** After a draw that did not answer, `redrawChart` decided "removed or still there" from the listing it
  had taken BEFORE the draw (`verify`, `anchorSeenBefore`). That listing cannot know whether the delete in the stalled batch landed, so
  it called a delete it had queued "removed". Nothing re-read the slide for that decision. Which of "the re-read did not answer" and "the
  re-read was not used" the code shows: **was not used.** The re-read (`identifyDrawDebris`) did run, to find strays, and the "up to N
  shapes ... could not be identified" sentence is only produced when it did NOT answer; but its listing never reached the decision about
  the old chart. In the fake host's `hostCrashesInDraw: "stale"` mode (the batch hangs, acknowledged deletes are rolled back) the parent
  said "removed ... Undo restores it" over a chart that was there; in `"silent"` mode (the host never answers again) it said the same
  plus "Up to 10 shapes ... could not be identified".
- **The rule now.** After a timeout the old chart is decided from a fresh, whole listing taken after it (`DrawDebris.fresh`, counted
  against the slide's own count in the same sync): an id that listing names is there (the note says so, and gives no Undo promise), an
  id a WHOLE listing does not name is gone, and anything else is "not confirmed". With no fresh answer the note says it could not tell
  ("some or all of each old chart may still be on the slide"). The fresh listing is trusted only after a timeout: a host that agrees
  with its own empty count (`slideReadsEmpty`) must not turn a failed read into "gone" (`failed-draw-empty-baseline-reported`).
- **Help.** Update, Explode, Same Scale, an Insert whose draw failed and the Stop note, when the host timed out, end with "PowerPoint
  stopped answering. If it shows an error or stays unresponsive, refresh the page, then check the slide." (`HOST_STALLED_HELP`), and never
  promise Undo for a chart that may be there. **So does any other action whose failure was a timeout** (`addStalledHelpOnce`, called by `guard`): an Update, Explode, Same Scale or Edit that timed out
  BEFORE it deleted anything has no wreckage sentence to carry the help and used to print only "did not respond while ..." (`test/timeout-before-a-delete-says-what-helps.test.ts`);
  a note that already ends with the help is not given it twice.
- **Fake host.** `faults.hostCrashesInDraw`: `"stale"`, `"silent"` or `"kept"` (the delete really did not take). Tests:
  `test/failed-redraw-after-a-stall-rereads-the-slide.test.ts`.
- **A scratch slide the add-in could not remove is said (round 48).** **Observed once in two stalled Explodes on PowerPoint for the web, 2026-12-22:** after the first the deck had an extra slide with layout "Blank" and no shapes; after the second it did not. A later check of the published build stalled the same way 4 of 4 times without leaving a blank slide. To redraw off-screen on a one-slide deck, `withSlideDeselected`
  adds a blank slide, parks the view on it and deletes it afterwards. An unconfirmed delete was a `console.warn`; it is now recorded
  (`scratch-leftover.ts`) and the action guard (and the auto-update push) says "A blank slide the add-in used while drawing could not be
  removed. It is the last slide; delete it by hand." in the action's note, on success and on failure. "It is the last slide" is said only
  when the deck's own listing, read on this failure path alone, shows that id last; otherwise the position is left out. It does NOT delete
  a leftover on the next action: on this host a slide id from an earlier call does not reliably resolve, and proving "empty and the
  scratch one" costs syncs a fault-free path must not pay. It is left and said.
- **A fault-free Same Scale said "PowerPoint did not confirm the old chart was removed" in the FAKE and not on the real host (the real one said "Same scale applied to 2 charts (max 113)").** The product was right: the redraw queues the slide listing and count behind its delete on a windowed slide handle, and the fake answered the listing as the slide stood when the items were read (new shape included) and the count as of the delete, so `listingIsProvenWhole` saw 1 item against a count of 0. The measured host answers both at the delete and they agree (`docs/evidence/same-sync-listing-after-delete-2026-12-22.json`). The fake now does too (`test/same-scale-no-fault-says-no-doubt.test.ts`; it only shows on slides the session added, which the host hands back windowed).
- **A size Excel reports as NaN.** `sizeOf` took any number. The window scan ends after `size` rows, never true of NaN, and the loop
  never synced, so the pane froze. A reported size must be a non-negative safe integer or the selection is refused with a note. The old
  loop cannot be made to fail an assertion (it never yields), so its proof is that the parent run hangs and is killed.
- **Where the time goes for share links over 1 MB (investigated, not changed).** Measured in the test harness: setting
  `location.hash` to a 1.5 MB title link takes 3.5-5.7 s and to an 8 MB (60,000 bands) link 17-19 s, all of it in jsdom's JavaScript URL
  parser (Node's native `URL` parses the same 8 MB fragment in 23 ms). The add-in's own work after the fragment is set is small: boot
  with the link 0.55 s (huge title) and 0.85-0.89 s (many bands), the event loop free again within 79-98 ms, `exportCfg` 7-136 ms, and
  `buildChart` 104 ms (huge title, 9 nodes), 3 ms (huge footnote or series name), 23 ms (many bands, 13 nodes) and 68 ms (many value
  lines, 521 nodes), because the text and band caps apply before the cost. So the wait is the harness, and no user-felt freeze was found.
  What this does not cover: a real browser's own fragment parsing, which we did not measure.
- **Grammar.** One shape left is said in the singular in every variant ("1 of its shapes is still on the slide", "at least 1 shape ...
  is"); the "shape(s)" placeholder is gone.

## A redraw sends ten shapes a sync, on every slide (round 53, 2026-12-23)

**Measured on PowerPoint for the web, 2026-12-23: one machine, one tenant, a quiet machine, the default stacked chart (40 shapes, with a CAGR
arrow).** The step traces are in `docs/evidence/redraw-batches-rollback-cold-listing-2026-12-23.txt`.

- **The default chart can never be updated in place, so every changed number is a delete and a redraw.** The changed line and arrowhead were not on
  the list of kinds `planSceneUpdate` writes to, so the two scenes were "not node-compatible" and the old chart was deleted and the new one drawn. (The
  first reading of this said the host had "no writable geometry" for them; nothing measured that. A diagonal line is a rotated rectangle and an arrowhead a
  rotated triangle, and `left`, `top`, `width`, `height` and `rotation` are writable from PowerPointApi 1.10.)
- **Since 2026-12-23 a line and an arrowhead are written in place, and that has only been run on the offline host.** Not yet seen on PowerPoint for the
  web: (1) that a `rotation` write onto an existing shape takes and reads back (the fake models it; `rotation-did-not-take` is the probe that asks the
  host); (2) that the `left`/`top` of a rotated member INSIDE a group mean the same as those of an unrotated one (the box before the turn, in slide
  coordinates), which is what a fresh draw's own rotation write assumes too and is the open `rotation-keeps-the-unrotated-box` question; (3) that a rotated
  rectangle's `width`/`height` write lands as the unrotated side (so the size check skips turned shapes and compares only gridlines and bars);
  (4) that a line connector's `lineFormat.color`/`weight` write onto an existing shape takes. A write the host refuses is a redraw, not a broken chart.
- **A redraw of 40 shapes in ONE sync never answered.** Sent right after the delete (`OFFSCREEN_BATCH` = 40, used because the view had been moved
  off the slide): no answer in 45 s, 5 of 5 Updates, and every Explode ever tried. The same 40 shapes in batches of ten landed every time (3.0, 5.5,
  7.8, 10.1 s a batch). The same was seen on `2e0b3377` (`old1` in `docs/evidence/live-2026-12-23.md`), so it is old, not a regression of the day.
- **One number now.** `OFFSCREEN_BATCH` and `SHAPES_PER_SYNC_OFFSCREEN` are gone; `SHAPES_PER_SYNC` (10) is the batch for Update, Explode, Same
  scale, the demo deck and the agenda. The case for 40 was fewer round-trips, which measured at nothing (a sync about 5 ms, a batch of ten about 5 s). What
  was NOT measured: 40 on an EMPTY new slide (the demo deck ran that way for months without a stall that was blamed on it), so "a bigger batch never
  works off-screen" is not claimed. The claim is only that no slide the product redraws onto takes 40, and that ten does.
- **After a timeout the old chart is back, though the sync that deleted it had answered.** The host rolled the uncommitted edit back: the deleting sync's
  answer was not a commit. The fake host models it (`faults.rollsBackOnStall`, with `faults.neverSettlesBatchOver` for the oversized batch).
  `faults.hostCrashesInDraw: "stale"` (round 48) models the same loss for one draw; the new fault is per context and persistent.
  **What the code now does about it** (`src/render/old-chart-back.ts`): when a redraw's draw timed out after an answered delete and a fallback
  (the picture) then drew, the slide is asked in a fresh context whether a shape with the OLD anchor's id AND draw nonce is there. If so it is
  deleted, with the parts that hold the old owner tag, and a sync of its own confirms it is gone; only that answer drops the "old chart may
  still be there" sentences. A chart that cannot be proven (no nonce) or a host that does not answer says the old chart may be under the new
  one. Not done: the same check after a slide swap (the swap replaces the slide) and for Same scale. Run under a rollback host, three existing
  tests that model a stall as "slow" (the stalled batch lands late) fail, because the rollback makes the stalled batch land nothing: they are
  about the stall, not the rollback, so the fault stays off by default.
- **With ten a sync the redraw lands, but a listing of the slide in the DELETING context is empty for 5.6 s (four tries)**, so grouping is given up
  ("no member handle this host will accept"); 2 s later, in another context, the same slide lists all 40 of ours (`b10` in `docs/evidence/live-2026-12-23.md`: "after its tags,
  the loose chart's slide lists ... oursListed 40"). The cold listing is a property of the context that deleted, not of the slide.
- **So the chart is now grouped late, in a context of its own** (`src/render/group-late.ts`, called from `groupAndTagAll` only for a chart whose re-read
  never came back whole). One new context lists the slide after the tags have landed; if it names every shape of the draw, the shapes are grouped by
  FRESH handles, and the config, parts, origin and draw nonce move onto the group so it is the anchor exactly as an ordinary grouped chart's. A shape is
  taken as ours by id AND draw nonce (the anchor's `POWERCHART_DRAW`, each part's `POWERCHART_OWNER` = `<anchorId>:<nonce>`), never by name or by being
  on the slide. Anything short of that leaves the chart loose and the note as it was. The wait before it is unchanged; the late stage adds about six
  syncs, on the failure path only. NOT done: reading in a fresh context FIRST after a delete (nobody has measured that it lists at once, and the
  four tries are what is known to work). NOT verified on the real host: that grouping in the new context is accepted (`addGroup` of handles from a
  slide listed in that context). The fake host models the cold listing (`faults.listsEmptyInTheContextThatChangedTheSlide`).

## A draw starts small and grows (round 54, 2026-12-23)

**Measured on PowerPoint for the web, 2026-12-23, one machine and tenant (traces f4, g1, el, tb, k1, z1 in `docs/evidence/live-2026-12-23.md` and the round-53 scratch).**

- **Ten shapes a sync is not safe on a crowded slide, whatever the rule after it.** On a slide of about 60 to 120 shapes (members of groups counted) ten shapes took 15 to 30 s, and the FIRST batch of ten never answered within 45 s
  several times (a table of 23 shapes on a slide of about 100, twice; chart B1, twice; a redraw): the draw failed at "drawing shapes 1-10" and the halving after a
  slow batch never ran. The same table went through in 94 s at 10, 5, 2, 2, 2, 2. A shape costs about 0.3 s on an empty slide and 2 to 4.5 s on a crowded one, and
  the cost grows with what is on the slide: 3.0, 5.5, 8.0, 10.4 s for four batches of ten, about 0.18 s plus 0.0245 s per shape already there.
- **So the first sync is three shapes, and the size follows the time per shape the last sync measured** (`src/render/batch-pace.ts`): as many as fit in 10 s with a
  margin of 1.3 for the cost rising as they land, at most three times the batch before, never under 2, never over ten (six for an in-place write). A slow host shrinks
  the next sync at once (a 15 s batch of three is 5 s a shape: two), a quick one grows it (3, 9, 10). A draw onto a slide this run measured in the last five minutes
  starts from that measurement: believed at once when slow, and a fast one only up to six, because the person may have filled the slide since. The slide's own shape
  count is not used: a listing shows a group as one shape.
- **What it costs on a quick slide**, from the traces' four batches of ten for 40 shapes (3.0, 5.5, 8.0, 10.4 s on an empty slide): the same 27 s in total and 5 syncs
  instead of 4 (3, 9, 10, 10, 8 on the model of those four numbers), one more sync of about 5 ms. A chart of 24 shapes or of 10 takes one more sync as well. On a crowded
  slide the total time is the shapes times their cost either way (the table's 94 s), and what changes is that no sync is the one that never answers: three shapes at
  4.5 s is 14 s, a third of the limit.
- **What is not known.** Whether three is small enough where a shape costs more than 15 s (nothing measured that; the host then answers nothing anyway and the draw
  ends at the limit with the same note, now at "drawing shapes 1-3"). The model above is fitted to four batches on an empty slide; the crowded-slide rates are single
  readings (2.1 to 4.5 s a shape, spread 2x on the same slide).
- **An in-place write follows the same rule with a ceiling of six** (k1: six writes took 6 to 8 s on the slide of 40, 12 to 15 s on a crowded one and 19 to 22 s at
  124 to 262 s, so 3 to 6 are written at a time there). Its half-write handling reads the shapes back and does not depend on the chunk, and the tags still ride the
  last chunk.

## An in-place write beats a redraw even when most shapes change (round 53, 2026-12-23)

**Measured on PowerPoint for the web, 2026-12-23: one edit of the default stacked chart (40 shapes), drawn once and edited four times in a row (`lim.txt`; evidence in `docs/evidence/live-2026-12-23.md`).** In place, with the share limit lifted: 34 of 40 shapes changed, written in 7 syncs of at most six, 37.5 to 40 s each, 4 of 4 ended "Done." The redraw of the same edit measured 87 to 133 s and failed or swapped the slide 2 of 4 times. The reason the limit gave, that a redraw is the better-tested way to a clean chart, is overturned. The share limit (a constant of 0.8, and its function) is removed: any node-compatible change is written in place. What keeps the host up is `IN_PLACE_WRITES_PER_SYNC` (6), which stays. Not measured: a chart with more than 40 shapes, and 40 of 40 changed.

## The run's closing sync can be refused after all its work landed (round 53, 2026-12-23)

Seen on PowerPoint for the web in an Explode (ex10, ex2), a picture Update (two of two) and a Same scale (ss2): every shape and tag was on the slide, and
the run then rejected with `InvalidParam passed to GetItem(id)`, code 5010, the failing statements being `shapes.getItem(...)` with `.fill` or the alt
text of a shape created earlier in the run. The ordinary grouped-chart Update never does it. What the failing runs share: the old chart was a picture, or
"resolving the charts' shapes" had thrown `GeneralException` at `Shape.group` and the slide was re-read instead. **Proven live 2026-12-23 (710702df, trace p3 in `docs/evidence/live-2026-12-23.md`):** after the fix an Explode, a picture Update and a Same scale all ended whole and the trace
carried "the run's closing sync was refused after its callback had its result - keeping the result" (also in four of the picture-Update's runs). The working
explanation: commands left queued on proxies whose object path a failed sync rewrote are sent by the closing sync that Office.js makes to carry the callback's result out. Which
statement exactly was NOT found by reading the code (every read of `fill` resolves by `getItemOrNullObject`), so the fix is where the rejection
arrives: `ppRun` keeps the callback's result when that one refusal comes after the result, and traces "keeping the result". It does not make the
sync succeed, so what the refused sync was carrying (a write left queued) is not known to have landed; the callers of `ppRun` end their callbacks on a sync of
their own, so none is known to rely on it. Same scale, four charts on two slides, came back whole (matched 40) on the same build, so its lost first batch (ss2) is intermittent.

## Draw first, delete after; and a draw can be listed late (round 53, 2026-12-23)

Why delete-then-draw existed: no documented reason beyond comments that a per-chart delete bounds the damage of a stalled redraw and keeps the z-order plan simple; every reason that still holds is carried over (z-order remember/replacedChart/finish, the group made from created ids while the old chart is still there, the draw nonce telling new from old during the overlap). It lost charts on the real host (trace ss2, t1: a 27 s first batch, a 45 s batch, the draw abandoned after the delete; a cold listing said "10 shapes could not be removed" over a slide holding none). The redraw now draws first and deletes last; the in-place path is unchanged. Batches over 12 s halve the next one.

**A fresh-context listing AND count can both agree on the OLD state right after an answered draw (trace d1, picture Update).** The slide then shows the draw a second or more later. So "short count, whole listing" is not proof of missing: the check reads again, with growing pauses (about 10 s in all), and believes "missing" only when every read says it. A repair redraw that follows a wrongly believed "missing" leaves two copies when the first one appears, so the update watches for the first attempt's ids at the very end and removes them, or says there is a second copy. The one case no read can see is a copy that lands after the watch's last read. When not one of the drawn shapes is listed ("missing 40, landed 0") the whole draw is late, not lost (trace z1: it showed after the six reads and the chart was drawn a second time), so the reads go on every 4 s, about 40 s in all, a Stop ends the wait at once, and a partial landing keeps the six reads.

## A failed redraw is judged from a fresh read of the slide (round 53, 2026-12-23)

**Live (trace s1, `docs/evidence/live-2026-12-23.md`): a redraw's new shapes never landed (the host did not answer for 45 s), the repair stalled, the old chart was still whole (`oldChart: untouched`), and the pane still replaced the slide** (speaker notes, transition and animation gone), with the chart at the middle of the slide. The slide-swap gate asked only whether the slide held a lone chart, and the old chart still was one. **Now the swap gate (`swapGate` in `update-chart.ts`) asks which chart is on the slide** (`chartsOnSlide` in `chart-on-slide.ts`: the deck scan in a context of its own, a chart known by shape id AND draw nonce, never by name) **before it considers a swap:**

- a chart that is not the old one, holds the config the update wrote, and whose group holds every shape the draw made is the redraw landing whole: the update is done (the old chart, if the delete did not take, is said to stay);
- the old chart still there (id and nonce) and no wreckage of it: **nothing is replaced and nothing is drawn as a picture**; the target stays, the sweep says what a failed draw may have left, and the note is "Nothing was changed: the chart on the slide is as it was. Try again.";
- the swap is offered only when the whole deck was read and holds neither, and the slide then reads empty or as the lone chart that is the target; a chart that is a picture is never rebuilt as shapes; a swap builds the file at the chart's own left and top (`frameOriginAt`, `DeckItem.at`) and not centred.

A deck scan that came back incomplete is "unknown", never "the old chart is gone". Not verified on the real host: the swap itself after this change (the offline host's `insertSlidesFromBase64` takes the file but the position is checked on the file, not on a slide PowerPoint placed). Explode takes the same read after a throw (`readAfterAThrow` in `explode.ts`), and falls back to the pane's own chart (`loadChartFromTarget`) when nothing is selected.

**The slide added for "put it on a slide of its own" (trace i1) is not in the next listing.** `addSlideForChart` reported `landed: 1`, the deck's listing did not hold the new slide yet, and the draw went to the slide the user was looking at, timed out, and left the added slide empty in the deck. The listing is now asked again every half second for up to six seconds (`ADDED_SLIDE_WAIT_MS`, `listUntilHeld`) before the draw falls back; a chart that still goes elsewhere is said to have (`takeChartWentToTheSelectedSlide`); and a draw that fails on the added slide takes it out only when the deck lists it under the id `addSlideForChart` returned AND a fresh count reads exactly 0 (`takeBackAddedSlide`), and says what became of it. How long the host's listing lags the add is not known beyond this one trace.

## An in-place write that stopped halfway is read back before anything is said of the chart (round 53, 2026-12-23)

**Live (trace h1, `docs/evidence/live-2026-12-23.md`): 34 of a chart's 40 shapes were written in place, one sync never answered, the fallback redraw stalled too, and the note said the chart was "unchanged".** It stood at two scales. An update that has written something is no longer `untouched`: `tryInPlaceUpdate` records the write before its first sync (`seen.writing`), and from then on every path that would have said "untouched" or "nothing was changed" asks `settleHalfWrite` (`half-write.ts`) first. Consumers: Update, the picture Update, Same scale, Explode and Insert-as-update (all go through `updateChartsInSlides`).

- **The read.** In a fresh context, every node's box, rotation, fill, line colour, text and font size, colour and weight are read and compared with BOTH scenes (`judgeNode`, `half-write-attrs.ts`). A node is new, old, both (the two scenes agree on it), mixed, or unread; an attribute that reads a value that is neither scene's makes the node unread. The font name is not evidence (the host rounds it).
- **The verdict.** All new: the update is finished (counted as done). All old: untouched, proven by the read. Mixed: carry on to the new scene in syncs of three nodes, and if that cannot be done, write the old scene back; the last read decides, and a second read shortly after must agree. The wait is bounded (three batch timeouts in all; two silences in a row end it) and a Stop ends it at once, after one read, with no write. When the fallback redraw fails as well, the same read decides what the note may say.
- **When it cannot be proven.** The note says so (`may no longer match its data`, the chart named in Same scale, Press Update again or Undo) and the chart is never listed as unchanged. The state is carried on the error (`markMayNotMatch`, `mayNotMatchOf`), as `untouchedOf` carries "untouched".
- **Healing.** Names and order match, the sizes disagree with the stored scene, and **no single factor per axis fits the rects the host reported** (`liveScaleOfScene` answers null with at least two rects read): that is not a person's resize, and the next Update or Same scale rewrites every node in place (`sizesOfAHalfWrite`, `fullWritePlan`). The group's own box and the unchanged members do NOT veto it. A first version asked them and failed on the real chart (trace h1, 45.2 s, B1 with a CAGR arrow): the engine cannot measure the group of a chart with an arrow (`drawn: null`); the unchanged members were a title and four labels, which carry no size in the comparison, and a baseline 0.5 pt tall, so the height axis had no reference; and the fallback demanded every disagreeing node sit at the NEW scene's size, while the first column sat at a third scale (1.529 pt a unit; the other columns at the stored 1.276, the next scene 1.233). The refusal now says why in the trace (`not healing the chart in place: ...`). A uniform resize fits one factor and is redrawn at the kept size; a renamed or reordered member and a host that reported no member sizes are declined as before. **What the code does for a hand-edited bar:** a single bar made taller by hand fits no one factor either, so it is rewritten in place with the rest of the chart (it used to be redrawn; the redraw deleted that bar and drew every shape again, so nothing the person made is lost that the redraw kept). Test, built from the real config and the 40 boxes the host reported: `test/fixtures/b1-live-host-boxes.json`.
- **Not detected by size.** A half-written recolour or retitle leaves every size as it was. It is found by the read at the failure, and healed only if the next update rewrites those nodes.
- **Stop.** The chunk loop of the in-place write has no stop check (unchanged), so a Stop pressed during a stalled sync still waits for that sync's timeout.

**Leftovers of a stalled draw (trace h1).** A batch whose sync was given up on can land afterwards. `render-shapes.ts` now says so where the deadline is raised (`noteRefusedBatch`), and the sweep counts such a batch's boxes (the kind of shape its adder makes must fit the listed type) as proof, with the old rules unchanged: a shape in the listing from before the draw is never proven, a box matches one new shape at most once, and a shape that is not an exact match is kept. The cause is read from the code; the trace could not show it, and now can.

**A delete the host lists late is not a delete it ignored (trace h2, 303.8 to 304.6 s, chart G1).** A draw stalled at shapes 36-40 of 40, the sweep proved all 40 and deleted them, and 0.3 s later "the host ignored the delete of wreckage, asked 40, stayed 40" made the note say 40 shapes could not be removed. A read minutes later showed only the old chart: the listing lagged. Now `readUntilGone` (`draw-first.ts`) re-reads in fresh contexts on the draw's own schedule (0, 0.5, 1, 2, 3, 4 s), ends at the first whole listing without the shapes, and if some are still listed at the end asks for the delete once more and reads again. A Stop ends the wait at once and the shapes are then "unconfirmed" (the note says they may remain), never "could not be removed". It is used by the sweep of a failed draw's shapes (`sweepShapesById`: the redraw, Same scale, Explode, picture Update), by the delete of the old chart (`removeOldChart`) and by the delete of a slide added for a chart (`deleteSlideById`). A delete the host really ignores is still said, after the patient reads. The fake host lags a delete with `faults.deleteListsLate`. How long the real listing lags is not known beyond this trace (under 5 minutes).

**Undo after an Update that redrew the chart (PowerPoint for the web, 2026-12-25, one run).** The first Undo brought the old chart back under its old id and left the new one on the slide beside it; two more presses changed nothing on that slide. So an undo is several steps, the add-in's calls are not one, and the pane's next Update said it could not find the chart by its settings and to check the slide, which was right.

**Not verified on the real host:** the read-back and the healing, the leftovers sweep after a timed-out batch, the patient delete reads, and how long a late write takes to land.

## A call straight after a view or selection move gets no answer (round 48)

**Round 53 (2026-12-23): the stall this section was built for is explained by the batch size, so read what is still known.** The Update and Explode
stalls (45 s, every try) were 40 shapes sent in one sync onto a slide that had just had its chart deleted; the same shapes in tens landed every time
(section above), and those landing runs had the 1000 ms pause in place. What stays known, from the probe below: a plain READ issued straight after
a view move got no answer in 6 of 7 tries with no pause, and in none of 23 with a pause of 750 ms or more. What is NOT known: whether the pause matters to the product
once the batch is ten (no run of ten without the pause exists), and why 35 shapes drew in the probe at all (a slide that did not carry the chart). It costs
about a second, so it stays; do not credit it with the stall it was built for.

**OPEN, and read this first: the pause below did not cure the stall it was written for, and the stall has only been seen in a browser
driven by Playwright.** Nobody has yet reported or reproduced it by hand in an ordinary browser. Later the same day, with the pause in the
build, Explode of a picture chart stalled again (1 of 1). A probe then deleted a SELECTED shape and drew 35 more, one fresh session per row:

| Before the draw | Draw answered | A later plain read then hung |
|---|---|---|
| pause of 1, 1.5 or 3 s after the delete, another slide in view | 7 of 9 | 7 of those 7 |
| selection dropped first (another slide in view, or the slide itself) | 6 of 9 | 5 of those 6 |
| nothing, waited 110 s | 1 of 1 | 1 of 1 |

Raw answers: `docs/evidence/delete-selected-then-draw-2026-12-22.json`. In 13 of the 19 sessions one read answered and the identical read issued straight after it did not. A cause that is only "the selection
moved" does not explain that, so treat every row here, and the pause table below, as a description of this automated session and not
as a property of PowerPoint. In 171 earlier live runs up to September `explode a degraded picture` never stalled. What would settle it: the
same Explode by hand in an ordinary browser.

**Measured on PowerPoint for the web, 2026-12-22: one machine, one tenant, one day, Chrome 159, one two-slide deck.** Answers and the harness:
`docs/evidence/view-move-then-call-hangs-2026-12-22.json` and `.js`.

- **The move answers; the call issued straight after it does not.** `presentation.setSelectedSlides([id])` plus its sync answered in 0.3-0.6 s
  every time. The next host call, whoever made it, then got no answer in 25-60 s (6 of 7 tries; sometimes PowerPoint's own crash dialog).
  Selecting the slide that is ALREADY selected does it too (the view does not change). `slide.setSelectedShapes([id])` plus a sync, then an
  immediate read, hung (1 of 1). So the cause is the move, not the wait for a different slide to be shown, and the older reading
  ("`setSelectedShapes` wedges the selection subsystem for good", office-js#7111, "selection wedges the host") was too narrow: nothing stays
  wedged (that is what these tries showed; see the open question at the top).
- **In these tries the pause between the move and the next call decided it.**

  | Pause | Result |
  |---|---|
  | none | 6 of 7 next calls never answered (25-60 s); the .json keeps the two timed to 25 s |
  | 4 s | 3 of 3 answered |
  | 1 s | 6 of 6 answered (one of them threw "items not available" after the window was minimised and restored) |
  | 750 ms | 14 of 14 answered |
  | 500 ms | no hang, 2 of 14 reads threw ("result object has not been loaded yet") |
  | 250 ms | 1 of 14 threw |
  | 100 ms | the 6th move's next call hung |

  The edge is therefore a little under a second here, with errors rather than hangs between about 100 and 500 ms. We wait 1000 ms
  (`VIEW_SETTLE_MS`): 750 ms and 1 s never hung (20 of 20 together) and 1 s has a margin; it is a measurement on this machine, not a property of the host.
- **Drawing is not the problem.** 35 shapes took 0.15 s with another slide in view and about 0.65 s a shape on the visible slide.
- **What it did to the product.** `withSlideDeselected` moves the view away and the draw followed immediately. In the automated browser an
  Explode on the published build stalled 45 s in every one of 5 tries (3 more on this branch's build), sometimes crashed PowerPoint and left the scratch slide behind (which is what the "stalled draw" and
  "scratch slide" notes of this round describe).
- **The fix (`src/render/view-settle.ts`).** After a sync that carried a view or selection move, the NEXT host call waits until 1000 ms have
  passed since that sync answered. Only the remainder is waited; nothing waits if no call follows. Decisions:
  - The wait sits in `ppRun`'s patched `context.sync` and in `boundedSync`, `bareSync` and `boundedRun`, so every call, including a
    later sync in the SAME context as the move and the pane's own selection-changed read, waits. The move's own sync does not.
  - A move whose own sync timed out or threw still counts as a move (the host may have moved the view): the next call waits the grace
    plus the settle, not less.
  - The wait is measured on a monotonic clock (`performance.now`), not the wall clock: a clock set back by 5 s (a time sync, a laptop waking) used
    to make the next call wait 5 s, and the remainder is also capped at the settle (the grace plus the settle for a move still in flight)
    whatever the clock says (`test/view-settle-clock-step.test.ts`).
  - The wait is not charged to the next call's deadline (`creditedTimer`: the budget is the call's own plus the time it waited). **A Stop
    pressed during the wait (or standing when it begins) ends it with the ordinary "Stopped." and the call is NOT sent**: sending it at once
    put it into the window the wait protects, and it may be a draw the Stop was meant to prevent. Aborting is the default. The calls that
    UNWIND a Stop or a failed action (`deleteSlideById`, `deleteShapesById`, putting the view back, taking the scratch slide out, the
    failed-draw sweep) are marked `unwinding` and finish the wait and then go; the selection banner's own read is marked `unrelatedToStop`, so
    a Stop neither fails it nor leaves the banner stale. An unmarked cleanup fails loudly (Stopped in the cleanup), never by being sent into
    the window (`test/view-settle-stop-aborts-the-wait.test.ts`). It holds no lock, so the pane's busy counter and the selection watcher are not blocked: concurrent callers wait
    together.
  - `ppRun`'s closing auto-sync (the one Office.js adds when the callback returns) does not wait. It is the same call the move ran in, and
    the move's run answered in 0.3-0.6 s with it included. This rests on that observation, not on a probe of its own.
  - Exempt by design (`withoutViewSettle`): the self-test's held-selection scenarios and `selectionLadder`, which ask the OLD question
    ("is a call straight after a move answered?") and would otherwise be unable to ask it. They still stall on the real host as before. The
    archived held-selection claim is qualified, not retired: the control arm also draws after a slide move and did not stall in 516
    draws, so "selection STANDING" is no longer the only reading.
  - Same Scale redraws in place (`updateChartsInSlides`) and does not move the view itself; it is covered because the wait is central, so
    a Same Scale pressed straight after an Update's restore, an Insert's let-go or a click on another slide waits too.
  - No sync is added and no note changes on a fault-free host; the cost is wall time only, at most 1 s per move that a call follows
    (about 2 s for an Update or Explode that parks the view and puts it back).
  - Fake host: `faults.hangWithinMsOfSelectionChange` (a sync issued within N ms of a selection change never settles), with
    `selectedSlidesLoadable` (the fake's `getSelectedSlides` has no `load` unless asked; no suite had ever parked the view before) and
    `moveRaisesSelectionEvent`. Tests: `test/view-settle.test.ts` (the mechanism) and `test/view-move-then-call-actions.test.ts` (Update,
    Explode, Same Scale on one- and two-slide decks, Insert over a selected shape, batch insert, template then Insert, Edit selected chart).
- **Not verified:** the fix itself on the real host. The fake models the hang by a wall-clock window, not the real mechanism, and 1000 ms is
  the edge measured on one machine and one day.
- **Shape ids after a reopen (recorded here, measured the same day).** PowerPoint DOES hand out a deleted shape's id again after the deck
  is reopened: new shapes got ids 2, 3 and 4 where 2 and 3 had been the deleted title and subtitle (`live8`, last listing of the run; not
  kept in `docs/evidence`, which holds hangs, waits and counts). Within one session 6 of 6 adds got new ids
  (`same-sync-listing-after-delete-2026-12-22.json`). So an id is unique within a session and may be reused across a reopen; the owner tag
  and the nonce (see "The parts tag is forgeable") are what tell a reused id from the shape that held it.

## A list one shift away is another chart's, and silence is not "no" (round 48 trace)

Found by tracing the randomized harness's unexplained lines (seeds 650162, 650455, 630297, 650273 and a legacy-copy scenario the
harness could not reach).

- **A copy of an old-build chart (no owner tags) updated after its original deleted the original's shapes and said nothing.** The parts
  list is a bare list of ids with no anchor id in it, so a Ctrl+D copy carries the original's. Measured on the fake: a clustered chart 23
  shapes, a heatmap 66, then `note: ""`. Evidence the update already holds without a sync: the listed parts' name, left, top, width and
  height (`queuePartReads`) and the old config on the anchor (`buildStoredScene`). A part sits at `anchor + (node.xy - node0.xy)`, and
  a list that belongs to another chart sits off that spot by ONE vector on every part (`list-fit.ts`). It says "not this chart's" only
  when at least three rect or text sizes match the rebuilt scene (and none disagrees), at least three parts have a position, none fits and
  they all share the shift within 1.5 pt. Moved, resized, nudged parts and a copy on another slide do not trigger it; 175 cases (25 kinds x 7
  states) changed nothing but the copy case. The rebuild runs under `buildStoredScene`'s budget and only for a chart none of whose parts has an
  owner tag, so a big or unparsable chart is left as it was. Not proven: a real host (the fake rounds positions exactly); a legacy chart whose
  anchor alone was dragged reads as a copy (a note and no deletion), and a copy pasted at the same place on another slide fits.
  Test: `test/legacy-copy-update-list-is-not-the-anchors.test.ts`.

- **Silence in a selection read is "did not answer", never "not a chart" (seeds 650162, 650455, 655293).** `configPresent` answers true,
  false or undefined, and `loadChartFromSelection` / `listChartsInSelection` filtered on `=== true`. It was not only the multi-select
  fall-through: a single selected chart whose key load went unanswered (`faults.unansweredTagLoads`) said "not an SSF chart" in 8 of 8
  variants (one or Ctrl+A, grouped or not, one or two unanswered loads). Now `loadChartFromSelection` throws the did-not-answer sentence when
  it found no chart and a key went unanswered, and `listChartsInSelection` refuses the whole selection (the union of ALL the charts is what
  Same Scale scales to). Callers: Edit, Explode and Same Scale show it through the guard; the banner's `catch` leaves the banner as it was. The
  fall-through (a later selected chart that did answer is loaded when the first one did not) is unchanged, a pending owner decision. Not
  changed: a host that will not name the slide still reads as "no chart" (`typeof slideId !== "string"`), by design. Test:
  `test/selection-unanswered-key-is-not-no-chart.test.ts`.
- **A chart whose anchor lost its settings is not "no longer on the slide" (seed 630297, round 48).** The anchor shape answered, so the chart was there, but its config key read absent, so `anchor-proof.ts` judged it `no-settings` and dropped it from the update; the pane then said "That chart is no longer on the slide — insert it again", an invitation to duplicate a chart that is still visible. `ownAnchors` now reports those separately (`noSettings`), `UpdatedTargets.settingsGone` carries them and `UpdateAnswer.settingsGone` hands it to the pane, which says "The add-in can't find that chart by its settings any more. It may still be on the slide — check the slide before inserting it again." Update and Explode both use it. "No longer on the slide" is kept where the shape or slide is proven gone (`slide-listed.ts`), and the unconfirmed sentence where the host did not answer. Proven at the fake host only (`faults.refuseTagWrites` at insert); the Explode path is tested at the renderer-answer level. Test: `test/update-of-a-chart-that-lost-its-settings-says-check-the-slide.test.ts`.
- **A failed Update owes a sentence before the host's raw id refusal (seed 650273, round 48).** The trace found a harness cause more likely than a product one (the chart was intact, the original untouched), but the pane showed only "Failed: InvalidParam passed to GetItem(id)". `explainRefusedLookup` (`failed-draw.ts`) puts "PowerPoint would not look up one of the chart's shapes, so the update did not finish. Try again." before the host's text when the error begins with that refusal; it is wording only, nothing about the update changed. Proven with `faults.refuseShapeIdLoads` at the fake host; what the real host does there is unproven. Test: `test/update-failed-id-refusal-says-it-in-words.test.ts`.

## Input that is long on purpose (round 50, security)

Findings that came from text a deck, a link, a file or the clipboard can carry, each reproduced before it was touched.

- **A colour is at most 200 characters, and the swatch pattern is linear.** `displayHex` matched `rgb(` with `\s*[, ]\s*`, where a run of blanks can be split between the two `\s*` and the space at every position: "rgb(1" and 40,000 spaces froze the pane 6.4 s (half the length, a quarter of that). The gaps are now "blanks, a comma, blanks" or "blanks" (`RGB_FUNCTION`), and a colour over `MAX_COLOUR_CHARS` (200, the length a style colour was already held to) is no colour: `displayHex` runs nothing on it, `paintText` (core and the deck writer) reads it as empty, so the engine drops it and the deck writer draws the fallback, and `withSafeStyle` (the config gate every way in shares) removes a series `color` and nulls a `colors` entry over it, where the stored tag used to carry 40 KB per series. Widened by one thing: a tab between the numbers of `rgb(1<TAB>2<TAB>3)` now reads (CSS allows it). Tests: `test/colour-display-linear-and-capped.test.ts` (spies on what any pattern is asked to read; the pattern's growth for a run 8 times as long is about 8 times, not 64).
- **Every other pattern was swept, and none reachable has the same ambiguity.** A walk of all 303 regular expression literals in `src` and `skill/scripts` (each against 24 repeated units x 10 prefixes x 6 suffixes, 12,000 characters) found one other quadratic: `/(\d+)$/` on a shape id in `render/shape-evidence.ts`, whose input is the host's own id ("27"), never user text. Judged safe on reading: the anchored forms with one `\s*` either side of a fixed token (the cell-text `#####` test, the elements delta and tag patterns, `HUNDRED_ROW`), the series-name row patterns (`/^band\s*low$/i` and siblings: one `\s*` between literals), `PAINT_OK` in svg.ts (a class OR the word `deg`, no overlap), the hsl hue reads, and the date pattern in format.ts (every optional group starts with its own `\s*` and needs a letter or digit after it, so a blank run is skipped in one pass). The datasheet's dynamic patterns are held by the data-cell cap (next entry).
- **A pasted data cell is read only as far as a number can be long, in the pane as in the Excel companion.** The companion already made a data cell past `MAX_DATA_CELL_CHARS` (1,024) a gap; the pane's sheet reader did not, and 600 pasted cells of 32,767 characters took 10 to 24 seconds (digits 10.5 s, "1,1,1..." 11.2 s, plain text 5.2 s, Arabic-Indic digits 24.5 s in jsdom; the readers alone, 2 to 9 s a shape). Two causes. The readers: `readNumberText`, `numericValue`, `rawCellValue`, `bareNumber` (the European vote), `isOneValue` (the CSV test) and `sheetToData`'s own row reader now answer "no number" for a cell past the cap before any pattern runs, so a long cell is a gap in the chart. The constant moved to `core/chart.ts` (`cell-text.ts` re-exports it): `cell-text.ts` imports `cell-number.ts` (which holds `readNumberText`, `numericValue`, `rawCellValue` and `bareNumber`; `isOneValue` and `parseDelimited` are in `clipboard-grid.ts`, `sheetToData` in `sheet-model.ts`, all split out of `datasheet.ts`), so the constant sits in the engine, which every one of them may import. And the clipboard reader: `parseDelimited` built a cell a character at a time with `+=`, which makes a chain of one string node per character; 600 cells of 32,767 characters were 2.5 s of garbage collection and 1.5 s of flattening in the first reader to look at them. It now takes slices (`runStart`), and the paste's own time in the pane fell from 4.6 s to 0.27 s for the same block. **What is NOT done on purpose:** the grid keeps the pasted text whole (nothing is cut, so the paste note has nothing to add), a label keeps its own cap (`capText`, 2,000, at the engine), and a formula is read to its own limit of 1,000 characters (`MAX_FORMULA_LENGTH`), which is below the data cap, so no working formula changes. A long text in a data cell is a gap in the chart and is not announced, as it is not in the Excel companion. Not touched: `typedNumber` (the number boxes and value lists), whose input is a typed box. Test: `test/datasheet-data-cell-cap.test.ts`.
- **The headless deck writer needed 4.4 MB of heap a chart, nearly all of it in base64.** 300 charts of 40 categories x 12 series (534 shapes each) ran `skill/scripts/render-pptx.mjs` out of memory at 1 GB with a raw V8 dump. Where it went, measured with a heap limit and a bisect (80 charts, 16 MB of deck): the chart loop keeps only what pptxgenjs holds, 0.8 MB a chart; `pres.write({ outputType: "base64" })` and `injectGroupsAndTags` (which loads and generates base64) each needed over 200 MB at 80 charts on their own, because JSZip builds a base64 result a character at a time into a string and reads one the same way. The same two steps as bytes (`uint8array`, and the new `injectGroupsAndTagsToBytes`, exported from the lib) need under 60 MB. The writer now goes bytes all the way to the file and lets the pptxgenjs presentation go before the deck is read back. Heap needed to finish 80 charts: 340 to 370 MB before, 85 to 90 MB after; 300 charts: over 1 GB before (it died at 1 GB), 250 to 300 MB after; peak process memory 987 MB at 80 charts before, 944 MB at 300 after. The file is the same: every part of the 123-slide showcase equals the committed `examples/showcase.pptx` except `docProps/core.xml` (its own date, which also differs between two runs of the old writer). The add-in's own path (`insertSlidesFromBase64`) needs base64 and still uses `injectGroupsAndTags`.
- **A deck past 300,000 shapes, with each slide counted as 16 more, is refused with a message, before anything is written.** `deckRefusal` (`pptx-paint.mjs`) adds up the shapes of the charts drawn as native shapes (a `render: "image"` chart is one) and `SLIDE_SHAPES` (16) for every slide, and at the chart that would take the deck past `MAX_DECK_SHAPES` the writer prints how many charts the file asked for, where it stopped, and "Split the file", and exits 1 with no file. The deck's line never refuses a chart for being big on its own (one chart has a line of its own, next paragraph). The line is 545 clustered charts of 40 x 12 (561 when only the shapes were counted); the showcase (123 charts) is 5,577 shapes, and 100 or 300 charts of 40 x 12 (53,400 and 160,200 shapes) go through, as do 8,000 charts of three bars. **Memory follows the shapes AND the slides, and this entry said "memory follows the shapes" until 2026-12-22.** A shape count alone let through 20,000 charts of three bars (220,000 shapes) and 60,000 charts with nothing to draw (no shapes), and both ended in a raw V8 heap dump under a 1 GB heap. What a slide costs was measured on the writer as the smallest `--max-old-space-size` that finishes, in steps of 32 MB: one empty slide 32 MB, 12,000 of them 416 MB, so about 32 KB each; 4,000 charts of three bars (11 shapes each) 256 MB and 8,000 of them 480 MB; 1,000 charts of 40 categories 224 MB. A shape is about 2 KB, so a slide is about 16 shapes, and the line is the same 600 MB of heap however a deck reaches it. At the line (11,111 charts of three bars, 299,997 weighed) the writer finished in 107 s under a 1 GB heap; 8,000 took 62 s. A shape is about 2 KB of heap and 6 KB of process memory at the peak, and a chart can be 534 shapes or 328,000 as BUILT (4,096 categories x 40 series, an area chart: the scene takes 0.9 s), but that second chart was never WRITTEN: this entry called it a chart that could be drawn until 2026-12-23, and the writer had not finished it at 160 s. Test: `test/render-pptx-deck-memory-and-bound.test.ts` (it runs 30 charts under an 80 MB heap, which the base64 writer needs about 130 MB for). **ONE chart has a line of its own, 66,000 shapes (`MAX_CHART_SHAPES`), and it is about TIME.** The deck's first chart used to be exempt ("one big chart is the author's to size"), and one of 4,096 x 256 (1,048,578 shapes) ran until it was stopped. Measured by running the writer on one stacked chart of 4,096 categories (a shape a cell), on one machine at 8, 12 and 16 series: 32,777 shapes 29 s, 49,165 45 s, 65,553 90 s; 17 series (69,649) 160 s; 24 (98,329) and 32 (131,105) not finished at 300 s (those two ran while a test run shared the machine). An area chart of 4,096 x 8 (65,529) 89 s; 4,096 x 40 (327,641) not finished at 160 s. Below about 20,000 shapes it is 0.4 ms a shape (8,201 shapes 3.7 s, 16,393 6.7 s) and the cost per shape climbs from there. The line is just above the largest chart measured to finish in about a minute and a half. A chart past it is refused ON ITS OWN, as chart N (of M) with "this one chart is too big to draw as shapes", before it is built where `PREBUILD_ESTIMATE` (the estimate divided by the kind's slack, which never runs over what is drawn) says so, and at the line where the build is stopped on the way (`withNodeBudget`); the other charts of the file are drawn, the refused one is an error slide, and the run exits 1. `render: "image"` is not held to it: 4,096 x 40 took 6 s, 4,096 x 128 (524,000 shapes) 17 s, 4,096 x 192 (786,000) 20 s, and 4,096 x 256 (1,048,578) fails in the rasteriser (resvg's own nodes limit), which is why the message says "up to about a million". Test: `test/render-pptx-one-chart-too-big.test.ts`.
- **`render: "image"` costs 1.1 to 2.4 s a chart, and nearly all of it is the rasteriser loading the system fonts.** 20 picture charts took 41.7 s. For one chart: `new Resvg(svg)` 1.1 to 1.6 s, `render()` 50 to 75 ms, `asPng()` 15 to 30 ms; with `font: { loadSystemFonts: false }` the constructor is 2 ms, but the text is not drawn (the PNG is 106 KB against 123 KB), so that is not an option. resvg-js builds its font database per instance and has no way to share one, so 300 picture charts are 6 to 12 minutes whatever is done here, and memory is not the problem (a picture slide holds 160 KB of base64). Left as it is; `skill/SKILL.md` now says what it costs. Not tried: loading only the fonts the scene names, which depends on the machine's font files and could change what is drawn.
- **Recorded, not changed: a grid label that starts with `=`, `+`, `-` or `@`, copied out of the grid into Excel, is read there as a formula.** A label comes from the sheet, a pasted block, a share link, an imported config or a deck's tag, so a link can carry `=HYPERLINK("http://example.com","click")` as a category name; copied from the pane's grid and pasted into Excel, is taken by Excel for a formula, as any pasted text that starts with those characters is (the known spreadsheet-injection behaviour; the round-50 probe saw the clipboard text, `"=HYPERLINK(""http://x"",""y"")"`, and did not run it against Excel). The grid's copy writes a label as typed, wrapped in quotes only when it holds a quote, a break or a tab, and the quotes do not stop it. **Why it is left:** the labels that start with those four characters are ordinary ones: `-5%`, `+3 pts`, `- Other`, `@ risk`, a signed delta in a waterfall's category strip. Prefixing every one with an apostrophe on copy (the way the Excel companion prefixes `'` on text it reads that starts with `=`) would put an apostrophe in front of text headed for Word, a slide or another chart, where nothing strips it; and a pane that guesses which of those is an attack is guessing about the user's own data. What limits it: the user has to copy labels out of the grid and paste them into Excel; whether Excel then asks before the formula acts depends on the formula and on Excel's settings, and was not tested here. If it is ever done, the place is `wireBreakCopy`'s `asCell` branch (`taskpane/line-breaks.ts`), for a whole-cell copy of a label (row 0 and column 0), not data cells, which are numbers.

## What passed in Excel for the web (2026-12-23)

The Excel companion, driven once in Excel for the web (2026-12-23), read percent, euro and "kr." currency cells, date headers, a hidden row, a hidden
column and a real AutoFilter as documented; two small faults were found and fixed, the transpose checkbox standing apart from its text
(`.field input` asked a checkbox for 8rem) and text cells ("n/a", "tbd") becoming gaps without a word (the note now counts them).
Nothing else was driven there; the Round 50 security items were not.

## Open

- **A redrawn chart keeps its z-order: UNVERIFIED on a real host.** `z-order.ts` reads
  `slide.shapes.items` (read as the stack, bottom first) before the redraw deletes anything, and
  after grouping and tagging brings every shape that was above the chart back to the front with
  `Shape.setZOrder("BringToFront")` (PowerPointApi 1.8, as is `zOrderPosition`), up to three syncs per redrawn slide (the read before, the read after and the moves; two when nothing moves),
  at most 300 shapes, placed where the shapes the update deleted sat (never by the anchor's raw parts
  tag, which a deck can forge to name its bottom shape), and none at all on a slide listing more than 5000 (`MOST_SHAPES`: the order is
  dropped after the first read, and the work is linear in the slide's shapes, not quadratic). Only the fake host has been asked: no probe has checked that the collection
  lists in z-order, that queued `setZOrder` calls on listed handles land, or what a group does to
  its members' positions. Any failure leaves the chart on top, which is what redraw did before.

- **Why an insert onto an occupied slide loses draws.** (Narrowed 2026-08-25 —
  the selection half of this is now answered, see the claim above.) Pooled over the archive:
  `a selected shape survives an insert` stalls 10 of 455 draws (2.2%),
  `insert onto a slide that already has content` 8 of 920, while
  `edit a chart on the visible slide` and `explode a degraded picture` stall on
  none of 366 and 171. A stall costs the scenario its verdict — it SKIPS and
  checks nothing — so this is the largest source of unchecked rounds in the
  battery, and it reads as "14 of 14" every time.
  What REMAINS open is insert-versus-update and how full the target slide is.
  I wrote here that "the experiment that would settle it does not exist yet" and
  that was wrong twice over: a dedicated arm was built and deliberately removed
  (every slot allocated, widening the band broke the no-overlap invariant), and
  the comparison it was for has been running all along as
  `edit the chart the user selected`. Read the scenario's own note before
  proposing it again. `npm run rounds` carries the rates.

- **✓ The first chart always lands on the deck's busiest slide**, by construction.
  `first-chart-is-on-the-busiest-slide`
  This is the CONFOUND behind four corrections. A STALE reading here would be
  good news: it would mean the harness stopped confounding position with load.
- **✓ No chart has ever reached an update carrying a parts list.**
  `parts-list-never-consumed`
  **Corrected 2026-08-26: this is not a fix that is late, it is impossible by the
  route everyone assumed.** A grouped chart's children are not addressable by id
  off the slide, so a parts tag written for one would name ids that resolve to
  nothing — and essentially every chart groups now. What would move this line is
  charts starting to FAIL to group, which would be a warning rather than a
  victory.
  **This does NOT mean the redraw is unavoidable.** A parts tag of ids cannot
  work, but `shape.group.shapes` enumerates fine on a real slide — see the next
  line. The two were conflated here for most of 2026-08-26.
- **✓ Tag faults are zero** across the last 20 rounds. `tag-faults-are-zero`
  Thread 1 therefore cannot be tested — both arms of any experiment score zero.
  It needs a trigger that reproduces tag loss on demand.
- **✓ The `no-queue` trace is dead** (last round 065). `no-queue-trace-is-dead`
  Thread 3 as written is closed; its live successor is a sparse single-chart
  `tagging failed`.
- **Whether a STORED id survives, as opposed to a freshly observed one.**
  Corrected 2026-08-25: an earlier version of this line said the tested charts
  were "observed seconds later" and called the aged case untested. That
  conflated two different ages. The chart's age was measured from the archive
  and is **9-10 minutes** — drawn by ms 251-275k of the round, asked at ms
  794-845k (rounds 248 and 251). It is the OBSERVATION that is seconds old,
  because the re-ask scans the deck immediately before asking.
  So what remains open is narrower than it looked, and it already has a claim:
  an id written down and reused later WITHOUT re-enumeration is the parts-list
  case, tracked by `parts-list-never-consumed`. **Closed 2026-08-26 for the case
  that matters**: a grouped chart's children are not addressable by id at all, so
  a stored id would name nothing. It is not blocked by 5010 waiting for a fix —
  there is no route. A persistent-deck harness was considered for this and is not
  needed.
- **Load's independent effect on update cost.** The experiment is named: the lone
  arm on a LOADED slide against the lone arm on a clear one, holding run-length
  at one. Occupancy is now recorded, so both arms are readable.

## Habits that earned their place

- **Every difference gets its sample size and its spread before it gets a
  sentence.** Two claims died on their error bars on 2026-08-25; one IQR column
  would have caught both.
- **When a question survives two attempts at analysis, instrument it.** The
  position-vs-load question took four corrections and ~200 rounds of argument,
  and one `getCount()` in the right place.
- **Read the code that writes a field before grouping by it.** A proxy renamed
  for being a bad proxy was then used as one, twice in a day.
- **Mutate every new test.** Five tests passed against the code they were written
  to catch, in one day, and no gate caught any of them.
- **Before believing a host finding, prove the input was good.** The probe read
  `unreadable` five times and it looked like office-js#2903 confirmed. It was a
  stale id every time. What settled it was making the instrument report the
  things that would explain the answer WITHOUT the host being at fault — did the
  slide resolve, does it hold shapes, is the id in its listing — each of which
  was added only after an answer had already been misread once.
- **The noise floor is RANGE 73%, IQR 14%** — build `eba1c4d`, nine
  first-of-session rounds (230-238), in-place update 18-of-24. The IQR is the
  honest headline: the range only ever grows with n, so it is a lower bound that
  looks like an estimate. **A difference smaller than 14% is not evidence of a
  change.**
- **A report that opens with "too few to call it" when an answer exists is
  wrong, not merely unhelpful.** The floor section prints a block per build and
  most builds have one qualifying round, so it opened with five refusals and
  buried the n=9 answer in the middle. It was read as "the floor is
  unmeasurable" and a four-hour plan to re-measure it was proposed against a
  figure the archive already held. It now leads with the best available floor.
- **Every headline probe answer in the archive is a COLD answer.** `record`
  keeps the first real answer and lets nothing real displace it — deliberately,
  so a sheet means today what it meant yesterday. Measured 2026-08-25, the cost
  of that rule is real: `shape-add-positional-slide-proxy` says `yes` 85% of the
  time on pass 1 and 67% later; `binding-names-shape-later` is `silent` 15% cold
  and ~0% warm; `shape-add-held-slide-proxy` says `yes` 3% cold and 11% warm.
  The directions differ — **collection reads are worse cold, positional slide
  reads are worse warm** — so this is the shape of the HARNESS, not of
  PowerPoint. `npm run rounds` now prints the shifts. A single archived answer
  should be read as "what this host said first", not "what this host does".
- **A renamed trace message is indistinguishable from a fixed fault.** Both read
  as a zero. `a slide's shape count would not settle — not counting it` sat in
  the quiet-instruments list for 140 rounds while the instrument fired every
  round under a rewritten tail. `npm run rounds` now classifies each quiet line
  as STOPPED, RENAMED or REMOVED by searching the source's string literals —
  comments excluded, because this codebase names retired lines in prose and a
  comment saying "this is dead" otherwise vouches for it being alive.
- **When a record keeps going stale, stop recording and start observing.** The
  named id was fixed twice for freshness and was still wrong; a deck scan taken
  seconds before the question is right by construction rather than by
  maintenance.
- **A correction sweeps its own section.** Five stale statements survived four
  hours directly above the correction that replaced them.
- **State findings over the population, not the window you measured.**
  "Rested rounds skip nothing" was true of the nine rounds it came from and false
  of the twelve that qualified.
