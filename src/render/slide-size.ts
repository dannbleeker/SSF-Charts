/**
 * The presentation's slide size: the per-deck cache and the ladder of ways to read it.
 */
import type { JSZipObject } from "jszip";
import { lazy } from "./lazy";
import { EMU_PER_POINT, parseSlideSizeEmu } from "./ooxml";
import { trace } from "../core/trace";
import { supports } from "./host-support";
import { boundedRun, isTimeout, withTimeout } from "./host-deadline";
import { DOCUMENT_FILE_TIMEOUT_MS, SLIDE_EXPORT_TIMEOUT_MS, SLIDE_SIZE_TIMEOUT_MS } from "./host-timing";
import { ppRun } from "./host-run";

/** Where a slide-size answer came from — recorded so a wrong placement can be
 *  traced to the rung that produced the number. */
export type SlideSizeSource = "pageSetup" | "exportedSlide" | "documentFile" | "assumed";

export interface SlideSize {
  /** Points. */
  width: number;
  /** Points. */
  height: number;
  source: SlideSizeSource;
}

/**
 * 16:9, the overwhelmingly common default, used when nothing can be read.
 *
 * Only ever the floor of the ladder below, and always labelled `assumed` so no
 * caller mistakes it for a measurement.
 */
const ASSUMED_SLIDE_SIZE: SlideSize = { width: 960, height: 540, source: "assumed" };

/**
 * The rungs whose answer is a MEASUREMENT of the live deck.
 *
 * `pageSetup` asks the host what the deck is. `exportedSlide` reads it out of a
 * slide the host just exported. Both describe the presentation as it is now.
 *
 * `documentFile` does not: it reads the SAVED file, which lags the session by
 * however long PowerPoint takes to persist a change — and after a programmatic
 * resize that lag is exactly when the question gets asked. `assumed` is not a
 * reading at all. Neither may end the ladder permanently.
 */
const AUTHORITATIVE_SIZE_SOURCES: ReadonlySet<SlideSizeSource> = new Set(["pageSetup", "exportedSlide"]);

/**
 * Cached because two of the three rungs below are expensive, and slide size is
 * a property of the deck rather than of any one operation.
 *
 * Not permanent: a user can change slide size mid-session from PowerPoint's own
 * Design tab, and a cached 16:9 would then place charts off the edge of a deck
 * that is now 4:3. `slideSize({ refresh: true })` walks the whole ladder again,
 * and every other call asks the cheap rung (`readPageSetupSize`) again before it
 * answers from the cache.
 *
 * THAT SECOND CLAUSE WAS A SENTENCE WITH NO CODE BEHIND IT, and it stood here
 * for weeks. The early return in `slideSize` skipped every rung whenever a
 * measurement was cached, so the "re-read" never happened: no product caller
 * passes `refresh` (`placeChart`'s call, the slide-swap deck and
 * `chartOnItsOwnSlideAsFile` all call it bare), so a deck resized from 16:9 to
 * 4:3 kept answering 960 until the pane reloaded. The next chart went beside the
 * first at full size and ended 177pt past a 720pt slide. The test that pinned
 * the behaviour asserted the stale 960 by design.
 */
let cachedSlideSize: SlideSize | undefined;

/**
 * Set while rung 2's export has gone unanswered past its budget: #7015's hang
 * is about the size of what is exported, not the moment, so the same first
 * slide hangs again, and every later Insert would pay the whole budget for
 * nothing. A refusal does not set it. The host refusing is the host talking,
 * and the next call may get an answer.
 *
 * CLEARED WHEN THE EXPORT ANSWERS AFTER ALL. It was set for the session, so an
 * export that was merely slow (the archive's stall of rung 2 in round 115 was a
 * host busy after a resize, not #7015) was filed as hung and its answer thrown
 * away: a 4:3 deck was told 960 wide by every Insert after it.
 */
let slideExportHung = false;

/** The handling of an export that answered after its budget, once it has. */
let lateSlideExport: Promise<void> = Promise.resolve();

/**
 * Bumped by `_resetSlideSizeCache`. A late export answers for the deck as it
 * was when it was asked, so one asked before a reset must not write its size,
 * or its "not hung after all", into the cache after it.
 */
let slideSizeGeneration = 0;

/** Test-only: wait for `lateSlideExport`. */
export function _lateSlideExportForTest(): Promise<void> {
  return lateSlideExport;
}

/** Drop the cached slide size — for tests, and for a deck whose setup changed. */
export function _resetSlideSizeCache(): void {
  cachedSlideSize = undefined;
  slideExportHung = false;
  slideSizeGeneration++;
}

/**
 * The most of a deck's `ppt/presentation.xml` the slide-size read will inflate looking for `<p:sldSz>`.
 *
 * A real part is a few KB (the largest in the repo, `examples/showcase.pptx`, is 7 KB; a deck
 * with hundreds of slides lists them in `<p:sldIdLst>` at about 60 bytes each) and the size
 * element sits in its first few hundred bytes. The part is read on every insert from a
 * PowerPointApi 1.8/1.9 host, so a hostile or corrupt deck whose part inflates to hundreds of
 * MB must not be inflated each time: the read stops at the element, or at this many bytes
 * without it, in which case it is refused and the last good size stands. 1 MiB is about 150
 * times the real thing.
 */
export const MAX_PRESENTATION_XML_BYTES = 1024 * 1024;

/**
 * The longest base64 export (in characters) the slide-size read will open at all: 64 MiB, about
 * 48 MB of file, far more than one slide with its pictures. Past it the export is not decoded.
 * A whole deck of more bytes than this is not read either.
 */
export const MAX_EXPORT_BASE64_CHARS = 64 * 1024 * 1024;

type ZipEntry = { internalStream?(type: "uint8array"): ZipStream };
type ZipStream = {
  on(event: string, cb: (...args: never[]) => void): ZipStream;
  pause(): ZipStream;
  resume(): ZipStream;
};

/**
 * The start of a zip entry's text, up to and including its `<p:sldSz ...>` element; the whole text
 * when it has none and is under `MAX_PRESENTATION_XML_BYTES`; null when it is over that without one.
 *
 * Streamed and stopped, never inflated whole: the size an entry declares is the sender's claim, so
 * the cap is on what actually comes out. Throws as `async("string")` would on a corrupt entry.
 */
async function readSlideSizeText(part: JSZipObject): Promise<string | null> {
  const entry = part as unknown as ZipEntry;
  if (!entry.internalStream) return part.async("string"); // no stream API in this jszip
  const stream = entry.internalStream("uint8array");
  const decoder = new TextDecoder("utf-8");
  return new Promise<string | null>((resolve, reject) => {
    let text = "";
    let total = 0;
    let settled = false;
    const settle = (fn: () => void) => {
      if (!settled) {
        settled = true;
        stream.pause();
        fn();
      }
    };
    stream
      .on("data", ((chunk: Uint8Array) => {
        if (settled) return;
        total += chunk.length;
        text += decoder.decode(chunk, { stream: true });
        const at = text.indexOf("<p:sldSz");
        if (at >= 0 && text.indexOf(">", at) >= 0) settle(() => resolve(text));
        else if (total > MAX_PRESENTATION_XML_BYTES) settle(() => resolve(null));
      }) as never)
      .on("error", ((err: unknown) => settle(() => reject(err))) as never)
      .on("end", (() => settle(() => resolve(text + decoder.decode()))) as never)
      .resume();
  });
}

/** Read `<p:sldSz>` out of a base64 .pptx, in points. */
export async function slideSizeFromPptxBase64(base64: string): Promise<SlideSize | null> {
  if (base64.length > MAX_EXPORT_BASE64_CHARS) {
    trace("host", "the exported slide is too large to read the slide size from", { chars: base64.length });
    return null;
  }
  try {
    const { default: JSZip } = await lazy(() => import("jszip"), "the file reader");
    const zip = await JSZip.loadAsync(base64, { base64: true });
    const part = zip.file("ppt/presentation.xml");
    if (!part) return null;
    const text = await readSlideSizeText(part);
    if (text === null) {
      trace("host", "the exported presentation.xml has no slide size within its cap — not read from it", {
        cap: MAX_PRESENTATION_XML_BYTES,
      });
      return null;
    }
    const emu = parseSlideSizeEmu(text);
    if (!emu) return null;
    return {
      width: emu.cx / EMU_PER_POINT,
      height: emu.cy / EMU_PER_POINT,
      source: "exportedSlide",
    };
  } catch {
    return null;
  }
}

/**
 * Rung 1 of `slideSize` on its own: ask `presentation.pageSetup`, bounded.
 *
 * `undefined` when the host cannot answer — below PowerPointApi 1.10, a throw,
 * the bound expiring, or numbers that are not a size — and never a guess, so the
 * ladder falls through and the cache re-check keeps what it already holds.
 *
 * Its own function because two callers ask this exact question: the ladder, on
 * its way down, and the cache, which re-asks before it vouches for a measurement
 * taken minutes ago. See `cachedSlideSize`.
 */
async function readPageSetupSize(): Promise<{ width: number; height: number } | undefined> {
  if (!supports("1.10")) return undefined;
  try {
    // Bounded: this is rung ONE of a ladder whose whole design is "fall
    // through to the next rung", and it runs on the Insert click path. An
    // unbounded first rung turns a graceful degradation into a hang — the
    // ladder never reaches rungs 2, 3 or 4, and the pane never draws.
    const got = await boundedRun(
      "reading the slide size",
      async (context) => {
        const setup = (context.presentation as unknown as { pageSetup: { slideWidth: number; slideHeight: number } })
          .pageSetup;
        (setup as unknown as { load(p: string): void }).load("slideWidth,slideHeight");
        await context.sync();
        return { width: setup.slideWidth, height: setup.slideHeight };
      },
      // NOT `SELECTION_TIMEOUT_MS`, which this borrowed until 2026-08-29 and
      // which bounds five genuine selection calls besides this one.
      SLIDE_SIZE_TIMEOUT_MS,
      // Quiet: a rung whose answer the ladder can do without (see the export's
      // rung). Its late answer is still recorded for the harness.
      true,
    );
    if (Number.isFinite(got.width) && Number.isFinite(got.height) && got.width > 0 && got.height > 0) return got;
  } catch {
    /* 1.10 advertised but the property is not there — the caller tries the next rung */
  }
  return undefined;
}

/**
 * Rung 2 on its own: export the first slide and read the size it declares.
 *
 * On its own budget (`SLIDE_EXPORT_TIMEOUT_MS` says why), and not again while an
 * export it gave up on has not answered. `null` when the host cannot, will not,
 * or has not answered in time; a late answer is kept for a later call.
 *
 * Its own function because two callers ask it: the ladder, and the cache of a
 * host below PowerPointApi 1.10, which has no cheap rung to re-ask.
 */
async function readExportedSize(rungStarted: number): Promise<SlideSize | null> {
  if (!supports("1.8") || slideExportHung) return null;
  const exporting = ppRun(async (context) => {
    const slide = context.presentation.slides.getItemAt(0);
    const out = (slide as unknown as { exportAsBase64(): { value: string } }).exportAsBase64();
    await context.sync();
    return out.value;
  });
  try {
    // Quiet: the ladder goes on without it, and a late answer is used below.
    const what = "exporting the first slide to read the slide size";
    const base64 = await withTimeout(exporting, SLIDE_EXPORT_TIMEOUT_MS, what, undefined, true);
    return base64 ? await slideSizeFromPptxBase64(base64) : null;
  } catch (err) {
    // An empty deck, or a host that will not export: try the next rung. One
    // that has not answered is not asked again until it does (see
    // `slideExportHung`).
    if (isTimeout(err)) {
      slideExportHung = true;
      trace("host", "the slide export has not answered — not asked again until it does", {
        ms: Date.now() - rungStarted,
      });
      const askedIn = slideSizeGeneration;
      lateSlideExport = exporting.then(
        async (late) => {
          const got = late ? await slideSizeFromPptxBase64(late) : null;
          if (askedIn !== slideSizeGeneration) return; // the cache was dropped since
          // Over a fallback only: a measurement taken since stands.
          if (got && !(cachedSlideSize && AUTHORITATIVE_SIZE_SOURCES.has(cachedSlideSize.source))) {
            cachedSlideSize = got;
            trace("host", "slide size read", { ...got, late: true, ms: Date.now() - rungStarted });
          }
          slideExportHung = false;
        },
        () => {
          if (askedIn === slideSizeGeneration) slideExportHung = false;
        },
      );
    }
    return null;
  }
}

/**
 * The presentation's slide dimensions, in points.
 *
 * This add-in spent its life assuming them. `placeChart` still says why that
 * was survivable — every standard slide is 540pt tall, 4:3 and 16:9 alike — but
 * it was only ever true of the HEIGHT, and width is the dimension that decides
 * whether a second chart can sit beside the first or has to go underneath it.
 * The assumption is also what makes the generated-deck fast path rescale on a
 * 4:3 deck, since the file it builds declares 16:9.
 *
 * Three rungs, cheapest and most exact first:
 *
 *  1. **`presentation.pageSetup`** (PowerPointApi 1.10) states both dimensions
 *     in points. One property load on a sync we are opening anyway.
 *  2. **`slide.exportAsBase64()`** (1.8) hands back the slide as its own .pptx,
 *     and that file's `ppt/presentation.xml` carries the SOURCE deck's
 *     `<p:sldSz>`. Bounded: an export over `MAX_EXPORT_BASE64_CHARS`, or a
 *     `presentation.xml` with no `<p:sldSz>` in its first `MAX_PRESENTATION_XML_BYTES`, is
 *     refused (the last good size stands, or rung 3 is asked where there is none). Exact, and jszip is already a dependency, but it is a whole
 *     file round-trip for two numbers.
 *  3. **`Office.context.document.getFileAsync`** (Common API, no PowerPointApi
 *     gate at all) returns the entire deck in 4MB slices. Same parse, and the
 *     only rung that works below 1.8 — but it copies the whole presentation,
 *     which on a large deck is seconds and tens of MB, so it is genuinely last, and a deck over
 *     `MAX_EXPORT_BASE64_CHARS` bytes is not read at all.
 *
 * Anything that fails falls through to the next rung, and a total failure
 * answers 16:9 marked `assumed` rather than throwing: a wrong-but-labelled
 * width degrades placement to what it did before, while a throw would take down
 * an insert over a layout hint.
 */
export async function slideSize(opts: { refresh?: boolean } = {}): Promise<SlideSize> {
  // ONLY AN AUTHORITATIVE READING IS ALLOWED TO END THE LADDER FOR GOOD.
  //
  // Round 115 is what this repairs. The driver had just changed the deck to
  // 16:9 and confirmed it twice against live `PageSetup`; the round then filed
  // itself as `720x540, source: "documentFile"` — the WRONG PROFILE, in the
  // field every later comparison is grouped by. What happened is that the first
  // `slideSize()` after the resize found the host still busy: rung 1 threw,
  // rung 2's export stalled, and rung 3 read the SAVED FILE, which PowerPoint
  // had not yet written the new size into. That fallback was then cached, so
  // one unlucky moment became the round's permanent answer.
  //
  // A fallback is a reading taken when the good ones were unavailable. Caching
  // it as though it were a measurement is this project's oldest mistake wearing
  // a new hat: a low-confidence answer promoted to a fact because nothing
  // recorded how it was obtained. It IS recorded here — that is what `source`
  // is for — so the cache can simply respect it.
  //
  // The cost of re-trying is small and the comment on `cachedSlideSize` already
  // says so: rung 1 is one property load riding on a sync that happens anyway.
  // Rung 3 is the expensive one, and it is precisely the one no longer allowed
  // to stick.
  //
  // AND A MEASUREMENT IS AN ANSWER FOR THE MOMENT IT WAS TAKEN, NOT FOR THE
  // SESSION. This used to be `return cachedSlideSize` and nothing else, which
  // is what made the sentence above only half true: the fallbacks could no
  // longer stick, and the authoritative readings could never be corrected. A
  // user changing Design > Slide Size with the pane open (16:9 to 4:3 is the
  // ordinary case) kept being told 960 wide — `placeChart` put the next chart
  // beside the first at full size and 177pt past the edge of the new slide —
  // because nothing in the product passes `refresh`.
  //
  // So the cheap rung is asked again, and ONLY the cheap rung. Falling through
  // to the export on every call would charge a whole-file round trip per
  // insert for a question that almost always has the same answer; if rung 1
  // cannot answer this time the last good measurement stands, which is what the
  // cache was for. Rung 2's reading is upgraded when rung 1 can speak, for the
  // reason the fallbacks are: a direct read outranks an exported file.
  if (!opts.refresh && cachedSlideSize && AUTHORITATIVE_SIZE_SOURCES.has(cachedSlideSize.source)) {
    const kept = cachedSlideSize;
    const live = await readPageSetupSize();
    if (!live) {
      // BELOW POWERPOINTAPI 1.10 THERE IS NO CHEAP RUNG TO RE-ASK, and an export-read size
      // would otherwise stand for the whole session: Design > Slide Size to 4:3 left every
      // later chart placed at 960-wide geometry, 177pt past the new edge. A host that read
      // its size by export reads it by export again, bounded like the first time (about
      // 280ms, on the insert path only), and keeps the last good size if the export fails.
      if (kept.source !== "exportedSlide") return kept;
      const again = await readExportedSize(Date.now());
      if (!again) return kept;
      cachedSlideSize = again;
      if (again.width !== kept.width || again.height !== kept.height)
        trace("host", "slide size changed since it was read", { was: kept, now: again });
      return again;
    }
    cachedSlideSize = { ...live, source: "pageSetup" };
    // Said only when it MOVED. Every insert asks, so a line per answer would
    // bury the one the archive can use: that a deck was resized mid-session.
    if (live.width !== kept.width || live.height !== kept.height)
      trace("host", "slide size changed since it was read", { was: kept, now: cachedSlideSize });
    return cachedSlideSize;
  }

  // HOW LONG EACH RUNG TOOK, because the archive can count these and cannot
  // time them.
  //
  // The sweep of 2026-08-29 over 270 rounds found something sharper than the
  // "hangs about twice as often as it answers" this was filed under:
  //
  //     rounds that hang on rung 1 and then record pageSetup        82
  //     rounds that hang on rung 1 and then record exportedSlide    75
  //     rounds that record a size without hanging on rung 1          0
  //
  // Every round that reads a slide size times out on rung 1 first — 157 of 157,
  // always the full 4000ms — and rung 1 still supplies the final answer in 82 of
  // them. So the four seconds is universal rather than occasional, and the rung
  // paying it is also the rung that wins half the time. Neither "lower the
  // bound" nor "drop the rung" follows from that.
  //
  // What decides it is the one number nobody has: how long a SUCCESSFUL rung-1
  // read takes. Under 4000ms and the timeout is being paid by a different call
  // than the one that answers, so the bound can come down for free. Over it, and
  // the bound is what makes those 82 answers possible and lowering it would
  // trade them for exports. One field, and the next round says which.
  const rungStarted = Date.now();
  const took = () => Date.now() - rungStarted;

  // Rung 1 — the direct read.
  const direct = await readPageSetupSize();
  if (direct) {
    cachedSlideSize = { ...direct, source: "pageSetup" };
    trace("host", "slide size read", { ...cachedSlideSize, ms: took() });
    return cachedSlideSize;
  }

  // Rung 2 — export one slide and read what it declares. On its own budget
  // (`SLIDE_EXPORT_TIMEOUT_MS` says why), and not again while an export it
  // gave up on has not answered.
  const exported = await readExportedSize(rungStarted);
  if (exported) {
    cachedSlideSize = exported;
    trace("host", "slide size read", { ...cachedSlideSize, ms: took() });
    return cachedSlideSize;
  }

  // KEEP THE FALLBACK, DO NOT PAY FOR IT TWICE. Rungs 1 and 2 have just had
  // another go and failed again, so the cheap upgrade path is exhausted for
  // now. Re-reading the entire deck in 4MB slices to re-learn what we already
  // have would turn a correctness fix into a performance fault — the point of
  // the change above is that a fallback stops being FINAL, not that it stops
  // being USED.
  if (cachedSlideSize) return cachedSlideSize;

  // Rung 3 — the whole document, through the Common API.
  const fromFile = await slideSizeFromDocumentFile();
  if (fromFile) {
    cachedSlideSize = { ...fromFile, source: "documentFile" };
    trace("host", "slide size read", { ...cachedSlideSize, ms: took() });
    return cachedSlideSize;
  }

  trace("host", "slide size unavailable — assuming 16:9", { ...ASSUMED_SLIDE_SIZE, ms: took() });
  cachedSlideSize = ASSUMED_SLIDE_SIZE;
  return cachedSlideSize;
}

/**
 * The deepest rung: pull the whole presentation through the Common API.
 *
 * `Office.context.document.getFileAsync` predates the PowerPointApi requirement
 * sets entirely, so this is the only read available on a 1.4 host. It is also
 * by far the most expensive — the entire deck, in 4MB slices, copied to reach
 * two numbers in the first part — which is why nothing calls it until the two
 * cheaper rungs have declined.
 *
 * The file handle MUST be closed. An add-in that leaves one open holds the
 * host's copy of the document alive, and the docs are explicit that a leaked
 * handle can block later `getFileAsync` calls outright.
 */
async function slideSizeFromDocumentFile(): Promise<{ width: number; height: number } | null> {
  type Slice = { data: number[] | Uint8Array };
  type OfficeFile = {
    size: number;
    sliceCount: number;
    getSliceAsync(i: number, cb: (r: { status: string; value: Slice }) => void): void;
    closeAsync(cb?: () => void): void;
  };
  let file: OfficeFile | undefined;
  try {
    const doc = (
      Office as unknown as {
        context?: {
          document?: {
            getFileAsync(t: unknown, o: unknown, cb: (r: { status: string; value: OfficeFile }) => void): void;
          };
        };
      }
    ).context?.document;
    const fileType = (Office as unknown as { FileType?: { Compressed?: unknown } }).FileType?.Compressed;
    if (!doc?.getFileAsync || fileType === undefined) return null;

    // Both callbacks on a deadline. Neither had one, so a host that never
    // called back held the ladder, and the Insert waiting on it, for good.
    const handed = new Promise<OfficeFile>((resolve, reject) => {
      doc.getFileAsync(fileType, { sliceSize: 4194304 }, (r) =>
        r.status === "succeeded" ? resolve(r.value) : reject(new Error("getFileAsync failed")),
      );
    });
    try {
      file = await withTimeout(handed, DOCUMENT_FILE_TIMEOUT_MS, "reading the document file for the slide size");
    } catch (err) {
      // A handle handed over after we stopped waiting still has to be closed:
      // the `finally` below never sees it, and a leaked one is exactly what the
      // note above warns about.
      if (isTimeout(err))
        handed.then(
          (late) => late.closeAsync(),
          () => undefined,
        );
      throw err;
    }

    // The same limit as an exported slide's: a deck past it would be copied into the pane's memory whole, twice.
    if (file.size > MAX_EXPORT_BASE64_CHARS) {
      trace("host", "document file too large to read the slide size from", { bytes: file.size });
      return null;
    }
    const parts: Uint8Array[] = [];
    for (let i = 0; i < file.sliceCount; i++) {
      const slice = await withTimeout(
        new Promise<Slice>((resolve, reject) => {
          file!.getSliceAsync(i, (r) =>
            r.status === "succeeded" ? resolve(r.value) : reject(new Error("slice failed")),
          );
        }),
        DOCUMENT_FILE_TIMEOUT_MS,
        "reading a slice of the document file for the slide size",
      );
      parts.push(slice.data instanceof Uint8Array ? slice.data : Uint8Array.from(slice.data));
    }
    const total = parts.reduce((n, p) => n + p.length, 0);
    const bytes = new Uint8Array(total);
    let at = 0;
    for (const p of parts) {
      bytes.set(p, at);
      at += p.length;
    }
    const { default: JSZip } = await lazy(() => import("jszip"), "the file reader");
    const zip = await JSZip.loadAsync(bytes);
    const part = zip.file("ppt/presentation.xml");
    if (!part) return null;
    const text = await readSlideSizeText(part);
    const emu = text === null ? null : parseSlideSizeEmu(text);
    if (!emu) return null;
    return { width: emu.cx / EMU_PER_POINT, height: emu.cy / EMU_PER_POINT };
  } catch {
    return null;
  } finally {
    try {
      file?.closeAsync();
    } catch {
      /* nothing useful to do — the host will reclaim it */
    }
  }
}
