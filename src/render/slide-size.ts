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

/** Where a slide-size answer came from, so a wrong placement can be traced to its rung. */
export type SlideSizeSource = "pageSetup" | "exportedSlide" | "documentFile" | "assumed";

export interface SlideSize {
  /** Points. */
  width: number;
  /** Points. */
  height: number;
  source: SlideSizeSource;
}

/** 16:9, the floor of the ladder below, always labelled `assumed` so no caller mistakes it for a measurement. */
const ASSUMED_SLIDE_SIZE: SlideSize = { width: 960, height: 540, source: "assumed" };

/**
 * The rungs whose answer measures the live deck. `documentFile` reads the SAVED file, which lags the session (exactly when asked
 * after a programmatic resize), and `assumed` is no reading, so neither may end the ladder permanently.
 */
const AUTHORITATIVE_SIZE_SOURCES: ReadonlySet<SlideSizeSource> = new Set(["pageSetup", "exportedSlide"]);

/**
 * The slide size, cached because two of the three rungs are expensive. Not permanent: the user can change the slide size mid-session
 * (Design tab) and a stale 16:9 would place charts off a 4:3 slide. `slideSize({ refresh: true })` walks the whole ladder again;
 * every other call re-asks the cheap rung (`readPageSetupSize`) before answering from the cache.
 */
let cachedSlideSize: SlideSize | undefined;

/**
 * Set while rung 2's export has gone unanswered past its budget: office-js#7015's hang depends on what is exported, so the same
 * first slide hangs again and every later Insert would pay the whole budget. A refusal does not set it. Cleared when the export
 * answers after all, so a merely slow export (a host busy after a resize) is not filed as hung for the session.
 */
let slideExportHung = false;

/** The handling of an export that answered after its budget, once it has. */
let lateSlideExport: Promise<void> = Promise.resolve();

/**
 * Bumped by `_resetSlideSizeCache`. A late export answers for the deck as it was when asked, so one asked before a reset must not
 * write its size, or its "not hung after all", into the cache after it.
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
 * The most of a deck's `ppt/presentation.xml` the slide-size read will inflate looking for `<p:sldSz>`. A real part is a few KB
 * and the element sits in its first few hundred bytes; the part is read on every insert from a PowerPointApi 1.8/1.9 host, so a
 * corrupt deck must not be inflated each time. Without the element within this many bytes the read is refused and the last good
 * size stands.
 */
export const MAX_PRESENTATION_XML_BYTES = 1024 * 1024;

/**
 * The longest base64 export (in characters) the slide-size read will open: 64 MiB, far more than one slide with its pictures.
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
 * Rung 1 of `slideSize`: ask `presentation.pageSetup`, bounded. `undefined` when the host cannot answer (below PowerPointApi
 * 1.10, a throw, the bound expiring, or numbers that are not a size), never a guess. Shared by the ladder and the cache re-check.
 */
async function readPageSetupSize(): Promise<{ width: number; height: number } | undefined> {
  if (!supports("1.10")) return undefined;
  try {
    // Bounded: an unbounded first rung on the Insert click path would hang the ladder before it reached the others.
    const got = await boundedRun(
      "reading the slide size",
      async (context) => {
        const setup = (context.presentation as unknown as { pageSetup: { slideWidth: number; slideHeight: number } })
          .pageSetup;
        (setup as unknown as { load(p: string): void }).load("slideWidth,slideHeight");
        await context.sync();
        return { width: setup.slideWidth, height: setup.slideHeight };
      },
      SLIDE_SIZE_TIMEOUT_MS,
      // Quiet: the ladder can do without this rung; a late answer is still recorded.
      true,
    );
    if (Number.isFinite(got.width) && Number.isFinite(got.height) && got.width > 0 && got.height > 0) return got;
  } catch {
    /* 1.10 advertised but the property is not there — the caller tries the next rung */
  }
  return undefined;
}

/**
 * Rung 2: export the first slide and read the size it declares, on its own budget (`SLIDE_EXPORT_TIMEOUT_MS`) and not again
 * while an export it gave up on has not answered. `null` when the host cannot, will not, or has not answered in time; a late
 * answer is kept for a later call. Shared by the ladder and the cache of a host below PowerPointApi 1.10.
 */
async function readExportedSize(rungStarted: number): Promise<SlideSize | null> {
  if (!supports("1.8") || slideExportHung) return null;
  const exporting = ppRun(async (context) => {
    const slide = context.presentation.slides.getItemAt(0);
    const out = (slide as unknown as { exportAsBase64(): { value: string } }).exportAsBase64();
    // No deadline of its own: the one below gives up waiting, and an answer after it is still used.
    await context.sync();
    return out.value;
  });
  try {
    // Quiet: the ladder goes on without it, and a late answer is used below.
    const what = "exporting the first slide to read the slide size";
    const base64 = await withTimeout(exporting, SLIDE_EXPORT_TIMEOUT_MS, what, undefined, true);
    return base64 ? await slideSizeFromPptxBase64(base64) : null;
  } catch (err) {
    // An empty deck or a host that will not export: try the next rung. A timeout sets `slideExportHung`.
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
 * The presentation's slide dimensions, in points. Width decides whether a second chart sits beside the first or goes under it.
 *
 * Three rungs, cheapest and most exact first:
 *
 *  1. `presentation.pageSetup` (PowerPointApi 1.10): both dimensions in points, one property load.
 *  2. `slide.exportAsBase64()` (1.8): the exported .pptx's `ppt/presentation.xml` carries the SOURCE deck's `<p:sldSz>`. An
 *     export over `MAX_EXPORT_BASE64_CHARS`, or a presentation.xml with no `<p:sldSz>` in its first
 *     `MAX_PRESENTATION_XML_BYTES`, is refused. Exact, but a whole file round-trip for two numbers.
 *  3. `Office.context.document.getFileAsync` (Common API): the whole deck in 4MB slices, the only rung below 1.8. It is the
 *     last resort because it copies the whole presentation (a deck over `MAX_EXPORT_BASE64_CHARS` bytes is not read at all).
 *
 * A failure falls through to the next rung, and a total failure answers 16:9 marked `assumed` rather than throwing: a throw
 * would take down an insert over a layout hint.
 */
export async function slideSize(opts: { refresh?: boolean } = {}): Promise<SlideSize> {
  // Only an authoritative reading ends the ladder: a fallback read while the host was busy (rung 3 reads the SAVED file, which
  // lags a resize) must not stick for the session. A cached measurement is not permanent either: only the cheap rung is
  // re-asked, since falling through to the export would cost a whole-file round trip per insert. If it cannot answer, the last
  // good measurement stands.
  if (!opts.refresh && cachedSlideSize && AUTHORITATIVE_SIZE_SOURCES.has(cachedSlideSize.source)) {
    const kept = cachedSlideSize;
    const live = await readPageSetupSize();
    if (!live) {
      // Below PowerPointApi 1.10 there is no cheap rung to re-ask, so a host that read its size by export reads it by export
      // again (bounded, insert path only) and keeps the last good size if that fails.
      if (kept.source !== "exportedSlide") return kept;
      const again = await readExportedSize(Date.now());
      if (!again) return kept;
      cachedSlideSize = again;
      if (again.width !== kept.width || again.height !== kept.height)
        trace("host", "slide size changed since it was read", { was: kept, now: again });
      return again;
    }
    cachedSlideSize = { ...live, source: "pageSetup" };
    // Traced only when it moved: every insert asks.
    if (live.width !== kept.width || live.height !== kept.height)
      trace("host", "slide size changed since it was read", { was: kept, now: cachedSlideSize });
    return cachedSlideSize;
  }

  // Measured over 270 archived rounds: every round that read a slide size timed out on rung 1 first (157 of 157, always the
  // full 4000 ms it was then given), and rung 1 still supplied the final answer in 82 of them. `ms` is traced to show how long a successful
  // rung-1 read takes.
  const rungStarted = Date.now();
  const took = () => Date.now() - rungStarted;

  // Rung 1 — the direct read.
  const direct = await readPageSetupSize();
  if (direct) {
    cachedSlideSize = { ...direct, source: "pageSetup" };
    trace("host", "slide size read", { ...cachedSlideSize, ms: took() });
    return cachedSlideSize;
  }

  // Rung 2 — export one slide and read what it declares.
  const exported = await readExportedSize(rungStarted);
  if (exported) {
    cachedSlideSize = exported;
    trace("host", "slide size read", { ...cachedSlideSize, ms: took() });
    return cachedSlideSize;
  }

  // Rungs 1 and 2 just failed again: keep the cached fallback rather than re-read the whole deck for what we already have.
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
 * Rung 3: pull the whole presentation through the Common API (`getFileAsync` predates the PowerPointApi sets, so it is the only
 * read on a 1.4 host) and by far the most expensive. The file handle MUST be closed: a leaked one holds the host's copy of the
 * document alive and can block later `getFileAsync` calls.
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

    // Both callbacks are on a deadline: a host that never called back would hold the Insert for good.
    const handed = new Promise<OfficeFile>((resolve, reject) => {
      doc.getFileAsync(fileType, { sliceSize: 4194304 }, (r) =>
        r.status === "succeeded" ? resolve(r.value) : reject(new Error("getFileAsync failed")),
      );
    });
    try {
      file = await withTimeout(handed, DOCUMENT_FILE_TIMEOUT_MS, "reading the document file for the slide size");
    } catch (err) {
      // A handle handed over after we stopped waiting still has to be closed; the `finally` below never sees it.
      if (isTimeout(err))
        handed.then(
          (late) => late.closeAsync(),
          () => undefined,
        );
      throw err;
    }

    // The same limit as an exported slide's: a larger deck would be copied into the pane's memory whole, twice.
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
