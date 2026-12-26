// @vitest-environment jsdom
/**
 * The slide-size read of an exported slide is bounded.
 *
 * On PowerPointApi 1.8/1.9 every Insert re-reads the size by exporting the first slide and
 * inflating `ppt/presentation.xml` out of it. That part is a few KB in a real deck (7 KB in
 * `examples/showcase.pptx`); a hostile one inflated to hundreds of MB on every insert. Past
 * `MAX_PRESENTATION_XML_BYTES` the read is refused and the last good size stands.
 */
import { afterEach, beforeEach, describe, expect, it, vi } from "vitest";
import JSZip from "jszip";
import { installHost, makeSlide } from "./helpers/office-host";
import {
  _resetSlideSizeCache,
  MAX_EXPORT_BASE64_CHARS,
  MAX_PRESENTATION_XML_BYTES,
  slideSize,
  slideSizeFromPptxBase64,
} from "../src/render/slide-size";

const SLD = '<p:sldSz cx="9144000" cy="6858000"/>';

async function zipOf(xml: string): Promise<string> {
  const z = new JSZip();
  z.file("ppt/presentation.xml", xml);
  return z.generateAsync({ type: "base64", compression: "DEFLATE" });
}

/** Overwrite the uncompressed-size field of every local and central header in a zip. */
function lieAboutSize(bytes: Uint8Array, claimed: number): void {
  const v = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  for (let i = 0; i + 30 < bytes.length; i++) {
    const sig = v.getUint32(i, true);
    if (sig === 0x04034b50) v.setUint32(i + 22, claimed, true);
    if (sig === 0x02014b50) v.setUint32(i + 24, claimed, true);
  }
}

/** Counts `async("string")` reads of a zip entry: the whole part inflated into one string. */
function spyOnUnboundedReads(): () => number {
  const proto = Object.getPrototypeOf(new JSZip().file("a", "b").file("a")!);
  const original = proto.async;
  let n = 0;
  vi.spyOn(proto, "async").mockImplementation(function (this: unknown, ...args: unknown[]) {
    if (args[0] === "string") n++;
    return original.apply(this, args);
  });
  return () => n;
}

describe("slide size read from an exported slide", () => {
  beforeEach(() => _resetSlideSizeCache());
  afterEach(() => {
    _resetSlideSizeCache();
    vi.restoreAllMocks();
    vi.unstubAllGlobals();
  });

  it("reads an ordinary presentation.xml", async () => {
    const got = await slideSizeFromPptxBase64(await zipOf(`<p:presentation>${SLD}</p:presentation>`));
    expect(got).toMatchObject({ width: 720, height: 540, source: "exportedSlide" });
  });

  it("stops inflating at <p:sldSz> instead of reading the whole part", async () => {
    const pad = "<p:extLst>" + '<p:ext uri="x"/>'.repeat((16 * MAX_PRESENTATION_XML_BYTES) / 16) + "</p:extLst>";
    const b64 = await zipOf(`<p:presentation>${SLD}${pad}</p:presentation>`);
    const reads = spyOnUnboundedReads();
    expect(await slideSizeFromPptxBase64(b64)).toMatchObject({ width: 720, height: 540 });
    expect(reads(), "the whole 16 MiB part was inflated to a string").toBe(0);
  });

  it("refuses a part with no slide size inside the cap, however large it is", async () => {
    const pad = "<p:extLst>" + '<p:ext uri="x"/>'.repeat((4 * MAX_PRESENTATION_XML_BYTES) / 16) + "</p:extLst>";
    const b64 = await zipOf(`<p:presentation>${pad}${SLD}</p:presentation>`);
    const reads = spyOnUnboundedReads();
    expect(await slideSizeFromPptxBase64(b64), "a slide size 4 MiB into the part was read").toBeNull();
    expect(reads(), "the whole 4 MiB part was inflated to a string").toBe(0);
  });

  it("refuses by what comes out, not by what the zip declares", async () => {
    const pad = '<p:ext uri="x"/>'.repeat((4 * MAX_PRESENTATION_XML_BYTES) / 16);
    const z = new JSZip();
    z.file("ppt/presentation.xml", `<p:presentation>${pad}${SLD}</p:presentation>`);
    const bytes = await z.generateAsync({ type: "uint8array", compression: "DEFLATE" });
    lieAboutSize(bytes, 7000);
    const b64 = Buffer.from(bytes).toString("base64");
    expect(await slideSizeFromPptxBase64(b64), "a part claiming 7000 bytes was read past the cap").toBeNull();
  });

  it("does not open an export whose base64 is over the cap", async () => {
    const load = vi.spyOn(JSZip, "loadAsync");
    expect(await slideSizeFromPptxBase64("A".repeat(MAX_EXPORT_BASE64_CHARS + 1))).toBeNull();
    expect(load, "an export over the base64 cap was decoded").not.toHaveBeenCalled();
  });

  it("does not read a whole deck over the cap, and closes the file", async () => {
    installHost([makeSlide("s1")], [], undefined, () => false);
    let slices = 0;
    let closed = 0;
    const file = {
      size: MAX_EXPORT_BASE64_CHARS + 1,
      sliceCount: 17,
      getSliceAsync: (_i: number, cb: (r: unknown) => void) => {
        slices++;
        cb({ status: "succeeded", value: { data: new Uint8Array(4) } });
      },
      closeAsync: () => void closed++,
    };
    const office = globalThis as unknown as { Office: { FileType?: unknown; context: { document: object } } };
    office.Office.FileType = { Compressed: "compressed" };
    office.Office.context.document = {
      getFileAsync: (_t: unknown, _o: unknown, cb: (r: unknown) => void) => cb({ status: "succeeded", value: file }),
    };
    expect((await slideSize()).source).toBe("assumed");
    expect(slices, "slices of the deck were copied into memory").toBe(0);
    expect(closed).toBe(1);
  });

  it("keeps the last good size when a later export is oversized (host below 1.10)", async () => {
    installHost([makeSlide("s1")], [], undefined, (v) => v !== "1.10");
    expect(await slideSize()).toMatchObject({ width: 960, height: 540, source: "exportedSlide" });
    const pad = '<p:ext uri="x"/>'.repeat((4 * MAX_PRESENTATION_XML_BYTES) / 16);
    const big = await zipOf(`<p:presentation>${pad}<p:sldSz cx="9144000" cy="6858000"/></p:presentation>`);
    vi.spyOn(JSZip.prototype, "generateAsync").mockImplementation((() => Promise.resolve(big)) as never);
    const next = await slideSize();
    expect(next, "an oversized export replaced the last good size").toMatchObject({ width: 960, height: 540 });
  });
});
