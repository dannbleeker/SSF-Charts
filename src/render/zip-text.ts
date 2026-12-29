import type JSZipType from "jszip";
import { lazy } from "./lazy";

/** The classes whose `file` already hands text over as bytes. */
const mended = new WeakSet<object>();

/**
 * JSZip, writing every text it is given with its characters whole. On its own it cuts a string into pieces of 16,384 units and encodes
 * each by itself, so an emoji (two units) with a cut through it is written as two U+FFFD, on the slide and in the chart's stored config.
 * Given bytes it has nothing to encode. Mended on the class, because pptxgenjs writes its parts through the same one: load this
 * before a deck is written.
 */
export async function loadZipWriter(): Promise<typeof JSZipType> {
  const { default: JSZip } = await lazy(() => import("jszip"), "the file reader");
  const proto = (JSZip as unknown as { prototype: { file: (...args: unknown[]) => unknown } }).prototype;
  if (!mended.has(proto)) {
    mended.add(proto);
    const file = proto.file;
    proto.file = function (this: unknown, ...args: unknown[]) {
      const options = args[2] as { base64?: boolean; binary?: boolean } | undefined;
      // A copy: JSZip asks `instanceof Uint8Array`, and an encoder of another realm (jsdom) answers with that realm's bytes.
      if (typeof args[1] === "string" && !options?.base64 && !options?.binary)
        args[1] = new Uint8Array(new TextEncoder().encode(args[1]));
      return file.apply(this, args);
    };
  }
  return JSZip;
}
