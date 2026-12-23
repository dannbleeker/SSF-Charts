/**
 * A chart that was a picture has no other shapes, so an Update of it never says "the old chart's other shapes could not
 * be counted" (PowerPoint for the web, 2026-12-23: a picture Update, a refused by-id resolve, and that false alarm).
 *
 * The re-resolve hands back the config tag unloaded and the anchor's fill unread, so nothing in the proxies said "picture".
 * The recovery now reads the recovered anchor's fill in a sync of its own (`loadRecoveredFills`), and the scan's config stands
 * in for the tag. The stored `render: "image"` flag decides nothing: a chart whose rasterising failed says it over native shapes.
 */
import { describe, expect, it } from "vitest";
import { sampleConfig } from "../src/core/samples";
import { LEFT_BEHIND_UNKNOWN, unlistedOldShapes } from "../src/render/parts-list-kept";
import { rememberConfig } from "../src/render/prior-config";

const unreadConfig = {
  get value(): string {
    throw new Error("PropertyNotLoaded");
  },
  get isNullObject(): boolean {
    throw new Error("PropertyNotLoaded");
  },
};
const pictureFill = { type: "GeometricShape", fill: { type: "PictureAndTexture" } };
const unreadFill = {
  type: "GeometricShape",
  get fill(): never {
    throw new Error("PropertyNotLoaded");
  },
};
const target = (shapeId: string) => ({ slideId: "s9", shapeId, left: 0, top: 0 }) as never;
const configOf = (render: string | undefined) =>
  JSON.stringify({ ...JSON.parse(JSON.stringify(sampleConfig("clustered"))), render });

describe("the old chart's other shapes, when the re-resolve read neither the config nor the fill", () => {
  it("a picture (its fill read as Picture) has none to count, though the tag was never loaded", () => {
    rememberConfig("s9", "pic", configOf("image"));
    expect(unlistedOldShapes({ target: target("pic"), old: pictureFill as never, config: unreadConfig as never })).toBe(
      undefined,
    );
  });
  it("CONTROL: render: image alone, with the fill unread, still cannot be counted (native shapes may stay)", () => {
    rememberConfig("s9", "img", configOf("image"));
    expect(unlistedOldShapes({ target: target("img"), old: unreadFill as never, config: unreadConfig as never })).toBe(
      LEFT_BEHIND_UNKNOWN,
    );
  });
  it("CONTROL: a native chart (render: shapes) still cannot be counted", () => {
    rememberConfig("s9", "nat", configOf("shapes"));
    expect(unlistedOldShapes({ target: target("nat"), old: unreadFill as never, config: unreadConfig as never })).toBe(
      LEFT_BEHIND_UNKNOWN,
    );
  });
  it("CONTROL: a chart no read remembers still cannot be counted", () => {
    expect(
      unlistedOldShapes({ target: target("nobody"), old: unreadFill as never, config: unreadConfig as never }),
    ).toBe(LEFT_BEHIND_UNKNOWN);
  });
});
