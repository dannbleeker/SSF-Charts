// @vitest-environment jsdom
/**
 * The repair pass's `retag` writes a config onto the lone shape named `PowerChart`. A name is not proof of identity, so it also
 * refuses a shape that already carries a config (another chart's, or a copy's: the write would replace it) and one that is not
 * what a chart that lost its config is (a group, or a picture). The repair then reports the chart unidentified.
 */
import { describe, expect, it } from "vitest";
import { CHART_TAG } from "../src/render/powerpoint";
import { retagSlideChart } from "../src/render/settle";
import { installHost, makeSlide, type FakeSlide } from "./helpers/office-host";
import { proofOfSlide } from "./helpers/slide-proof";

/** The slide the helper below built: the retag is handed the proof of THAT slide, read back as it stands. */
let deck: FakeSlide[] = [];
const retag = async (tag: string) => retagSlideChart(0, tag, await proofOfSlide(deck));

function lone(kind: "group" | "picture" | "plain") {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  deck = [slide];
  if (kind === "group") {
    const parts = [0, 1].map((i) => slide.shapes.addTextBox(`n${i}`, { left: 0, top: 0, width: 10, height: 10 }));
    const group = slide.shapes.addGroup(parts);
    group.name = "PowerChart";
    return group;
  }
  const sh = slide.shapes.addGeometricShape("rectangle", { left: 0, top: 0, width: 50, height: 50 });
  sh.name = "PowerChart";
  if (kind === "picture") sh.fill.setImage("AAAA");
  return sh;
}

describe("retag never writes onto a shape that is not a chart that lost its config", () => {
  it("refuses a group that already carries another chart's config, and leaves it untouched", async () => {
    const group = lone("group");
    group.tags.add(CHART_TAG, "FOREIGN");
    expect(await retag("CFG")).toBe(false);
    expect(group.tagStore.get(CHART_TAG)).toBe("FOREIGN");
  });

  it("refuses a picture that already carries a config", async () => {
    const pic = lone("picture");
    pic.tags.add(CHART_TAG, "FOREIGN");
    expect(await retag("CFG")).toBe(false);
    expect(pic.tagStore.get(CHART_TAG)).toBe("FOREIGN");
  });

  it("refuses a plain rectangle named PowerChart: it is neither a group nor a picture", async () => {
    const rect = lone("plain");
    expect(await retag("CFG")).toBe(false);
    expect(rect.tagStore.has(CHART_TAG)).toBe(false);
  });

  it("still tags a group and a picture that carry no config", async () => {
    const group = lone("group");
    expect(await retag("CFG")).toBe(true);
    expect(group.tagStore.get(CHART_TAG)).toBe("CFG");
  });

  it("still tags a picture-mode chart that carries no config", async () => {
    const pic = lone("picture");
    expect(await retag("CFG")).toBe(true);
    expect(pic.tagStore.get(CHART_TAG)).toBe("CFG");
  });
});
