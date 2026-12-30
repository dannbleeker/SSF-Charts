// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import type { ChartConfig } from "../src/core/types";
import { sceneToSvg } from "../src/render/svg";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane } from "./helpers/pane-boot";

/**
 * The previews of the elements and of the agenda are drawn in the pane's style, as Insert draws them. They were painted again when
 * a tab was opened, so a style that changed while their tab was showing left them in the old one.
 */
const dark = { text: "#ffffff", background: "#10151c" };
const deckStyle = { palette: ["#123456", "#654321"] };
const chart: ChartConfig = {
  kind: "stacked",
  width: 400,
  height: 260,
  data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
  style: dark,
};

afterEach(() => vi.restoreAllMocks());

async function expectPreviewsToBeWhatInsertDraws(background: string, sign: string) {
  const { harveyScene, flowScene } = await import("../src/taskpane/elements-ui");
  const { agendaSlide, agendaChapters } = await import("../src/taskpane/agenda-ui");
  const { mergedStyle } = await import("../src/taskpane/pane-state");
  const drawn = (scene: Parameters<typeof sceneToSvg>[0]) => {
    const host = document.createElement("div");
    host.innerHTML = sceneToSvg(scene, { background });
    return host.innerHTML;
  };
  expect($("harvey-preview").innerHTML).toBe(drawn(harveyScene()));
  expect($("flow-preview").innerHTML).toBe(drawn(flowScene()));
  expect($("agenda-preview").innerHTML).toBe(drawn(agendaSlide(agendaChapters(), 0, undefined, mergedStyle())));
  expect($("agenda-preview").innerHTML).toContain(sign);
}

async function paneWithChapters(search: string) {
  installHost([makeSlide("s1")]);
  Element.prototype.scrollIntoView = () => {};
  await bootPane(undefined, search);
  const box = $<HTMLTextAreaElement>("agenda-chapters");
  box.value = "One\nTwo";
  box.dispatchEvent(new Event("input", { bubbles: true }));
}

describe("a style that changes while the elements or the agenda are showing", () => {
  it("is drawn when a chart with a style of its own is opened", async () => {
    await paneWithChapters("?tab=elements&el=harvey");
    const { applyConfig } = await import("../src/taskpane/apply-config");
    applyConfig(chart, null);
    await vi.waitFor(() => expectPreviewsToBeWhatInsertDraws(dark.background, dark.background), { timeout: 5000 });
  }, 60000);

  it("is drawn when the deck's own style arrives late", async () => {
    await paneWithChapters("?tab=elements&el=harvey");
    const { styleSources } = await import("../src/taskpane/pane-state");
    const { drawPreview } = await import("../src/taskpane/preview");
    styleSources.deck = deckStyle;
    drawPreview();
    await expectPreviewsToBeWhatInsertDraws("#ffffff", "#123456");
  }, 60000);
});
