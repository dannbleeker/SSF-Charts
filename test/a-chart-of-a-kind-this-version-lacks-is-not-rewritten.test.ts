// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import { $, bootPane, exportCfg, selectionListener, sleep } from "./helpers/pane-boot";

/**
 * A deck from a newer version can hold a chart whose `kind` this one lacks. Every other way in refuses such a kind; Edit it loaded
 * it (kept as the kind, drawn as columns) and Same scale leaves it alone (its value extent is null, as a pie's is); pinned here.
 */
const host = { scan: null as unknown, redrawn: [] as { target?: { shapeId?: string } }[] };

vi.mock("../src/render/powerpoint", async (importOriginal) => {
  const real = await importOriginal<typeof import("../src/render/powerpoint")>();
  return {
    ...real,
    updateChartsInSlides: async (items: { target?: { shapeId?: string } }[]) => {
      host.redrawn.push(...items);
      throw new Error("stop here");
    },
    listChartsInDeck: async () => host.scan,
  };
});
afterAll(async () => {
  await sleep(250);
});

const newer = (extra: object = {}) => ({
  ...(sampleConfig("clustered") as any),
  kind: "futurekind",
  title: "NEWER",
  ...extra,
});

describe("Edit it on a chart of a kind this version does not know", () => {
  it("refuses in words and leaves the pane as it was", async () => {
    const slides = [makeSlide("s1")];
    const ctx: any = installHost(slides);
    const renderer = await import("../src/render/powerpoint");
    const cfg: any = newer();
    const target: any = await renderer.insertSceneIntoSlide(buildChart(sampleConfig("clustered") as any), {
      tagData: JSON.stringify(cfg),
      slideId: "s1",
    });
    await bootPane();
    const before = JSON.stringify(exportCfg());
    ctx.presentation.setSelectedSlides(["s1"]);
    slides[0].setSelectedShapes([target.shapeId]);
    void selectionListener?.();
    await sleep(200);
    $("load-selection").click();
    await sleep(300);
    expect($("host-note").textContent).toBe(
      'This chart is of a type ("futurekind") this version of SSF Charts does not know, perhaps from a newer one. It was not opened and nothing was changed.',
    );
    expect($("host-note").className).toContain("status-err");
    expect(JSON.stringify(exportCfg())).toBe(before);
  }, 30_000);
});

describe("Same scale with a chart of a kind this version does not know in the deck", () => {
  it("passes it over (its value extent is null, as a pie's is) and redraws the others", async () => {
    const goods = [1, 2].map((n) => ({ ...(sampleConfig("clustered") as any), title: `GOOD${n}`, scale: undefined }));
    const charts = [...goods, newer()].map((c, i) => ({
      configJson: JSON.stringify(c),
      target: { slideId: "s1", shapeId: `a${i}`, left: 0, top: 0 },
    }));
    host.scan = { charts, unread: 0, short: 0, tagsUnread: 0, slides: 1, nested: [] };
    host.redrawn = [];
    installHost([makeSlide("s1")]);
    await bootPane();
    $("same-scale").click();
    for (let i = 0; i < 600 && host.redrawn.length < 2; i++) await sleep(10);
    await sleep(100);
    expect(host.redrawn.map((c) => c.target?.shapeId).sort()).toEqual(["a0", "a1"]);
  }, 60_000);
});
