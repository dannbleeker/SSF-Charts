// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { identifyDrawDebris, recordQueuedBoxes, settleBatch } from "../src/render/draw-debris";
import { faults, failSyncsOn, installHost, makeSlide } from "./helpers/office-host";

/**
 * A refused batch counts as COMMITTED (its queued boxes then prove which new shapes are the draw's) only
 * when the host's own words are `InvalidParam passed to GetItem(id)`. That was decided on `errorText(err)`,
 * which prints `debugInfo.fullStatements`, the echoed source of the batch, and the batch carries the
 * chart's own text: a category or title that quotes the sentence made a REJECTED batch (nothing created)
 * count as committed, and a co-author's lookalike at that box was swept as the draw's debris.
 */
afterEach(() => {
  vi.unstubAllGlobals();
  faults.refuseShapeIdLoads = 0;
  failSyncsOn.clear();
});

/** A rejected command: its debugInfo carries the batch's statements, which carry the chart's text. */
const rejected = (labelText: string) =>
  Object.assign(new Error("GeneralException"), {
    code: "GeneralException",
    debugInfo: {
      code: "GeneralException",
      errorLocation: "ShapeCollection.addTextBox",
      fullStatements: [
        `var shape = shapes.addTextBox(${JSON.stringify(labelText)}, {"left":120,"top":80,"width":60,"height":20})`,
      ],
      surroundingStatements: [`shapes.addTextBox(${JSON.stringify(labelText)})`],
    },
  });

/** The one answer that says the shapes committed and cannot be named, as the real host gives it. */
const unnameable = () =>
  Object.assign(new Error("InvalidParam passed to GetItem(id)"), {
    code: "5010",
    debugInfo: { code: "5010", errorLocation: "ShapeCollection.getItem" },
  });

async function sweep(labelText: string, refusal: (label: string) => unknown) {
  const slide = makeSlide("s1");
  installHost([slide], [], slide);
  const box = { left: 120, top: 80, width: 60, height: 20 };
  const g = globalThis as unknown as { PowerPoint: { run: (f: (c: any) => Promise<unknown>) => Promise<unknown> } };
  let lookalikeId = "";
  let before = new Set<string>();
  let drawn: unknown[] = [];
  await g.PowerPoint.run(async (ctx) => {
    const shapes = ctx.presentation.slides.getItem("s1").shapes;
    shapes.load("items/id");
    await ctx.sync();
    before = new Set((shapes.items as { id: string }[]).map((s) => s.id));
    // The draw queues one text box at `box`, and its batch's sync is refused.
    const mine = recordQueuedBoxes(shapes).addTextBox(labelText, box);
    drawn = [mine];
    // A co-author's lookalike: an engine part name and exactly that box, added while the draw ran.
    const theirs = shapes.addGeometricShape("Rectangle", box);
    theirs.name = "bar-0";
    theirs.load("id");
    await ctx.sync();
    lookalikeId = theirs.id;
    await settleBatch(Promise.reject(refusal(labelText)), [mine as never]).catch(() => undefined);
  });
  const d = await identifyDrawDebris("s1", before, drawn as never[]);
  return { swept: d.ids.includes(lookalikeId), ids: d.ids, unidentified: d.unidentified };
}

describe("what makes a refused batch count as committed", () => {
  it("a rejected batch over an ordinary label proves nothing", async () => {
    expect((await sweep("Revenue", rejected)).swept).toBe(false);
  });

  it("a label that quotes the InvalidParam sentence does not turn a rejected batch into a committed one", async () => {
    const r = await sweep("InvalidParam passed to GetItem(id)", rejected);
    expect(r.swept, JSON.stringify(r)).toBe(false);
  });

  it("nor does the sentence inside a longer label", async () => {
    const r = await sweep("Q3: InvalidParam passed to GetItem(id) | code=5010", rejected);
    expect(r.swept, JSON.stringify(r)).toBe(false);
  });

  it("the host's own refusal still does: the shapes committed and are the draw's", async () => {
    const r = await sweep("Revenue", unnameable);
    expect(r.swept, JSON.stringify(r)).toBe(true);
  });

  it("including when it is the debugInfo that carries the sentence", async () => {
    const r = await sweep("Revenue", () =>
      Object.assign(new Error("An internal error occurred"), {
        code: "5010",
        debugInfo: { code: "5010", message: "InvalidParam passed to GetItem(id)" },
      }),
    );
    expect(r.swept, JSON.stringify(r)).toBe(true);
  });
});
