// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { buildProcessFlow, PROCESS_FLOW_MAX_STEPS } from "../src/core/elements";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A PROCESS FLOW HOLDS AT MOST 8 STEPS, and says how many it left out.
 *
 * It had no limit: 20 steps drew labels 17pt wide at the 6pt floor ("Step" unreadable), 60 drew empty chevrons, and 200 gave the
 * labels a negative width. The agenda holds 16 for the same reason (`agenda-chapter-cap`).
 */
const steps = (n: number) => Array.from({ length: n }, (_, i) => `Step ${i + 1}`);

describe("buildProcessFlow", () => {
  it("draws the first 8 steps of any longer list, every label with a positive width", () => {
    for (const n of [9, 20, 60, 200]) {
      const scene = buildProcessFlow(steps(n), 0);
      const labels = scene.nodes.filter((x) => x.kind === "text");
      expect(labels, `${n} steps`).toHaveLength(PROCESS_FLOW_MAX_STEPS);
      expect(
        labels.every((x) => x.w > 30),
        `${n} steps: a label too narrow to read`,
      ).toBe(true);
      expect(scene.desc, `${n} steps: the description names a step that was not drawn`).not.toMatch(/Step 9\b/);
    }
  });

  it("draws exactly 8 as they were", () => {
    expect(buildProcessFlow(steps(PROCESS_FLOW_MAX_STEPS)).nodes.filter((x) => x.kind === "text")).toHaveLength(8);
  });
});

describe("Elements > Process flow > Insert", () => {
  async function insertWith(n: number) {
    const slide = makeSlide("s1");
    const ctx: any = installHost([slide], []);
    ctx.presentation.setSelectedSlides(["s1"]);
    await bootPane();
    ($("flow-steps") as HTMLInputElement).value = steps(n).join(", ");
    $("flow-steps").dispatchEvent(new Event("input"));
    $("flow-insert").click();
    await sleep(2500);
    const note = document.getElementById("host-note")!;
    return { text: note.textContent ?? "", cls: note.className };
  }

  it("says how many steps were left out, in red, when the box holds more than 8", async () => {
    const { text, cls } = await insertWith(12);
    expect(text).toMatch(/Inserted the first 8 steps — 4 more were left out, as a process flow holds at most 8\./);
    expect(cls).toContain("err");
  }, 30000);

  it("says it in the singular for one step over", async () => {
    const { text } = await insertWith(9);
    expect(text).toMatch(/Inserted the first 8 steps — 1 more was left out/);
  }, 30000);

  it("says nothing of the kind for 8 steps", async () => {
    const { text } = await insertWith(8);
    expect(text).not.toMatch(/left out/);
  }, 30000);
});
