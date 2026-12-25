// @vitest-environment jsdom
import { afterAll, describe, expect, it } from "vitest";
import { $, bootPane, sleep } from "./helpers/pane-boot";
import { installHost, makeSlide } from "./helpers/office-host";

afterAll(async () => {
  await sleep(250);
});

describe("The process flow's highlight, decided where it is drawn", () => {
  it("is a whole number, the last step when past it, and none for 0 or empty", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const { flowScene } = await import("../src/taskpane/elements-ui");
    ($("flow-steps") as HTMLInputElement).value = "A, B, C";
    const which = (typed: string): number => {
      ($("flow-highlight") as HTMLInputElement).value = typed;
      const chevrons = flowScene().nodes.filter((n: any) => n.kind === "chevron") as any[];
      const fills = new Set(chevrons.map((c) => c.fill));
      if (fills.size === 1) return -1;
      return chevrons.findIndex((c) => c.fill !== "#dcdbd2");
    };
    expect(which("2")).toBe(1);
    expect(which("9")).toBe(2);
    expect(which("2.5")).toBe(1);
    expect(which("0")).toBe(-1);
    expect(which("")).toBe(-1);
    expect(($("flow-highlight") as HTMLInputElement).value).toBe("");
  });
});
