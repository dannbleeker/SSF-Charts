// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeShape, makeSlide } from "./helpers/office-host";
import { $, bootPane, importText, sleep } from "./helpers/pane-boot";

/**
 * AN ACTION ENDS ON "Done." WHEN THE PANE IS STILL BUSY, WHOEVER ELSE SETTLED A NOTE DURING IT.
 *
 * `guard` used to compare a pane-wide count of settled notes with the count at its own start. While the slow-insert
 * question was open a JSON Import posted "Imported"; the Insert saw the count move, took it for its own end state, and
 * finished on "Working… done" in busy blue with the progress bar sliding on.
 */

function crowded(id: string) {
  const s = makeSlide(id);
  for (let i = 0; i < 80; i++)
    s.created.push(
      makeShape("geometricShape", "rectangle", {
        left: 40 + (i % 4) * 120,
        top: 70 + Math.floor(i / 4) * 12,
        width: 110,
        height: 10,
      }) as never,
    );
  return s;
}

afterEach(() => vi.restoreAllMocks());

async function guardAndNote() {
  installHost([makeSlide("s1")]);
  await bootPane();
  const { createGuard } = await import("../src/taskpane/action-guard");
  const status = await import("../src/taskpane/status");
  return { guard: createGuard(document.createElement("button")), note: status.note };
}

describe("the closing note of a guarded action", () => {
  it("a settled note posted by someone else mid-run does not stand in for this action's own end", async () => {
    const { guard, note } = await guardAndNote();
    await guard(async () => {
      note("Working… done", "busy");
      note("Imported.", "ok"); // a background listener or another handler, not this action
      await Promise.resolve();
      note("Working… done", "busy");
    })();
    expect($("host-note").textContent).toBe("Done.");
    expect($("host-note").className).toMatch(/status-ok/);
  });

  it("an action that ends on its own settled note keeps it", async () => {
    const { guard, note } = await guardAndNote();
    await guard(async () => {
      note("Working… done", "busy");
      note("Inserted 1 chart.", "ok");
    })();
    expect($("host-note").textContent).toBe("Inserted 1 chart.");
  });

  it("a note a listener posts after the action's last phase note is kept, and the strip is not left busy", async () => {
    const { guard, note } = await guardAndNote();
    await guard(async () => {
      note("Working… done", "busy");
      note("Selection changed.", "none");
    })();
    expect($("host-note").textContent).toBe("Selection changed.");
    expect($("host-note").className).not.toMatch(/busy/);
  });

  it("two overlapping actions: the one that ends last says Done, even if it was the nested one", async () => {
    const { guard, note } = await guardAndNote();
    let release!: () => void;
    const gate = new Promise<void>((r) => (release = r));
    const outer = guard(async () => {
      note("Working… building shapes…", "busy");
    })();
    const inner = guard(async () => {
      await gate;
      note("Working… done", "busy");
    })();
    await outer; // the outer one ends first, while the other is still running
    expect($("host-note").textContent).not.toBe("Done.");
    release();
    await inner;
    expect($("host-note").textContent).toBe("Done.");
    expect($("host-note").className).toMatch(/status-ok/);
  });

  it("the Insert that follows a JSON Import made while the slow-insert question was open ends on a settled note", async () => {
    const deck = [crowded("s1"), makeSlide("s2")];
    const ctx: any = installHost(deck as never);
    await bootPane();
    $("insert").click();
    for (let i = 0; i < 300 && $("slow-offer").hidden; i++) await sleep(20);
    ctx.presentation.setSelectedSlides(["s2"]);
    await sleep(300);
    await importText(
      JSON.stringify({
        kind: "stacked",
        width: 480,
        height: 300,
        data: { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] },
      }),
    );
    $("slow-offer-here").click();
    for (let i = 0; i < 1000 && ($("insert") as HTMLButtonElement).disabled; i++) await sleep(10);
    await sleep(500);
    const n = $("host-note");
    expect(n.className, `note: ${n.textContent}`).not.toMatch(/busy/);
    expect(n.textContent).not.toMatch(/^Working/);
  }, 60000);
});
