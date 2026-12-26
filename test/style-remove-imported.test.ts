// @vitest-environment jsdom
import { afterAll, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * "Import style" stored a style in the browser with no way back short of clearing site data.
 * "Remove style" sits beside it, only while there is something to remove.
 */
const importStyle = async (style: object) => {
  ($("json-io") as HTMLTextAreaElement).value = JSON.stringify(style);
  $("style-import").click();
  await sleep(100);
};
const stored = () => localStorage.getItem("ssf-charts-style");
const note = () => $("host-note").textContent ?? "";
const remove = (): HTMLButtonElement => {
  const btn = document.getElementById("style-remove") as HTMLButtonElement | null;
  expect(btn, "the pane has a Remove style button").not.toBeNull();
  return btn!;
};

afterAll(async () => {
  await sleep(200);
});

describe("Remove style", () => {
  it("is not shown while no style of the person's own is stored, and appears when one is imported", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    expect(remove().hidden).toBe(true);
    await importStyle({ palette: ["#22aa33", "#334455"] });
    expect(remove().hidden).toBe(false);
  });
  it("is shown at load when the browser already holds a style", async () => {
    installHost([makeSlide("s1")]);
    await bootPane(() => localStorage.setItem("ssf-charts-style", JSON.stringify({ palette: ["#22aa33"] })));
    expect(remove().hidden).toBe(false);
  });
  it("deletes the stored style, redraws the preview and says the defaults are in force", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#22aa33", "#334455"] });
    expect($("preview").innerHTML.toLowerCase()).toContain("#22aa33");
    remove().click();
    await sleep(200);
    expect(stored()).toBeNull();
    expect($("preview").innerHTML.toLowerCase(), "the preview still draws with the removed palette").not.toContain(
      "#22aa33",
    );
    expect(note()).toBe("Imported style removed — charts now use the default style.");
    expect(remove().hidden).toBe(true);
    // The next chart carries nothing of it.
    $("style-export").click();
    expect(JSON.parse(($("json-io") as HTMLTextAreaElement).value).palette).toBeUndefined();
  });
  it("also forgets a style kept under the pre-rename key", async () => {
    installHost([makeSlide("s1")]);
    await bootPane(() => localStorage.setItem("powerchart-style", JSON.stringify({ palette: ["#22aa33"] })));
    expect(remove().hidden).toBe(false);
    remove().click();
    await sleep(200);
    expect(localStorage.getItem("powerchart-style")).toBeNull();
  });
  it("leaves the deck's own style alone and says it is the one in force", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#22aa33", "#334455"] });
    $("style-to-deck").click();
    await sleep(150);
    expect(note()).toMatch(/saved into this deck/i);
    remove().click();
    await sleep(200);
    expect(note()).toBe("Imported style removed — charts now use this deck's own style.");
    expect($("preview").innerHTML.toLowerCase(), "the deck's style still draws").toContain("#22aa33");
    $("style-from-deck").click();
    await sleep(150);
    expect(note()).toBe("Using this deck's own style.");
  });
  it("says that a chart opened with its own style keeps it, whatever is imported, used or removed", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const keeps = "The chart that is open keeps its own palette.";
    const load = async (style?: object) => {
      const data = { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] };
      ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({ kind: "clustered", data, style });
      $("json-import").click();
      await sleep(100);
    };
    await load({ palette: ["#aa0000"] });
    await importStyle({ palette: ["#22aa33"] });
    expect($("preview").innerHTML.toLowerCase()).toContain("#aa0000");
    expect(note()).toContain(keeps);
    $("style-from-deck").click();
    await sleep(150);
    expect(note()).toContain(keeps);
    remove().click();
    await sleep(100);
    expect(note()).toContain(keeps);
    // A palette picked in the pane is kept as well, and a style without one takes the imported colours.
    await load();
    const pick = [...document.querySelectorAll("select")].find((el) =>
      [...el.options].some((o) => o.value === "Blues"),
    )!;
    pick.value = "Blues";
    pick.dispatchEvent(new Event("change"));
    await importStyle({ palette: ["#22aa33"] });
    expect(note()).toContain(keeps);
    await load({ fontSize: 12 });
    await importStyle({ palette: ["#22aa33"] });
    expect($("preview").innerHTML.toLowerCase()).toContain("#22aa33");
    expect(note()).toContain("The chart that is open keeps its own fontSize.");
    await load();
    await importStyle({ palette: ["#22aa33"] });
    expect($("preview").innerHTML.toLowerCase()).toContain("#22aa33");
    expect(note()).not.toContain(keeps);
  });
  it.each([false, true])(
    "says the truth when the browser will not delete the stored copy (chart with a palette: %s)",
    async (own) => {
      installHost([makeSlide("s1")]);
      await bootPane();
      if (own) {
        const data = { categories: ["A", "B"], series: [{ name: "S", values: [1, 2] }] };
        ($("json-io") as HTMLTextAreaElement).value = JSON.stringify({
          kind: "clustered",
          data,
          style: { palette: ["#aa0000"] },
        });
        $("json-import").click();
        await sleep(100);
      }
      await importStyle({ palette: ["#22aa33"] });
      const spy = vi.spyOn(Storage.prototype, "removeItem").mockImplementation(() => {
        throw new Error("blocked by the browser");
      });
      try {
        remove().click();
        await sleep(50);
      } finally {
        spy.mockRestore();
      }
      expect(note()).toContain("would not delete the stored copy (blocked by the browser)");
      expect(note()).toContain("it comes back when the pane reloads");
      expect(note().includes("keeps its own palette")).toBe(own);
      expect($("host-note").className).toContain("status-err");
      expect(stored(), "the stored copy is still there, as the note says").not.toBeNull();
    },
  );
  it("hands focus to Import style when it disappears under the keyboard", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#22aa33"] });
    // The button is on the Automation tab: a person has it open, and focus is never handed to a tab that is not showing.
    $("tab-automation").click();
    remove().focus();
    remove().click();
    await sleep(200);
    expect(document.activeElement).toBe($("style-import"));
  });
  it("control: importing still works as before and says what it said", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importStyle({ palette: ["#22aa33"] });
    expect(note()).toBe("Style imported — applied to every chart from this pane.");
    expect(JSON.parse(stored()!)).toEqual({ palette: ["#22aa33"] });
  });
});
