// @vitest-environment jsdom
import { beforeAll, describe, expect, it, vi } from "vitest";

/**
 * SEVERAL SEPARATE RANGES SELECTED (Ctrl-click): Excel's `getSelectedRange()` answers with its documented
 * `InvalidSelection` error, "The current selection is invalid for this operation". The note printed that after
 * "Failed: " and nothing else, which tells a person nothing they can do. It now says that Generate needs one block of
 * cells and how to get one. Every other failure keeps Excel's own text.
 */
let failWith: unknown = null;
let rangeValues: unknown[][] = [];
/** What `getSelectedRanges()` is refused with: a chart or a shape is selected, so there are no cells at all. */
let rangesFailWith: unknown = null;
let asked = "";

/** What Office.js throws: an Error carrying the host's `code`. */
const officeError = (code: string, message: string) => Object.assign(new Error(message), { code });

beforeAll(async () => {
  document.body.innerHTML = `<select id="kind"><option value="stacked">s</option></select><input id="title" value=""><input type="checkbox" id="transpose"><button id="generate"></button><button id="copy"></button><textarea id="output"></textarea><p id="note"></p>`;
  vi.stubGlobal("Office", {
    onReady: (cb: () => void) => cb(),
    context: { host: "Excel", requirements: { isSetSupported: (_: string, v: string) => v === "1.9" } },
  });
  vi.stubGlobal("Excel", {
    run: async (cb: any) =>
      cb({
        workbook: {
          getSelectedRanges: () => ({
            load() {
              asked = "ranges";
            },
          }),
          getSelectedRange: () => ({
            load() {},
            get values() {
              return rangeValues;
            },
            address: "Sheet1!A1:C3",
          }),
        },
        // The first sync is the one that carries `getSelectedRange`, so that is where the host refuses.
        sync: async () => {
          const ranges = asked === "ranges";
          asked = "";
          if (ranges) {
            if (rangesFailWith) throw rangesFailWith;
          } else if (failWith) throw failWith;
        },
      }),
  });
  await import("../src/excel/excel");
});

const gen = async () => {
  (document.getElementById("generate") as HTMLButtonElement).click();
  await new Promise((r) => setTimeout(r, 0));
  return {
    out: (document.getElementById("output") as HTMLTextAreaElement).value,
    note: document.getElementById("note")!.textContent!,
  };
};

describe("the Excel companion with several separate ranges selected", () => {
  it("says it needs one block of cells, and how to get one", async () => {
    failWith = officeError("InvalidSelection", "The current selection is invalid for this operation.");
    const r = await gen();
    expect(r.note).toMatch(/^Failed: /);
    expect(r.note).toContain("one block of cells");
    expect(r.note).toContain("several separate ranges");
    expect(r.note).toMatch(/hide the columns or rows between them/i);
    expect(r.note).toMatch(/copy the ranges side by side/i);
    expect(r.out).toBe("");
  });

  it("keeps Excel's own words after it, for whoever has to look the error up", async () => {
    failWith = officeError("InvalidSelection", "Den aktuelle markering er ugyldig til denne handling.");
    expect((await gen()).note).toContain("(Excel says: Den aktuelle markering er ugyldig til denne handling.)");
  });

  it("goes by the code, not the English message (Excel translates the message)", async () => {
    failWith = officeError("InvalidSelection", "");
    const r = await gen();
    expect(r.note).toContain("one block of cells");
    expect(r.note).not.toContain("Excel says");
  });
});

describe("the Excel companion with a chart or a shape selected", () => {
  it("says no cells are selected, not several ranges", async () => {
    failWith = officeError("InvalidSelection", "The current selection is invalid for this operation.");
    rangesFailWith = failWith;
    const r = await gen();
    rangesFailWith = null;
    expect(r.note).toContain("no cells are selected");
    expect(r.note).not.toContain("separate ranges");
  });
});

describe("every other failure keeps its text", () => {
  it("another Excel error code", async () => {
    failWith = officeError("ItemNotFound", "The requested resource doesn't exist.");
    expect((await gen()).note).toBe("Failed: The requested resource doesn't exist.");
  });

  it("an error with no code", async () => {
    failWith = new Error("Boom");
    expect((await gen()).note).toBe("Failed: Boom");
  });

  it("a message that only mentions the selection is not taken for the code", async () => {
    failWith = officeError("GeneralException", "The current selection is invalid for this operation.");
    expect((await gen()).note).toBe("Failed: The current selection is invalid for this operation.");
  });

  it("something thrown that is not an Error", async () => {
    failWith = "plain text";
    expect((await gen()).note).toBe("Failed: plain text");
  });

  it("a normal selection still generates once the host answers", async () => {
    failWith = null;
    rangeValues = [
      ["", "A", "B"],
      ["S", 1, 2],
    ];
    const r = await gen();
    expect(r.note).toMatch(/^Generated/);
    expect(r.out).toContain('"S"');
  });
});
