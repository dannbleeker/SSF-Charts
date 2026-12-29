// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { EN, pluralKey, t, tn } from "../src/taskpane/i18n";
import { batchClauses } from "../src/taskpane/batch-insert";
import { unchangedSentences } from "../src/taskpane/same-scale-failures";
import { scanGap } from "../src/render/deck-scan";

/**
 * "1 chart(s)", "Chart(s) 1, 2", "Rewrote 1 cell(s)" and "1 shapes" (nit 9): a note says its own count. A sentence about a
 * count is two catalogue keys, picked by `pluralKey` / `tn`, and NOTHING is left over: the notes of same-scale.ts, failed-draw.ts
 * and same-scale-failures.ts, which an earlier list excused, are pairs too, and so are the two sentences the renderer writes
 * itself (deck-scan.ts, selection-read.ts).
 */
// A "(s)" inside a quoted string; an arrow parameter or a call such as `has(s)` is code and is not one.
const IN_A_STRING = /["'`][^"'`\n]*[A-Za-z]\(s\)/;
const NOTE_FILES = [
  "src/taskpane/same-scale.ts",
  "src/taskpane/failed-draw.ts",
  "src/taskpane/same-scale-failures.ts",
  "src/render/selection-read.ts",
  "src/render/deck-scan.ts",
];

describe("the catalogue says its counts (nit 9)", () => {
  const withS = Object.keys(EN).filter((k) => /\(s\)|\(es\)|\(ies\)/.test(k));

  it("has no '(s)' key at all", () => {
    expect(withS).toEqual([]);
  });

  it("has no '(s)' in a string of any file that writes a note about a count", () => {
    for (const f of NOTE_FILES) {
      const code = readFileSync(f, "utf8")
        .split("\n")
        .filter((l) => !/^\s*(\/\/|\*|\/\*)/.test(l));
      expect(
        code.filter((l) => IN_A_STRING.test(l)),
        f,
      ).toEqual([]);
    }
  });

  it("is able to say so: a key with '(s)' is found, and an arrow parameter is not", () => {
    expect(["{n} slide(s) of nothing", "plain"].filter((k) => /\(s\)/.test(k))).toEqual(["{n} slide(s) of nothing"]);
    expect(IN_A_STRING.test("series.map((s) => s)")).toBe(false);
    expect(IN_A_STRING.test(`"{n} slide(s) here"`)).toBe(true);
  });

  it("holds the app's own sentences as singular and plural pairs", () => {
    for (const k of [
      "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote 1 cell; edit it if it is wrong.",
      "Read as European numbers — 1.234 as 1234, 987,5 as 987.5. Rewrote {n} cells; edit any that are wrong.",
      "Inserted {n} of 1 chart.",
      "Inserted {n} of {total} charts.",
      "Inserted 1 chart, on its own slide.",
      "Inserted {n} charts, one per slide.",
      "Chart {which} went in as {shapes} loose shapes, and PowerPoint would not save its settings — it is not editable from the pane. Delete those shapes before inserting it again, or select them and group them by hand.",
      "Charts {which} went in as {shapes} loose shapes, and PowerPoint would not save their settings — they are not editable from the pane. Delete those shapes before inserting them again, or select them and group them by hand.",
      "The chart is on the slide as 1 loose shape, and PowerPoint would not save its settings onto it — the pane cannot re-open it. Delete it and insert the chart again.",
    ])
      expect(Object.keys(EN), k.slice(0, 50)).toContain(k);
  });
});

describe("pluralKey and tn", () => {
  const one = "Inserted 1 chart, on its own slide." as const;
  const many = "Inserted {n} charts, one per slide." as const;
  it("pick the singular key for exactly 1 and the plural key for anything else, 0 included", () => {
    expect(pluralKey(1, one, many)).toBe(one);
    for (const n of [0, 2, 3, 24, -1, 1.5]) expect(pluralKey(n, one, many)).toBe(many);
  });
  it("fill the count into the plural text and say the singular as it stands", () => {
    expect(tn(1, one, many, { n: 1 })).toBe("Inserted 1 chart, on its own slide.");
    expect(tn(2, one, many, { n: 2 })).toBe("Inserted 2 charts, one per slide.");
    expect(tn(0, one, many, { n: 0 })).toBe("Inserted 0 charts, one per slide.");
  });
  it("say a count of 1 without 's' or '(s)' in every pair the app uses", () => {
    const singulars = Object.keys(EN).filter((k) =>
      /^(1 |Nothing was drawn for 1 |Inserted 1 |Inserted \{n\} of 1 )/.test(k),
    );
    expect(singulars.length).toBeGreaterThan(8);
    for (const k of singulars)
      expect(t(k, { n: 1 }), k.slice(0, 40)).not.toMatch(/\(s\)|\b1 (charts|slides|cells|lines|shapes)\b/);
  });
});

describe("the batch note counts its charts, slides and shapes (nit 9)", () => {
  const base = {
    landed: 3,
    uneditable: 0,
    crowded: 0,
    skipped: [] as { n: number; title?: string; why: string }[],
    stranded: 0,
    rescued: 0,
    degraded: 0,
    stopped: false,
  };
  const said = (o: Record<string, unknown>, total = 3) => batchClauses({ ...base, ...o } as never, total);

  it.each([
    ["crowded", 1, "1 chart went on the current slide because PowerPoint would not add a slide for it."],
    ["crowded", 2, "2 charts went on the current slide because PowerPoint would not add a slide for them."],
    ["stranded", 1, "1 skipped chart may have left an empty or half-drawn slide in the deck — delete it if so."],
    ["stranded", 3, "3 skipped charts may have left empty or half-drawn slides in the deck — delete them if so."],
    [
      "unlisted",
      1,
      "1 chart went in, but PowerPoint would not save the list of its shapes — an Update of it leaves the old shapes beside the new chart.",
    ],
    [
      "unlisted",
      2,
      "2 charts went in, but PowerPoint would not save the list of their shapes — an Update of them leaves the old shapes beside the new charts.",
    ],
    [
      "unlistedUnknown",
      1,
      "1 chart went in, but PowerPoint did not confirm the list of its shapes was saved — an Update of it may leave the old shapes beside the new chart.",
    ],
    [
      "loose",
      1,
      "1 chart went in, but PowerPoint would not group all of its shapes — some sit loose beside the chart.",
    ],
    [
      "loose",
      4,
      "4 charts went in, but PowerPoint would not group all of their shapes — some sit loose beside the charts.",
    ],
  ] as const)("%s = %i says: %s", (field, n, text) => {
    expect(said({ [field]: n }).setback).toContain(text);
    expect(said({ [field]: n }).setback).not.toMatch(/\(s\)/);
  });

  it.each([
    [1, "Nothing was drawn for 1 chart — it has no values to draw."],
    [2, "Nothing was drawn for 2 charts — they have no values to draw."],
  ])("empty = %i says: %s", (n, text) => {
    expect(said({ empty: new Map([["no-values", n]]) }).setback).toContain(text);
  });

  it("says 'Chart 2' for one loose chart and 'Charts 1, 2' for several", () => {
    const one = said({ uneditable: 1, uneditableLoose: { charts: [2], shapes: 24 } }).setback;
    expect(one).toContain("Chart 2 went in as 24 loose shapes, and PowerPoint would not save its settings");
    const two = said({ uneditable: 2, uneditableLoose: { charts: [1, 2], shapes: 48 } }).setback;
    expect(two).toContain("Charts 1, 2 went in as 48 loose shapes, and PowerPoint would not save their settings");
  });

  it("says the totals by their count", () => {
    expect(said({ landed: 1 }, 1).base).toBe("Inserted 1 chart, on its own slide.");
    expect(said({ landed: 2 }, 2).base).toBe("Inserted 2 charts, one per slide.");
    expect(said({ landed: 1, crowded: 1 }, 1).base).toBe("Inserted 1 of 1 chart.");
    expect(said({ landed: 2, crowded: 1 }, 3).base).toBe("Inserted 2 of 3 charts.");
  });
});

describe("same scale says a chart it could not redraw once", () => {
  const f = (stalled: string[], unchanged: string[]) => ({ stalled, unchanged, mismatched: [], remaining: 0 }) as never;

  it("does not name the unchanged charts again when the first sentence already named them all", () => {
    expect(unchangedSentences(f(["B1"], ["B1"]))).toEqual(["It was not rescaled and is unchanged."]);
    expect(unchangedSentences(f(["B1", "B2"], ["B1", "B2"]))).toEqual(["They were not rescaled and are unchanged."]);
  });

  it("names them when only some of the named charts were left as they were, because then the names tell them apart", () => {
    expect(unchangedSentences(f(["B1", "B2"], ["B2"]))).toEqual(["1 chart was not rescaled and is unchanged: B2."]);
    expect(unchangedSentences(f(["A", "B", "C"], ["B", "C"]))).toEqual([
      "2 charts were not rescaled and are unchanged: B, C.",
    ]);
  });

  it("says nothing when none were left as they were", () => {
    expect(unchangedSentences(f(["B1"], []))).toEqual([]);
  });
});

describe("the deck scan's gap says its own counts", () => {
  const scan = (o: Record<string, unknown>) =>
    ({ charts: [], slides: 4, unread: 0, short: 0, tagsUnread: 0, nested: [], overBudget: 0, ...o }) as never;

  it("says one in the singular", () => {
    expect(scanGap(scan({ unread: 1 }))).toBe("1 of 4 slides would not answer");
    expect(scanGap(scan({ slides: 1, unread: 1 }))).toBe("1 of 1 slide would not answer");
    expect(scanGap(scan({ short: 1 }))).toBe("1 slide answered with fewer shapes than it holds");
    expect(scanGap(scan({ tagsUnread: 1 }))).toBe("1 shape would not say whether it is a chart");
    expect(scanGap(scan({ nested: [{ slide: 2 }] }))).toBe(
      "1 chart sits inside a group you made (slide 2), which a deck-wide read cannot reach — ungroup it first",
    );
    expect(scanGap(scan({ overBudget: 1 }))).toMatch(/^1 chart is too large to read with the others/);
  });

  it("says more than one in the plural", () => {
    expect(scanGap(scan({ short: 2 }))).toBe("2 slides answered with fewer shapes than they hold");
    expect(scanGap(scan({ tagsUnread: 3 }))).toBe("3 shapes would not say whether they are charts");
    expect(scanGap(scan({ nested: [{ slide: 1 }, { slide: 2 }] }))).toMatch(/^2 charts sit inside a group you made/);
    expect(scanGap(scan({ overBudget: 2 }))).toMatch(/^2 charts are too large to read with the others/);
  });
});
