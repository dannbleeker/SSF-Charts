// @vitest-environment jsdom
import { readFileSync } from "node:fs";
import { describe, expect, it } from "vitest";
import { EN, pluralKey, t, tn } from "../src/taskpane/i18n";
import { batchClauses } from "../src/taskpane/batch-insert";

/**
 * "1 chart(s)", "Chart(s) 1, 2", "Rewrote 1 cell(s)" and "1 shapes" (nit 9): a note says its own count. A sentence about a
 * count is two catalogue keys, picked by `pluralKey` / `tn`; the catalogue holds no "(s)" except for the notes of the files
 * another change owns (listed here, each checked to still be in the file it is listed for, so the list shrinks to nothing
 * as those files are fixed and cannot go stale).
 */
const OFF_LIMITS: { file: string; prefixes: string[] }[] = [
  {
    file: "src/taskpane/same-scale.ts",
    prefixes: [
      "{n} chart(s) were rescaled, but PowerPoint would not save their settings back",
      "{n} chart(s) were rescaled, but PowerPoint would not confirm",
      "{n} chart(s) were too dense for this host",
      "{n} image chart(s) fell back to native shapes.",
      "Same scale: PowerPoint would not redraw {n} chart(s)",
    ],
  },
  {
    file: "src/taskpane/failed-draw.ts",
    prefixes: [
      "{n} chart(s) were removed and not redrawn.",
      "{n} chart(s) were not redrawn, and some or all of each old chart",
      "{n} chart(s) were not redrawn: at least 1 shape",
      "{n} chart(s) were not redrawn: at least {shapes} shapes",
      "{n} chart(s) were not redrawn and PowerPoint removed only part of each old chart: 1 of its shape",
      "{n} chart(s) were not redrawn and PowerPoint removed only part of each old chart: {shapes} of its shapes",
      "{n} chart(s) were not redrawn, and PowerPoint did not confirm each old chart",
      "{n} chart(s) are now empty",
      "{n} chart(s) were not redrawn and are unchanged",
    ],
  },
];

describe("the catalogue says its counts (nit 9)", () => {
  const withS = Object.keys(EN).filter((k) => /\(s\)|\(es\)|\(ies\)/.test(k));
  const listed = OFF_LIMITS.flatMap((o) => o.prefixes.map((p) => ({ file: o.file, p })));

  it("has no '(s)' key except the ones listed for the files another change owns", () => {
    const stray = withS.filter((k) => !listed.some((l) => k.startsWith(l.p)));
    expect(stray).toEqual([]);
  });

  it("lists nothing that is gone: each listed note still stands in its file and in the catalogue", () => {
    for (const { file, p } of listed) {
      const source = readFileSync(file, "utf8").replace(/"\s*\+\s*\n\s*"/g, "");
      expect(source, `${file} no longer holds "${p}": drop it from the list`).toContain(p);
      expect(
        withS.some((k) => k.startsWith(p)),
        `the catalogue no longer holds "${p}"`,
      ).toBe(true);
    }
  });

  it("is able to say so: a key with '(s)' that is not listed is stray", () => {
    const probe = [...withS, "{n} slide(s) of nothing"];
    expect(probe.filter((k) => !listed.some((l) => k.startsWith(l.p)))).toEqual(["{n} slide(s) of nothing"]);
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
    ["stranded", 1, "1 slide added for a skipped chart may be empty or half-drawn — delete it if so."],
    ["stranded", 3, "3 slides added for a skipped chart may be empty or half-drawn — delete them if so."],
    ["empty", 1, "Nothing was drawn for 1 chart — it has no values to draw."],
    ["empty", 2, "Nothing was drawn for 2 charts — they have no values to draw."],
    [
      "unlisted",
      1,
      "1 chart went in, but PowerPoint would not save the list of its shapes — an Update of it leaves the old shapes beside the new chart.",
    ],
    [
      "unlisted",
      2,
      "2 charts went in, but PowerPoint would not save the list of their shapes — an Update of them leaves the old shapes beside the new chart.",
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
