// @vitest-environment jsdom
import { afterEach, describe, expect, it, vi } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { buildChart } from "../src/core/chart";
import { MAX_DATA_CELL_CHARS as CORE_CAP } from "../src/core/format";
import { MAX_DATA_CELL_CHARS as FROM_EXCEL_READER } from "../src/excel/cell-text";
import { fromEuropeanNumber, looksEuropean } from "../src/taskpane/cell-number";
import { parseClipboardBlock } from "../src/taskpane/clipboard-grid";
import { sheetToData } from "../src/taskpane/sheet-model";
import { bootPane, exportCfg, importConfig, sleep } from "./helpers/pane-boot";

/**
 * A pasted data cell is read only as far as any number, date or percent can be long (`MAX_DATA_CELL_CHARS`, the
 * figure the Excel companion already holds a data cell to). 600 cells of 32,767 characters took the pane 10 to 24
 * seconds: the European vote and the sheet reader walked every character of each, and the clipboard reader built each
 * cell a character at a time. Counted by what any pattern is asked to read, never by the clock.
 */

/** The longest string any regular expression is asked to read while `run` runs, and every length above `floor`. */
function regexInputs(run: () => void, floor: number): number[] {
  const original = RegExp.prototype.exec;
  const seen: number[] = [];
  const spy = vi.spyOn(RegExp.prototype, "exec").mockImplementation(function (this: RegExp, text: string) {
    if (String(text).length > floor) seen.push(String(text).length);
    return original.call(this, text);
  });
  try {
    run();
  } finally {
    spy.mockRestore();
  }
  return seen;
}

afterEach(() => vi.restoreAllMocks());

/** The cap as a number, not as the export: the tests below must still bite on a build where the export does not exist. */
const CAP = 1024;
const LONG = CAP + 1;
/** Shapes of one long cell: each is a different way a reader could be made to walk it. */
const SHAPES: Record<string, string> = {
  digits: "1".repeat(32767),
  groups: "1,".repeat(16383) + "1",
  europe: "1.234,".repeat(5000) + "5",
  spaces: "1" + " ".repeat(30000) + "5",
  arabic: "١".repeat(32767),
  text: "x".repeat(32767),
  percents: "5%".repeat(16000),
  date: "2026-01-01 ".repeat(3000),
  formula: "=" + "1+".repeat(16000) + "1",
};

const sheetWith = (cell: string) => ({
  cells: [
    ["", "A", "B", "C"],
    ["S1", cell, "2", "3"],
    ["S2", "4", cell, "6"],
  ],
});

describe("the sheet reader never walks a data cell past the cap", () => {
  for (const [name, cell] of Object.entries(SHAPES))
    it(name, () => {
      let data: ReturnType<typeof sheetToData> | undefined;
      const walked = regexInputs(() => {
        data = sheetToData(sheetWith(cell));
        looksEuropean(sheetWith(cell).cells);
        fromEuropeanNumber(cell);
      }, CAP);
      expect(walked, "regular expressions asked to read more than the cap").toEqual([]);
      // The long cell is a gap and its neighbours are untouched.
      expect(data!.series[0].values).toEqual([null, 2, 3]);
      expect(data!.series[1].values).toEqual([4, null, 6]);
    });

  it("the cap is 1,024, defined once and the figure the Excel reader holds", () => {
    expect(CORE_CAP).toBe(CAP);
    expect(FROM_EXCEL_READER).toBe(CAP);
  });
});

describe("what is still read, at and below the cap", () => {
  const read = (cell: string) =>
    sheetToData({
      cells: [
        ["", "A"],
        ["S", cell],
      ],
    }).series[0].values[0];
  it("a number, however it is dressed", () => {
    expect(read("1234")).toBe(1234);
    expect(read("1,234.5")).toBe(1234.5);
    expect(read("35%")).toBe(35);
    expect(read("(20)")).toBe(-20);
    expect(read("$1,234")).toBe(1234);
    expect(read("1e3")).toBe(1000);
  });
  it("a number as long as the cap allows (padding counts, since it is not trimmed away)", () => {
    expect(read("1".repeat(300))).toBe(Number("1".repeat(300)));
    expect(read(" ".repeat(CAP - 1) + "5")).toBe(5);
  });
  it("a formula, up to its own limit of 1,000 characters", () => {
    const sum = (terms: number) => "=" + Array(terms).fill("1").join("+");
    expect(sum(10).length).toBeLessThan(1000);
    expect(read(sum(10))).toBe(10);
    const nearLimit = sum(499); // 997 characters
    expect(nearLimit.length).toBeLessThanOrEqual(1000);
    expect(read(nearLimit)).toBe(499);
    // Past 1,000 a formula was always a gap; it still is, and so is anything past the data cap.
    expect(read(sum(600))).toBeNull();
    expect(read("=" + "1+".repeat(LONG))).toBeNull();
  });
  it("a long LABEL keeps its whole text in the sheet and in the categories", () => {
    const label = "w".repeat(5000);
    const data = sheetToData({
      cells: [
        ["", label],
        [label, "1"],
      ],
    });
    expect(data.categories[0]).toBe(label);
    expect(data.series[0].name).toBe(label);
  });
  it("a date and a European paste are read as before", () => {
    expect(read("2026-01-15")).toBeGreaterThan(20000);
    expect(looksEuropean([["1.234,5", "987,5"]])).toBe(true);
    expect(fromEuropeanNumber("1.234,50")).toBe("1234.50");
  });
});

/** The reader as it was: a cell built a character at a time. The oracle for what the sliced one must return. */
function oldParse(text: string, delim: string): string[][] {
  const s = text
    .replace(/^\uFEFF/, "")
    .replace(/\r\n/g, "\n")
    .replace(/\r/g, "\n");
  const rows: string[][] = [];
  let row: string[] = [];
  let cell = "";
  let quoted = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (quoted) {
      if (ch === '"' && s[i + 1] === '"') {
        cell += '"';
        i++;
      } else if (ch === '"') quoted = false;
      else cell += ch;
      continue;
    }
    if (ch === '"' && cell === "") quoted = true;
    else if (ch === delim) {
      row.push(cell);
      cell = "";
    } else if (ch === "\n") {
      row.push(cell);
      rows.push(row);
      row = [];
      cell = "";
    } else cell += ch;
  }
  row.push(cell);
  rows.push(row);
  const last = rows[rows.length - 1];
  if (rows.length > 1 && last.length === 1 && last[0] === "") rows.pop();
  return rows;
}

describe("the clipboard reader builds the same cells it always did", () => {
  const corpus = [
    "a\tb\nc\td",
    'a\t"b\tc"\n"d""e"\tf',
    '5" pipe\tx\n""\t"a"b\t"unterminated',
    '"a\nb"\t"c"\r\n1\t2\r\n',
    '""""\t""x\t"" "\n',
    "\uFEFFx\ty\r1\t2",
    "one\n\n\ntwo\t\t\n",
    "\t\t\n\t",
    'a"b"c\td',
    "a\nb\nc", // no tab and no delimiter: one column
  ];
  for (const text of corpus)
    it(JSON.stringify(text), () => {
      expect(parseClipboardBlock(text).grid).toEqual(oldParse(text, "\t"));
    });

  it("a seeded mix of quotes, delimiters and line ends gives the old answer", () => {
    let seed = 20261222;
    const rnd = () => (seed = (seed * 1664525 + 1013904223) % 4294967296) / 4294967296;
    const alphabet = ['"', "\t", "\n", "\r\n", "a", "b", " ", '""'];
    for (let n = 0; n < 400; n++) {
      const text = Array.from(
        { length: 1 + Math.floor(rnd() * 24) },
        () => alphabet[Math.floor(rnd() * alphabet.length)],
      ).join("");
      const tabbed = oldParse(text, "\t");
      if (!tabbed.some((r) => r.length > 1)) continue; // the comma and semicolon readers are another path
      expect(parseClipboardBlock(text).grid, JSON.stringify(text)).toEqual(tabbed);
    }
  });
});

describe("the clipboard reader builds a long cell from slices", () => {
  it("costs a fraction of the character-at-a-time reader on the same text, flattening its cells included", () => {
    // A cell built a character at a time is a chain of one string node per character: it is cheap to build and
    // costs seconds in garbage collection and in the first read of each. Measured against that reader (`oldParse`)
    // and not against a native scan: under coverage V8 slows both readers and not the native code, and a ratio to
    // the native scan went from 10 to 40 up to 118 with nothing changed.
    const cell = "x".repeat(32767);
    const text =
      Array.from({ length: 10 }, (_, r) => ["S" + r, ...Array.from({ length: 20 }, () => cell)].join("\t")).join("\n") +
      "\n";
    const cost = (read: () => string[][]) => {
      const t0 = performance.now();
      for (const row of read()) for (const c of row) if (c.length) c.charCodeAt(c.length >> 1);
      return performance.now() - t0;
    };
    const ratios = [1, 2, 3].map(
      () =>
        cost(() => parseClipboardBlock(text).grid) /
        Math.max(
          cost(() => oldParse(text, "\t")),
          0.5,
        ),
    );
    expect(Math.min(...ratios)).toBeLessThan(0.6);
  });
});

describe("a paste of long data cells in the pane", () => {
  const base = {
    kind: "clustered",
    title: "T",
    data: { categories: ["A", "B"], series: [{ name: "S", values: [3, 4] }] },
  };
  const paste = (text: string) => {
    const ev = new Event("paste", { bubbles: true, cancelable: true }) as any;
    ev.clipboardData = { getData: () => text };
    document.querySelector<HTMLInputElement>('#datasheet input[data-row="0"][data-col="0"]')!.dispatchEvent(ev);
  };

  it("keeps every character in the grid and charts the long cells as gaps", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(base);
    const cell = "9".repeat(32767);
    const head = ["x", "C0", "C1", "C2"].join("\t");
    const rows = [0, 1, 2, 3].map((r) => ["S" + r, "1,5", cell, String(r + 10)].join("\t"));
    const text = [head, ...rows].join("\n") + "\n";
    paste(text);
    await sleep(300);
    // Nothing cut from the grid: the pasted cell is there whole.
    const grid = document.querySelector<HTMLInputElement>('#datasheet input[data-row="1"][data-col="2"]')!;
    expect(grid.value).toHaveLength(32767);
    // The chart reads it as a gap; the cells beside it are numbers (the paste is decimal-comma: "1,5" is 1.5 only
    // when the block votes European, and it does not here, so it is a gap too - the point is the long cell).
    const series = exportCfg().data.series;
    expect(series.map((s: any) => s.values[1])).toEqual([null, null, null, null]);
    expect(series.map((s: any) => s.values[2])).toEqual([10, 11, 12, 13]);
  }, 60_000);
});

it("a date row of a config is held to the same length", () => {
  const plan = (start: string) => ({
    kind: "gantt" as const,
    width: 480,
    height: 300,
    data: {
      categories: ["Design", "Build"],
      series: [
        { name: "Start", values: [start, "2026-02-01"] as unknown as number[] },
        { name: "End", values: ["2026-03-01", "2026-04-01"] as unknown as number[] },
      ],
    },
  });
  const read = regexInputs(() => void buildChart(plan("Jan ".repeat(5000))), CAP);
  expect(read).toEqual([]);
  expect(buildChart(plan("2026-01-01")).nodes.some((n) => n.name === "bar-0")).toBe(true);
});
