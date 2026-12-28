import { readFileSync, readdirSync, statSync } from "node:fs";
import { join } from "node:path";
import { pathToFileURL } from "node:url";
import { describe, expect, it, vi } from "vitest";
import { parseDateToken } from "../src/core/format";
import { xmlText } from "../src/render/svg";

/**
 * No regex lookbehind anywhere in `src/`.
 *
 * Safari 16.3 and older cannot PARSE one. A regular-expression literal is read when the script is, so a single
 * lookbehind in the bundle is a SyntaxError that stops the whole pane on an older Mac, not one feature. Vite's default
 * build target is Safari 16.4, so the build does not lower it and nothing else would notice.
 *
 * Seven lookbehinds were replaced: six in `src/`, and one in `skill/scripts/pptx-paint.mjs`, which the bundle takes in (found by
 * looking in the built bundle, not the source). Each pair below keeps the OLD pattern next to the NEW one the source now holds (and
 * reads the source to prove it still does), and compares them over every string an alphabet builds up to a length, and
 * over seeded random long ones. A lookbehind is spelled `(?<` followed by `=` or `!`; named groups (`(?<name>`) are fine.
 */
const files = (dir: string): string[] =>
  readdirSync(dir).flatMap((n) => {
    const p = join(dir, n);
    return statSync(p).isDirectory() ? files(p) : [p];
  });
const read = (p: string) => readFileSync(p, "utf8");

describe("src/ and the skill script it bundles", () => {
  it("hold no lookbehind, in a literal or in a string handed to RegExp", () => {
    // `skill/scripts/pptx-paint.mjs` is imported by `src/render/pptx-deck.ts`, so it is in the bundle.
    const found = [...files("src"), ...files("skill/scripts")]
      .filter((f) => /\.(ts|js|mjs|html|css)$/.test(f))
      .flatMap((f) =>
        read(f)
          .split("\n")
          .map((line, i) => ({ at: `${f}:${i + 1}`, line }))
          .filter(({ line }) => /\(\?<[=!]/.test(line))
          .map(({ at }) => at),
      );
    expect(found).toEqual([]);
  });

  // A group name used twice in one pattern, even in two alternatives, is new in Chrome 125, Safari 17 and Node 24 and a SyntaxError before
  // them. `WORD_DATES` held one: every test file failed on CI's Node 22 while Node 24 at the desk ran them all, and an older Mac or
  // WebView would have had no pane. So it is judged by the pattern's text, never by whether this engine takes it.
  const twice = (source: string): boolean => {
    const names = [...source.matchAll(/\(\?<([A-Za-z_$][\w$]*)>/g)].map((m) => m[1]);
    return new Set(names).size < names.length;
  };

  it("use no group name twice in one pattern that is built when a module loads", async () => {
    const seen: string[] = [];
    const Real = RegExp;
    const Spy: RegExpConstructor = new Proxy(Real, {
      construct(target, args, self): object {
        seen.push(String(args[0] instanceof Real ? args[0].source : args[0]));
        return Reflect.construct(target, args, self === Spy ? target : self);
      },
    });
    vi.resetModules();
    vi.stubGlobal("RegExp", Spy);
    try {
      for (const f of files("src/core").filter((n) => n.endsWith(".ts") && !n.endsWith(".d.ts")))
        await import(/* @vite-ignore */ pathToFileURL(f).href);
    } finally {
      vi.unstubAllGlobals();
      vi.resetModules();
    }
    expect(
      seen.some((p) => p.includes("(?<mon>")),
      "the date patterns were not seen being built",
    ).toBe(true);
    expect(seen.filter(twice)).toEqual([]);
  });

  it("use no group name twice in one literal", () => {
    const found = [...files("src"), ...files("skill/scripts")]
      .filter((f) => /\.(ts|js|mjs)$/.test(f))
      .flatMap((f) =>
        [...read(f).matchAll(/\/(?![*/])(?:[^\\/[\n]|\\.|\[(?:[^\]\\\n]|\\.)*\])+\/[a-z]*/g)].map((m) => m[0]),
      )
      .filter(twice);
    expect(found).toEqual([]);
    expect(twice("(?<y>a)|(?<y>b)") && !twice("(?<y>a)|(?<z>b)")).toBe(true);
  });
});

function* strings(alpha: string[], maxLen: number): Generator<string> {
  yield "";
  for (let len = 1; len <= maxLen; len++) {
    const total = alpha.length ** len;
    for (let n = 0; n < total; n++) {
      let x = n;
      let s = "";
      for (let i = 0; i < len; i++) {
        s += alpha[x % alpha.length];
        x = Math.floor(x / alpha.length);
      }
      yield s;
    }
  }
}
function* randoms(alpha: string[], count: number, maxLen: number): Generator<string> {
  let seed = 20261223;
  const next = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0;
    return seed / 4294967296;
  };
  for (let i = 0; i < count; i++) {
    let s = "";
    for (let j = 1 + Math.floor(next() * maxLen); j > 0; j--) s += alpha[Math.floor(next() * alpha.length)];
    yield s;
  }
}
function* both(alpha: string[], exhaustive: number, count: number, maxLen: number) {
  yield* strings(alpha, exhaustive);
  yield* randoms(alpha, count, maxLen);
}

describe("format.ts: a date shape inside a token", () => {
  const OLD = /(?<!\d)\d{1,2}([./-]|\s) ?\d{1,2}\1 ?(?:\d{4}|\d{2})(?!\d)/;
  const NEW = /(?:^|\D)\d{1,2}([./-]|\s) ?\d{1,2}\1 ?(?:\d{4}|\d{2})(?!\d)/;
  it("the source holds the new pattern", () => {
    expect(read("src/core/format.ts")).toContain(`const EMBEDDED_NUMBER_DATE = ${String(NEW)};`);
  });
  it("answers like the old one on every string of 1 2 0 . / - space a up to 7, and 200,000 long ones", () => {
    let n = 0;
    for (const s of both(["1", "2", "0", ".", "/", "-", " ", "a"], 7, 200_000, 24)) {
      n++;
      if (OLD.test(s) !== NEW.test(s)) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(2_000_000);
  });
  it("still refuses a date shape inside a longer token, and still reads a day beside a word", () => {
    expect(parseDateToken("x 03/01/2026 and more")).toBeNull();
    expect(parseDateToken("1203/01/2026 and more")).toBeNull();
    expect(parseDateToken("03/01/2026 Mon")).toBeNull();
    // Controls, the same before the change: a month-word date, and a lone number beside a word.
    expect(parseDateToken("5 Jan 2026")).toBe(20458);
    expect(parseDateToken("Jan 5, 2026")).toBe(20458);
    expect(parseDateToken("15 Jan")).toBe(11337);
  });
});

describe("format.ts: the one number of one or two digits in a token that names its month", () => {
  const OLD = (t: string) => ((m) => (m && m.length === 1 ? m[0] : undefined))(t.match(/(?<!\d)\d{1,2}(?!\d)/g));
  const NEW = (t: string) =>
    ((m) => (m.length === 1 ? m[0] : undefined))((t.match(/\d+/g) ?? []).filter((run) => run.length <= 2));
  it("the source holds the new expression", () => {
    expect(read("src/core/format.ts")).toContain(
      "((m) => (m.length === 1 ? m[0] : undefined))((t.match(/\\d+/g) ?? []).filter((run) => run.length <= 2))",
    );
  });
  it("picks the same number as the old one, always", () => {
    let n = 0;
    for (const s of both(["1", "2", "0", " ", "-", "a", "٣"], 6, 200_000, 24)) {
      n++;
      if (OLD(s) !== NEW(s)) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(300_000);
  });
});

describe("cell-text.ts: a bare d or dd in a number format", () => {
  const OLD = /(?<!d)d{1,2}(?!d)/;
  const NEW = /(?:^|[^d])d{1,2}(?!d)/;
  it("the source holds the new pattern", () => {
    expect(read("src/excel/cell-text.ts")).toContain(`if (${String(NEW)}.test(pattern)`);
  });
  it("answers like the old one on every string of d m y / \\ space up to 8", () => {
    let n = 0;
    for (const s of both(["d", "m", "y", "/", "\\", " ", '"'], 8, 100_000, 24)) {
      n++;
      if (OLD.test(s) !== NEW.test(s)) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(2_000_000);
  });
});

describe("svg.ts: what XML cannot hold", () => {
  /* eslint-disable no-control-regex -- the old pattern, control characters and all */
  const OLD =
    /[\u0000-\u0008\u000B\u000C\u000E-\u001F\uFFFE\uFFFF]|[\uD800-\uDBFF](?![\uDC00-\uDFFF])|(?<![\uD800-\uDBFF])[\uDC00-\uDFFF]/g;
  /* eslint-enable no-control-regex */
  it("the source holds the new pattern", () => {
    expect(read("src/render/svg.ts")).toContain(
      "/([\\uD800-\\uDBFF][\\uDC00-\\uDFFF])|[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]|[\\uD800-\\uDFFF]/g",
    );
  });
  it("drops what the old pattern dropped and keeps what it kept, for every arrangement", () => {
    const alpha = ["\uD83D", "\uDE00", "\uD800", "\uDBFF", "\uDC00", "\uDFFF", "a", "\u000B", "￾", "\u0009"];
    let n = 0;
    for (const s of both(alpha, 6, 200_000, 30)) {
      n++;
      if (xmlText(s) !== s.replace(OLD, "")) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(1_000_000);
    expect(xmlText("😀 a\uD83D b\uDE00 c\u000B")).toBe("😀 a b c");
  });
});

describe("skill/scripts/pptx-paint.mjs: the same XML filter, in the file that ships standalone", () => {
  it("holds the new pattern and drops what svg.ts drops", async () => {
    const paint = (await import("../skill/scripts/pptx-paint.mjs")) as { xmlText: (s: string) => string };
    expect(read("skill/scripts/pptx-paint.mjs")).toContain(
      "/([\\uD800-\\uDBFF][\\uDC00-\\uDFFF])|[\\u0000-\\u0008\\u000B\\u000C\\u000E-\\u001F\\uFFFE\\uFFFF]|[\\uD800-\\uDFFF]/g",
    );
    const alpha = ["\uD83D", "\uDE00", "\uD800", "\uDC00", "\uDFFF", "a", "\u000B", "\uFFFE"];
    let n = 0;
    for (const s of both(alpha, 5, 100_000, 30)) {
      n++;
      if (paint.xmlText(s) !== xmlText(s)) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(100_000);
  });
});

describe("sheet-formula-shift.ts: a cell reference not glued to a letter, digit, $ or point", () => {
  const REF = "(\\$?)([A-Za-z]{1,3})(\\$?)([0-9]{1,4})(?![0-9])";
  // What the old code did with a match: the whole thing, or nothing when the character before blocked it.
  const OLD_ONE = new RegExp(`(?<![A-Za-z0-9$.])${REF}(?:\\s*:\\s*${REF})?(?!\\()`, "g");
  const NEW_ONE = new RegExp(`(^|[^A-Za-z0-9$.])${REF}(?:\\s*:\\s*${REF})?(?!\\()`, "g");
  const OLD_PLAIN = new RegExp(`(?<![A-Za-z0-9$.])${REF}`, "g");
  const NEW_PLAIN = new RegExp(`(^|[^A-Za-z0-9$.])${REF}`, "g");
  /** Every match as [start of the reference, the reference's text, its groups]. */
  const oldMatches = (re: RegExp, s: string) =>
    [...s.matchAll(re)].map((m) => [m.index, m[0], ...m.slice(1)].join("|"));
  const newMatches = (re: RegExp, s: string) =>
    [...s.matchAll(re)].map((m) => [m.index! + m[1].length, m[0].slice(m[1].length), ...m.slice(2)].join("|"));
  it("the source holds the new patterns", () => {
    const src = read("src/taskpane/sheet-formula-shift.ts");
    expect(src).toContain('const BEFORE_REF = "(^|[^A-Za-z0-9$.])";');
    expect(src).toContain("`${BEFORE_REF}(\\\\$?)([A-Za-z]{1,3})(\\\\$?)([0-9]{1,4})(?![0-9])`");
    expect(src).toContain("`${BEFORE_REF}${ref}(?:\\\\s*:\\\\s*${ref})?(?!\\\\()`");
  });
  it("finds the same references, at the same places, with the same parts, in every formula text", () => {
    const alpha = ["A", "b", "AB", "ABCD", "$", ".", "1", "9", "12345", "(", ")", ":", "+", " ", "x", "é", "\n"];
    let n = 0;
    for (const s of both(alpha, 4, 100_000, 12)) {
      n++;
      if (newMatches(NEW_PLAIN, s).join("\n") !== oldMatches(OLD_PLAIN, s).join("\n"))
        throw new Error(JSON.stringify(s));
      if (newMatches(NEW_ONE, s).join("\n") !== oldMatches(OLD_ONE, s).join("\n")) throw new Error(JSON.stringify(s));
    }
    expect(n).toBeGreaterThan(150_000);
  });
});
