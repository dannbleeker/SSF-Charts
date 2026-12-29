// @vitest-environment jsdom
import { readdirSync, readFileSync } from "node:fs";
import ts from "typescript";
import { afterEach, describe, expect, it } from "vitest";
import { scanGap, type DeckScan } from "../src/render/deck-scan";
import { joinSentences } from "../src/render/host-deadline";
import { eachSaid, say, sayCount } from "../src/render/said";
import { SeveralChartsSelected } from "../src/render/several-charts";
import { EN, errorLine, inPaneLanguage, localizePane, registerLanguage, type StringKey } from "../src/taskpane/i18n";

/**
 * The layer that talks to PowerPoint writes sentences a person reads, and knows nothing of the pane's catalogue. They go through
 * `say` and `sayCount` (`src/render/said.ts`), and the pane finds them again to say them in its own language.
 */
const files = readdirSync("src/render")
  .filter((f) => f.endsWith(".ts"))
  .map((f) => ts.createSourceFile(f, readFileSync(`src/render/${f}`, "utf8"), ts.ScriptTarget.Latest, true));

/** Errors that only a trace or a log ever prints, or that the caller catches and puts in its own words. */
const NOT_FOR_A_PERSON = [
  /^the slide named for the chart is not in the deck/, // caught by `insertSceneIntoSlide`, which draws on the selected slide
  /^ooxml: /,
  /^no chart's tag could be queued$/,
  /^the chart's (shapes|tags) /,
  // The insert draws on the selected slide instead, and says that.
  /^the slide the chart was being drawn on is no longer in the deck$/,
  /^the host would not resolve the slide$/,
  /^this host has no insertSlidesFromBase64$/,
  /^Stopped\.$/,
  /^no answer in /,
  /^(getFileAsync|slice) failed$/,
];
const PROBES = /probe|experiments/;

function walk(visit: (n: ts.Node, file: ts.SourceFile) => void) {
  for (const f of files) {
    const go = (n: ts.Node) => {
      visit(n, f);
      ts.forEachChild(n, go);
    };
    go(f);
  }
}

describe("the sentences of the render layer", () => {
  it("are all in the pane's catalogue", () => {
    const consts = new Map<string, string>();
    walk((n) => {
      if (ts.isVariableDeclaration(n) && n.initializer && ts.isStringLiteralLike(n.initializer))
        consts.set(n.name.getText(), n.initializer.text);
    });
    const missing: string[] = [];
    let seen = 0;
    walk((n, f) => {
      if (!ts.isCallExpression(n) || f.fileName === "said.ts") return;
      const fn = n.expression.getText();
      const texts = fn === "say" ? [n.arguments[0]] : fn === "sayCount" ? [n.arguments[1], n.arguments[2]] : [];
      for (const a of texts) {
        seen++;
        const text = ts.isStringLiteralLike(a) ? a.text : consts.get(a.getText());
        if (text === undefined || !(text in EN)) missing.push(`${f.fileName}: ${text ?? a.getText()}`);
      }
    });
    expect(missing).toEqual([]);
    expect(seen).toBeGreaterThan(30);
  });

  it("are what an error is thrown with, unless no person reads it", () => {
    const bare: string[] = [];
    walk((n, f) => {
      if (PROBES.test(f.fileName) || !ts.isNewExpression(n) || n.expression.getText() !== "Error") return;
      const a = n.arguments?.[0];
      if (!a || !(ts.isStringLiteralLike(a) || ts.isTemplateExpression(a))) return;
      const text = ts.isStringLiteralLike(a) ? a.text : a.head.text;
      if (!NOT_FOR_A_PERSON.some((r) => r.test(text))) bare.push(`${f.fileName}: ${text}`);
    });
    expect(bare).toEqual([]);
  });
});

describe("the pane in another language", () => {
  afterEach(() => localizePane("en"));
  const mark = () => {
    const dict = Object.fromEntries(Object.keys(EN).map((k) => [k, `<${k}>`])) as Record<StringKey, string>;
    registerLanguage("xx", dict);
    localizePane("xx");
  };

  it("says a refused read, a stall and the sentences joined to them", () => {
    mark();
    expect(errorLine(new SeveralChartsSelected(3))).toBe(
      "<3 charts are selected, and this works on one. Select one chart and try again.>",
    );
    const stalled = say("PowerPoint did not respond while {what} ({seconds}s)", { what: "adding slides", seconds: 45 });
    const left = say("No shape from the failed draw remains on the slide.");
    expect(errorLine(new Error(joinSentences(stalled, left)))).toBe(
      "<PowerPoint did not respond while adding slides (45s)>. <No shape from the failed draw remains on the slide.>",
    );
    expect(errorLine(new Error("the host's own words"))).toBe("the host's own words");
  });

  it("says what a scan missed", () => {
    mark();
    const scan = { slides: 4, unread: 1, short: 0, tagsUnread: 2, nested: [], overBudget: 0 } as unknown as DeckScan;
    expect(inPaneLanguage(scanGap(scan))).toBe(
      "<1 of 4 slides would not answer>; <2 shapes would not say whether they are charts>",
    );
  });
});

describe("say", () => {
  it("fills a placeholder once, so a title that holds one stays as it is", () => {
    expect(say('slide {slide} "{title}"', { slide: 2, title: "{slide}" })).toBe('slide 2 "{slide}"');
    expect(sayCount(1, "1 slide", "{n} slides")).toBe("1 slide");
    expect(sayCount(0, "1 slide", "{n} slides")).toBe("0 slides");
  });

  it("finds a sentence inside a longer message, and remembers only the last ones", () => {
    const first = say("the very first sentence");
    for (let i = 0; i < 200; i++) say("sentence {i}.", { i });
    expect(eachSaid(first, () => "changed")).toBe(first);
    expect(eachSaid("a sentence 199. b", (text) => `[${text}]`)).toBe("a [sentence {i}.] b");
  });
});
