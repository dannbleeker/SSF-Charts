import { readdirSync, readFileSync } from "node:fs";
import ts from "typescript";
import { expect, it } from "vitest";
import { EN } from "../src/taskpane/i18n";

/**
 * `note` and `t` find a sentence in the catalogue by its English text, and one that is not there is never translated: a sentence split in
 * two for one caller was left whole at another. The renderer's own sentences have the same test.
 */
const SAYS = new Set(["note", "noteOf", "t", "noteUntilEdit", "noteAboutBox", "noteAboutBoxUntilEdit", "dropNote"]);
/** The panels only a developer opens. */
const NOT_FOR_A_PERSON = /selftest|harness|i18n|crashlog/;

/** The sentences an argument can be: a text, or either of two. */
const texts = (n: ts.Expression): string[] =>
  ts.isStringLiteralLike(n) ? [n.text] : ts.isConditionalExpression(n) ? [n.whenTrue, n.whenFalse].flatMap(texts) : [];

it("every sentence the pane says is a key of the catalogue", () => {
  const missing: string[] = [];
  let seen = 0;
  for (const f of readdirSync("src/taskpane").filter((name) => name.endsWith(".ts") && !NOT_FOR_A_PERSON.test(name))) {
    const go = (n: ts.Node) => {
      if (ts.isCallExpression(n) && SAYS.has(n.expression.getText()) && n.arguments[0])
        for (const text of texts(n.arguments[0]).filter(Boolean)) {
          seen++;
          if (!(text in EN)) missing.push(`${f}: ${text}`);
        }
      ts.forEachChild(n, go);
    };
    go(ts.createSourceFile(f, readFileSync(`src/taskpane/${f}`, "utf8"), ts.ScriptTarget.Latest, true));
  }
  expect(missing).toEqual([]);
  expect(seen).toBeGreaterThan(100);
});
