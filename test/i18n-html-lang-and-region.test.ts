// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { EN, localizePane, registerLanguage, t, type StringKey } from "../src/taskpane/i18n";

const dictOf = (tag: string) =>
  Object.fromEntries((Object.keys(EN) as StringKey[]).map((k) => [k, `${tag}<${k}>`])) as Record<StringKey, string>;

describe("localizePane sets <html lang> and finds a dictionary by region", () => {
  it("sets <html lang> to the language applied, and back to en when none matches", () => {
    registerLanguage("da", dictOf("da"));
    document.documentElement.lang = "en";
    localizePane("da-DK");
    expect(document.documentElement.lang).toBe("da");
    expect(t("Other")).toBe("da<Other>");
    localizePane("ja-JP");
    expect(document.documentElement.lang).toBe("en");
    expect(t("Other")).toBe("Other");
    localizePane(undefined);
    expect(document.documentElement.lang).toBe("en");
  });

  it("prefers the full tag (case-insensitive, _ as -) over the primary subtag", () => {
    registerLanguage("pt", dictOf("pt"));
    registerLanguage("pt-BR", dictOf("pt-BR"));
    registerLanguage("zh-TW", dictOf("zh-TW"));
    localizePane("pt_br");
    expect(t("Other")).toBe("pt-BR<Other>");
    expect(document.documentElement.lang).toBe("pt-br");
    localizePane("pt-PT");
    expect(t("Other")).toBe("pt<Other>");
    expect(document.documentElement.lang).toBe("pt");
    localizePane("zh-TW");
    expect(t("Other")).toBe("zh-TW<Other>");
    localizePane("zh-CN");
    expect(t("Other")).toBe("Other");
    expect(document.documentElement.lang).toBe("en");
  });

  it("nb and nn find a no dictionary, and no finds nb or nn", () => {
    registerLanguage("no", dictOf("no"));
    for (const tag of ["nb-NO", "nn-NO", "nb", "no-NO"]) {
      localizePane(tag);
      expect(t("Other"), tag).toBe("no<Other>");
      expect(document.documentElement.lang, tag).toBe("no");
    }
    registerLanguage("nb", dictOf("nb"));
    localizePane("no");
    expect(t("Other")).toBe("no<Other>");
    localizePane("nn-NO");
    expect(t("Other")).toBe("no<Other>");
    localizePane("nb-NO");
    expect(t("Other")).toBe("nb<Other>");
  });
});
