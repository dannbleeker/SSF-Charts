import { expect, it } from "vitest";
import { normalizeConfig } from "../src/core/chart";
import { sampleConfig } from "../src/core/samples";
import type { ChartConfig } from "../src/core/types";

// Text where an object belongs was read one character at a time, at every build: two million took up to eight seconds.
it.each(["decorations", "labelOffsets"] as const)("%s that is text or a list is read as none", (part) => {
  for (const given of ["x".repeat(2_000_000), ["a"], 5]) {
    const cfg = { ...sampleConfig("clustered"), [part]: given } as unknown as ChartConfig;
    expect(normalizeConfig(cfg)[part]).toBeUndefined();
  }
});
