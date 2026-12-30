import { expect, it } from "vitest";
import { scanGap } from "../src/render/deck-scan";

it("names a slide once however many untitled charts of it sit inside your groups", () => {
  const said = scanGap({ charts: [], nested: [{ slide: 2 }, { slide: 2 }], unread: 0 } as never);
  expect(said.match(/slide 2/g)).toHaveLength(1);
  expect(said).toContain("2 charts were grouped by you");
});
