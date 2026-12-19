// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { AGENDA_MAX_CHAPTERS, buildAgendaScene } from "../src/core/agenda";
import { agendaChapters, agendaDroppedCount } from "../src/taskpane/agenda-ui";

/**
 * An agenda builds one scene per chapter, each of n rows, so an unbounded paste was n^2 nodes
 * (2000 lines 8M nodes, 5000 a heap out-of-memory). The cap bounds it.
 */
function fill(n: number): void {
  document.body.innerHTML = '<textarea id="agenda-chapters"></textarea>';
  (document.getElementById("agenda-chapters") as HTMLTextAreaElement).value = Array.from(
    { length: n },
    (_, i) => `Chapter ${i}`,
  ).join("\n");
}

describe("agenda chapter cap", () => {
  it("keeps at most the cap from a huge paste and counts the lines left out", () => {
    fill(50_000);
    expect(agendaChapters().length).toBe(AGENDA_MAX_CHAPTERS);
    expect(agendaChapters()[0]).toBe("Chapter 0");
    expect(agendaDroppedCount()).toBe(50_000 - AGENDA_MAX_CHAPTERS);
  });

  it("drops nothing at or under the cap", () => {
    fill(AGENDA_MAX_CHAPTERS);
    expect(agendaChapters().length).toBe(AGENDA_MAX_CHAPTERS);
    expect(agendaDroppedCount()).toBe(0);
  });

  it("the scene builder draws at most the cap rows, so n scenes cost n * cap nodes", () => {
    const chapters = Array.from({ length: 5000 }, (_, i) => `C${i}`);
    const scene = buildAgendaScene(chapters, { highlight: 0 });
    const rows = scene.nodes.filter((n) => n.name?.startsWith("agenda-num-"));
    expect(rows.length).toBe(AGENDA_MAX_CHAPTERS);
  });
});
