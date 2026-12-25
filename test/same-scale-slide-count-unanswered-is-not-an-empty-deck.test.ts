// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";
import { $, bootPane, sleep } from "./helpers/pane-boot";

/**
 * A SLIDE COUNT THE HOST NEVER ANSWERED IS NOT AN EMPTY DECK.
 *
 * The deck scan paged over `0..count`, so an unanswered count read nothing and the scan looked complete: Same scale said "needs at
 * least two value-axis charts in the deck" over a deck it had not looked at. The scan now says it could not tell, and Same scale
 * says to try again and that nothing was changed.
 */
afterEach(() => {
  faults.slideCountUnanswered = false;
});

describe("Same scale when the host does not say how many slides there are", () => {
  it("says it could not see the deck, not that the deck has too few charts", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    faults.slideCountUnanswered = true;
    $("same-scale").click();
    await sleep(800);
    const said = $("host-note").textContent ?? "";
    expect(said).not.toMatch(/at least two value-axis charts/);
    expect(said).toMatch(/would not say how many slides the deck has.*Try again; nothing was changed/);
  }, 30000);
});
