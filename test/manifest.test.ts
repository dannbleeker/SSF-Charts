import { describe, expect, it } from "vitest";
import { createHash } from "node:crypto";
import { readFileSync } from "fs";
import { fileURLToPath } from "url";
// @ts-expect-error — plain .mjs tools with no types. The rules live THERE so the
// weekly published-install sweep and this test cannot drift apart.
import { checkManifest, urlsIn } from "../scripts/manifest-rules.mjs";
// @ts-expect-error — as above.
import { MANIFEST_PATH } from "../scripts/round.mjs";
// @ts-expect-error — as above.
import { judgePublished, reportBody } from "../scripts/check-published-install.mjs";

/**
 * The manifests, checked offline against the rules that matter.
 *
 * CI runs Microsoft's own `office-addin-manifest validate` in a job of its own,
 * and that is the authority. This is not a second copy of it: it pins the small
 * number of rules whose violation this project has actually met, so they cannot
 * come back when the validator is unreachable — which is not hypothetical. The
 * validator calls a Microsoft SERVICE, so it cannot run in a sandbox with no
 * route to it, and for the whole life of this repo that meant the manifests were
 * never validated at all.
 *
 * The first thing the CI job found on its first run: `<Version>0.1.0</Version>`.
 * "Manifest Version Too Low: The manifest has unsupported version number less
 * than 1.0" — an error, on all four manifests, since the day they were written.
 * It passed every test in this repo, because nothing here had ever looked.
 */
const MANIFESTS = ["manifest.xml", "manifest-excel.xml", "manifest-prod.xml", "manifest-excel-prod.xml"];

const read = (name: string) => readFileSync(fileURLToPath(new URL(`../${name}`, import.meta.url)), "utf8");

describe("the add-in manifests", () => {
  // The rules live in `scripts/manifest-rules.mjs` because a SECOND caller needs
  // them: the file a user downloads is not this file, and the two have diverged
  // twice. See `scripts/check-published-install.mjs`.
  it.each(MANIFESTS)("%s satisfies every rule this project has been bitten by", (name) => {
    expect(checkManifest(read(name), name)).toEqual([]);
  });

  /**
   * ALL FOUR CARRY THE SAME `<Version>`, and this is a cross-manifest rule so it
   * cannot live in `manifest-rules.mjs`, which checks one file at a time.
   *
   * Two hazards, both met on 2026-09-13. The first: `<Version>` sat at 1.0.0.0
   * across v0.4.0, v0.5.0 and v0.6.0 while the manifests themselves changed —
   * and a centrally-deployed or sideloaded add-in refreshes on the strength of
   * that number, so a changed manifest can go on serving the cached one. The
   * second, within a minute of fixing the first: the PowerPoint pair was bumped
   * to 1.0.1.0 and the Excel pair was left behind, because the two have
   * separate source files and only one was edited.
   *
   * The first came back after v0.6.1: two descriptions and a button's name changed
   * under 1.0.1.0, with the rule standing in `manifest.xml` for anyone to read. So
   * what each version said is recorded here, and a manifest that says something
   * else needs a new one.
   */
  it("carry one version, and a new one whenever what they say changes", () => {
    const versions = MANIFESTS.map((name) => /<Version>([\d.]+)<\/Version>/.exec(read(name))?.[1]);
    expect(new Set(versions).size, versions.join(", ")).toBe(1);
    const said = MANIFESTS.map((name) =>
      read(name)
        .split("<!--")
        .map((part, i) => (i ? part.slice(part.indexOf("-->") + 3) : part))
        .join("")
        .replace(/<Version>.*<\/Version>/, "")
        .replace(/\s+/g, " "),
    ).join("\n");
    const now = { version: versions[0], says: createHash("sha256").update(said).digest("hex").slice(0, 16) };
    expect(now, "the manifests changed: give all five a higher <Version> and record it here").toEqual({
      version: "1.0.2.0",
      says: "64c6fb0a18c4695e",
    });
  });

  /**
   * THE README HAS TO STATE THE FLOOR THE MANIFEST ACTUALLY ASKS FOR.
   *
   * It is the first thing a user reads and the only place most will look before
   * trying to install. On 2026-09-13 it said **1.4+** in two passages — "Windows
   * 2207+, Mac 16.62+" — while the shipped manifests asked for 1.10. That tells
   * someone on Office 2021 the add-in works when it will not even appear in
   * **My Add-ins**, which is the worst kind of wrong: silent, and blamed on the
   * product.
   *
   * Nothing read the README before this, which is exactly why it drifted
   * through two floor raises in one day.
   */
  it("keeps the README's stated PowerPointApi floor equal to the manifest's", () => {
    const floor = /<Set\s+Name="PowerPointApi"\s+MinVersion="([\d.]+)"/.exec(read("manifest.xml"))?.[1];
    const readme = read("README.md");
    const claims = [...readme.matchAll(/PowerPointApi\s+\*{0,2}(\d+\.\d+)\+/g)].map((m) => m[1]);
    expect(claims.length, "README no longer states a PowerPointApi floor at all").toBeGreaterThan(0);
    for (const claimed of claims) {
      expect(
        claimed,
        `README claims PowerPointApi ${claimed}+ but manifest.xml requires ${floor}. A user reads the ` +
          `README and installs; the manifest decides whether they can. Update both together.`,
      ).toBe(floor);
    }
  });

  /**
   * THE MANUAL AND THE PUBLISHING RUNBOOK HAVE TO STATE IT TOO (r3-53).
   *
   * The test above read the README alone, so when the floor went 1.4 -> 1.10 on
   * 2026-09-13 the README was corrected and guarded and the other two kept
   * saying "Windows 2207+, Mac 16.62+, PowerPointApi 1.4+" and "most missing
   * capabilities degrade gracefully" for six weeks, through dozens of edits to
   * the manual. The manual is what a user opens after the README, and it told
   * a reader on Windows 2512 that the add-in would work; the manifest then
   * refused it, which the user blames on the product.
   *
   * The pattern is the README's: a `PowerPointApi N.N+` is a CLAIM about the
   * floor, and every claim must equal the manifest's. A finer set named without
   * a plus ("grouping needs 1.8") is a fact about the API, not a floor.
   */
  it.each(["docs/MANUAL.md", "docs/PUBLISHING.md"])(
    "keeps %s's stated PowerPointApi floor equal to the manifest's",
    (doc) => {
      const floor = /<Set\s+Name="PowerPointApi"\s+MinVersion="([\d.]+)"/.exec(read("manifest.xml"))?.[1];
      const text = read(doc);
      const claims = [...text.matchAll(/PowerPointApi\s+\*{0,2}(\d+\.\d+)\+/g)].map((m) => m[1]);
      expect(claims.length, `${doc} no longer states a PowerPointApi floor at all`).toBeGreaterThan(0);
      for (const claimed of claims) {
        expect(claimed, `${doc} claims PowerPointApi ${claimed}+ but manifest.xml requires ${floor}.`).toBe(floor);
      }
    },
  );

  it.each(["README.md", "docs/MANUAL.md"])("does not give %s's reader the builds of the old floor", (doc) => {
    // 2207 and 16.62 are where PowerPointApi 1.4 began; the floor is 2601 and 16.105.
    expect(read(doc)).not.toMatch(/Windows\s+2207|Mac\s+16\.62/);
  });

  it("gives all four manifests the same version, so a bump cannot land on half of them", () => {
    const versions = Object.fromEntries(
      MANIFESTS.map((name) => [name, /<Version>([^<]+)<\/Version>/.exec(read(name))?.[1]]),
    );
    const distinct = [...new Set(Object.values(versions))];
    expect(distinct, `the manifests disagree about the version: ${JSON.stringify(versions)}`).toHaveLength(1);
  });

  /**
   * THE FLOOR IS 1.10 BECAUSE BELOW IT NINE SHIPPED CHARTS LOSE THEIR SUBJECT.
   *
   * Raised 1.4 -> 1.8 -> 1.10 on 2026-09-13. 1.8 is where `Shape.group` and
   * `canInsertPicture` arrive, so below it a chart lands as ~40 loose shapes
   * with nothing said about it. 1.10 is where `Shape.rotation` arrives, and
   * without it `addWedgeFan` and the arrowhead case trace and return nothing:
   * 18 of the 123 shipped showcase charts lose ink and 9 lose their subject
   * entirely. `test/below-1-10-census.test.ts` re-derives that rather than
   * citing it, which is how the published figure was caught at 8.
   *
   * THE FLOOR IS ALSO THE ONLY PLATFORM LEVER, and this part reads backwards.
   * An add-in cannot be scoped by platform — `<Host Name="Presentation" />` is
   * web + Windows + Mac + iPad as one unit — and Partner Center derives the
   * certified platform list from this Requirements block (office-js#6658).
   * Certification policy 1120.3: "Add-ins must work across all platforms that
   * support methods defined in the Requirements element". So lowering the floor
   * does not hedge, it ENLARGES what must be certified. At 1.8 the only hosts
   * that could install AND lack rotation were Mac 16.96-16.104, which made the
   * picture fallback Mac-only code on the one platform never measured.
   *
   * The temptation is to lower it for reach. Measured against Microsoft's
   * update history on 2026-09-13, there is no reach to win: every serviced
   * Microsoft 365 channel and retail Office 2024 sit on 2606-2608 against the
   * 2601 that 1.10 needs, and Mac is on 16.112.4 against 16.105. What a lower
   * floor buys is volume-licensed/LTSC (capped at 1.5) and iPad (capped at
   * 1.1), neither of which can ever be updated into a working state.
   *
   * This pins the number to the argument. Change both together or neither.
   */
  it("does not let the PowerPointApi floor slip below the version that draws every chart whole", () => {
    for (const name of ["manifest.xml", "manifest-prod.xml"]) {
      const xml = read(name);
      const floor = /<Set\s+Name="PowerPointApi"\s+MinVersion="([\d.]+)"/.exec(xml)?.[1];
      expect(floor, `${name}: no PowerPointApi requirement at all`).toBeDefined();
      const [major, minor] = String(floor).split(".").map(Number);
      expect(
        major > 1 || minor >= 10,
        `${name}: PowerPointApi floor is ${floor}. Below 1.10 there is no Shape.rotation, so 9 of the ` +
          `123 shipped charts lose their subject; below 1.8 there is no Shape.group either and a chart ` +
          `arrives as loose shapes. Lowering this also ENLARGES the platform set Microsoft certifies — ` +
          `see the comment in manifest.xml.`,
      ).toBe(true);
    }
  });

  it("would catch each of those rules being broken", () => {
    // The rules are only worth importing if they can still fail. Every branch
    // below is a thing this repo has actually shipped or nearly shipped.
    const good = read("manifest-prod.xml");
    // "Manifest Version Too Low" — an error on all four manifests since the day
    // they were written, found by Microsoft's validator on its first CI run.
    expect(
      checkManifest(good.replace(/<Version>[^<]+<\/Version>/, "<Version>0.1.0</Version>"), "manifest-prod.xml"),
    ).toEqual([expect.stringContaining("below 1.0")]);
    // A changed GUID is a different add-in: every sideload orphaned.
    expect(
      checkManifest(
        good.replace(/<Id>[^<]+<\/Id>/, "<Id>00000000-0000-0000-0000-000000000000</Id>"),
        "manifest-prod.xml",
      ),
    ).toEqual([expect.stringContaining("orphaned")]);
    // A prod manifest can be perfectly CURRENT and full of localhost, if the
    // rewrite in build-manifest.mjs ever stops matching.
    expect(
      checkManifest(good.replace("ssf-chart.struktureretsundfornuft.dk", "localhost:3000"), "manifest-prod.xml"),
    ).toEqual([expect.stringContaining("localhost")]);
    expect(checkManifest("<html>not a manifest</html>", "manifest-prod.xml")).toEqual([
      expect.stringContaining("not an Office add-in manifest"),
    ]);
  });
});

/**
 * The install path the README hands a user, which nothing else here can see.
 *
 * Every other gate in this repo reads the working tree. A user downloads the
 * asset attached to the latest RELEASE, and those two have now diverged twice —
 * v0.1.0 shipped the dev manifests, and v0.3.0 shipped the `<Version>0.1.0</Version>`
 * that Microsoft's validator rejects, a fix that landed in the repo on
 * 2026-08-06 and has still reached nobody.
 *
 * The network half runs weekly in `quality-sweep.yml`. This is the half that
 * decides what it found, and it is the half that was missing: a byte comparison,
 * not just a rules check, because the release was VALID when it was cut and went
 * stale when main moved past it.
 */
describe("the published install path", () => {
  const committed = read("manifest-prod.xml");

  it("passes when the release carries exactly what is committed", () => {
    expect(judgePublished([{ name: "manifest-prod.xml", published: committed, committed }])).toEqual([]);
    // Line endings alone are not a finding — a release asset that has been
    // through a checkout elsewhere can differ by \r, and crying wolf about that
    // trains the reader to ignore this check inside a fortnight.
    const crlf = committed.replace(/\n/g, "\r\n");
    expect(judgePublished([{ name: "manifest-prod.xml", published: crlf, committed }])).toEqual([]);
  });

  it("says so when the release is missing the file the README names", () => {
    // v0.1.0, verbatim: the only documented install path was a 404 for twelve
    // days while release.yml sat correct and un-run.
    expect(judgePublished([{ name: "manifest-prod.xml", published: null, committed }])).toEqual([
      expect.stringContaining("not in the latest release"),
    ]);
  });

  it("says so when main has moved past the release", () => {
    // The live case, and the one a rules check alone cannot see: the published
    // manifest is a perfectly well-formed manifest. It is just the OLD one.
    const stale = committed.replace(/<Version>[^<]+<\/Version>/, "<Version>1.0.0.1</Version>");
    const problems = judgePublished([{ name: "manifest-prod.xml", published: stale, committed }]);
    expect(problems).toEqual([expect.stringContaining("NOT the committed one")]);
    expect(problems[0]).toContain("Cut a release");
  });

  it("reports a published manifest Office would reject, whatever main says", () => {
    const rejected = committed.replace(/<Version>[^<]+<\/Version>/, "<Version>0.1.0</Version>");
    const problems = judgePublished([{ name: "manifest-prod.xml", published: rejected, committed }]);
    expect(problems.some((p: string) => p.includes("below 1.0"))).toBe(true);
  });

  it("never reads a clean sweep as a broken one", () => {
    expect(reportBody([], "v9.9.9")).toContain("sound");
    expect(reportBody(["something"], "v0.3.0")).toContain("v0.3.0");
    expect(reportBody(["something"], "v0.3.0")).toContain("Cut a release");
  });
});

/**
 * Which URLs the sweep will actually go and fetch.
 *
 * The first version filtered namespaces with `u.includes("schemas.microsoft.com")`,
 * and CodeQL failed the PR for it — `js/incomplete-url-substring-sanitization`,
 * high. The consequence here is not an injection: it is that any real URL
 * carrying that string anywhere would be silently excused from being checked,
 * which is the sanitiser deciding what the checker gets to look at.
 */
describe("the URLs a manifest asks the host to fetch", () => {
  it("drops namespaces by hostname, and is not fooled by one in a query string", () => {
    // Asserted on HOSTNAMES, not substrings — CodeQL flags a substring test
    // against a URL wherever it appears, and it is right to: the assertion would
    // pass for a host that merely carries the string. Same rule as the code.
    const hosts = urlsIn(read("manifest-prod.xml")).map((u: string) => new URL(u).hostname);
    expect(hosts).not.toContain("schemas.microsoft.com");
    expect(hosts).toContain("ssf-chart.struktureretsundfornuft.dk");
    // The substring test excused this one. It is a real host and must be checked.
    expect(urlsIn('"https://evil.example/x?ref=schemas.microsoft.com"')).toEqual([
      "https://evil.example/x?ref=schemas.microsoft.com",
    ]);
    // And a subdomain is not the namespace host either.
    expect(urlsIn('"https://schemas.microsoft.com.evil.example/x"')).toEqual([
      "https://schemas.microsoft.com.evil.example/x",
    ]);
  });
});

/**
 * THE TESTING SECTION AND THE MANIFESTS HAVE TO MOVE TOGETHER.
 *
 * The Automation tab's first half is the round-loop harness, and every published
 * build has shipped it to every user. `TESTING_UI_NEEDS_OPT_IN` in
 * `src/taskpane/app.ts` can hide it — but the SAME section is how `round.mjs`
 * drives a round: it clicks `Probe, then self-test` and waits on
 * `Download run log`, both by name, in the accessibility tree that `hidden`
 * removes them from.
 *
 * So flipping that constant without giving the driver a manifest that opts back
 * in does not fail loudly. It ends the round loop, quietly, and the next person
 * to notice is whoever wonders why no round has been archived in a week. That is
 * this repo's most-repeated defect — the fix that reached all but one call site
 * — and this is the test that refuses to let it happen again.
 */
describe("hiding the test harness from a published add-in", () => {
  const appSrc = read("src/taskpane/app.ts");
  const paneHtml = read("src/taskpane/taskpane.html");
  const optIn = /const TESTING_UI_NEEDS_OPT_IN = (true|false);/.exec(appSrc)?.[1];

  it("keeps the switch where a reader can find it", () => {
    expect(optIn, "`TESTING_UI_NEEDS_OPT_IN` is gone or no longer a plain boolean literal").toBeDefined();
  });

  it("targets a section that actually exists", () => {
    // The gate hides `#testing-section`. Rename the id in the HTML and the gate
    // silently stops hiding anything — a published add-in would then ship the
    // harness while this file claimed otherwise.
    expect(appSrc, "the gate no longer names the section it hides").toContain('getElementById("testing-section")');
    expect(paneHtml, "the section the gate hides is not in the pane").toContain('id="testing-section"');
    // And it must be the block that holds the harness, not some other section.
    const at = paneHtml.indexOf('id="testing-section"');
    expect(paneHtml.slice(at, at + 400), "`#testing-section` is not the Testing block").toContain("<h2>Testing</h2>");
  });

  it("turns the verbose-trace toggle off, not merely out of sight", () => {
    // THE TRAP THE FIRST DRAFT OF THIS GATE SHIPPED. `#demo-trace` lives inside
    // `#testing-section`, ships `checked`, and `wireInsert` reads it at boot to
    // call `setTracing(true)` — which reaches `enableExtendedErrorLogging`.
    // `hidden` takes an element out of the accessibility tree; it does not
    // uncheck a checkbox. So hiding the section on its own would leave verbose
    // tracing running for every user with its only switch invisible.
    expect(paneHtml, "the toggle is no longer inside the gated section — re-check this gate").toMatch(
      /id="testing-section"[\s\S]*id="demo-trace"/,
    );
    const gate = /if \(TESTING_UI_NEEDS_OPT_IN[\s\S]*?\n\}/.exec(appSrc)?.[0] ?? "";
    /**
     * COMMENTS STRIPPED BEFORE MATCHING, and this one was caught the hard way.
     *
     * Commenting the line out — `// setTracing(false);` — left both assertions
     * below green, because the text is still in the block. The gate's OWN
     * comments name both symbols too: the block explains at length why
     * unchecking `#demo-trace` and calling `setTracing(false)` are two different
     * things. So this guard was reading the postmortem and reporting the fix.
     *
     * The same strip, for the same reason, is in `pane-state.test.ts`'s
     * one-note detector and `test/helpers/module-source.ts`. Verified by
     * commenting each line out and watching this fail, 2026-09-29.
     */
    const gateCode = gate
      .split(/\/\*[\s\S]*?\*\//)
      .join("")
      .split("\n")
      .map((l) => l.replace(/\/\/.*$/, ""))
      .join("\n");
    expect(gateCode, "the gate does not uncheck the trace toggle").toContain('getElementById("demo-trace")');
    expect(gateCode, "the gate does not stop tracing that has already started").toContain("setTracing(false)");
  });

  it("requires a harness manifest the moment the switch is flipped", () => {
    if (optIn !== "true") {
      // Not flipped: the harness is visible to everyone, which is today's
      // behaviour and the driver works. Nothing to require.
      expect(optIn).toBe("false");
      return;
    }
    // Flipped: THE MANIFEST THE DRIVER ACTUALLY SIDELOADS must ask for the pane
    // with the opt-in, or no round can be driven against the deployment ever
    // again.
    //
    // "Does at least one manifest carry it" was the first thing written here and
    // it is the weaker question: it passes while `round.mjs` points at
    // `manifest-prod.xml`, which is precisely the arrangement that kills the
    // loop. So the driver's own choice is asked instead.
    // `manifest-harness.xml` is deliberately not in `MANIFESTS` — it is
    // GENERATED, and `test/build-manifest-harness.test.ts` owns its properties.
    const driverManifest = MANIFEST_PATH.split("/").pop() ?? "";
    expect(
      driverManifest,
      "TESTING_UI_NEEDS_OPT_IN is true and `round.mjs` sideloads a manifest that is not the harness one — " +
        "the round loop cannot reach `Probe, then self-test` and will stop without saying so",
    ).toBe("manifest-harness.xml");
    expect(
      /taskpane\.html\?[^"<]*harness=1/.test(read(driverManifest)),
      `TESTING_UI_NEEDS_OPT_IN is true but ${driverManifest} does not open the pane with \`?harness=1\` — ` +
        "the round loop cannot reach `Probe, then self-test` and will stop without saying so",
    ).toBe(true);
    // And the manifest a USER installs must NOT carry it, or nothing was gained.
    expect(
      /taskpane\.html\?[^"<]*harness=1/.test(read("manifest-prod.xml")),
      "the production manifest opts INTO the harness, so users still get it",
    ).toBe(false);
  });
});
