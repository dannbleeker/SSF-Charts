import { sceneToSvg } from "../render/svg";
import { canInsertPicture, marksThisHostWillDrop, wantsAutoPicture } from "../render/powerpoint";
import type { ChartConfig } from "../core/types";
import type { Scene } from "../core/scene";
import { estimateOfficeShapes } from "../core/scene";
import { $ } from "./dom";
import { t } from "./i18n";
import { rasterSize } from "./raster-size";
import { PICTURE_PREF_KEY, setNewChartPicturePref, state } from "./pane-state";
import { renderPreview } from "./preview";

/**
 * Turning a drawn scene into the picture an insert may send instead of shapes,
 * and deciding when it should: the browser rasteriser, its bounded wrapper, and
 * `chartPicture`, the one question every write path asks before it draws.
 */

/**
 * Rasterize a scene to a bare base64 PNG for `InsertOptions.pictureBase64`.
 *
 * Deliberately **transparent** — no background is painted. Shapes mode drops the
 * chart's ink straight onto the real slide with no background rect at all (see
 * `canvasColor`), so painting one here would make image mode land an opaque
 * white box over a themed or dark slide. Transparency is what keeps the two
 * modes visually interchangeable, which is the whole promise of the flag.
 *
 * The `download-png` handler below does the same SVG→Image→canvas dance but ends
 * in `toBlob` for a file download; this one ends in `toDataURL` because Office.js
 * wants base64. The shared middle is three lines, and factoring it would couple
 * an export button to the insert path for no real gain.
 *
 * Resolves with the payload after the comma; rejects on a decode failure, a
 * missing 2D context, or a `toDataURL` that hands back something that isn't a
 * PNG data URI (jsdom returns null). The caller degrades to native shapes.
 */
export function rasterizeScene(scene: Scene): Promise<string> {
  const svg = sceneToSvg(scene);
  return new Promise<string>((resolve, reject) => {
    const url = URL.createObjectURL(new Blob([svg], { type: "image/svg+xml" }));
    const img = new Image();
    img.onload = () => {
      try {
        const canvas = document.createElement("canvas");
        // 2x the point size (a point-for-pixel PNG looks fuzzy once a slide is zoomed), capped.
        const size = rasterSize(scene);
        canvas.width = size.width;
        canvas.height = size.height;
        const ctx = canvas.getContext("2d");
        if (!ctx) throw new Error("no 2d canvas context");
        ctx.scale(size.scale, size.scale);
        ctx.drawImage(img, 0, 0, scene.width, scene.height);
        const uri = canvas.toDataURL("image/png");
        if (!uri || !uri.startsWith("data:image/png")) throw new Error("canvas could not encode a PNG");
        resolve(uri.slice(uri.indexOf(",") + 1));
      } catch (err) {
        reject(err instanceof Error ? err : new Error(String(err)));
      } finally {
        URL.revokeObjectURL(url);
      }
    };
    img.onerror = () => {
      URL.revokeObjectURL(url);
      reject(new Error("the browser could not decode the chart SVG"));
    };
    img.src = url;
  });
}

/**
 * A picture for a scene this host cannot draw, or null when it can draw it.
 *
 * SHARED, because ELEMENTS need it too and they do not go through
 * `chartPicture` at all — they call `insertSceneIntoSlide` directly. That is
 * where the marks in question actually live: a Harvey ball is a wedge at every
 * fraction between 1% and 99% (0% and 100% are ellipses and survive, so exactly
 * the informative range is lost), and a table `[up]`/`[down]` cell is an
 * arrowhead. Shipping this on the chart path alone would have left the two
 * element kinds that need it most silently dropping their glyphs.
 */
export async function pictureForUndrawableMarks(scene: Scene): Promise<{ png?: string; warn: string } | null> {
  const dropped = marksThisHostWillDrop(scene);
  if (!dropped.nodes) return null;
  const missing = dropped.what.join(" and ");
  if (!canInsertPicture())
    return {
      warn: t(
        "This PowerPoint cannot draw {missing}, and cannot insert a picture either (that needs PowerPointApi 1.8). Drawing it as shapes — {missing} will be missing.",
        { missing },
      ),
    };
  const png = await boundedRaster(scene);
  return png
    ? {
        png,
        warn: t(
          "This PowerPoint cannot draw {missing} — that needs a newer Office (PowerPointApi 1.10). Inserted as a picture so it is complete; it stays an image here.",
          { missing },
        ),
      }
    : {
        warn: t(
          "This PowerPoint cannot draw {missing}, and it could not be turned into a picture either. Drawing it as shapes — {missing} will be missing.",
          { missing },
        ),
      };
}

/**
 * The picture payload for one insert, plus the reason there isn't one.
 *
 * `warn` is returned rather than noted here on purpose: every insert path posts
 * `phaseNote` as its first act, which would immediately overwrite a note posted
 * before the insert. The caller notes it AFTER the insert resolves, where it
 * survives — and where it counts as this action's settlement, so `guard` leaves
 * it standing instead of closing with "Done."
 */
export async function chartPicture(cfg: ChartConfig, scene: Scene): Promise<{ png?: string; warn?: string }> {
  /**
   * MARKS THIS HOST CANNOT DRAW — asked before density, because this one is
   * about the chart being WRONG rather than about the host being slow.
   *
   * Below PowerPointApi 1.10 a wedge and an arrowhead each trace and draw
   * nothing, so a pie inserts as four labels around empty space. 18 of the 123
   * shipped charts lose ink there and 8 lose their subject outright.
   *
   * DELIBERATELY NOT `wantsAutoPicture`, and the difference is the whole point:
   * that one gates on `web`, because density is what kills PowerPoint on the
   * WEB. This is the opposite host — the web reports 1.10 and never reaches
   * here, while desktop, Mac and every volume-licensed build never have it.
   * Sharing the predicate would have made this dead code on the only hosts it
   * exists for.
   *
   * A picture is the whole chart, correct, on a host that cannot draw it. The
   * message says what would have been missing and does NOT offer Explode:
   * exploding is the door back to the broken version, which is the mistake
   * `doExplode`'s own comment records the product having made once already.
   */
  if (cfg.render !== "image") {
    const undrawable = await pictureForUndrawableMarks(scene);
    if (undrawable) return undrawable;
  }

  // A chart nobody asked to rasterize, on the one host that cannot survive
  // drawing it. The densest kinds are far past what PowerPoint on the web will
  // take as shapes — violin 253, area 176, tile map 122, waffle 103 — and the
  // budget below is the same number the demo deck has always used to decide a
  // chart "too dense for this host". It used to skip those and stamp a
  // placeholder; drawing a picture is strictly better than not drawing.
  const shapes = estimateOfficeShapes(scene);
  if (
    wantsAutoPicture(shapes, {
      web: isWebHost(),
      canPicture: canInsertPicture(),
      alreadyPicture: cfg.render === "image",
    })
  ) {
    // Bounded, like every other rasterize on a rescue path. A canvas that
    // never fires `onload` does not throw and does not resolve — it simply
    // stops, and an unbounded await here hung Insert, Same Scale and the JSON
    // batch insert forever: buttons disabled, no error, no way out but
    // reloading the pane. Same Scale awaits one of these per chart, so a
    // single wedged decode froze the whole deck's operation.
    const png = await boundedRaster(scene);
    if (png)
      return {
        png,
        /**
         * THIS USED TO PROMISE SOMETHING THE PRODUCT THEN REFUSED.
         *
         * It read: `Inserted as a picture; "Explode to native shapes" turns it
         * back.` And `doExplode`, reached by the button that sentence names,
         * asks `wantsAutoPicture` with THE SAME ARGUMENTS as the branch you are
         * reading — and on the web answers "so it stays a picture. Open it on
         * the desktop app to explode it, or make the chart simpler."
         *
         * One predicate, two contradictory promises. Being told the door back
         * exists and then finding it locked is worse than never being offered
         * it, and it is the exact complaint a rival markets this whole category
         * against: "a colleague asks you to just tweak the Q3 bar, and there's
         * nothing to tweak."
         *
         * What is TRUE is better than what was promised, and was never said:
         * the picture carries the chart's config tag, so this pane can still
         * load it, change its data and restyle it. Only the conversion to
         * native SHAPES needs a host that can draw them.
         */
        warn: t(
          "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it went in as a picture. You can still edit it here: select it and this pane reloads its data. Turning it into native shapes needs the desktop app.",
          { shapes },
        ),
      };
    // The rescue itself failed. Drawing the shapes anyway is still better than
    // refusing the user's chart, but this is precisely the case the budget
    // exists to intercept — so say so instead of silently doing the dangerous
    // thing. It used to fall through with no message at all.
    return {
      warn: t(
        "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, and it could not be turned into a picture either. Drawing it as shapes; if PowerPoint stops responding, that is why.",
        { shapes },
      ),
    };
  }
  if (cfg.render !== "image") return {};
  if (!canInsertPicture()) {
    return {
      warn: t("This PowerPoint can't insert pictures (needs PowerPointApi 1.8) — inserted native shapes instead."),
    };
  }
  const png = await boundedRaster(scene);
  if (png) return { png };
  console.warn("PC-IMG-RASTER could not rasterize the chart in the browser.");
  return { warn: t("Couldn't rasterise the chart — inserted native shapes instead.") };
}

/**
 * Rasterize, or give up. A canvas that never fires `onload` would otherwise
 * hang a run at the exact moment it is trying to rescue one.
 */
export function boundedRaster(scene: Scene): Promise<string | undefined> {
  return Promise.race([
    rasterizeScene(scene),
    new Promise<undefined>((resolve) => setTimeout(() => resolve(undefined), 8_000)),
  ]).catch(() => undefined);
}

/** True when the add-in is running inside PowerPoint on the web. */
export function isWebHost(): boolean {
  try {
    return Office.context?.diagnostics?.platform === Office.PlatformType.OfficeOnline;
  } catch {
    return false;
  }
}

/** Wire the "Insert as picture" checkbox. Called once, at boot. */
export function wirePicturePreference(): void {
  // The picture/shapes choice changes nothing about the SCENE, so the preview
  // looks the same — it always shows the vector chart. What it changes is what the
  // next insert hands PowerPoint, and with a chart loaded that is an EDIT like any
  // other: it goes through `renderPreview`, which is what arms Auto-update. (It
  // used to touch state and nothing else, so a ticked Auto-update never pushed it.)
  $("render-image").addEventListener("change", () => {
    state.renderImage = ($("render-image") as HTMLInputElement).checked;
    renderPreview();
    // THE STANDING PREFERENCE IS ABOUT NEW CHARTS, and it is only changed from a
    // pane that has none loaded. With a chart open the box shows THAT chart's
    // `render` — a fact about it, not a wish about the next chart — and writing it
    // here made one picture-mode chart turn every later new chart into a picture.
    if (state.editTarget) return;
    setNewChartPicturePref(state.renderImage);
    // REMEMBERED, so it is a preference rather than something to re-tick on every
    // chart. It seeds a NEW chart only — see `PICTURE_PREF_KEY`.
    //
    // Wrapped, because a browser with storage blocked must not take the pane down
    // over a checkbox. Failing to remember the choice is a small loss; failing to
    // make it is not.
    try {
      localStorage.setItem(PICTURE_PREF_KEY, state.renderImage ? "1" : "0");
    } catch {
      /* a pane that cannot remember still works */
    }
  });
}
