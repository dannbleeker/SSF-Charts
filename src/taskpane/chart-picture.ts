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

/** Turning a drawn scene into the picture an insert may send instead of shapes, and deciding when it should (`chartPicture`). */

/**
 * Rasterize a scene to a bare base64 PNG for `InsertOptions.pictureBase64`.
 * Deliberately **transparent**: shapes mode paints no background either, so an opaque one here would land a white box on a themed or
 * dark slide. Resolves with the payload after the comma; rejects on a decode failure, a missing 2D context, or a `toDataURL` that is
 * not a PNG data URI (jsdom returns null). The caller degrades to native shapes.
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
 * A picture for a scene this host cannot draw, or null when it can draw it. A Harvey ball is a wedge at every fraction from 1% to 99%
 * (0% and 100% are ellipses and survive), and a table `[up]`/`[down]` cell is an arrowhead.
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

/** `editNote`: what can still be done with a chart that went in as a picture. True of one whose settings are on it, so it is said only of those (`rescueStands`). */
export interface ChartPicture {
  png?: string;
  warn?: string;
  editNote?: string;
}

/** Whether a chart went in as a picture in the shapes' stead AND can be edited or exploded later: the host took the picture and kept the settings. */
export const rescueStands = (pic: ChartPicture, landed: { lost?: unknown; pictureRefused?: unknown }): boolean =>
  !!pic.warn && !!pic.png && !landed.lost && !landed.pictureRefused;

/**
 * The picture payload for one insert, plus the reason there isn't one. `warn` is returned, not noted here: every insert path posts
 * `phaseNote` first, which would overwrite an earlier note. The caller notes it AFTER the insert, where it survives and counts as
 * that action's settlement, so `guard` leaves it standing instead of closing with "Done."
 */
export async function chartPicture(cfg: ChartConfig, scene: Scene): Promise<ChartPicture> {
  // MARKS THIS HOST CANNOT DRAW, asked before density because the chart would be WRONG, not slow. Below PowerPointApi 1.10 a wedge
  // and an arrowhead draw nothing (a pie inserts as labels round empty space). Deliberately not `wantsAutoPicture`, which gates
  // on `web`: a desktop host can lack these marks too. The manifests require 1.10, so on every host that installs the add-in this
  // finds nothing to do; kept as `canRotate` is. The message does not offer Explode, which would rebuild the chart without them.
  if (cfg.render !== "image") {
    const undrawable = await pictureForUndrawableMarks(scene);
    if (undrawable) return undrawable;
  }

  // A chart nobody asked to rasterize, on the one host that cannot survive drawing it (PowerPoint on the web, past the demo deck's
  // shape budget): a picture is better than not drawing it.
  const shapes = estimateOfficeShapes(scene);
  if (
    wantsAutoPicture(shapes, {
      web: isWebHost(),
      canPicture: canInsertPicture(),
      alreadyPicture: cfg.render === "image",
    })
  ) {
    // Bounded: a canvas that never fires `onload` neither throws nor resolves, and an unbounded await hung Insert, Same Scale and the
    // JSON batch insert.
    const png = await boundedRaster(scene);
    if (png)
      return {
        png,
        // A picture still loads in this pane (it carries the config tag); only turning it into shapes needs the desktop app.
        warn: t(
          "That chart is {shapes} shapes — too many for PowerPoint on the web to draw, so it went in as a picture.",
          { shapes },
        ),
        editNote: t("You can still edit it in this pane. Turning it into native shapes needs the desktop app."),
      };
    // The rescue failed: draw the shapes anyway, but say so, because this is the case the budget exists to intercept.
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

/** Rasterize, or give up after 8 seconds: a canvas that never fires `onload` would otherwise hang the run it is rescuing. */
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
  $("render-image").closest("label")!.title = $("render-image-hint").textContent!.replace(/\s+/g, " ").trim();
  // The choice changes nothing about the scene (the preview always shows the vector chart) but changes what the next insert sends, so
  // with a chart loaded it is an edit: it goes through `renderPreview`, which arms Auto-update.
  $("render-image").addEventListener("change", () => {
    state.renderImage = ($("render-image") as HTMLInputElement).checked;
    renderPreview();
    // The standing preference is about NEW charts, so it changes only from a pane with none loaded: with a chart open the box shows
    // THAT chart's `render`.
    if (state.editTarget) return;
    setNewChartPicturePref(state.renderImage);
    // Remembered, and it seeds a NEW chart only (see `PICTURE_PREF_KEY`). Wrapped: storage may throw, and a checkbox must not take the
    // pane down.
    try {
      localStorage.setItem(PICTURE_PREF_KEY, state.renderImage ? "1" : "0");
    } catch {
      /* a pane that cannot remember still works */
    }
  });
}
