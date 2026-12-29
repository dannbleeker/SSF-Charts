/**
 * The files of the clone a tool runs from. Asked here and not written out in each tool: a path to one clone sends every other clone's
 * tools to that clone's browser and manifest.
 */
import { fileURLToPath } from "node:url";

/** The browser is found by the folder it was opened from: this clone's, as in `scripts/pw.sh`. */
export const SESSION_DIR = process.env.PW_SESSION_DIR ?? fileURLToPath(new URL("../.pw-session", import.meta.url));

/** The manifest the round driver sideloads, with forward slashes, as the browser tool takes it. */
export const HARNESS_MANIFEST =
  process.env.PW_MANIFEST ?? fileURLToPath(new URL("../manifest-harness.xml", import.meta.url)).replace(/\\/g, "/");
