/**
 * A round log or crash record as the archive's readers may take it: its lists are lists and hold only objects. A record cut short or
 * edited by hand can have anything inside a sound top level, and one odd value must cost that value and not the whole report.
 */
const isObject = (v) => v !== null && typeof v === "object" && !Array.isArray(v);
const objectsOf = (v) => (Array.isArray(v) ? v.filter(isObject) : undefined);

/** `log` with every list its readers walk made sound, or null when it is no object at all. */
export function soundRound(log) {
  if (!isObject(log)) return null;
  const out = { ...log };
  for (const key of ["findings", "steps"]) if (key in out) out[key] = objectsOf(out[key]);
  if ("trace" in out)
    out.trace = isObject(out.trace)
      ? { ...out.trace, ...("entries" in out.trace ? { entries: objectsOf(out.trace.entries) } : {}) }
      : undefined;
  if ("deck" in out)
    out.deck = isObject(out.deck)
      ? {
          ...out.deck,
          ...("inventory" in out.deck ? { inventory: objectsOf(out.deck.inventory) } : {}),
          ...("newSlides" in out.deck
            ? { newSlides: Array.isArray(out.deck.newSlides) ? out.deck.newSlides : undefined }
            : {}),
        }
      : undefined;
  return out;
}
