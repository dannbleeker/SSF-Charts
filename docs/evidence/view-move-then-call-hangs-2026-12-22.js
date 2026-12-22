/**
 * Does PowerPoint for the web answer a call made straight after the view or the selection has moved?
 *
 * Run inside PowerPoint for the web with the SSF Charts pane's frame reachable, on a throwaway deck of two slides (the first
 * with a few shapes), once per sequence of steps:
 *   playwright-cli -s=<session> run-code --filename=docs/evidence/view-move-then-call-hangs-2026-12-22.js
 * after replacing the last argument of `p.evaluate` (marked OPS) by the sequence (a JSON array of strings, as the notation in the .json names them). Each step is its
 * own `PowerPoint.run` and is given 25 s; the first step that does not answer ends the sequence. The pane is only the page the
 * calls are made from: nothing the add-in draws is involved.
 * Answers of 2026-12-22: view-move-then-call-hangs-2026-12-22.json.
 */
// eslint-disable-next-line @typescript-eslint/no-unused-expressions -- the CLI evaluates this file as one expression
async (page) => {
  const t = page.context().pages().slice(-1)[0];
  const p = t.frames().find((x) => /ssf-chart\./.test(x.url()));
  if (!p) return "no pane";
  return await p.evaluate(async (ops) => {
    const out = [];
    const run = async (name, fn, ms = 25000) => {
      const s = performance.now();
      const v = await Promise.race([PowerPoint.run(fn).catch((e) => "THREW " + String(e.message).slice(0, 60)), new Promise((z) => setTimeout(() => z("HANG"), ms))]);
      out.push(name + " " + Math.round(performance.now() - s) + "ms " + JSON.stringify(v));
      return v !== "HANG";
    };
    const list = async (c) => { const x = c.presentation.slides.getItemAt(0).shapes; x.load("items/id,items/name"); const n = c.presentation.slides.getItemAt(0).shapes.getCount(); await c.sync(); let l; try { l = x.items.length; } catch { l = "hollow"; } return { list: l, count: n.value }; };
    for (const op of ops) {
      const [k, a] = op.split(":");
      let ok = true;
      if (k === "sel") ok = await run(op, async (c) => { const s = c.presentation.slides; s.load("items/id"); await c.sync(); c.presentation.setSelectedSlides([s.items[+a].id]); await c.sync(); return "ok"; });
      if (k === "shape") ok = await run(op, async (c) => { const x = c.presentation.slides.getItemAt(0); x.shapes.load("items/id"); await c.sync(); x.setSelectedShapes([x.shapes.items[+a].id]); await c.sync(); return "ok"; });
      if (k === "none") ok = await run(op, async (c) => { c.presentation.slides.getItemAt(0).setSelectedShapes([]); await c.sync(); return "ok"; });
      if (k === "which") ok = await run(op, async (c) => { const s = c.presentation.getSelectedSlides(); s.load("items/id"); await c.sync(); return s.items.map((x) => x.id); });
      if (k === "list") ok = await run(op, list);
      if (k === "wait") await new Promise((z) => setTimeout(z, +a));
      if (k === "draw") ok = await run(op, async (c) => { const x = c.presentation.slides.getItemAt(0).shapes; for (let i = 0; i < +a; i++) { const h = x.addGeometricShape("Rectangle", { left: 500 + (i % 10) * 20, top: 400 + Math.floor(i / 10) * 20, width: 18, height: 18 }); h.name = "probe"; h.load("id"); } await c.sync(); return "ok"; });
      if (k === "clean") ok = await run(op, async (c) => { const x = c.presentation.slides.getItemAt(0).shapes; x.load("items/id,items/name"); await c.sync(); const m = x.items.filter((h) => h.name === "probe"); m.forEach((h) => h.delete()); const y = c.presentation.slides.getItemAt(0).shapes; y.load("items/id"); const n = c.presentation.slides.getItemAt(0).shapes.getCount(); await c.sync(); let l; try { l = y.items.length; } catch { l = "hollow"; } return { deleted: m.length, list: l, count: n.value }; });
      if (!ok) break;
    }
    return JSON.stringify(out);
  }, ["which", "list"]); // OPS: replace this array by the sequence to run
}
