/**
 * Does a listing (and a shape count) queued BEHIND a delete, in the same sync, describe the slide after it?
 *
 * Run inside PowerPoint for the web with the SSF Charts pane's frame reachable, on a throwaway deck:
 *   playwright-cli -s=<session> run-code --filename=docs/evidence/same-sync-listing-after-delete.js
 * It adds its own small shapes to slide 1, deletes them again, and also asks whether a deleted shape's id is handed out
 * again, whether a shape binding survives grouping, and what type and fill an unfilled text shape reports.
 * Answers of 2026-12-22: same-sync-listing-after-delete-2026-12-22.json.
 */
// eslint-disable-next-line @typescript-eslint/no-unused-expressions -- the CLI evaluates this file as one expression
async (page) => {
  const t = page.context().pages().slice(-1)[0];
  const f = t.frames().find((f) => f.name() === "WacFrame_PowerPoint_0");
  const pane = () => t.frames().find((x) => /ssf-chart\.struktureretsundfornuft\.dk/.test(x.url()));
  if (!pane()) {
    const item = f.getByRole("menuitem", { name: "Insert chart", exact: true }).first();
    const btn = f.getByRole("button", { name: "Insert chart", exact: true }).last();
    if (await item.count()) await item.click({ timeout: 6000 }).catch(() => {});
    else await btn.click({ timeout: 6000 }).catch(() => {});
    for (let i = 0; i < 20 && !pane(); i++) await t.waitForTimeout(1500);
  }
  const p = pane();
  if (!p) return "no pane; frames " + t.frames().map((x) => x.url().split("?")[0]).join(" ");
  await t.waitForTimeout(6000);
  return await p.evaluate(async () => {
    const out = {};
    const step = async (name, fn) => {
      try {
        out[name] = await fn();
      } catch (e) {
        out[name] = "THREW " + String((e && e.message) || e).slice(0, 160);
      }
    };
    const S = (c) => c.presentation.slides.getItemAt(0).shapes;
    const add = (c, x, n) => {
      const s = S(c).addGeometricShape("Rectangle", { left: x, top: 420, width: 20, height: 20 });
      s.name = n;
      return s;
    };
    const fresh = () =>
      PowerPoint.run(async (c) => {
        const l = S(c);
        l.load("items/id,items/name,items/type");
        const n = S(c).getCount();
        await c.sync();
        return { ids: l.items.map((s) => s.id), names: l.items.map((s) => s.name), count: n.value };
      });
    out.support = ["1.3", "1.4", "1.5", "1.8", "1.9", "1.10"].map(
      (v) => v + ":" + Office.context.requirements.isSetSupported("PowerPointApi", v),
    );
    await step("start", fresh);
    const trial = (grouped) => async () => {
      const id = await PowerPoint.run(async (c) => {
        const a = [add(c, 10, "u1"), add(c, 40, "u2"), add(c, 70, "p1"), add(c, 100, "p2")];
        a.forEach((s) => s.load("id"));
        await c.sync();
        if (!grouped) return a[2].id;
        const g = S(c).addGroup([a[2], a[3]]);
        g.name = "ProbeGroup";
        g.load("id");
        const n = S(c).getCount();
        await c.sync();
        out.countSameSyncAsAddGroup = (out.countSameSyncAsAddGroup || []).concat(n.value);
        return g.id;
      });
      const pre = await fresh();
      const r = await PowerPoint.run(async (c) => {
        const before = S(c);
        before.load("items/id");
        const nBefore = S(c).getCount();
        const target = S(c).getItem(id);
        target.delete();
        const after = S(c);
        after.load("items/id");
        const nAfter = S(c).getCount();
        await c.sync();
        return {
          listQueuedBeforeDelete: before.items.length,
          holdsIt: before.items.some((s) => s.id === id),
          countQueuedBeforeDelete: nBefore.value,
          listQueuedAfterDelete: after.items.length,
          stillListed: after.items.some((s) => s.id === id),
          countQueuedAfterDelete: nAfter.value,
        };
      });
      const post = await fresh();
      return { id, preList: pre.ids.length, preCount: pre.count, ...r, postList: post.ids.length, postCount: post.count, goneLater: !post.ids.includes(id) };
    };
    for (let i = 0; i < 4; i++) await step("ungrouped" + i, trial(false));
    for (let i = 0; i < 4; i++) await step("grouped" + i, trial(true));
    await step("idReuse", async () => {
      const seen = [];
      for (let i = 0; i < 6; i++) {
        const id = await PowerPoint.run(async (c) => {
          const s = add(c, 200, "reuse");
          s.load("id");
          await c.sync();
          return s.id;
        });
        seen.push(id);
        await PowerPoint.run(async (c) => {
          S(c).getItem(id).delete();
          await c.sync();
        });
      }
      return seen;
    });
    await step("bindings", async () => {
      const r = {};
      const ids = await PowerPoint.run(async (c) => {
        const a = [add(c, 300, "b1"), add(c, 330, "b2")];
        a.forEach((s) => s.load("id"));
        await c.sync();
        c.presentation.bindings.add(a[0], "Shape", "ssf-probe-part");
        await c.sync();
        return a.map((s) => s.id);
      });
      const read = (key) =>
        PowerPoint.run(async (c) => {
          const s = c.presentation.bindings.getItem(key).getShape();
          s.load("id,name");
          await c.sync();
          return s.id + " " + s.name;
        }).catch((e) => "THREW " + String(e.message).slice(0, 100));
      r.shapeId = ids[0];
      r.readBack = await read("ssf-probe-part");
      r.groupId = await PowerPoint.run(async (c) => {
        const l = S(c);
        l.load("items/id");
        await c.sync();
        const g = S(c).addGroup(l.items.filter((s) => ids.includes(s.id)));
        g.name = "BoundGroup";
        g.load("id");
        c.presentation.bindings.add(g, "Shape", "ssf-probe-group");
        await c.sync();
        return g.id;
      });
      r.partAfterGrouping = await read("ssf-probe-part");
      r.groupReadBack = await read("ssf-probe-group");
      await PowerPoint.run(async (c) => {
        S(c).getItem(r.groupId).delete();
        await c.sync();
      });
      r.groupAfterDelete = await read("ssf-probe-group");
      r.cleanup = await PowerPoint.run(async (c) => {
        const b = c.presentation.bindings;
        b.load("items/id");
        await c.sync();
        const all = b.items.map((x) => x.id);
        b.items.filter((x) => /^ssf-probe/.test(x.id)).forEach((x) => x.delete());
        await c.sync();
        return all;
      }).catch((e) => "THREW " + String(e.message).slice(0, 100));
      return r;
    });
    await step("types", () =>
      PowerPoint.run(async (c) => {
        const tb = S(c).addTextBox("x", { left: 400, top: 420, width: 40, height: 20 });
        const nf = add(c, 450, "nf");
        nf.fill.clear();
        const sf = add(c, 480, "sf");
        sf.fill.setSolidColor("#ff0000");
        [tb, nf, sf].forEach((s) => (s.load("id,type"), s.fill.load("type")));
        await c.sync();
        const r = [tb, nf, sf].map((s) => s.type + "/" + s.fill.type);
        [tb, nf, sf].forEach((s) => s.delete());
        await c.sync();
        return r;
      }),
    );
    await step("tidy", () =>
      PowerPoint.run(async (c) => {
        const l = S(c);
        l.load("items/id,items/name");
        await c.sync();
        const mine = l.items.filter((s) => /^(u1|u2|p1|p2|b1|b2|reuse|nf|sf|ProbeGroup|BoundGroup)$/.test(s.name));
        mine.forEach((s) => s.delete());
        await c.sync();
        return mine.length;
      }),
    );
    await step("end", fresh);
    return JSON.stringify(out);
  });
}
