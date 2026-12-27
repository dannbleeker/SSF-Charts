/**
 * One host question, answered on demand from the pane, outside a round. Experiments touch no production
 * path; they are not scenarios (nothing asserts the product works) and not probes (a fixed scheduled sheet).
 *
 * Rules: every experiment gets its own scratch slide, given back on every path. A question that must be asked
 * on a real slide (the scratch slide misreports collections) names what the slide holds first, draws only
 * beside it, and takes back what it drew by id on every answer (`heldIds`). Answers use a fixed vocabulary so
 * runs compare; `detail` records what was actually observed.
 */
import { addScratchSlide, deleteSlideById, deleteShapesById, withProbeContext, type ProbeContext } from "./powerpoint";
import { trace } from "../core/trace";

export interface ExperimentResult {
  id: string;
  asks: string;
  /** A fixed word, so a run can be compared with the last one. */
  answer: string;
  /** What was actually seen — the half that survives a wrong vocabulary. */
  detail?: string;
  ms: number;
}

export interface Experiment {
  id: string;
  asks: string;
  /** Given a scratch slide it may use freely; it will be taken back afterwards. */
  run(slideId: string): Promise<{ answer: string; detail?: string }>;
}

/** How long one experiment may take before it counts as unanswered. */
const EXPERIMENT_BUDGET_MS = 20_000;

/** Read a property that may not be loaded. An unloaded read throws `PropertyNotLoaded` on a real host; that is an answer here, not a crash. */
const read = <T>(f: () => T): T | undefined => {
  try {
    return f();
  } catch {
    return undefined;
  }
};

/** A shape's id, when the host named it. */
const idOf = (s: unknown): string | undefined => {
  const id = read(() => (s as { id?: string }).id);
  return typeof id === "string" && id.length > 0 ? id : undefined;
};

/**
 * Ids of what the deck's first slide already holds, read BEFORE an experiment draws on it, or `undefined`
 * when the host would not list it.
 *
 * The first slide is the user's, so an experiment must tell its own shapes from theirs: grouping the slide's
 * whole collection would swallow the user's shapes and the tidy-up would delete them with the group.
 * `undefined` is not an empty slide (a collection the host did not populate would make every shape look like
 * the experiment's own), so an experiment that cannot say what was there first does not start.
 */
async function heldIds(ctx: ProbeContext, target: () => PowerPoint.Slide): Promise<Set<string> | undefined> {
  const before = target().shapes;
  before.load("items/id");
  await ctx.sync();
  const items = read(() => before.items);
  return items && new Set(items.map(idOf).filter((id): id is string => id !== undefined));
}

/** The answer an experiment gives when `heldIds` could not say what the slide held. */
const UNLISTED = {
  answer: "no-child-ids",
  detail:
    "the slide would not list what it already holds, so its own shapes could not be told from the new ones; nothing was drawn",
};

/** Of a re-read collection, only the shapes the slide did not hold before. */
const addedSince = <T>(items: T[] | undefined, had: Set<string>): T[] =>
  (items ?? []).filter((s) => {
    const id = idOf(s);
    return id !== undefined && !had.has(id);
  });

/** Delete what an experiment put on the user's slide, by id. Best-effort and silent: a failed tidy-up must not become the answer. */
const takeBack = async (slideId: string | undefined, ids: (string | undefined)[]): Promise<void> => {
  const named = ids.filter((id): id is string => id !== undefined);
  if (slideId && named.length) await deleteShapesById(slideId, named).catch(() => 0);
};

/**
 * Can a shape inside a group still be resolved by id off the slide? If so, a grouped chart can be updated in
 * place instead of redrawn. Asked with plain shapes, outside the drawing batch. The write matters as much as
 * the read: the update has to write through these proxies.
 */
const groupedChildById: Experiment = {
  id: "grouped-child-by-id",
  asks: "Can a shape inside a group still be resolved, and written to, by id off the slide?",
  async run(slideId) {
    return withProbeContext(slideId, EXPERIMENT_BUDGET_MS, async (ctx) => {
      // The deck's first slide, not the scratch slide: measured, the host names zero of three new shapes on a
      // scratch slide (by `load("id")`, by `.id` and by a collection read), so the question cannot be asked there.
      const target = () => ctx.slides.getItemAt(0);
      // Its id, captured once: the clean-up has to name the slide and a handle cannot be held across syncs.
      const named = target();
      named.load("id");
      await ctx.sync();
      const targetSlideId = read(() => (named as unknown as { id?: string }).id);
      const had = await heldIds(ctx, target);
      if (!had) return UNLISTED;
      const made = [0, 1, 2].map((n) =>
        target().shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
          left: 20 + n * 40,
          top: 20,
          width: 30,
          height: 30,
        }),
      );
      // No `load("id")` on the creation proxies: measured, the host then names zero of three, and `load()` is
      // what rewrites a creation proxy into `shapes.getItem(id)`, which the host refuses. A by-id lookup is
      // refused; a collection read is honoured, so ids come from a collection read below.
      await ctx.sync();
      let ids: string[] = [];
      let groupId: string | undefined;
      try {
        const collection = target().shapes;
        collection.load("items/id");
        await ctx.sync();
        // Only the shapes this drew: grouping the slide's whole collection would swallow the user's shapes.
        const members = addedSince(
          read(() => collection.items),
          had,
        );
        ids = members.map(idOf).filter((id): id is string => id !== undefined);
        if (ids.length < made.length) {
          return { answer: "no-child-ids", detail: `named ${ids.length} of ${made.length} before grouping` };
        }
        // Grouped from the collection read, not the creation proxies: a creation proxy rewritten to
        // `shapes.getItem(id)` is refused (`InvalidParam passed to GetItem(id)`, code 5010, errorLocation
        // `ShapeCollection.getItem`), so `addGroup` would throw before the question is put.
        let group;
        try {
          group = (target().shapes as unknown as { addGroup(shapes: unknown[]): PowerPoint.Shape }).addGroup(members);
          group.load("id");
          await ctx.sync();
        } catch (err) {
          return {
            answer: "no-group",
            detail: `grouping ${ids.length} shapes threw: ${String((err as { message?: string })?.message ?? err).slice(0, 140)}`,
          };
        }
        groupId = read(() => (group as unknown as { id?: string }).id);
        // The question: a fresh proxy by the child's pre-group id. Caught because a refusal here is the answer
        // (the host throws the same 5010 `GetItem(id)` error), not an experiment failure.
        let child;
        try {
          child = target().shapes.getItemOrNullObject(ids[0]);
          child.load("id");
          await ctx.sync();
        } catch (err) {
          return {
            answer: "refused-by-id",
            detail: `resolving child ${ids[0]} of group ${String(groupId)} threw: ${String((err as { message?: string })?.message ?? err).slice(0, 140)}`,
          };
        }
        const gone = read(() => (child as unknown as { isNullObject?: boolean }).isNullObject) === true;
        const back = read(() => (child as unknown as { id?: string }).id);
        if (gone || back !== ids[0]) {
          return {
            answer: gone ? "no-such-shape" : "unreadable",
            detail: `child ${ids[0]} of group ${String(groupId)} read back as ${String(back)}`,
          };
        }
        // Can it be written to? The update writes through these proxies.
        try {
          (child as unknown as { fill: { setSolidColor(c: string): void } }).fill.setSolidColor("FF0000");
          await ctx.sync();
          return { answer: "yes", detail: `child ${ids[0]} resolved and took a fill inside group ${String(groupId)}` };
        } catch (err) {
          return {
            answer: "reads-but-refuses-writes",
            detail: `child ${ids[0]} resolved; the write threw: ${String((err as { message?: string })?.message ?? err).slice(0, 120)}`,
          };
        }
      } finally {
        // On every answer: the group once there is one (deleting a group deletes its children), else the loose rectangles.
        await takeBack(targetSlideId, groupId ? [groupId] : ids);
      }
    });
  },
};

/**
 * Does a tag written on a real slide read back, and does writing it twice overwrite? `DEMO_SLOT_TAG` is
 * written onto slides and read back to find a demo slide's slot. The probe asks this on the scratch slide,
 * which misreports; this asks on a real slide and removes the tag afterwards.
 */
const slideTagRoundTrip: Experiment = {
  id: "slide-tag-round-trip",
  asks: "Does a tag written on a real slide read back, and does a second write overwrite it?",
  async run(slideId) {
    // Slideless (last argument true): this works on the deck's first slide, so the scratch slide's liveness check does not apply.
    return withProbeContext(
      slideId,
      EXPERIMENT_BUDGET_MS,
      async (ctx) => {
        const KEY = "POWERCHART_EXPERIMENT";
        const target = () => ctx.slides.getItemAt(0);
        const tags = () => (target() as unknown as { tags: { add(k: string, v: string): void } }).tags;
        tags().add(KEY, "first");
        await ctx.sync();
        tags().add(KEY, "second");
        await ctx.sync();
        const back = (
          target() as unknown as {
            tags: { getItemOrNullObject(k: string): { load(p: string): void; value?: string; isNullObject?: boolean } };
          }
        ).tags.getItemOrNullObject(KEY);
        back.load("value");
        await ctx.sync();
        const absent = read(() => back.isNullObject) === true;
        const value = read(() => back.value);
        // Best-effort tidy; never changes what this reports.
        try {
          (target() as unknown as { tags: { delete(k: string): void } }).tags.delete(KEY);
          await ctx.sync();
        } catch {
          /* a tag left behind is a nuisance only */
        }
        if (absent) return { answer: "no-such-tag", detail: "the write did not land on a real slide either" };
        if (value === "second") return { answer: "overwrites", detail: "second write replaced the first" };
        if (value === "first") return { answer: "keeps-first", detail: "the second write did not take" };
        return { answer: "unreadable", detail: `tag present, value read back as ${String(value)}` };
      },
      undefined,
      true,
    );
  },
};

/**
 * Can a group enumerate its children (`shape.group.shapes`) on a real slide? The probe asks this on the
 * scratch slide, which answers differently from a real one. If it enumerates, a grouped chart's update can
 * map its nodes instead of redrawing.
 */
const groupMembersOnRealSlide: Experiment = {
  id: "group-members-real-slide",
  asks: "Can a group enumerate its own children on a real slide?",
  async run(slideId) {
    return withProbeContext(
      slideId,
      EXPERIMENT_BUDGET_MS,
      async (ctx) => {
        const target = () => ctx.slides.getItemAt(0);
        const named = target();
        named.load("id");
        await ctx.sync();
        const targetSlideId = read(() => (named as unknown as { id?: string }).id);
        const had = await heldIds(ctx, target);
        if (!had) return UNLISTED;
        for (const n of [0, 1, 2]) {
          target().shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
            left: 20 + n * 40,
            top: 90,
            width: 30,
            height: 30,
          });
        }
        await ctx.sync();
        let drew: string[] = [];
        let groupId: string | undefined;
        try {
          const collection = target().shapes;
          collection.load("items/id");
          await ctx.sync();
          const members = addedSince(
            read(() => collection.items),
            had,
          );
          drew = members.map(idOf).filter((id): id is string => id !== undefined);
          if (members.length < 3)
            return { answer: "no-child-ids", detail: `slide listed ${members.length} new shapes of 3` };
          let group;
          try {
            group = (target().shapes as unknown as { addGroup(shapes: unknown[]): PowerPoint.Shape }).addGroup(members);
            group.load("id");
            await ctx.sync();
          } catch (err) {
            return { answer: "no-group", detail: String((err as { message?: string })?.message ?? err).slice(0, 140) };
          }
          groupId = read(() => (group as unknown as { id?: string }).id);
          // Asked as production asks it: `shape.group.shapes` loaded for `items/id`. No default values: every
          // path assigns both (the linter flags an unread default).
          let answer: string;
          let detail: string;
          try {
            const inner = (group as unknown as { group: { shapes: { load(p: string): void; items?: unknown[] } } })
              .group.shapes;
            inner.load("items/id");
            await ctx.sync();
            const kids = read(() => inner.items) ?? [];
            const withIds = kids
              .map((k) => read(() => (k as { id?: string }).id))
              .filter((id): id is string => typeof id === "string" && id.length > 0);
            // Three outcomes: listing children without naming them is a half answer, listing none is a flat refusal.
            answer = withIds.length ? "yes" : kids.length ? "listed-but-unnamed" : "empty";
            detail = `group ${String(groupId)} listed ${kids.length} child(ren), ${withIds.length} named`;
          } catch (err) {
            answer = "threw";
            detail = String((err as { message?: string })?.message ?? err).slice(0, 140);
          }
          return { answer, detail };
        } finally {
          // Every answer: a group that would not form leaves its rectangles loose on the slide.
          await takeBack(targetSlideId, groupId ? [groupId] : drew);
        }
      },
      undefined,
      true,
    );
  },
};

/**
 * Can a group enumerate its children through an aged proxy? The same enumeration as
 * `group-members-real-slide`, but on a group re-resolved by id off the slide, which is how the update
 * reaches a chart it did not just draw, rather than the proxy that created it.
 */
const groupMembersAgedProxy: Experiment = {
  id: "group-members-aged-proxy",
  asks: "Can a group enumerate its children through a proxy resolved later, not the one that made it?",
  async run(slideId) {
    return withProbeContext(
      slideId,
      EXPERIMENT_BUDGET_MS,
      async (ctx) => {
        const target = () => ctx.slides.getItemAt(0);
        const named = target();
        named.load("id");
        await ctx.sync();
        const targetSlideId = read(() => (named as unknown as { id?: string }).id);
        const had = await heldIds(ctx, target);
        if (!had) return UNLISTED;
        for (const n of [0, 1, 2]) {
          target().shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
            left: 20 + n * 40,
            top: 150,
            width: 30,
            height: 30,
          });
        }
        await ctx.sync();
        const collection = target().shapes;
        collection.load("items/id");
        await ctx.sync();
        // Only the three this added: grouping the user's shapes would delete them in the tidy-up.
        const mine = addedSince(
          read(() => collection.items),
          had,
        );
        const mineIds = mine.map(idOf);
        if (mine.length < 3) {
          await takeBack(targetSlideId, mineIds);
          return { answer: "no-child-ids", detail: `named ${mine.length} of 3 new shapes` };
        }
        let groupId: string | undefined;
        try {
          const group = (target().shapes as unknown as { addGroup(shapes: unknown[]): PowerPoint.Shape }).addGroup(
            mine,
          );
          group.load("id");
          await ctx.sync();
          groupId = read(() => (group as unknown as { id?: string }).id);
        } catch (err) {
          await takeBack(targetSlideId, mineIds);
          return { answer: "no-group", detail: String((err as { message?: string })?.message ?? err).slice(0, 140) };
        }
        if (!groupId) {
          await takeBack(targetSlideId, mineIds);
          return { answer: "no-group-id", detail: "the group would not name itself" };
        }
        // Age it: a sync of its own, then a fresh resolve by id off the slide.
        await ctx.sync();
        let answer: string;
        let detail: string;
        try {
          const aged = target().shapes.getItemOrNullObject(groupId);
          const inner = (aged as unknown as { group: { shapes: { load(p: string): void; items?: unknown[] } } }).group
            .shapes;
          inner.load("items/id");
          await ctx.sync();
          const kids = read(() => inner.items) ?? [];
          const withIds = kids
            .map((k) => read(() => (k as { id?: string }).id))
            .filter((id): id is string => typeof id === "string" && id.length > 0);
          answer = withIds.length ? "yes" : kids.length ? "listed-but-unnamed" : "empty";
          detail = `aged group ${groupId} listed ${kids.length} child(ren), ${withIds.length} named`;
        } catch (err) {
          answer = "threw";
          detail = String((err as { message?: string })?.message ?? err).slice(0, 140);
        }
        if (targetSlideId) await deleteShapesById(targetSlideId, [groupId]).catch(() => 0);
        return { answer, detail };
      },
      undefined,
      true,
    );
  },
};

/** Is the shape `addGroup` hands back usable, so it can be named and tagged? Asked on a real slide; the scratch slide's answers are not facts about real slides. */
const addGroupReturnsUsableOnRealSlide: Experiment = {
  id: "addgroup-usable-real-slide",
  asks: "Is the shape addGroup hands back usable — can it be named and tagged?",
  async run(slideId) {
    return withProbeContext(
      slideId,
      EXPERIMENT_BUDGET_MS,
      async (ctx) => {
        const target = () => ctx.slides.getItemAt(0);
        const named = target();
        named.load("id");
        await ctx.sync();
        const targetSlideId = read(() => (named as unknown as { id?: string }).id);
        const had = await heldIds(ctx, target);
        if (!had) return UNLISTED;
        for (const n of [0, 1]) {
          target().shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
            left: 300 + n * 40,
            top: 20,
            width: 30,
            height: 30,
          });
        }
        await ctx.sync();
        const coll = target().shapes;
        coll.load("items/id");
        await ctx.sync();
        const mine = addedSince(
          read(() => coll.items),
          had,
        );
        const mineIds = mine.map(idOf);
        if (mine.length < 2) {
          await takeBack(targetSlideId, mineIds);
          return { answer: "no-child-ids", detail: `named ${mine.length} of 2` };
        }
        let groupId: string | undefined;
        try {
          const group = (target().shapes as unknown as { addGroup(s: unknown[]): PowerPoint.Shape }).addGroup(mine);
          group.load("id");
          await ctx.sync();
          groupId = read(() => (group as unknown as { id?: string }).id);
          if (!groupId) {
            await takeBack(targetSlideId, mineIds);
            return { answer: "unreadable", detail: "addGroup returned a shape that would not name itself" };
          }
          // Naming it is half the question; the product also tags the group it gets back.
          (group as unknown as { tags: { add(k: string, v: string): void } }).tags.add("POWERCHART_EXPERIMENT", "x");
          await ctx.sync();
        } catch (err) {
          await takeBack(targetSlideId, groupId ? [groupId] : mineIds);
          return { answer: "threw", detail: String((err as { message?: string })?.message ?? err).slice(0, 140) };
        }
        if (targetSlideId) await deleteShapesById(targetSlideId, [groupId]).catch(() => 0);
        return { answer: "yes", detail: `group ${groupId} named itself and took a tag` };
      },
      undefined,
      true,
    );
  },
};

const tagOnFreshShapeRealSlide: Experiment = {
  id: "tag-on-fresh-shape-real-slide",
  asks: "Does a tag written on a freshly drawn shape read back, on a real slide?",
  async run(slideId) {
    return withProbeContext(
      slideId,
      EXPERIMENT_BUDGET_MS,
      async (ctx) => {
        const target = () => ctx.slides.getItemAt(0);
        const named = target();
        named.load("id");
        await ctx.sync();
        const targetSlideId = read(() => (named as unknown as { id?: string }).id);
        const had = await heldIds(ctx, target);
        if (!had) return UNLISTED;
        target().shapes.addGeometricShape(PowerPoint.GeometricShapeType.rectangle, {
          left: 300,
          top: 90,
          width: 30,
          height: 30,
        });
        await ctx.sync();
        const coll = target().shapes;
        coll.load("items/id");
        await ctx.sync();
        const [mine] = addedSince(
          read(() => coll.items),
          had,
        );
        const shapeId = idOf(mine);
        if (!mine || !shapeId) return { answer: "no-child-ids", detail: "the new shape was not named" };
        try {
          (mine as unknown as { tags: { add(k: string, v: string): void } }).tags.add("POWERCHART_EXPERIMENT", "v1");
          await ctx.sync();
          const back = (
            target().shapes.getItemOrNullObject(shapeId) as unknown as {
              tags: {
                getItemOrNullObject(k: string): { load(p: string): void; value?: string; isNullObject?: boolean };
              };
            }
          ).tags.getItemOrNullObject("POWERCHART_EXPERIMENT");
          back.load("value");
          await ctx.sync();
          const absent = read(() => back.isNullObject) === true;
          const value = read(() => back.value);
          if (targetSlideId) await deleteShapesById(targetSlideId, [shapeId]).catch(() => 0);
          if (absent) return { answer: "no-such-tag", detail: `shape ${shapeId} carried no tag back` };
          return value === "v1"
            ? { answer: "yes", detail: `shape ${shapeId} kept its tag` }
            : { answer: "unreadable", detail: `tag present, value read back as ${String(value)}` };
        } catch (err) {
          if (targetSlideId) await deleteShapesById(targetSlideId, [shapeId]).catch(() => 0);
          return { answer: "threw", detail: String((err as { message?: string })?.message ?? err).slice(0, 140) };
        }
      },
      undefined,
      true,
    );
  },
};

export const EXPERIMENTS: Experiment[] = [
  groupedChildById,
  slideTagRoundTrip,
  groupMembersOnRealSlide,
  groupMembersAgedProxy,
  addGroupReturnsUsableOnRealSlide,
  tagOnFreshShapeRealSlide,
];

/** Run one experiment on a slide of its own; the slide is given back on every path (answered, refused or thrown). */
export async function runExperiment(
  id: string,
  add = addScratchSlide,
  remove = deleteSlideById,
): Promise<ExperimentResult> {
  const experiment = EXPERIMENTS.find((e) => e.id === id);
  if (!experiment) return { id, asks: "(unknown)", answer: "no-such-experiment", ms: 0 };
  const started = Date.now();
  const slideId = await add();
  if (!slideId) {
    return {
      id: experiment.id,
      asks: experiment.asks,
      answer: "no-scratch-slide",
      detail: "the host would not add a slide to work on",
      ms: Date.now() - started,
    };
  }
  try {
    const { answer, detail } = await experiment.run(slideId);
    const result = { id: experiment.id, asks: experiment.asks, answer, detail, ms: Date.now() - started };
    trace("experiment", "an experiment answered", { ...result });
    return result;
  } catch (err) {
    const detail = String((err as { message?: string })?.message ?? err).slice(0, 200);
    trace("experiment", "an experiment threw", { id: experiment.id, error: detail });
    return { id: experiment.id, asks: experiment.asks, answer: "threw", detail, ms: Date.now() - started };
  } finally {
    // Best-effort: a cleanup failure must not mask the answer.
    try {
      await remove(slideId);
    } catch {
      /* the next round's sweep finds a slide left behind */
    }
  }
}
