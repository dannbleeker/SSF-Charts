// @vitest-environment jsdom
import { afterEach, describe, expect, it } from "vitest";
import { faults, installHost, makeSlide } from "./helpers/office-host";

/**
 * A HOST ERROR QUEUED BY A BATCH IS RAISED AT THAT BATCH'S SYNC, AND NOWHERE ELSE.
 *
 * The fake latched the error a command queued (`Shape.group` under `refuseGroupReadTimes`) and, when the same sync
 * rejected for another reason (`refuseShapeById`), left it latched: the NEXT sync, a fresh batch, threw a raw
 * GeneralException. Real Office.js reports a batch's errors at that batch's sync. Round 31 seed 300034 read that as an
 * Explode leaking a raw error; the product was never involved.
 */

afterEach(() => {
  faults.refuseShapeById = false;
  faults.refuseGroupReadTimes = 0;
});

describe("fake host: errors stay in their own sync", () => {
  it("a group-read refusal does not outlive a sync that was rejected for another reason", async () => {
    const slides = [makeSlide("s1")];
    installHost(slides, [], slides[0]);
    const id = await PowerPoint.run(async (context) => {
      const shape = context.presentation.slides
        .getItemAt(0)
        .shapes.addGeometricShape("Rectangle", { left: 1, top: 1, width: 10, height: 10 });
      shape.load("id");
      await context.sync();
      return shape.id;
    });
    faults.refuseShapeById = true;
    faults.refuseGroupReadTimes = 1;
    const rejected = await PowerPoint.run(async (context) => {
      const shape = context.presentation.slides.getItemAt(0).shapes.getItemOrNullObject(id);
      shape.load("type");
      try {
        void (shape as unknown as { group: unknown }).group;
      } catch {
        // the fake throws for a non-group, after queuing the refusal
      }
      try {
        await context.sync();
        return "";
      } catch (e) {
        return String(e);
      }
    });
    expect(rejected, "precondition: this batch was rejected by the by-id refusal").toContain("GetItem");
    faults.refuseShapeById = false;
    const next = await PowerPoint.run(async (context) => {
      context.presentation.slides.load("items/id");
      try {
        await context.sync();
        return "answered";
      } catch (e) {
        return String(e);
      }
    });
    expect(next).toBe("answered");
  });
});
