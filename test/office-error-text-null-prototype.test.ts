import { describe, expect, it } from "vitest";
import { errorText, NO_ERROR_DETAIL } from "../src/render/office-error-text";

/**
 * `errorText` is the funnel every failure goes through, so it must not throw
 * while describing one. `String(Object.create(null))` throws "Cannot convert
 * object to primitive value", as does a `toString` that throws.
 */
describe("errorText never throws while describing a thrown value", () => {
  it("an object with no prototype says the fixed sentence", () => {
    expect(errorText(Object.create(null))).toBe(NO_ERROR_DETAIL);
  });

  it("keeps the code and step of a prototype-less error", () => {
    const e = Object.assign(Object.create(null), { code: "GeneralException", __powerchartStep: "drawing" });
    expect(errorText(e)).toBe("at=drawing | code=GeneralException");
  });

  it("an object whose toString throws says the fixed sentence", () => {
    const e = {
      toString() {
        throw new Error("no");
      },
    };
    expect(errorText(e)).toBe(NO_ERROR_DETAIL);
  });

  it("a prototype-less error that carries a message still says it", () => {
    expect(errorText(Object.assign(Object.create(null), { message: "boom" }))).toBe("boom");
  });
});
