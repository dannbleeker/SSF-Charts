// @vitest-environment jsdom
import { describe, expect, it } from "vitest";
import { installHost, makeSlide } from "./helpers/office-host";
import { sampleConfig } from "../src/core/samples";
import { bootPane, exportCfg, importConfig, optionLabel } from "./helpers/pane-boot";

const box = (text: string) => optionLabel(text).querySelector("input")! as HTMLInputElement;
const wf = (decorations: Record<string, unknown>) => {
  const base: any = sampleConfig("waterfall");
  const { totals: _t, segmentLabels: _s, ...rest } = base.decorations ?? {};
  return { ...base, decorations: { ...rest, ...decorations } };
};

describe("the Column totals box on a waterfall shows what the chart draws", () => {
  it("is ticked when the total bars follow Segment labels, and one click turns them off", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(wf({}));
    expect(box("Column totals").checked, "totals ARE drawn here (totals ?? segmentLabels)").toBe(true);
    box("Column totals").click();
    expect(exportCfg().decorations.totals, "the first click must change the chart").toBe(false);
  });

  it("is unticked when Segment labels are off and totals is silent", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(wf({ segmentLabels: false }));
    expect(box("Column totals").checked).toBe(false);
    box("Column totals").click();
    expect(exportCfg().decorations.totals).toBe(true);
  });

  it("an explicit totals wins over Segment labels, both ways", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(wf({ segmentLabels: true, totals: false }));
    expect(box("Column totals").checked).toBe(false);
    await importConfig(wf({ segmentLabels: false, totals: true }));
    expect(box("Column totals").checked).toBe(true);
  });

  it("follows a Segment labels click while totals is silent", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    await importConfig(wf({}));
    box("Segment labels").click();
    expect(box("Column totals").checked).toBe(false);
  });

  it("is unchanged on a column chart (the default is off)", async () => {
    installHost([makeSlide("s1")]);
    await bootPane();
    const base: any = sampleConfig("stacked");
    const { totals: _t, ...rest } = base.decorations ?? {};
    await importConfig({ ...base, decorations: rest });
    expect(box("Column totals").checked).toBe(false);
  });
});
