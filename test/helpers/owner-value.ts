/** The owner tag every part of a chart drawn by this build carries: its anchor's id and the nonce the anchor holds. */
export function ownerValueOf(anchor: { id: string; tagStore: Map<string, string> }): string {
  return `${anchor.id}:${anchor.tagStore.get("POWERCHART_DRAW")}`;
}
