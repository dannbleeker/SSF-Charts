import { $, setLiveDisplay } from "./dom";
import { keepFocusWhile } from "./focus";

/**
 * Show or hide the banner that offers to load the selected chart.
 *
 * Its button, "Edit it", is the control a keyboard user has just pressed when the banner goes (loading the chart
 * hides it), and a browser drops focus to the page when the element holding it disappears. Focus goes to the chart
 * title, the first thing to edit in the chart that was just loaded, else to the Insert button.
 */
export function setSelectionBanner(shown: boolean): void {
  const banner = $("selection-banner");
  const display = shown ? "" : ("none" as const);
  if (banner.style.display === display) return;
  keepFocusWhile(banner, () => {
    setLiveDisplay(banner, display);
  }, [
    document.getElementById("chart-title"),
    document.getElementById("insert"),
    document.getElementById("more-actions"),
  ]);
}
