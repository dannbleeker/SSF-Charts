/**
 * Which cell of the grid the person is in: the one they last clicked, typed in or moved to with Enter or an arrow. Tab only passes
 * through: from the keyboard it is the way past the later cells to the buttons, which act on the cell the person was in.
 */
export function watchChosenCell(
  host: HTMLElement,
  choose: (cell: { row: number; col: number }) => void,
): { onFocus(cell: { row: number; col: number }): void } {
  /** Whether the focus is moving by Tab. */
  let tabbing = false;
  const page = host.ownerDocument;
  const chooseCell = (el: unknown): void => {
    if (el instanceof HTMLInputElement && el.dataset.row && host.contains(el))
      choose({ row: Number(el.dataset.row), col: Number(el.dataset.col) });
  };
  page.addEventListener(
    "keydown",
    (e) => {
      // A modifier alone says nothing: Shift goes down before the Tab of Shift+Tab.
      if (!/^(?:Shift|Control|Alt|Meta)$/.test(e.key)) tabbing = e.key === "Tab";
      if (!tabbing) chooseCell(e.target);
    },
    true,
  );
  // The focus moves between a Tab's keydown and its keyup. One that comes later is not Tab's: a screen reader moves it with no key.
  page.addEventListener("keyup", (e) => e.key === "Tab" && (tabbing = false), true);
  page.addEventListener(
    "pointerdown",
    () => {
      tabbing = false;
      // A click on a button acts on the cell the person is in, also where Tab brought them there.
      chooseCell(page.activeElement);
    },
    true,
  );
  return {
    onFocus: (cell) => {
      if (!tabbing) choose(cell);
    },
  };
}
