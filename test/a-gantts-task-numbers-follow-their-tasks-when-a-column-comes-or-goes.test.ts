import { expect, it } from "vitest";
import { insertColumn, removeColumn } from "../src/taskpane/sheet-model";

const sheet = () => [
  ["", "Plan", "Build", "Test", "Ship"],
  ["Start", "2026-01-01", "", "", ""],
  ["End", "2026-02-01", "", "", ""],
  ["After", "", "1", "2", "3"],
];

it("moves a number past a new column along with its task", () => {
  const cells = sheet();
  insertColumn(cells, 2, () => {});
  expect(cells[3].slice(1)).toEqual(["", "", "1", "3", "4"]);
});

it("moves a number past a removed column, and clears the one that named it", () => {
  const cells = sheet();
  expect(removeColumn(cells, 2, () => {})).toBe(true);
  expect(cells[3].slice(1)).toEqual(["", "", "2"]);
});

it("leaves a series that is only called After alone", () => {
  const cells = [
    ["", "A", "B"],
    ["After", "5", "7"],
  ];
  insertColumn(cells, 1, () => {});
  expect(cells[1].slice(1)).toEqual(["", "5", "7"]);
});
