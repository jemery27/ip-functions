/* global document, Excel, Office, window */

/*
 * What the ribbon buttons (and the matching task pane buttons) do in the workbook.
 * The grid logic is in ../lib/fill.ts; this file reads and writes Excel ranges.
 *
 * Excel's own Undo doesn't cover changes made by add-ins, so each action saves the cells it is
 * about to change and the Undo button puts them back (one level, like the old VBA add-in).
 */

import { IpError } from "../lib/ip.ts";
import type { Grid } from "../lib/fill.ts";
import {
  addressFillLength,
  asFormulaLiteral,
  asLiteral,
  convertFormulas,
  fillAddresses,
  fillSubnets,
  hasDataBelowTop,
  hasFormulas,
  sortOrder,
} from "../lib/fill.ts";

/** Largest selection the buttons will work on, in cells. */
const MAX_CELLS = 1000000;

// ---------------------------------------------------------------------------------------------
// Status messages and undo, shared by the ribbon and the task pane (they run in the same page).

export type StatusKind = "ok" | "info" | "error";

export function showStatus(message: string, kind: StatusKind = "info"): void {
  const el = document.getElementById("status");
  if (!el) return;
  el.textContent = message;
  el.className = `status status-${kind}`;
  el.hidden = false;
}

interface Snapshot {
  label: string;
  sheet: string;
  address: string;
  formulas: Grid;
  numberFormat: Grid;
}

const UNDO_KEY = "__ipFunctionsUndo";

function getUndo(): Snapshot | undefined {
  return (window as any)[UNDO_KEY];
}

function setUndo(s: Snapshot | undefined): void {
  (window as any)[UNDO_KEY] = s;
}

/** Loads what's needed to restore a range later. Call before changing it, then sync. */
function loadForUndo(range: Excel.Range): void {
  range.load("address, formulas, numberFormat");
  range.worksheet.load("name");
}

function saveUndo(label: string, range: Excel.Range): void {
  setUndo({
    label,
    sheet: range.worksheet.name,
    address: range.address,
    formulas: range.formulas,
    numberFormat: range.numberFormat,
  });
}

/** Runs one button action: errors and results go to the status line, and errors open the task pane. */
async function runAction(name: string, action: (context: Excel.RequestContext) => Promise<string>) {
  try {
    const message = await Excel.run(action);
    showStatus(`${name}: ${message}`, "ok");
  } catch (e) {
    let message: string;
    if (e instanceof IpError) message = e.message;
    else if (e instanceof Error) message = e.message;
    else message = String(e);
    showStatus(`${name}: ${message}`, "error");
    try {
      await Office.addin.showAsTaskpane();
    } catch {
      // The task pane can't open (for example while a cell is being edited); the message is still saved.
    }
  }
}

// ---------------------------------------------------------------------------------------------
// Ranges

/** The selected range, limited to the used part of the sheet (so selecting whole columns is fine). */
async function selectedData(context: Excel.RequestContext): Promise<Excel.Range> {
  const selection = context.workbook.getSelectedRange();
  const used = selection.worksheet.getUsedRangeOrNullObject();
  const range = selection.getIntersectionOrNullObject(used);
  range.load("rowCount, columnCount");
  await context.sync();
  if (range.isNullObject) throw new IpError("The selection is empty");
  if (range.rowCount * range.columnCount > MAX_CELLS)
    throw new IpError("The selection is too large (over 1,000,000 cells)");
  return range;
}

async function selection(context: Excel.RequestContext): Promise<Excel.Range> {
  const range = context.workbook.getSelectedRange();
  range.load("values, rowCount, columnCount, rowIndex, columnIndex");
  range.worksheet.load("name");
  await context.sync();
  if (range.rowCount * range.columnCount > MAX_CELLS)
    throw new IpError("The selection is too large (over 1,000,000 cells)");
  return range;
}

function plural(n: number, word: string): string {
  return `${n.toLocaleString("en-US")} ${word}${n === 1 ? "" : "s"}`;
}

// ---------------------------------------------------------------------------------------------
// Actions

/** Sorts the selected rows by the IP address in their first column. A header row stays on top. */
export function runSort(): Promise<void> {
  return runAction("IP Sort", async (context) => {
    const range = await selectedData(context);
    range.load("values, numberFormat");
    loadForUndo(range);
    await context.sync();
    if (hasFormulas(range.formulas)) {
      throw new IpError(
        "The selection has formulas, which sorting would break. Use Convert first, or =IP.SORT() in another cell."
      );
    }
    const order = sortOrder(range.values.map((row) => row[0]));
    saveUndo("IP Sort", range);
    range.numberFormat = order.map((i) => range.numberFormat[i]);
    range.values = order.map((i) => range.values[i].map(asLiteral));
    await context.sync();
    return `sorted ${plural(range.rowCount, "row")}`;
  });
}

/**
 * Fills IP addresses down from the top cell of each selected column.
 * With only the top row selected, fills from that address to the end of its subnet (the cells below must be empty).
 */
export function runFillAddresses(): Promise<void> {
  return runAction("Fill IPs", async (context) => {
    const sel = await selection(context);
    const top = sel.values[0];
    let rows = sel.rowCount;
    if (rows === 1) {
      rows = Math.max(...top.map((v) => addressFillLength(v)));
      if (rows === 1) return "nothing to fill (the subnet has one address)";
    }
    const target = sel.worksheet.getRangeByIndexes(
      sel.rowIndex + 1,
      sel.columnIndex,
      rows - 1,
      sel.columnCount
    );
    target.load("values");
    loadForUndo(target);
    await context.sync();
    if (sel.rowCount === 1 && hasDataBelowTop([[""], ...target.values])) {
      throw new IpError(
        `The ${plural(rows - 1, "cell")} below aren't all empty. Select exactly the cells to fill.`
      );
    }
    const grid = fillAddresses(top, rows).slice(1);
    saveUndo("Fill IPs", target);
    target.values = grid;
    await context.sync();
    return `filled ${plural(rows - 1, "row")}`;
  });
}

/** Fills subnets of the same size down from the top cell of each column, or across when one row is selected. */
export function runFillSubnets(): Promise<void> {
  return runAction("Fill Subnets", async (context) => {
    const sel = await selection(context);
    if (sel.rowCount === 1 && sel.columnCount === 1) {
      throw new IpError(
        "Select the starting subnet and the cells to fill below it (or to its right)"
      );
    }
    let target: Excel.Range;
    let grid: Grid;
    if (sel.rowCount === 1) {
      const [list] = fillSubnets([sel.values[0][0]], sel.columnCount);
      target = sel.worksheet.getRangeByIndexes(
        sel.rowIndex,
        sel.columnIndex + 1,
        1,
        sel.columnCount - 1
      );
      grid = [list.slice(1)];
    } else {
      const lists = fillSubnets(sel.values[0], sel.rowCount);
      target = sel.worksheet.getRangeByIndexes(
        sel.rowIndex + 1,
        sel.columnIndex,
        sel.rowCount - 1,
        sel.columnCount
      );
      grid = [];
      for (let r = 1; r < sel.rowCount; r++) grid.push(lists.map((list) => list[r]));
    }
    loadForUndo(target);
    await context.sync();
    saveUndo("Fill Subnets", target);
    target.values = grid;
    await context.sync();
    const count = sel.rowCount === 1 ? sel.columnCount - 1 : sel.rowCount - 1;
    return `filled ${plural(count, "subnet")}${sel.columnCount > 1 && sel.rowCount > 1 ? " per column" : ""}`;
  });
}

/** Replaces formulas in the selection with their displayed values, stored as text. */
export function runConvert(): Promise<void> {
  return runAction("Convert", async (context) => {
    const range = await selectedData(context);
    range.load("text");
    loadForUndo(range);
    await context.sync();
    const result = convertFormulas(range.formulas, range.text, range.numberFormat);
    if (result.changed === 0) return "no formulas in the selection";
    saveUndo("Convert", range);
    range.numberFormat = result.numberFormat;
    range.formulas = result.formulas;
    await context.sync();
    return `converted ${plural(result.changed, "formula")} to text`;
  });
}

/** Puts back the cells the last IP Functions action changed. */
export function runUndo(): Promise<void> {
  return runAction("Undo", async (context) => {
    const s = getUndo();
    if (!s) return "nothing to undo";
    const sheet = context.workbook.worksheets.getItemOrNullObject(s.sheet);
    await context.sync();
    if (sheet.isNullObject) throw new IpError(`The sheet "${s.sheet}" no longer exists`);
    const range = sheet.getRange(s.address.split("!").pop());
    range.numberFormat = s.numberFormat;
    range.formulas = s.formulas.map((row) => row.map(asFormulaLiteral));
    await context.sync();
    setUndo(undefined);
    return `undid ${s.label}`;
  });
}
