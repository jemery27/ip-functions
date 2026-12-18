/**
 * Grid logic for the ribbon buttons (sort, fill, convert), kept free of Excel calls so it can be tested.
 * Grids are arrays of rows, the same shape Excel's range.values uses.
 */

import {
  IpError,
  MAX_IP,
  broadcastOf,
  compareIpText,
  formatCidr,
  formatIp,
  isValid,
  nextSubnet,
  parseCidr,
} from "./ip.ts";
import type { Cidr } from "./ip.ts";

/** Most rows a single-cell fill may write. A /16 is 65,536 addresses. */
export const MAX_FILL_ROWS = 65536;

export type Grid = any[][];

function isBlank(v: unknown): boolean {
  return v === null || v === undefined || String(v).trim() === "";
}

function columnName(index: number): string {
  return `column ${index + 1} of the selection`;
}

function parseTop(value: unknown, column: number): Cidr {
  if (isBlank(value)) throw new IpError(`The top cell of ${columnName(column)} is blank`);
  if (!isValid(value))
    throw new IpError(`The top cell of ${columnName(column)} isn't an IP address: "${value}"`);
  return parseCidr(value);
}

/**
 * Row order for sorting by the first column. Invalid addresses go last.
 * If the first row isn't an address but some other row is, it's treated as a header and stays on top.
 */
export function sortOrder(firstColumn: unknown[]): number[] {
  const rows = firstColumn.map((v, i) => i);
  const header =
    firstColumn.length > 1 &&
    !isValid(firstColumn[0]) &&
    firstColumn.slice(1).some((v) => isValid(v));
  const body = header ? rows.slice(1) : rows;
  body.sort((a, b) => compareIpText(firstColumn[a], firstColumn[b]) || a - b);
  return header ? [0, ...body] : body;
}

/**
 * Number of rows a single-cell "Fill IPs" writes: from the address to the end of its subnet.
 * Throws when there's no mask or the subnet is bigger than MAX_FILL_ROWS.
 */
export function addressFillLength(top: unknown): number {
  const c = parseTop(top, 0);
  if (!c.hasMask) {
    throw new IpError("Add a /mask to the cell (such as 10.0.0.0/24) or select the cells to fill");
  }
  const count = broadcastOf(c.addr, c.len) - c.addr + 1;
  if (count > MAX_FILL_ROWS) {
    throw new IpError(
      `That would fill ${count.toLocaleString("en-US")} rows; the limit is ${MAX_FILL_ROWS.toLocaleString("en-US")}. Select the cells to fill instead.`
    );
  }
  return count;
}

/**
 * "Fill IPs": each column counts up from its top cell, one address per row.
 * When the top cell has a /mask, cells past the end of that subnet are left blank.
 * Results have no mask, except the top cell, which is kept as typed.
 */
export function fillAddresses(top: unknown[], rows: number): Grid {
  const starts = top.map((v, c) => parseTop(v, c));
  const out: Grid = [top.slice()];
  for (let r = 1; r < rows; r++) {
    out.push(
      starts.map((s) => {
        const last = s.hasMask ? broadcastOf(s.addr, s.len) : MAX_IP;
        const addr = s.addr + r;
        return addr <= last ? formatIp(addr) : "";
      })
    );
  }
  return out;
}

/**
 * "Fill Subnets": each step is the next subnet of the same size as the start cell, which needs a /mask.
 * Fills down each column, or across when the selection is a single row. Past 255.255.255.255 cells are blank.
 */
export function fillSubnets(start: unknown[], steps: number): string[][] {
  // Returns one list per start cell; the caller lays it out down or across.
  return start.map((v, c) => {
    const s = parseTop(v, c);
    if (!s.hasMask)
      throw new IpError(`The top cell of ${columnName(c)} needs a /mask, such as 10.0.0.0/24`);
    const out = [String(v)];
    let current: Cidr | null = s;
    for (let i = 1; i < steps; i++) {
      if (current) {
        try {
          current = nextSubnet(current);
        } catch (e) {
          if (!(e instanceof IpError)) throw e;
          current = null;
        }
      }
      out.push(current ? formatCidr(current.addr, current.len) : "");
    }
    return out;
  });
}

export interface ConvertResult {
  formulas: Grid;
  numberFormat: Grid;
  changed: number;
}

/**
 * "Convert": replaces every formula with its displayed value as text (number format "@").
 * Cells without a formula keep their contents and format.
 */
export function convertFormulas(formulas: Grid, text: Grid, numberFormat: Grid): ConvertResult {
  let changed = 0;
  const outFormulas = formulas.map((row, r) =>
    row.map((f, c) => {
      if (typeof f === "string" && f.startsWith("=")) {
        changed++;
        return text[r][c];
      }
      return f;
    })
  );
  const outFormat = numberFormat.map((row, r) =>
    row.map((nf, c) =>
      typeof formulas[r][c] === "string" && formulas[r][c].startsWith("=") ? "@" : nf
    )
  );
  return { formulas: outFormulas, numberFormat: outFormat, changed };
}

/**
 * Makes text safe to write back to a cell unchanged. Excel would turn "001" into 1, "1/2" into a date and
 * "=x" or "-x" into a formula, so such text gets a leading apostrophe, which Excel stores as "this is text".
 */
export function asLiteral(v: unknown): unknown {
  if (typeof v !== "string" || v === "") return v;
  const s = v.trim();
  const risky =
    /^[=+\-@']/.test(v) ||
    (s !== "" && !isNaN(Number(s))) ||
    /^\d{1,4}[/-]\d{1,2}([/-]\d{1,4})?$/.test(s) ||
    /^(true|false)$/i.test(s) ||
    /^-?\d+(\.\d+)?%$/.test(s);
  return risky ? "'" + v : v;
}

/** Like asLiteral for a range.formulas grid: formulas ("=...") are written back as formulas. */
export function asFormulaLiteral(v: unknown): unknown {
  return typeof v === "string" && v.startsWith("=") ? v : asLiteral(v);
}

/** True when any cell other than the first holds something. */
export function hasDataBelowTop(values: Grid): boolean {
  return values.some((row, r) => row.some((v, c) => (r > 0 || c > 0) && !isBlank(v)));
}

/** True when any cell holds a formula. */
export function hasFormulas(formulas: Grid): boolean {
  return formulas.some((row) => row.some((f) => typeof f === "string" && f.startsWith("=")));
}
