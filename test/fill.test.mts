// Tests for the ribbon-button grid logic in src/lib/fill.ts.
import { test } from "node:test";
import assert from "node:assert/strict";
import { IpError } from "../src/lib/ip.ts";
import {
  MAX_FILL_ROWS,
  addressFillLength,
  asFormulaLiteral,
  asLiteral,
  convertFormulas,
  fillAddresses,
  fillSubnets,
  hasDataBelowTop,
  hasFormulas,
  sortOrder,
} from "../src/lib/fill.ts";

const isIpError = (e: unknown) => e instanceof IpError;

test("sort order keeps a header row and puts invalid entries last", () => {
  assert.deepEqual(sortOrder(["10.0.0.10", "9.0.0.1", "10.0.0.2"]), [1, 2, 0]);
  assert.deepEqual(sortOrder(["Address", "10.0.0.10", "", "10.0.0.2"]), [0, 3, 1, 2]);
  assert.deepEqual(sortOrder(["10.0.0.2/24", "10.0.0.2/16"]), [1, 0]); // same address: shorter mask first
  assert.deepEqual(sortOrder(["b", "a"]), [0, 1]); // nothing valid: unchanged
  assert.deepEqual(sortOrder(["x"]), [0]);
});

test("single-cell Fill IPs length", () => {
  assert.equal(addressFillLength("10.0.0.0/24"), 256);
  assert.equal(addressFillLength("10.0.0.250/24"), 6); // from the address to the broadcast
  assert.equal(addressFillLength("10.0.0.0/16"), MAX_FILL_ROWS);
  assert.throws(() => addressFillLength("10.0.0.0/15"), isIpError); // over the limit (v1.2 bug: /8 = 16M rows)
  assert.throws(() => addressFillLength("10.0.0.1"), isIpError); // needs a mask
  assert.throws(() => addressFillLength(""), isIpError);
});

test("Fill IPs grid", () => {
  assert.deepEqual(fillAddresses(["10.0.0.254/30", "1.1.1.1"], 4), [
    ["10.0.0.254/30", "1.1.1.1"],
    ["10.0.0.255", "1.1.1.2"],
    ["", "1.1.1.3"], // past the /30's broadcast
    ["", "1.1.1.4"],
  ]);
  assert.deepEqual(fillAddresses(["255.255.255.254"], 3), [["255.255.255.254"], ["255.255.255.255"], [""]]);
  assert.throws(() => fillAddresses(["10.0.0.1", "nope"], 2), /column 2/);
});

test("Fill Subnets lists", () => {
  assert.deepEqual(fillSubnets(["10.0.0.0/24"], 3), [["10.0.0.0/24", "10.0.1.0/24", "10.0.2.0/24"]]);
  assert.deepEqual(fillSubnets(["10.0.0.5/30"], 2), [["10.0.0.5/30", "10.0.0.8/30"]]);
  assert.deepEqual(fillSubnets(["255.255.254.0/24"], 4), [["255.255.254.0/24", "255.255.255.0/24", "", ""]]);
  assert.throws(() => fillSubnets(["10.0.0.0"], 2), /needs a \/mask/);
});

test("Convert replaces only formulas, as text", () => {
  const r = convertFormulas(
    [["=IP.ADD(A1)", 5, "plain"]],
    [["10.0.0.2", "5", "plain"]],
    [["General", "0.00", "General"]]
  );
  assert.deepEqual(r.formulas, [["10.0.0.2", 5, "plain"]]);
  assert.deepEqual(r.numberFormat, [["@", "0.00", "General"]]);
  assert.equal(r.changed, 1);
});

test("text that Excel would reinterpret gets an apostrophe", () => {
  assert.equal(asLiteral("10.0.0.1"), "10.0.0.1");
  assert.equal(asLiteral("001"), "'001");
  assert.equal(asLiteral("1/2"), "'1/2");
  assert.equal(asLiteral("-x"), "'-x");
  assert.equal(asLiteral("=A1"), "'=A1");
  assert.equal(asLiteral("TRUE"), "'TRUE");
  assert.equal(asLiteral("50%"), "'50%");
  assert.equal(asLiteral(42), 42);
  assert.equal(asLiteral(""), "");
  assert.equal(asFormulaLiteral("=A1"), "=A1");
  assert.equal(asFormulaLiteral("007"), "'007");
});

test("grid checks", () => {
  assert.equal(hasDataBelowTop([["10.0.0.0/24"], [""], [null]]), false);
  assert.equal(hasDataBelowTop([["10.0.0.0/24"], [""], ["x"]]), true);
  assert.equal(hasFormulas([[1, "=A1"]]), true);
  assert.equal(hasFormulas([[1, "a=b"]]), false);
});
