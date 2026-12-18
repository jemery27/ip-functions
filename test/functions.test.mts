// Tests for the Excel layer (src/functions/functions.ts): argument handling and error codes.
// CustomFunctions only exists inside Excel, so a small stand-in is installed first.
import { test } from "node:test";
import assert from "node:assert/strict";

class FakeExcelError extends Error {
  code: string;
  constructor(code: string, message?: string) {
    super(message);
    this.code = code;
  }
}
// eslint-disable-next-line @typescript-eslint/no-explicit-any
(globalThis as any).CustomFunctions = {
  Error: FakeExcelError,
  ErrorCode: { invalidValue: "#VALUE!", invalidNumber: "#NUM!", notAvailable: "#N/A" },
};

const f = await import("../src/functions/functions.ts");

const excelError = (fn: () => unknown, code: string) =>
  assert.throws(fn, (e: unknown) => e instanceof FakeExcelError && e.code === code);

test("bad input gives #VALUE!, out-of-range results give #NUM!", () => {
  excelError(() => f.ipNetwork("10.1.2.300/24"), "#VALUE!");
  excelError(() => f.ipNetwork("10.1.2.3"), "#VALUE!"); // subnet functions need a mask
  excelError(() => f.ipAdd("255.255.255.255", 1), "#NUM!");
  excelError(() => f.ipNextNet("255.255.255.0/24"), "#NUM!");
  excelError(() => f.ipDec2Dd(-5), "#NUM!");
  assert.equal(f.ipValid("not an ip"), false); // VALID never errors
});

test("subnet functions", () => {
  assert.equal(f.ipNetwork("10.1.2.3/24"), "10.1.2.0");
  assert.equal(f.ipNetwork("10.1.2.3/24", true), "10.1.2.0/24");
  assert.equal(f.ipBroadcast("10.1.2.3/24"), "10.1.2.255");
  assert.equal(f.ipRange("10.1.2.3/24"), "10.1.2.0-10.1.2.255");
  assert.equal(f.ipRange("10.1.2.3/24", " to "), "10.1.2.0 to 10.1.2.255");
  assert.equal(f.ipRange("10.1.2.3/24", ""), "10.1.2.010.1.2.255");
  assert.equal(f.ipHosts("10.0.0.0/24"), 256);
  assert.equal(f.ipHosts("10.0.0.0/24", false), 254);
  assert.equal(f.ipIsNetwork("10.1.2.0/24"), true);
  assert.equal(f.ipIsNetwork("10.1.2.5/24"), false);
  assert.equal(f.ipIsIn("10.20.30.40", "10.20.30.12/24"), true);
  assert.equal(f.ipIsIn("10.1.2.3/24", "10.0.0.0/8"), true);
  assert.equal(f.ipNextNet("10.0.0.77/24"), "10.0.1.0/24");
  assert.equal(f.ipMask("10.0.0.0/25"), "255.255.255.128");
  assert.equal(f.ipMaskWild("10.0.0.0/24"), "0.0.0.255");
  assert.equal(f.ipMaskLen("10.0.0.0/24"), 24);
  assert.equal(f.ipMaskLen("10.0.0.1"), 32);
  assert.equal(f.ipToCidr("10.0.0.5", "255.255.255.128"), "10.0.0.5/25");
});

test("address functions and optional arguments", () => {
  assert.equal(f.ipAdd("10.0.0.255/24"), "10.0.1.0"); // default 1, mask dropped
  assert.equal(f.ipAdd("10.0.0.5", -5), "10.0.0.0");
  assert.equal(f.ipAddr("10.20.30.40/24"), "10.20.30.40");
  assert.equal(f.ipAddr("10.20.30.40/24", 2), "10.20.");
  excelError(() => f.ipAddr("10.20.30.40", 7), "#VALUE!");
  assert.deepEqual(f.ipOctet("10.20.30.40/8"), [[10, 20, 30, 40]]);
  assert.deepEqual(f.ipOctet("10.20.30.40", 3), [[30]]);
  assert.equal(f.ipClassOf("172.16.0.1"), "B");
});

test("conversions", () => {
  assert.equal(f.ipDd2Dec("192.168.1.1"), 3232235777);
  assert.equal(f.ipDec2Dd(3232235777), "192.168.1.1");
  assert.equal(f.ipDd2Hex("192.168.1.1"), "C0A80101");
  assert.equal(f.ipDd2Bin("0.0.0.1"), "0".repeat(31) + "1");
  assert.equal(f.ipBin2Dd("1"), "0.0.0.1");
});

test("LOOKUP with a column of subnets", () => {
  const subnets = [["10.0.0.0/8"], ["10.1.0.0/16"], [""], ["10.1.2.0/24"]];
  const results = [
    ["corp", 1],
    ["site", 2],
    ["blank", 3],
    ["lab", 4],
  ];
  assert.deepEqual(f.ipLookup("10.1.2.3", subnets, results), [["lab", 4]]);
  assert.deepEqual(f.ipLookup("10.9.9.9", subnets, results), [["corp", 1]]);
  assert.deepEqual(f.ipLookup("11.0.0.1", subnets, results, "none"), [["none"]]);
  excelError(() => f.ipLookup("11.0.0.1", subnets, results), "#N/A");
  excelError(() => f.ipLookup("10.1.2.3", subnets, results.slice(1)), "#VALUE!");
});

test("LOOKUP with a row of subnets", () => {
  const subnets = [["10.0.0.0/8", "10.1.0.0/16"]];
  const results = [
    ["corp", "site"],
    [1, 2],
  ];
  assert.deepEqual(f.ipLookup("10.1.5.5", subnets, results), [["site"], [2]]);
});

test("SORT", () => {
  const rows = [
    ["10.0.0.10", "a"],
    ["junk", "b"],
    ["9.0.0.1", "c"],
    ["10.0.0.2", "d"],
  ];
  assert.deepEqual(f.ipSort(rows), [
    ["9.0.0.1", "c"],
    ["10.0.0.2", "d"],
    ["10.0.0.10", "a"],
    ["junk", "b"],
  ]);
  assert.deepEqual(
    f.ipSort(rows, true).map((r) => r[0]),
    ["10.0.0.10", "10.0.0.2", "9.0.0.1", "junk"]
  );
  assert.equal(rows[0][0], "10.0.0.10"); // input not modified
});

test("EXTRACT and NSDECRYPT", () => {
  assert.deepEqual(f.ipExtract("gw 10.0.0.1 and 10.0.0.2"), [["10.0.0.1"]]);
  assert.deepEqual(f.ipExtract("gw 10.0.0.1 and 10.0.0.2", true), [["10.0.0.1", "10.0.0.2"]]);
  excelError(() => f.ipExtract("nothing"), "#N/A");
  excelError(() => f.ipNsDecrypt("JSESSIONID=1"), "#VALUE!");
});
