// Unit tests for src/lib/ip.ts. Run with: npm test (Node's built-in test runner).
// Cases marked "v1.2 bug" or "gist bug" gave wrong answers in the old VBA add-in or the Script Lab gists.
import { test } from "node:test";
import assert from "node:assert/strict";
import {
  IpError,
  addToIp,
  addressCount,
  broadcastOf,
  compareIpText,
  contains,
  decodeNetScalerCookie,
  extractIps,
  formatCidr,
  formatIp,
  fromBinary,
  fromDecimal,
  ipClass,
  isValid,
  longestPrefixMatch,
  maskFromLen,
  maskLength,
  networkOf,
  nextSubnet,
  octets,
  parseCidr,
  parseIp,
  toBinary,
  toHex,
  usableHostCount,
  wildcardFromLen,
} from "../src/lib/ip.ts";

const ip = (s: string) => parseIp(s);
const cidr = (s: string) => parseCidr(s);
const throwsKind = (fn: () => unknown, kind: "value" | "num") =>
  assert.throws(fn, (e: unknown) => e instanceof IpError && e.kind === kind);

test("parse and format dotted decimal", () => {
  assert.equal(ip("192.168.1.10"), 3232235786);
  assert.equal(ip("0.0.0.0"), 0);
  assert.equal(ip("255.255.255.255"), 4294967295);
  assert.equal(ip(" 10.0.0.1 "), ip("10.0.0.1"));
  assert.equal(ip("010.001.002.003"), ip("10.1.2.3"));
  assert.equal(formatIp(3232235786), "192.168.1.10");
  for (const bad of ["256.1.1.1", "1.2.3", "1.2.3.4.5", "a.b.c.d", "", "1..2.3", "1.2.3.1000"]) {
    throwsKind(() => ip(bad), "value");
  }
  throwsKind(() => formatIp(4294967296), "num");
  throwsKind(() => formatIp(-1), "num");
});

test("validity (v1.2 bug: IPVALID always returned TRUE)", () => {
  assert.equal(isValid("10.1.2.3"), true);
  assert.equal(isValid("10.1.2.3/24"), true);
  assert.equal(isValid("10.1.2.3/255.255.255.0"), true);
  assert.equal(isValid("10.1.2.300"), false);
  assert.equal(isValid("10.1.2.3/33"), false);
  assert.equal(isValid("10.1.2.3/255.0.255.0"), false);
  assert.equal(isValid("hello"), false);
});

test("parseCidr", () => {
  assert.deepEqual(cidr("10.0.0.5/24"), { addr: ip("10.0.0.5"), len: 24, hasMask: true });
  assert.deepEqual(cidr("10.0.0.5"), { addr: ip("10.0.0.5"), len: 32, hasMask: false });
  assert.equal(cidr("10.0.0.5/255.255.255.0").len, 24);
  assert.equal(cidr("10.0.0.5/0").len, 0);
  throwsKind(() => parseCidr("10.0.0.5", true), "value");
  throwsKind(() => parseCidr("10.0.0.5/x"), "value");
});

test("masks", () => {
  assert.equal(formatIp(maskFromLen(24)), "255.255.255.0");
  assert.equal(formatIp(maskFromLen(25)), "255.255.255.128");
  assert.equal(formatIp(maskFromLen(0)), "0.0.0.0");
  assert.equal(formatIp(maskFromLen(32)), "255.255.255.255");
  assert.equal(formatIp(wildcardFromLen(24)), "0.0.0.255");
  assert.equal(formatIp(wildcardFromLen(0)), "255.255.255.255");
  assert.equal(maskLength(ip("255.255.255.0")), 24);
  assert.equal(maskLength(ip("255.255.255.128")), 25); // gist bug: ip2cidr gave 26
  assert.equal(maskLength(ip("255.255.254.0")), 23);
  assert.equal(maskLength(ip("0.0.0.0")), 0);
  assert.equal(maskLength(ip("255.255.255.255")), 32);
  throwsKind(() => maskLength(ip("255.0.255.0")), "value");
  throwsKind(() => maskFromLen(33), "value");
});

test("network and broadcast", () => {
  const c = cidr("10.20.30.40/24");
  assert.equal(formatIp(networkOf(c.addr, c.len)), "10.20.30.0");
  assert.equal(formatIp(broadcastOf(c.addr, c.len)), "10.20.30.255");
  assert.equal(formatIp(networkOf(ip("172.16.5.4"), 12)), "172.16.0.0");
  assert.equal(formatIp(broadcastOf(ip("172.16.5.4"), 12)), "172.31.255.255");
  assert.equal(formatIp(networkOf(ip("1.2.3.4"), 0)), "0.0.0.0");
  assert.equal(formatIp(broadcastOf(ip("1.2.3.4"), 0)), "255.255.255.255");
  assert.equal(formatIp(networkOf(ip("1.2.3.4"), 32)), "1.2.3.4");
  assert.equal(formatIp(broadcastOf(ip("1.2.3.4"), 32)), "1.2.3.4");
});

test("host counts (v1.2 bug: /31 and /32 went negative)", () => {
  assert.equal(addressCount(24), 256);
  assert.equal(addressCount(0), 4294967296);
  assert.equal(usableHostCount(24), 254);
  assert.equal(usableHostCount(30), 2);
  assert.equal(usableHostCount(31), 2);
  assert.equal(usableHostCount(32), 1);
});

test("add to an address", () => {
  assert.equal(formatIp(addToIp(ip("10.0.0.255"), 1)), "10.0.1.0");
  assert.equal(formatIp(addToIp(ip("10.0.1.0"), -1)), "10.0.0.255");
  assert.equal(formatIp(addToIp(ip("10.0.0.1"), 0)), "10.0.0.1");
  throwsKind(() => addToIp(ip("255.255.255.255"), 1), "num"); // gist bug: no overflow check
  throwsKind(() => addToIp(ip("0.0.0.0"), -1), "num");
  throwsKind(() => addToIp(ip("10.0.0.1"), 1.5), "value");
});

test("next subnet", () => {
  const n = nextSubnet(cidr("10.0.0.0/24"));
  assert.equal(formatCidr(n.addr, n.len), "10.0.1.0/24");
  const m = nextSubnet(cidr("10.0.0.77/24")); // host address in, next network out
  assert.equal(formatCidr(m.addr, m.len), "10.0.1.0/24");
  const p = nextSubnet(cidr("10.0.0.0/30"));
  assert.equal(formatCidr(p.addr, p.len), "10.0.0.4/30");
  throwsKind(() => nextSubnet(cidr("255.255.255.0/24")), "num");
});

test("contains", () => {
  // v1.2 bug: an unmasked ip1 was replaced with ip2, so this always came out wrong
  assert.equal(contains(cidr("10.20.30.12/24"), cidr("10.20.30.40")), true);
  assert.equal(contains(cidr("10.20.30.12/24"), cidr("10.20.31.1")), false);
  assert.equal(contains(cidr("10.20.30.0/24"), cidr("10.20.30.128/25")), true);
  assert.equal(contains(cidr("10.20.30.128/25"), cidr("10.20.30.0/24")), false);
  assert.equal(contains(cidr("10.20.30.0/24"), cidr("10.20.30.0/24")), true);
  // v1.2 bug: mask lengths compared as text, so "8" counted as larger than "24"
  assert.equal(contains(cidr("10.0.0.0/8"), cidr("10.1.2.3/24")), true);
  assert.equal(contains(cidr("0.0.0.0/0"), cidr("8.8.8.8")), true);
});

test("longest prefix match", () => {
  const list = [cidr("10.0.0.0/8"), cidr("10.1.0.0/16"), null, cidr("10.1.2.0/24")];
  assert.equal(longestPrefixMatch(ip("10.1.2.3"), list), 3);
  assert.equal(longestPrefixMatch(ip("10.1.9.9"), list), 1);
  assert.equal(longestPrefixMatch(ip("10.9.9.9"), list), 0);
  assert.equal(longestPrefixMatch(ip("11.0.0.1"), list), -1);
});

test("binary, hex, decimal", () => {
  assert.equal(toBinary(ip("192.168.1.1")), "11000000101010000000000100000001");
  assert.equal(toBinary(0), "0".repeat(32));
  assert.equal(formatIp(fromBinary("11000000101010000000000100000001")), "192.168.1.1");
  assert.equal(formatIp(fromBinary("11000000.10101000.00000001.00000001")), "192.168.1.1");
  assert.equal(formatIp(fromBinary("1")), "0.0.0.1"); // v1.2 and gist bug: short input not padded
  throwsKind(() => fromBinary("1".repeat(33)), "value");
  throwsKind(() => fromBinary("1021"), "value");
  assert.equal(toHex(ip("192.168.1.1")), "C0A80101");
  assert.equal(toHex(ip("0.0.0.10")), "0000000A");
  assert.equal(formatIp(fromDecimal(3232235777)), "192.168.1.1");
  assert.equal(formatIp(fromDecimal("3232235777")), "192.168.1.1");
  throwsKind(() => fromDecimal(4294967296), "num");
  throwsKind(() => fromDecimal(""), "value");
  throwsKind(() => fromDecimal("12.5"), "value");
});

test("octets and class", () => {
  assert.deepEqual(octets(ip("10.20.30.40")), [10, 20, 30, 40]);
  assert.equal(ipClass(ip("10.0.0.1")), "A");
  assert.equal(ipClass(ip("127.0.0.1")), "A");
  assert.equal(ipClass(ip("172.16.0.1")), "B");
  assert.equal(ipClass(ip("192.168.0.1")), "C");
  assert.equal(ipClass(ip("224.0.0.5")), "D");
  assert.equal(ipClass(ip("240.0.0.1")), "E");
});

test("extract addresses from text", () => {
  assert.deepEqual(extractIps("Host 10.1.2.3/24 is up"), ["10.1.2.3/24"]);
  assert.deepEqual(extractIps("from 1.2.3.4 to 5.6.7.8."), ["1.2.3.4", "5.6.7.8"]);
  assert.deepEqual(extractIps("ip=192.168.0.1,gw=192.168.0.254"), ["192.168.0.1", "192.168.0.254"]);
  assert.deepEqual(extractIps("no address here"), []);
  assert.deepEqual(extractIps("999.1.1.1"), []);
  assert.deepEqual(extractIps("version 1.2.3.4.5"), []);
  assert.deepEqual(extractIps("10.0.0.1/33"), ["10.0.0.1"]);
});

test("sort order", () => {
  const list = ["10.0.0.10", "bad", "10.0.0.2/24", "10.0.0.2/16", "9.255.255.255"];
  assert.deepEqual([...list].sort(compareIpText), ["9.255.255.255", "10.0.0.2/16", "10.0.0.2/24", "10.0.0.10", "bad"]);
});

test("NetScaler cookie", () => {
  // Build a cookie the way NetScaler encodes it, then check it decodes back.
  const encodeName = (s: string) =>
    s.replace(/[a-zA-Z]/g, (ch) => {
      const base = ch <= "Z" ? 65 : 97;
      return String.fromCharCode(((ch.charCodeAt(0) - base + 1) % 26) + base);
    });
  const serverHex = ((ip("10.1.2.3") ^ 0x03081e11) >>> 0).toString(16).padStart(8, "0");
  const portHex = (443 ^ 0x3630).toString(16).padStart(4, "0");
  const cookie = `NSC_${encodeName("web-vip_Zone")}=ffffffff${serverHex}45525d5f4f58455e445a4a42${portHex}`;
  assert.deepEqual(decodeNetScalerCookie(cookie), { vip: "web-vip_Zone", server: "10.1.2.3", port: 443 });
  throwsKind(() => decodeNetScalerCookie("JSESSIONID=abc"), "value");
});
