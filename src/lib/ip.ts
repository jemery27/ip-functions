/**
 * IPv4 address math shared by the custom functions and the ribbon commands.
 *
 * Every address is an unsigned 32-bit integer (0 .. 4294967295). Doing the math on
 * numbers instead of strings keeps results exact and makes large fills and sorts fast.
 * Functions throw IpError on bad input; the Excel layer turns that into #VALUE! or #NUM!.
 */

export const MAX_IP = 0xffffffff;

/** "value" = the input isn't a valid IP/mask; "num" = the result is out of range. */
export type IpErrorKind = "value" | "num";

export class IpError extends Error {
  kind: IpErrorKind;
  constructor(message: string, kind: IpErrorKind = "value") {
    super(message);
    this.name = "IpError";
    this.kind = kind;
  }
}

/** An address with its prefix length. hasMask is false when the text had no "/mask". */
export interface Cidr {
  addr: number;
  len: number;
  hasMask: boolean;
}

function padLeft(text: string, width: number, fill: string): string {
  while (text.length < width) text = fill + text;
  return text;
}

function checkLen(len: number): number {
  if (!Number.isInteger(len) || len < 0 || len > 32) {
    throw new IpError(`Mask length must be a whole number from 0 to 32, got ${len}`);
  }
  return len;
}

function checkAddr(addr: number): number {
  if (!Number.isInteger(addr) || addr < 0 || addr > MAX_IP) {
    throw new IpError(`Address is outside 0.0.0.0 to 255.255.255.255`, "num");
  }
  return addr;
}

/**
 * Parses dotted decimal ("192.168.1.10") to a number.
 * Leading zeros are allowed and read as decimal ("010.001.002.003" = 10.1.2.3).
 */
export function parseIp(text: unknown): number {
  const s = String(text).trim();
  const parts = s.split(".");
  if (parts.length !== 4) throw new IpError(`Not an IPv4 address: "${s}"`);
  let n = 0;
  for (const part of parts) {
    if (!/^\d{1,3}$/.test(part)) throw new IpError(`Not an IPv4 address: "${s}"`);
    const octet = Number(part);
    if (octet > 255) throw new IpError(`Octet out of range in "${s}"`);
    n = n * 256 + octet;
  }
  return n;
}

/** True when the text is a valid address, with or without a /mask. */
export function isValid(text: unknown): boolean {
  try {
    parseCidr(text);
    return true;
  } catch (e) {
    if (e instanceof IpError) return false;
    throw e;
  }
}

/**
 * Parses "a.b.c.d", "a.b.c.d/len" or "a.b.c.d/255.255.255.0".
 * Without a mask the length is 32, unless requireMask is set, which throws instead.
 */
export function parseCidr(text: unknown, requireMask = false): Cidr {
  const s = String(text).trim();
  const slash = s.indexOf("/");
  if (slash === -1) {
    if (requireMask) throw new IpError(`"${s}" needs a mask, like /24`);
    return { addr: parseIp(s), len: 32, hasMask: false };
  }
  const addr = parseIp(s.substring(0, slash));
  const maskText = s.substring(slash + 1).trim();
  let len: number;
  if (maskText.indexOf(".") !== -1) {
    len = maskLength(parseIp(maskText));
  } else if (/^\d{1,2}$/.test(maskText)) {
    len = checkLen(Number(maskText));
  } else {
    throw new IpError(`Not a valid mask: "/${maskText}"`);
  }
  return { addr, len, hasMask: true };
}

/** Formats a number as dotted decimal. */
export function formatIp(addr: number): string {
  checkAddr(addr);
  return [addr >>> 24, (addr >>> 16) & 255, (addr >>> 8) & 255, addr & 255].join(".");
}

/** Formats an address with its mask length, "a.b.c.d/len". */
export function formatCidr(addr: number, len: number): string {
  return `${formatIp(addr)}/${checkLen(len)}`;
}

/** Subnet mask for a prefix length: 24 -> 255.255.255.0 (as a number). */
export function maskFromLen(len: number): number {
  checkLen(len);
  // JS shifts are mod 32, so /0 needs its own case.
  return len === 0 ? 0 : (MAX_IP << (32 - len)) >>> 0;
}

/** Wildcard (inverse) mask for a prefix length: 24 -> 0.0.0.255. */
export function wildcardFromLen(len: number): number {
  return ~maskFromLen(len) >>> 0;
}

/** Prefix length of a dotted mask: 255.255.255.128 -> 25. Throws if the 1 bits aren't contiguous. */
export function maskLength(mask: number): number {
  checkAddr(mask);
  const wildcard = ~mask >>> 0;
  // A valid wildcard is all 1s at the right: adding 1 leaves no bits in common.
  if ((wildcard & (wildcard + 1)) !== 0) {
    throw new IpError(`${formatIp(mask)} is not a valid subnet mask`);
  }
  let bits = 0;
  for (let w = wildcard; w !== 0; w >>>= 1) bits += w & 1;
  return 32 - bits;
}

export function networkOf(addr: number, len: number): number {
  return (addr & maskFromLen(len)) >>> 0;
}

export function broadcastOf(addr: number, len: number): number {
  return (networkOf(addr, len) | wildcardFromLen(len)) >>> 0;
}

/** Every address in the subnet, network and broadcast included: /24 -> 256. */
export function addressCount(len: number): number {
  return Math.pow(2, 32 - checkLen(len));
}

/**
 * Usable host addresses: /24 -> 254. /31 gives 2 (point-to-point, RFC 3021) and /32 gives 1,
 * since neither has a separate network or broadcast address.
 */
export function usableHostCount(len: number): number {
  const total = addressCount(len);
  return len >= 31 ? total : total - 2;
}

/** Adds a whole number (which may be negative) to an address. */
export function addToIp(addr: number, n: number): number {
  if (!Number.isInteger(n)) throw new IpError(`Number to add must be a whole number, got ${n}`);
  const result = addr + n;
  if (result < 0 || result > MAX_IP) {
    throw new IpError(`${formatIp(addr)} + ${n} is outside 0.0.0.0 to 255.255.255.255`, "num");
  }
  return result;
}

/** The next subnet of the same size: 10.0.0.0/24 -> 10.0.1.0/24. */
export function nextSubnet(c: Cidr): Cidr {
  const next = networkOf(c.addr, c.len) + addressCount(c.len);
  if (next > MAX_IP) {
    throw new IpError(
      `There is no subnet after ${formatCidr(networkOf(c.addr, c.len), c.len)}`,
      "num"
    );
  }
  return { addr: next, len: c.len, hasMask: true };
}

/** True when inner (an address or subnet) lies inside outer. A subnet counts as inside itself. */
export function contains(outer: Cidr, inner: Cidr): boolean {
  return (
    inner.len >= outer.len && networkOf(inner.addr, outer.len) === networkOf(outer.addr, outer.len)
  );
}

/**
 * Index of the most specific subnet in the list that contains addr, or -1.
 * Null entries (blank or invalid cells) are skipped.
 */
export function longestPrefixMatch(addr: number, subnets: (Cidr | null)[]): number {
  let best = -1;
  let bestLen = -1;
  const host: Cidr = { addr, len: 32, hasMask: false };
  subnets.forEach((s, i) => {
    if (s && s.len > bestLen && contains(s, host)) {
      best = i;
      bestLen = s.len;
    }
  });
  return best;
}

/** 32-character binary string. */
export function toBinary(addr: number): string {
  return padLeft(checkAddr(addr).toString(2), 32, "0");
}

/** Parses up to 32 binary digits (dots and spaces ignored); short input is padded on the left. */
export function fromBinary(text: unknown): number {
  const s = String(text).replace(/[.\s]/g, "");
  if (!/^[01]{1,32}$/.test(s))
    throw new IpError(`Not a binary address of up to 32 digits: "${String(text)}"`);
  return parseInt(s, 2);
}

/** 8-character upper-case hex string, as Excel's DEC2HEX writes it. */
export function toHex(addr: number): string {
  return padLeft(checkAddr(addr).toString(16).toUpperCase(), 8, "0");
}

/** Accepts a number or numeric text from 0 to 4294967295. */
export function fromDecimal(value: unknown): number {
  const n = typeof value === "number" ? value : Number(String(value).trim());
  if (String(value).trim() === "" || !Number.isInteger(n)) {
    throw new IpError(`Not a whole number: "${String(value)}"`);
  }
  return checkAddr(n);
}

export function octets(addr: number): [number, number, number, number] {
  checkAddr(addr);
  return [addr >>> 24, (addr >>> 16) & 255, (addr >>> 8) & 255, addr & 255];
}

/** Classful network class, A to E. */
export function ipClass(addr: number): "A" | "B" | "C" | "D" | "E" {
  const first = octets(addr)[0];
  if (first < 128) return "A";
  if (first < 192) return "B";
  if (first < 224) return "C";
  if (first < 240) return "D";
  return "E";
}

/** Every IPv4 address (with its /mask, if it has one) found in the text, in order. */
export function extractIps(text: unknown): string[] {
  const found: string[] = [];
  // Candidates: 4 groups of 1-3 digits not glued to more digits or dots, optional /mask.
  const re = /(^|[^\d.])(\d{1,3}(?:\.\d{1,3}){3})(\/\d{1,2})?(?![\d]|\.\d)/g;
  const s = String(text);
  let m: RegExpExecArray | null;
  while ((m = re.exec(s)) !== null) {
    const candidate = m[2] + (m[3] || "");
    if (isValid(candidate)) {
      found.push(candidate);
    } else if (isValid(m[2])) {
      found.push(m[2]); // valid address followed by a bad mask such as /33
    }
  }
  return found;
}

/** Sort order for IP text: by address, then by mask length. Invalid text sorts last. */
export function compareIpText(a: unknown, b: unknown): number {
  const ka = isValid(a) ? parseCidr(a) : null;
  const kb = isValid(b) ? parseCidr(b) : null;
  if (!ka || !kb) return ka ? -1 : kb ? 1 : 0;
  return ka.addr - kb.addr || ka.len - kb.len;
}

export interface NetScalerCookie {
  vip: string;
  server: string;
  port: number;
}

/**
 * Decodes a NetScaler / Citrix ADC persistence cookie ("NSC_xxx=...") into the virtual
 * server name, backend server IP and port.
 */
export function decodeNetScalerCookie(cookie: unknown): NetScalerCookie {
  const m = /^NSC_([a-zA-Z0-9\-_.]*)=[0-9a-f]{8}([0-9a-f]{8}).*([0-9a-f]{4})$/.exec(
    String(cookie).trim()
  );
  if (!m) throw new IpError("Not a NetScaler cookie (expected NSC_name=hex...)");
  const vip = m[1].replace(/[a-zA-Z]/g, (ch) => {
    const base = ch <= "Z" ? 65 : 97;
    return String.fromCharCode(((ch.charCodeAt(0) - base + 25) % 26) + base); // shift back one letter
  });
  const server = formatIp((parseInt(m[2], 16) ^ 0x03081e11) >>> 0);
  const port = parseInt(m[3], 16) ^ 0x3630;
  return { vip, server, port };
}
