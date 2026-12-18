/* global CustomFunctions, OfficeRuntime, fetch, Response */

/*
 * Excel custom functions for the IP namespace: =IP.NETWORK(A1), =IP.ISIN(A1, B1), ...
 * The JSDoc on each function becomes its description in Excel's formula help, so keep it current.
 * All IP math lives in ../lib/ip.ts; this file only converts between Excel values and that library.
 */

import type { Cidr } from "../lib/ip.ts";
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
} from "../lib/ip.ts";

/** Storage key for the ipinfo.io token, set from the add-in's settings panel. */
export const IPINFO_TOKEN_KEY = "ipinfoToken";

// ---------------------------------------------------------------------------------------------
// Helpers

function excelError(code: CustomFunctions.ErrorCode, message: string): CustomFunctions.Error {
  return new CustomFunctions.Error(code, message);
}

/** Runs f and turns an IpError into #VALUE! (bad input) or #NUM! (result out of range). */
function run<T>(f: () => T): T {
  try {
    return f();
  } catch (e) {
    if (e instanceof IpError) {
      const code =
        e.kind === "num"
          ? CustomFunctions.ErrorCode.invalidNumber
          : CustomFunctions.ErrorCode.invalidValue;
      throw excelError(code, e.message);
    }
    throw e;
  }
}

function isBlank(v: unknown): boolean {
  return v === null || v === undefined || String(v).trim() === "";
}

function subnet(text: string): Cidr {
  return parseCidr(text, true);
}

// ---------------------------------------------------------------------------------------------
// Addresses and masks

/**
 * Returns TRUE if the text is a valid IPv4 address, with or without a /mask.
 * @customfunction VALID
 * @param ip Address such as 10.1.2.3 or 10.1.2.3/24.
 * @returns TRUE or FALSE.
 */
export function ipValid(ip: string): boolean {
  return isValid(ip);
}

/**
 * Returns the address without its mask. With octets 1 to 3, returns only that many leading octets, such as "10.20.".
 * @customfunction ADDR
 * @param ip Address, with or without a /mask.
 * @param [octets] Number of leading octets to return, 1 to 3. Leave blank for the whole address.
 * @returns The address.
 */
export function ipAddr(ip: string, octets?: number): string {
  return run(() => {
    const address = formatIp(parseCidr(ip).addr);
    if (isBlank(octets) || octets === 4) return address;
    if (octets !== 1 && octets !== 2 && octets !== 3)
      throw new IpError("octets must be 1, 2, 3 or 4");
    return address.split(".").slice(0, octets).join(".") + ".";
  });
}

/**
 * Returns one octet of an address, or all four across a row when octet is blank.
 * @customfunction OCTET
 * @param ip Address, with or without a /mask.
 * @param [octet] Which octet, 1 to 4. Leave blank for all four.
 * @returns The octet as a number, or a row of four numbers.
 */

export function ipOctet(ip: string, octet?: number): any[][] {
  return run(() => {
    const parts = octets(parseCidr(ip).addr);
    if (isBlank(octet)) return [parts];
    if (octet !== 1 && octet !== 2 && octet !== 3 && octet !== 4)
      throw new IpError("octet must be 1, 2, 3 or 4");
    return [[parts[octet - 1]]];
  });
}

/**
 * Returns the dotted decimal subnet mask of a subnet: 10.0.0.0/24 gives 255.255.255.0.
 * @customfunction MASK
 * @param ip Subnet such as 10.0.0.0/24.
 * @returns The subnet mask.
 */
export function ipMask(ip: string): string {
  return run(() => formatIp(maskFromLen(subnet(ip).len)));
}

/**
 * Returns the wildcard (inverse) mask of a subnet: 10.0.0.0/24 gives 0.0.0.255.
 * @customfunction MASKWILD
 * @param ip Subnet such as 10.0.0.0/24.
 * @returns The wildcard mask.
 */
export function ipMaskWild(ip: string): string {
  return run(() => formatIp(wildcardFromLen(subnet(ip).len)));
}

/**
 * Returns the mask length of an address: 10.0.0.0/24 gives 24. An address with no mask gives 32.
 * @customfunction MASKLEN
 * @param ip Address, with or without a /mask.
 * @returns The mask length, 0 to 32.
 */
export function ipMaskLen(ip: string): number {
  return run(() => parseCidr(ip).len);
}

/**
 * Combines an address and a dotted decimal mask into CIDR notation: 10.0.0.5 and 255.255.255.0 give 10.0.0.5/24.
 * @customfunction TOCIDR
 * @param ip Address without a mask.
 * @param mask Subnet mask such as 255.255.255.0.
 * @returns The address in a.b.c.d/len form.
 */
export function ipToCidr(ip: string, mask: string): string {
  return run(() => formatCidr(parseIp(ip), maskLength(parseIp(mask))));
}

/**
 * Returns the classful network class of an address: A, B, C, D or E.
 * @customfunction CLASS
 * @param ip Address, with or without a /mask.
 * @returns A, B, C, D or E.
 */
export function ipClassOf(ip: string): string {
  return run(() => ipClass(parseCidr(ip).addr));
}

// ---------------------------------------------------------------------------------------------
// Subnets

/**
 * Returns the network address of a subnet: 10.1.2.3/24 gives 10.1.2.0.
 * @customfunction NETWORK
 * @param ip Address with a /mask.
 * @param [includeMask] TRUE to add the /mask to the result. Default FALSE.
 * @returns The network address.
 */
export function ipNetwork(ip: string, includeMask?: boolean): string {
  return run(() => {
    const c = subnet(ip);
    const net = networkOf(c.addr, c.len);
    return includeMask ? formatCidr(net, c.len) : formatIp(net);
  });
}

/**
 * Returns the broadcast (last) address of a subnet: 10.1.2.3/24 gives 10.1.2.255.
 * @customfunction BROADCAST
 * @param ip Address with a /mask.
 * @returns The broadcast address.
 */
export function ipBroadcast(ip: string): string {
  return run(() => {
    const c = subnet(ip);
    return formatIp(broadcastOf(c.addr, c.len));
  });
}

/**
 * Returns the first and last address of a subnet as one string: 10.1.2.0/24 gives 10.1.2.0-10.1.2.255.
 * @customfunction RANGE
 * @param ip Address with a /mask.
 * @param [separator] Text between the two addresses. Default "-".
 * @returns The address range.
 */
export function ipRange(ip: string, separator?: string): string {
  return run(() => {
    const c = subnet(ip);
    const sep = separator === null || separator === undefined ? "-" : separator;
    return formatIp(networkOf(c.addr, c.len)) + sep + formatIp(broadcastOf(c.addr, c.len));
  });
}

/**
 * Returns the number of addresses in a subnet. /24 gives 256, or 254 with includeNetwork FALSE.
 * @customfunction HOSTS
 * @param ip Address with a /mask.
 * @param [includeNetwork] TRUE (default) counts every address. FALSE leaves out the network and broadcast addresses (/31 gives 2, /32 gives 1).
 * @returns The number of addresses.
 */
export function ipHosts(ip: string, includeNetwork?: boolean): number {
  return run(() => {
    const len = subnet(ip).len;
    return includeNetwork === false ? usableHostCount(len) : addressCount(len);
  });
}

/**
 * Returns TRUE if the address is the network address of its subnet: 10.1.2.0/24 is, 10.1.2.5/24 isn't.
 * @customfunction ISNETWORK
 * @param ip Address with a /mask.
 * @returns TRUE or FALSE.
 */
export function ipIsNetwork(ip: string): boolean {
  return run(() => {
    const c = subnet(ip);
    return networkOf(c.addr, c.len) === c.addr;
  });
}

/**
 * Returns TRUE if an address or subnet lies inside another subnet. A subnet counts as inside itself.
 * @customfunction ISIN
 * @param ip Address or subnet to look for, such as 10.1.2.3 or 10.1.2.0/25.
 * @param subnet Subnet to look in, such as 10.1.0.0/16.
 * @returns TRUE or FALSE.
 */
export function ipIsIn(ip: string, subnet: string): boolean {
  return run(() => contains(parseCidr(subnet), parseCidr(ip)));
}

/**
 * Returns the next subnet of the same size: 10.0.0.0/24 gives 10.0.1.0/24.
 * @customfunction NEXTNET
 * @param ip Address with a /mask.
 * @returns The next subnet, with its mask.
 */
export function ipNextNet(ip: string): string {
  return run(() => {
    const n = nextSubnet(subnet(ip));
    return formatCidr(n.addr, n.len);
  });
}

/**
 * Adds a number to an address: 10.0.0.255 plus 1 gives 10.0.1.0. Any mask is dropped.
 * @customfunction ADD
 * @param ip Address, with or without a /mask.
 * @param [number] Whole number to add; may be negative. Default 1.
 * @returns The new address.
 */
export function ipAdd(ip: string, number?: number): string {
  return run(() => formatIp(addToIp(parseCidr(ip).addr, isBlank(number) ? 1 : Number(number))));
}

// ---------------------------------------------------------------------------------------------
// Conversions

/**
 * Converts dotted decimal to a 32-digit binary string.
 * @customfunction DD2BIN
 * @param ip Address, with or without a /mask.
 * @returns 32 binary digits.
 */
export function ipDd2Bin(ip: string): string {
  return run(() => toBinary(parseCidr(ip).addr));
}

/**
 * Converts binary (up to 32 digits; dots and spaces ignored) to dotted decimal.
 * @customfunction BIN2DD
 * @param binary Binary address.
 * @returns The dotted decimal address.
 */
export function ipBin2Dd(binary: string): string {
  return run(() => formatIp(fromBinary(binary)));
}

/**
 * Converts dotted decimal to a whole number, 0 to 4294967295. Useful for sorting and math.
 * @customfunction DD2DEC
 * @param ip Address, with or without a /mask.
 * @returns The address as a number.
 */
export function ipDd2Dec(ip: string): number {
  return run(() => parseCidr(ip).addr);
}

/**
 * Converts a whole number, 0 to 4294967295, to dotted decimal.
 * @customfunction DEC2DD
 * @param number The address as a number.
 * @returns The dotted decimal address.
 */

export function ipDec2Dd(number: any): string {
  return run(() => formatIp(fromDecimal(number)));
}

/**
 * Converts dotted decimal to 8 hex digits: 192.168.1.1 gives C0A80101.
 * @customfunction DD2HEX
 * @param ip Address, with or without a /mask.
 * @returns 8 hex digits.
 */
export function ipDd2Hex(ip: string): string {
  return run(() => toHex(parseCidr(ip).addr));
}

// ---------------------------------------------------------------------------------------------
// Lists and text

/**
 * Finds the most specific subnet in a list that contains the address, and returns the matching item from another list (like XLOOKUP). The list doesn't need to be sorted.
 * @customfunction LOOKUP
 * @param ip Address to look up.
 * @param subnets One column or row of subnets, such as 10.1.0.0/16. Blank or invalid cells are skipped.
 * @param results Column(s) or row(s) to return from, the same length as subnets.
 * @param [ifNotFound] Value to return when no subnet contains the address. Default #N/A.
 * @returns The matching item (a row or column when results has several).
 */

export function ipLookup(
  ip: string,
  subnets: any[][],
  results: any[][],
  ifNotFound?: any
): any[][] {
  return run(() => {
    const addr = parseCidr(ip).addr;
    const byRow = subnets[0].length === 1; // one column of subnets -> return a row of results
    if (!byRow && subnets.length !== 1) throw new IpError("subnets must be one column or one row");
    const list = byRow ? subnets.map((r) => r[0]) : subnets[0];
    const resultCount = byRow ? results.length : results[0].length;
    if (resultCount !== list.length)
      throw new IpError("subnets and results must be the same length");

    const index = longestPrefixMatch(
      addr,
      list.map((s) => (isValid(s) ? parseCidr(s) : null))
    );
    if (index === -1) {
      if (ifNotFound === null || ifNotFound === undefined) {
        throw excelError(
          CustomFunctions.ErrorCode.notAvailable,
          `No subnet contains ${formatIp(addr)}`
        );
      }
      return [[ifNotFound]];
    }
    return byRow ? [results[index]] : results.map((r) => [r[index]]);
  });
}

/**
 * Sorts rows by the IP address in their first column (then by mask length). Invalid addresses go last.
 * @customfunction SORT
 * @param values Range to sort; the first column holds the addresses.
 * @param [descending] TRUE for largest first. Default FALSE.
 * @returns The sorted rows.
 */

export function ipSort(values: any[][], descending?: boolean): any[][] {
  const sorted = values.slice().sort((a, b) => compareIpText(a[0], b[0]));
  if (!descending) return sorted;
  // Reverse the valid addresses but keep invalid ones at the end.
  const valid = sorted.filter((r) => isValid(r[0])).reverse();
  return valid.concat(sorted.filter((r) => !isValid(r[0])));
}

/**
 * Finds IPv4 addresses (with their /mask, if any) in text.
 * @customfunction EXTRACT
 * @param text Text to search.
 * @param [all] TRUE to return every address across a row. Default FALSE returns the first one.
 * @returns The address found, or #N/A if there is none.
 */

export function ipExtract(text: string, all?: boolean): any[][] {
  const found = extractIps(text);
  if (found.length === 0)
    throw excelError(CustomFunctions.ErrorCode.notAvailable, "No IPv4 address in the text");
  return all ? [found] : [[found[0]]];
}

/**
 * Decodes a NetScaler (Citrix ADC) persistence cookie into the virtual server name, backend server IP and port.
 * @customfunction NSDECRYPT
 * @param cookie Cookie such as NSC_name=ffffffff....
 * @param [part] "vip", "srv" or "port". Leave blank for all three across a row.
 * @returns The decoded part, or a row of vip, server and port.
 */

export function ipNsDecrypt(cookie: string, part?: string): any[][] {
  return run(() => {
    const d = decodeNetScalerCookie(cookie);
    if (isBlank(part)) return [[d.vip, d.server, d.port]];
    switch (String(part).trim().toLowerCase()) {
      case "vip":
        return [[d.vip]];
      case "srv":
      case "server":
        return [[d.server]];
      case "port":
        return [[d.port]];
      default:
        throw new IpError('part must be "vip", "srv" or "port"');
    }
  });
}

// ---------------------------------------------------------------------------------------------
// Online lookups (these send the address to ipinfo.io)

async function getIpinfoToken(): Promise<string | null> {
  if (typeof OfficeRuntime === "undefined") return null;
  return OfficeRuntime.storage.getItem(IPINFO_TOKEN_KEY);
}

async function fetchIpinfo(path: string, field?: string): Promise<any> {
  const token = await getIpinfoToken();
  const url = `https://ipinfo.io/${path}` + (token ? `?token=${encodeURIComponent(token)}` : "");
  let response: Response;
  try {
    response = await fetch(url);
  } catch {
    throw excelError(CustomFunctions.ErrorCode.notAvailable, "Couldn't reach ipinfo.io");
  }
  if (!response.ok) {
    const hint =
      response.status === 429 ? " (rate limit; add an ipinfo token in IP Functions settings)" : "";
    throw excelError(
      CustomFunctions.ErrorCode.notAvailable,
      `ipinfo.io: ${response.status}${hint}`
    );
  }
  const data = await response.json();
  if (isBlank(field)) return JSON.stringify(data);
  const key = String(field).trim();
  if (!(key in data))
    throw excelError(CustomFunctions.ErrorCode.notAvailable, `ipinfo.io has no "${key}" field`);
  const value = data[key];
  return typeof value === "object" ? JSON.stringify(value) : value;
}

/**
 * Looks up an address on ipinfo.io (sends the address to that service). Uses the token saved in IP Functions settings, if any.
 * @customfunction INFO
 * @param ip Public address to look up.
 * @param [field] Field to return, such as city, region, country, org or hostname. Leave blank for all fields as JSON text.
 * @returns The field value, or the full JSON text.
 */

export async function ipInfo(ip: string, field?: string): Promise<any> {
  const addr = run(() => formatIp(parseCidr(ip).addr));
  return fetchIpinfo(`${addr}/json`, field);
}

/**
 * Returns your public IP address (or another field) as ipinfo.io sees it.
 * @customfunction MYIP
 * @param [field] Field to return, such as ip, city or org. Default ip.
 * @returns The field value.
 */

export async function ipMyIp(field?: string): Promise<any> {
  return fetchIpinfo("json", isBlank(field) ? "ip" : field);
}
