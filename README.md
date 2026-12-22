# IP Functions for Excel

IPv4 subnet formulas and tools for Excel, as an Office Add-in. Works in Excel for Windows, Mac and the web (Microsoft 365).

- **Formulas:** `=IP.NETWORK("10.1.2.3/24")`, `=IP.ISIN(A2,"10.0.0.0/8")`, `=IP.LOOKUP(A2, subnets, names)` and 24 more.
- **Tools:** an **IP Functions** group on the Data tab to sort IP addresses, fill address or subnet sequences, convert formulas to values, and undo.

**Install:** see **https://jemery27.github.io/ip-functions/** for one-click instructions (Excel on the web, Excel for Windows, or organization-wide via the Microsoft 365 admin center). The add-in is served from GitHub Pages, so updates reach everyone automatically.

**Using Google Sheets?** Install [ip-functions for Google Sheets](https://workspace.google.com/marketplace/app/ipfunctions/367195827367) from the Google Workspace Marketplace. Its source is in [jemery27/ip-functions-sheets](https://github.com/jemery27/ip-functions-sheets).

## Functions

Subnets are written as `10.1.2.0/24` or `10.1.2.0/255.255.255.0`. Bad input returns `#VALUE!`, a result outside the IPv4 range returns `#NUM!`, and "not found" returns `#N/A`.

| Function | What it does |
|---|---|
| `IP.VALID(ip)` | TRUE if the text is a valid IPv4 address, with or without a /mask. |
| `IP.ADDR(ip, [octets])` | The address without its mask, or only its first 1–3 octets (`10.20.`). |
| `IP.OCTET(ip, [octet])` | One octet, or all four across a row. |
| `IP.MASK(ip)` | Dotted mask: `10.0.0.0/24` → `255.255.255.0`. |
| `IP.MASKWILD(ip)` | Wildcard mask: `10.0.0.0/24` → `0.0.0.255`. |
| `IP.MASKLEN(ip)` | Mask length: `10.0.0.0/24` → `24` (no mask → 32). |
| `IP.TOCIDR(ip, mask)` | `10.0.0.5` + `255.255.255.0` → `10.0.0.5/24`. |
| `IP.CLASS(ip)` | Classful network class: A–E. |
| `IP.NETWORK(ip, [includeMask])` | Network address: `10.1.2.3/24` → `10.1.2.0`. |
| `IP.BROADCAST(ip)` | Broadcast (last) address: `10.1.2.3/24` → `10.1.2.255`. |
| `IP.RANGE(ip, [separator])` | `10.1.2.0/24` → `10.1.2.0-10.1.2.255`. |
| `IP.HOSTS(ip, [includeNetwork])` | Address count: /24 → 256, or 254 usable. |
| `IP.ISNETWORK(ip)` | TRUE if the address is its subnet's network address. |
| `IP.ISIN(ip, subnet)` | TRUE if an address or subnet lies inside another subnet. |
| `IP.NEXTNET(ip)` | Next subnet of the same size: `10.0.0.0/24` → `10.0.1.0/24`. |
| `IP.ADD(ip, [number])` | Adds to an address: `10.0.0.255` + 1 → `10.0.1.0`. |
| `IP.DD2BIN(ip)` / `IP.BIN2DD(binary)` | Dotted decimal ↔ 32-digit binary. |
| `IP.DD2DEC(ip)` / `IP.DEC2DD(number)` | Dotted decimal ↔ whole number (0–4294967295). |
| `IP.DD2HEX(ip)` | Dotted decimal → 8 hex digits: `192.168.1.1` → `C0A80101`. |
| `IP.LOOKUP(ip, subnets, results, [ifNotFound])` | Most specific matching subnet in a list, returning the matching result (like XLOOKUP; list needn't be sorted). |
| `IP.SORT(values, [descending])` | Rows sorted by the IP in their first column, then mask length. |
| `IP.EXTRACT(text, [all])` | Finds IPv4 addresses (with /mask) in text. |
| `IP.NSDECRYPT(cookie, [part])` | Decodes a NetScaler (Citrix ADC) persistence cookie: virtual server, backend IP, port. |
| `IP.INFO(ip, [field])` | Looks up an address on ipinfo.io (sends the address there). |
| `IP.MYIP([field])` | Your public IP address as ipinfo.io sees it. |

An optional ipinfo.io token can be saved in the add-in's side panel (**IP Help**); it is stored on your device only. See the [privacy policy](https://jemery27.github.io/ip-functions/privacy.html).

## Development

Requires Node.js 22 or later.

```
npm install
npm test            # unit tests (node --test)
npm run typecheck
npm run lint
npm run dev-server  # serves https://localhost:3000 for sideloading manifest.xml
npm run build       # production build into dist/ (URLs point to GitHub Pages)
```

- `src/lib/ip.ts` – all IPv4 math (32-bit), shared by the formulas and the tools.
- `src/functions/` – the `IP.*` custom functions.
- `src/commands/`, `src/taskpane/` – the ribbon tools and side panel.
- `src/site/` – the install, support, privacy and terms pages.
- `scripts/make-test-workbook.py` – builds `test/excel/ip-functions-test.xlsx`, a self-checking workbook for testing inside Excel.

Pushing to `main` runs the tests and deploys `dist/` to GitHub Pages.

## Report a problem

Open an [issue](https://github.com/jemery27/ip-functions/issues).

## License

[MIT](LICENSE) © 2026 Jason Emery
