"""Builds test/excel/ip-functions-test.xlsx: a workbook for checking the add-in inside Excel.

Sheet "Functions": one row per check. Column E says PASS or FAIL, and B1 counts the passes.
Sheet "Tools": data and steps for trying each ribbon button by hand.

Needs openpyxl:  python -m pip install openpyxl   then:  python scripts/make-test-workbook.py
"""

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.formatting.rule import CellIsRule

OUT = Path(__file__).resolve().parent.parent / "test" / "excel" / "ip-functions-test.xlsx"


def netscaler_cookie(name: str, server: str, port: int) -> str:
    """Encodes a NetScaler cookie the way the appliance does, so IP.NSDECRYPT can be checked."""
    def shift(ch: str) -> str:
        if ch.isalpha():
            base = 65 if ch.isupper() else 97
            return chr((ord(ch) - base + 1) % 26 + base)
        return ch
    a, b, c, d = (int(x) for x in server.split("."))
    addr = (a << 24) | (b << 16) | (c << 8) | d
    return f"NSC_{''.join(shift(ch) for ch in name)}=ffffffff{addr ^ 0x03081E11:08x}45525d5f4f58455e445a4a42{port ^ 0x3630:04x}"


COOKIE = netscaler_cookie("web-vip", "10.1.2.3", 443)

# (function, formula, expected). Expected "#VALUE!" etc. means that error; "(online)" means any non-error.
CHECKS = [
    ("VALID", '=IP.VALID("10.1.2.3/24")', True),
    ("VALID", '=IP.VALID("10.1.2.300")', False),
    ("ADDR", '=IP.ADDR("10.20.30.40/24")', "10.20.30.40"),
    ("ADDR", '=IP.ADDR("10.20.30.40",2)', "10.20."),
    ("OCTET", '=IP.OCTET("10.20.30.40",3)', 30),
    ("OCTET", '=INDEX(IP.OCTET("10.20.30.40"),1,4)', 40),
    ("MASK", '=IP.MASK("10.0.0.0/25")', "255.255.255.128"),
    ("MASKWILD", '=IP.MASKWILD("10.0.0.0/24")', "0.0.0.255"),
    ("MASKLEN", '=IP.MASKLEN("10.0.0.0/24")', 24),
    ("MASKLEN", '=IP.MASKLEN("10.0.0.1")', 32),
    ("TOCIDR", '=IP.TOCIDR("10.0.0.5","255.255.255.128")', "10.0.0.5/25"),
    ("CLASS", '=IP.CLASS("172.16.0.1")', "B"),
    ("NETWORK", '=IP.NETWORK("10.1.2.3/24")', "10.1.2.0"),
    ("NETWORK", '=IP.NETWORK("10.1.2.3/24",TRUE)', "10.1.2.0/24"),
    ("NETWORK", '=IP.NETWORK("10.1.2.3")', "#VALUE!"),
    ("BROADCAST", '=IP.BROADCAST("10.1.2.3/24")', "10.1.2.255"),
    ("RANGE", '=IP.RANGE("10.1.2.3/24")', "10.1.2.0-10.1.2.255"),
    ("HOSTS", '=IP.HOSTS("10.0.0.0/24")', 256),
    ("HOSTS", '=IP.HOSTS("10.0.0.0/24",FALSE)', 254),
    ("HOSTS", '=IP.HOSTS("10.0.0.0/31",FALSE)', 2),
    ("ISNETWORK", '=IP.ISNETWORK("10.1.2.0/24")', True),
    ("ISNETWORK", '=IP.ISNETWORK("10.1.2.5/24")', False),
    ("ISIN", '=IP.ISIN("10.20.30.40","10.20.30.12/24")', True),
    ("ISIN", '=IP.ISIN("10.1.2.3/24","10.0.0.0/8")', True),
    ("ISIN", '=IP.ISIN("10.20.31.1","10.20.30.0/24")', False),
    ("NEXTNET", '=IP.NEXTNET("10.0.0.77/24")', "10.0.1.0/24"),
    ("NEXTNET", '=IP.NEXTNET("255.255.255.0/24")', "#NUM!"),
    ("ADD", '=IP.ADD("10.0.0.255")', "10.0.1.0"),
    ("ADD", '=IP.ADD("10.0.0.5",-5)', "10.0.0.0"),
    ("ADD", '=IP.ADD("255.255.255.255",1)', "#NUM!"),
    ("DD2BIN", '=IP.DD2BIN("192.168.1.1")', "11000000101010000000000100000001"),
    ("BIN2DD", '=IP.BIN2DD("1")', "0.0.0.1"),
    ("DD2DEC", '=IP.DD2DEC("192.168.1.1")', 3232235777),
    ("DEC2DD", "=IP.DEC2DD(3232235777)", "192.168.1.1"),
    ("DD2HEX", '=IP.DD2HEX("192.168.1.1")', "C0A80101"),
    ("EXTRACT", '=IP.EXTRACT("gw 10.0.0.1 and 10.0.0.2")', "10.0.0.1"),
    ("EXTRACT", '=INDEX(IP.EXTRACT("gw 10.0.0.1 and 10.0.0.2",TRUE),1,2)', "10.0.0.2"),
    ("EXTRACT", '=IP.EXTRACT("no address")', "#N/A"),
    ("NSDECRYPT", f'=IP.NSDECRYPT("{COOKIE}","srv")', "10.1.2.3"),
    ("NSDECRYPT", f'=IP.NSDECRYPT("{COOKIE}","port")', 443),
    ("NSDECRYPT", f'=IP.NSDECRYPT("{COOKIE}","vip")', "web-vip"),
    ("LOOKUP", '=IP.LOOKUP("10.1.2.3",$H$2:$H$5,$I$2:$I$5)', "lab"),
    ("LOOKUP", '=IP.LOOKUP("10.9.9.9",$H$2:$H$5,$I$2:$I$5)', "corp"),
    ("LOOKUP", '=IP.LOOKUP("11.0.0.1",$H$2:$H$5,$I$2:$I$5,"none")', "none"),
    ("LOOKUP", '=IP.LOOKUP("11.0.0.1",$H$2:$H$5,$I$2:$I$5)', "#N/A"),
    ("SORT", "=INDEX(IP.SORT($K$2:$K$5),1,1)", "9.0.0.1"),
    ("SORT", "=INDEX(IP.SORT($K$2:$K$5),4,1)", "junk"),
    ("MYIP", "=IP.MYIP()", "(online)"),
    ("INFO", '=IP.INFO("8.8.8.8","org")', "(online)"),
]

def pass_formula(row: int) -> str:
    c, d = f"C{row}", f"D{row}"
    # Desktop Excel: VALUETOTEXT turns an add-in error into its text ("#VALUE!"), so compare exactly.
    # Excel on the web: VALUETOTEXT passes add-in errors through and ERROR.TYPE reports 17 for all of
    # them, so fall back to "it's an error, and it's #N/A exactly when #N/A was expected".
    return (
        f'=IF({d}="(online)",IF(ISERROR({c}),"FAIL","PASS"),'
        f'IFERROR(IF(EXACT(_xlfn.VALUETOTEXT({c}),{d}),"PASS","FAIL"),'
        f'IF(AND(ISERROR({c}),LEFT({d},1)="#",ISNA({c})=({d}="#N/A")),"PASS","FAIL")))'
    )


def build_functions(ws) -> None:
    bold = Font(bold=True)
    ws["A1"] = "Passed:"
    first, last = 4, 3 + len(CHECKS)
    ws["B1"] = f'=COUNTIF(E{first}:E{last},"PASS")&" of {len(CHECKS)}"'
    ws["A1"].font = ws["B1"].font = Font(bold=True, size=13)
    ws["D1"] = 'If column C shows #NAME?, the add-in isn\'t loaded yet: open IP Help on the Data tab, then select C4:C52 and press Ctrl+H, replace "=" with "=" to re-enter the formulas.'
    for col, title in zip("ABCDE", ["Function", "Formula", "Result", "Expected", "Check"]):
        ws[f"{col}3"] = title
        ws[f"{col}3"].font = bold
    for i, (name, formula, expected) in enumerate(CHECKS):
        r = first + i
        ws[f"A{r}"] = name
        ws[f"B{r}"] = formula[1:]  # formula shown as text, without "="
        ws[f"C{r}"] = formula
        cell = ws[f"D{r}"]
        cell.value = expected
        if isinstance(expected, str):
            cell.data_type = "s"  # keep "11000000..." and "10.20." as text
        ws[f"E{r}"] = pass_formula(r)
    green = PatternFill("solid", fgColor="C6EFCE")
    red = PatternFill("solid", fgColor="FFC7CE")
    ws.conditional_formatting.add(f"E{first}:E{last}", CellIsRule(operator="equal", formula=['"PASS"'], fill=green))
    ws.conditional_formatting.add(f"E{first}:E{last}", CellIsRule(operator="equal", formula=['"FAIL"'], fill=red))

    # Lookup table (H:I) and sort input (K) used by the checks above.
    ws["H1"], ws["I1"], ws["K1"] = "Subnet", "Site", "To sort"
    for r, (net, site) in enumerate([("10.0.0.0/8", "corp"), ("10.1.0.0/16", "site"), ("", "blank"), ("10.1.2.0/24", "lab")], 2):
        ws[f"H{r}"], ws[f"I{r}"] = net, site
    for r, v in enumerate(["10.0.0.10", "junk", "9.0.0.1", "10.0.0.2"], 2):
        ws[f"K{r}"] = v
    for col, width in {"A": 12, "B": 52, "C": 36, "D": 36, "E": 8, "H": 14, "I": 8, "K": 12}.items():
        ws.column_dimensions[col].width = width


def build_tools(ws) -> None:
    bold = Font(bold=True)
    ws.column_dimensions["A"].width = 18
    ws.column_dimensions["B"].width = 8
    ws.column_dimensions["F"].width = 100
    steps = [
        (1, "Each block: do the step in column F, using the IP Functions group on the Data tab, and compare with the expected result."),
        (3, "1. IP Sort: select A3:B8 and click IP Sort. Expected: header stays; 9.0.0.1, 10.0.0.2/16, 10.0.0.2/24, 10.0.0.10/24, junk."),
        (4, "   Then click Undo IP. Expected: the original order comes back."),
        (11, "2. Fill IPs, one cell: select only A11 and click IP Fill > IP Addresses. Expected: A12:A26 = 10.0.0.1 through 10.0.0.15."),
        (28, "3. Fill limit: select only A28 and click IP Fill > IP Addresses. Expected: nothing changes; the pane opens with a message about the 65,536 row limit."),
        (31, "4. Fill Subnets down: select A31:A34 and click IP Fill > Subnets. Expected: 192.168.0.64/26, 192.168.0.128/26, 192.168.0.192/26."),
        (37, "5. Fill Subnets across: select A37:D37 and click IP Fill > Subnets. Expected: B37:D37 = 10.0.0.4/30, 10.0.0.8/30, 10.0.0.12/30."),
        (40, "6. Sort with formulas: select A40:A41 and click IP Sort. Expected: refused, with a message to use Convert first."),
        (41, "7. Convert: select A40:A41 and click Convert. Expected: both become text (left-aligned, no formula in the formula bar)."),
        (43, "8. IP Help: click IP Help. Expected: the pane lists all IP.* functions; typing 'mask' in the filter narrows the list."),
    ]
    for row, text in steps:
        ws[f"F{row}"] = text
    ws["F1"].font = bold
    rows = [("Address", "Name"), ("10.0.0.10/24", "a"), ("junk", "b"), ("9.0.0.1", "c"), ("10.0.0.2/24", "e"), ("10.0.0.2/16", "d")]
    for r, (a, b) in enumerate(rows, 3):
        ws[f"A{r}"], ws[f"B{r}"] = a, b
    ws["A3"].font = ws["B3"].font = bold
    ws["A11"] = "10.0.0.0/28"
    ws["A28"] = "10.0.0.0/8"
    ws["A31"] = "192.168.0.0/26"
    ws["A37"] = "10.0.0.0/30"
    ws["A40"] = '=IP.ADD("10.0.0.1",1)'
    ws["A41"] = '=IP.NETWORK("10.1.2.3/24")'


def main() -> None:
    wb = Workbook()
    build_functions(wb.active)
    wb.active.title = "Functions"
    build_tools(wb.create_sheet("Tools"))
    OUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUT)
    print(f"Wrote {OUT} with {len(CHECKS)} function checks")


if __name__ == "__main__":
    main()
