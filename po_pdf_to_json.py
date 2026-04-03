#!/usr/bin/env python3
"""
Garan Manufacturing Corp. Purchase Order PDF -> JSON Converter
Usage:  po_pdf_to_json  <input.pdf>  [output.json]
        Output defaults to same folder, same name, .json extension.
"""
import sys, re, json, os
from pathlib import Path
from collections import defaultdict

try:
    import pdfplumber
except ImportError:
    print("ERROR: pdfplumber not installed.  Run: pip install pdfplumber")
    sys.exit(1)

# ── tiny helpers ─────────────────────────────────────────────────────────────
def _val(txt, pat, default="", flags=0):
    m = re.search(pat, txt, flags)
    return m.group(1).strip() if m else default

def _int(s):
    try: return int(str(s).replace(",","").strip())
    except: return 0

def _float(s):
    try: return float(str(s).replace(",","").replace("$","").strip())
    except: return 0.0

def _lines(t): return [l.strip() for l in t.splitlines() if l.strip()]

def _wbl(page):
    """words-by-line: {round(top): [word, ...]}"""
    d = defaultdict(list)
    for w in page.extract_words():
        d[round(w["top"])].append(w)
    return dict(d)

def _row(words, x_min=0, x_max=9999):
    """Sorted text from words in x range."""
    return " ".join(w["text"] for w in sorted(words, key=lambda w:w["x0"])
                    if x_min <= w["x0"] <= x_max)

# ── page 1  (PO header, vendor, ship-to) ────────────────────────────────────
def parse_page1(page):
    txt = page.extract_text() or ""
    wbl = _wbl(page)

    # Right-column fields (always reliable from plain text)
    pay   = _val(txt, r"PAYMENT TERMS\s*:\s*(.+)")
    trade = _val(txt, r"TRADING TERMS\s*:\s*(.+)")
    port  = _val(txt, r"PORT OF DISCHARGE\s*:\s*(.+)")
    tot_u = _int(_val(txt,  r"TOTAL QTY UNITS\s*:\s*([\d,]+)"))
    tot_c = _int(_val(txt,  r"TOTAL QTY CASES\s*:\s*([\d,]+)"))
    tot_d = _float(_val(txt,r"TOTAL QTY DOLLARS\s*:\s*\$?([\d,\.]+)"))

    # Header fields (left+right merged lines)
    po_num   = _val(txt, r"PO\s*#\s*:\s*(.+?)(?:\s{2,}|\s+ORDER DATE)")
    customer = _val(txt, r"CUSTOMER:\s*(.+)")
    desc     = _val(txt, r"DESCRIPTION\s*:\s*(.+?)(?:\s{2,}|\s+REVISE DATE)")
    otype    = _val(txt, r"ORDER TYPE\s*:\s*(.+?)(?:\s{2,}|\s+EX-COUNTRY)")
    season   = _val(txt, r"SEASON\s*:\s*(\S+)")
    div      = _val(txt, r"DIVISION\s*:\s*(\S+)")
    odate    = _val(txt, r"ORDER DATE\s*:\s*(\d{2}/\d{2}/\d{4})")
    rdate    = _val(txt, r"REVISE DATE\s*:\s*(\d{2}/\d{2}/\d{4})")
    exdate   = _val(txt, r"EX-COUNTRY DATE\s*:\s*(\d{2}/\d{2}/\d{4})")
    order_by = _val(txt, r"ORDER BY\s*:\s*(.+)")
    vid      = _val(txt, r"VENDOR ID\s*:\s*(\S+)")
    contact  = _val(txt, r"CONTACT\s*:\s*(.+?)(?:\s{2,}|TOTAL|$)")

    # ── Vendor name + address: left column only (x < 400) ──
    vendor_name = ""
    vendor_addr = []
    in_v = False
    for top, words in sorted(wbl.items()):
        ll = _row(words, x_max=400)
        full = _row(words)
        if "PURCHASED FROM" in full:
            in_v = True
            vendor_name = re.sub(r"PURCHASED FROM\s*:\s*","",ll).strip()
            continue
        if in_v:
            if any(k in full for k in ("CONTACT :", "TELEPHONE :", "VENDOR ID :")):
                break
            if ll: vendor_addr.append(ll)

    # ── Ship-to: lines after VENDOR ID row, before boilerplate ──
    ship_lines = []
    past_v = False
    for top, words in sorted(wbl.items()):
        full = _row(words)
        if re.search(r"VENDOR ID\s*:", full): past_v = True; continue
        if past_v:
            if re.search(r"TERMS AND|GARAN PURCHASE|THIS PURCHASE|PLEASE SIGN", full): break
            if full: ship_lines.append(full)

    ship_name = ship_lines[0] if ship_lines else ""
    ship_addr, ship_attn, ship_tel = [], "", ""
    for ln in ship_lines[1:]:
        if re.search(r"ATTENTION", ln, re.I):
            ship_attn = re.sub(r"ATTENTION\s*:","",ln,flags=re.I).strip()
        elif re.search(r"^TELEPHONE", ln, re.I):
            ship_tel = re.sub(r"TELEPHONE[:\s]*","",ln,flags=re.I).strip()
        else:
            ship_addr.append(ln)

    return dict(
        po_number=po_num, customer=customer, description=desc,
        order_type=otype, season=season, division=div,
        order_date=odate, revise_date=rdate, ex_country_date=exdate,
        order_by=order_by,
        vendor=dict(name=vendor_name, address=", ".join(vendor_addr),
                    contact=contact, vendor_id=vid),
        payment_terms=pay, trading_terms=trade, port_of_discharge=port,
        total_qty_units=tot_u, total_qty_cases=tot_c, total_qty_dollars=tot_d,
        ship_to=dict(name=ship_name, address=", ".join(ship_addr),
                     attention=ship_attn, telephone=ship_tel),
    )

# ── page 2  (order summary + garment specs) ──────────────────────────────────
SIZE_LABELS = ["0/3M","3/6M","6/9M","12M","18M","24M"]

def parse_page2(page):
    txt = page.extract_text() or ""
    wbl = _wbl(page)

    garan_style    = _val(txt, r"(F\d{6,8})\s+WN")
    cust_style     = _val(txt, r"(HQ\d+)")
    style_name     = _val(txt, r"F\d{6,8}\s+(WN[^\n/]+)")
    fabric_content = _val(txt, r"Body Fabric Content:\s*(.+?)\s*/")
    fabric_weight  = _val(txt, r"Body Fabric Weight:\s*(.+?)\s*/")

    # ── locate size column x-positions from header row ──
    size_x = {}   # x → normalised size label
    for top, words in sorted(wbl.items()):
        row_text = _row(words)
        if re.search(r"0-3M.*3-6M", row_text):
            for w in words:
                raw = w["text"]
                if re.match(r"\d+[-/]?\d*M", raw):
                    norm = raw.replace("-","/")
                    # map "0/3M"->"0/3M" etc
                    size_x[round(w["x0"])] = norm
            break

    def nearest_size(x):
        if not size_x: return None
        return size_x[min(size_x, key=lambda sx: abs(sx-x))]

    # ── find color rows by color-code pattern (e.g. 262A3) ──
    # The PDF has colour code, name, qty-per-size, total, price on nearby rows
    colors = []
    tops_sorted = sorted(wbl.keys())

    for i, top in enumerate(tops_sorted):
        words = wbl[top]
        code_word = next((w for w in words if re.match(r"^\d{3}[A-Z]\d$", w["text"])), None)
        if code_word is None:
            continue

        color_code = code_word["text"]
        # Collect name words on same row (text after code, non-numeric)
        name_parts = [w["text"] for w in sorted(words, key=lambda w:w["x0"])
                      if w["x0"] > code_word["x0"]
                      and not re.match(r"^\$?[\d,\.]+$", w["text"])]

        # Gather nearby rows within ±12 pixels for qty / price data
        size_units = {}   # size_label -> units
        price_unit = 0.0
        price_total = 0.0
        total_units = 0

        for other_top in tops_sorted:
            if abs(other_top - top) > 15:
                continue
            for w in wbl[other_top]:
                txt_w = w["text"]
                x = w["x0"]
                # price: starts with $
                if txt_w.startswith("$"):
                    val = _float(txt_w)
                    if "." in txt_w and val < 10:
                        price_unit = val
                    else:
                        price_total = val
                    continue
                # total units column: far right (x > 600)
                if re.match(r"^\d[\d,]+$", txt_w) and x > 600:
                    total_units = _int(txt_w)
                    continue
                # size quantity: aligned within size column x-range (x 250-550)
                if re.match(r"^\d[\d,]*$", txt_w) and 250 <= x <= 550:
                    val = _int(txt_w)
                    if val > 0:
                        sz = nearest_size(x)
                        if sz:
                            size_units[sz] = val

        size_breakdown = {}
        for sz in SIZE_LABELS:
            size_breakdown[sz] = {"units": size_units.get(sz, 0), "cases": 0}

        colors.append(dict(
            color_code=color_code,
            color_name=" ".join(name_parts),
            unit_price=price_unit,
            total_units=total_units,
            total_cases=0,
            total_price=price_total,
            size_breakdown=size_breakdown,
        ))

    return dict(
        garment_specifications=dict(
            garan_style=garan_style, customer_style=cust_style,
            style_name=style_name.strip(),
            fabric_content=fabric_content, fabric_weight=fabric_weight,
        ),
        colors=colors,
    )

# ── page 3  (packing + cases per size + carton markings) ────────────────────
def parse_page3(page, tot_cases):
    txt = page.extract_text() or ""
    wbl = _wbl(page)

    pack_m  = re.search(r"(\d+)\s+Pcs Pack Box\s+(.+?),\s*Total\s+(\d+)\s+Polybags", txt)
    inner_m = re.search(r"(\d+)\s+Pcs Per Inner Polybag\s+(.+?)\s*/", txt)
    hang_m  = re.search(r"(Flat Pack[^/]+)/", txt)

    packing = dict(
        case_qty        = _int(pack_m.group(1))  if pack_m  else 0,
        inner_qty       = _int(inner_m.group(1)) if inner_m else 0,
        polybags_per_box= _int(pack_m.group(3))  if pack_m  else 0,
        pack_type       = (pack_m.group(1)+" Pcs Pack Box "+pack_m.group(2).strip()+
                           ", Total "+pack_m.group(3)+" Polybags Per Box") if pack_m else "",
        inner_polybag   = (inner_m.group(1)+" Pcs Per Inner Polybag "+inner_m.group(2).strip())
                          if inner_m else "",
        hanger          = hang_m.group(1).strip() if hang_m else "",
    )

    # Size column x-positions
    size_x = {}
    for top, words in sorted(wbl.items()):
        if any(w["text"]=="0-3M" for w in words):
            for w in words:
                if re.match(r"\d+[-/]?\d*M", w["text"]):
                    size_x[round(w["x0"])] = w["text"].replace("-","/")
            break

    def nearest_sz(x):
        if not size_x: return None
        return size_x[min(size_x, key=lambda sx: abs(sx-x))]

    case_by = {}; unit_by = {}
    for top, words in sorted(wbl.items()):
        row = _row(words)
        if re.match(r"Cases\s", row):
            for w in words:
                if re.match(r"^\d[\d,]*$", w["text"].replace(",","")):
                    sz = nearest_sz(w["x0"])
                    if sz: case_by[sz] = _int(w["text"])
        if re.match(r"Units\s", row):
            for w in words:
                if re.match(r"^\d[\d,]*$", w["text"].replace(",","")):
                    sz = nearest_sz(w["x0"])
                    if sz: unit_by[sz] = _int(w["text"])

    # Carton markings / RFID: right column (x > 500) — may be empty if not in text layer
    dept=cat=desc=bg=rfid_col=rfid_rfid=rfid_sea=rfid_wk=""
    for top, words in sorted(wbl.items()):
        rw = [w for w in words if w["x0"] > 500]
        if not rw: continue
        ln = _row(rw)
        if re.search(r"Department:",ln,re.I):
            dept = re.sub(r".*Department:\s*","",ln,flags=re.I).strip()
        elif re.search(r"Category:",ln,re.I):
            cat  = re.sub(r".*Category:\s*","",ln,flags=re.I).strip()
        elif re.search(r"^Description:",ln,re.I):
            desc = re.sub(r"^Description:\s*","",ln,flags=re.I).strip()
        elif re.search(r"Back\s*Ground",ln,re.I):
            bg   = re.sub(r".*Color:\s*","",ln,flags=re.I).strip()
        elif re.search(r"Print\s*Color",ln,re.I):
            rfid_col = re.sub(r".*Color\s*[-:]\s*","",ln,flags=re.I).strip()
        elif re.search(r"RFID\s+with",ln,re.I):
            rfid_rfid = ln.strip()
        elif re.search(r"Season\s*-",ln,re.I):
            rfid_sea  = re.sub(r".*Season\s*-\s*","",ln,flags=re.I).strip()
        elif re.search(r"Set\s*week",ln,re.I):
            rfid_wk   = re.sub(r".*week\s*[-:]\s*","",ln,flags=re.I).strip()

    return dict(
        packing_details=packing,
        case_by_size=case_by, unit_by_size=unit_by,
        carton_markings=dict(department=dept,category=cat,
                             description=desc,background_color=bg),
        inner_poly_bag_rfid_print=dict(print_color=rfid_col,rfid=rfid_rfid,
                                       season=rfid_sea,set_week=rfid_wk),
    )

# ── page 4  (delivery schedule) ──────────────────────────────────────────────
def parse_page4(page):
    txt = page.extract_text() or ""
    date = _val(txt, r"EX-COUNTRY DATE\s*:\s*(\d{2}/\d{2}/\d{4})")
    sched = []
    for m in re.finditer(
            r"^(\d+)\s+(F\d{6,8})\s+(\w+)\s+(REP\w*)\s+([\w\-]+)\s+([\d,]+)",
            txt, re.MULTILINE):
        sched.append(dict(division=m.group(1), style=m.group(2),
                          color=m.group(3), pack=m.group(4),
                          size=m.group(5),
                          total_units=_int(m.group(6)),
                          delivery_date=date))
    return sched

# ── page 5  (fabric performance specs) ──────────────────────────────────────
def parse_page5(page):
    txt = page.extract_text() or ""
    start = txt.find("WN BB LS LAP BODYSUIT")
    if start == -1: start = txt.find("FABRIC PERFORMANCE")
    block = txt[start:] if start != -1 else txt
    specs = []
    for ln in _lines(block):
        if re.match(r"F\d{6}", ln) or "WN BB LS LAP" in ln: continue
        specs.append(ln)
    return specs

# ── assemble ─────────────────────────────────────────────────────────────────
def pdf_to_json(pdf_path):
    with pdfplumber.open(pdf_path) as pdf:
        p = pdf.pages
        p1 = parse_page1(p[0])
        p2 = parse_page2(p[1])
        p3 = parse_page3(p[2], p1["total_qty_cases"])
        delivery  = parse_page4(p[3]) if len(p) > 3 else []
        fab_specs = parse_page5(p[4]) if len(p) > 4 else []

    # merge case counts into size_breakdown
    for color in p2["colors"]:
        color["total_cases"] = p1["total_qty_cases"]
        for sz in color["size_breakdown"]:
            color["size_breakdown"][sz]["cases"] = p3["case_by_size"].get(sz, 0)

    return {
        "purchase_order": {k: p1[k] for k in [
            "po_number","customer","description","order_type","season","division",
            "order_date","revise_date","ex_country_date","order_by","vendor",
            "payment_terms","trading_terms","port_of_discharge",
            "total_qty_units","total_qty_cases","total_qty_dollars","ship_to"]},
        "garment_specifications":            p2["garment_specifications"],
        "colors":                            p2["colors"],
        "packing_details":                   p3["packing_details"],
        "carton_markings":                   p3["carton_markings"],
        "inner_poly_bag_rfid_print":         p3["inner_poly_bag_rfid_print"],
        "fabric_performance_specifications": fab_specs,
        "delivery_schedule":                 delivery,
        "order_totals": dict(
            total_units   = p1["total_qty_units"],
            total_cases   = p1["total_qty_cases"],
            total_dollars = p1["total_qty_dollars"],
        ),
    }

# ── entry point ──────────────────────────────────────────────────────────────
def main():
    if len(sys.argv) < 2:
        print("Garan PO PDF → JSON Converter")
        print("Usage:  po_pdf_to_json  <input.pdf>  [output.json]")
        sys.exit(1)

    pdf_path = sys.argv[1]
    if not os.path.isfile(pdf_path):
        print(f"ERROR: file not found: {pdf_path}"); sys.exit(1)

    json_path = sys.argv[2] if len(sys.argv) >= 3 \
                else str(Path(pdf_path).with_suffix(".json"))

    print(f"Reading : {pdf_path}")
    try:
        result = pdf_to_json(pdf_path)
    except Exception as e:
        import traceback; traceback.print_exc(); sys.exit(1)

    with open(json_path, "w", encoding="utf-8") as f:
        json.dump(result, f, indent=2, ensure_ascii=False)

    po = result["purchase_order"]
    print(f"Saved   : {json_path}")
    print(f"PO #    : {po['po_number']}")
    print(f"Customer: {po['customer']}")
    print(f"Units   : {po['total_qty_units']}  |  Cases: {po['total_qty_cases']}  |  ${po['total_qty_dollars']}")

if __name__ == "__main__":
    main()
