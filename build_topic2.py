"""Topic 2 of the Store 68 Daily Board: KVI / Own Brand / Makro Mail stock monitoring, pack & component,
and O2O item shortage. Reads the five source files from anywhere under this folder and writes JSON datasets.

Names of customers, salespeople (SE), pickers and member numbers are never written out: those sheets are
only summed up.
Usage: python build_topic2.py [out_folder]
"""
import glob, json, os, re, sys, warnings
from collections import defaultdict, Counter
from datetime import datetime, date
import openpyxl

warnings.filterwarnings("ignore")
sys.stdout.reconfigure(encoding="utf-8")
HERE = os.path.dirname(os.path.abspath(__file__))
# the Excel files are looked for here; EXCEL_DIR (set by daily_build.py) narrows it to a day folder (+ fill-ins)
XL = os.environ.get("EXCEL_DIR") or HERE
OUT = sys.argv[1] if len(sys.argv) > 1 else os.path.join(HERE, "data_t2")
os.makedirs(OUT, exist_ok=True)


def find(pattern):
    hits = sorted([h for d in XL.split(os.pathsep) for h in glob.glob(os.path.join(d, "**", pattern), recursive=True)], key=os.path.getmtime)
    if not hits:
        sys.exit(f"{pattern} not found under {XL}")
    print("reading", hits[-1])
    return hits[-1]


def num(v):
    if v is None or isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(",", "").replace("%", "").replace("~", "").strip()
    try:
        return float(s)
    except ValueError:
        return None


def rnd(v, d=2):
    v = num(v)
    return None if v is None else round(v, d)


def txt(v):
    return "" if v is None else str(v).strip()


def code(v):
    n = num(v)
    return str(int(n)) if n is not None and n == int(n) else txt(v)


def day(v):
    if isinstance(v, (datetime, date)):
        return v.strftime("%Y-%m-%d")
    m = re.match(r"(\d{2})[-_/](\w{2,3})[-_/](\d{4})", txt(v))
    if m and not m.group(2).isdigit():
        try:
            return datetime.strptime(f"{m.group(1)}-{m.group(2)}-{m.group(3)}", "%d-%b-%Y").strftime("%Y-%m-%d")
        except ValueError:
            return None
    m = re.match(r"(\d{2})-(\d{2})-(\d{4})", txt(v))
    return f"{m.group(3)}-{m.group(2)}-{m.group(1)}" if m else None


def save(name, rows):
    with open(os.path.join(OUT, name + ".json"), "w", encoding="utf-8") as f:
        json.dump(rows, f, ensure_ascii=False, separators=(",", ":"))
    print(f"{name}: {len(rows)} rows")


DIV = {"FF": "FRESH FOOD", "DF": "DRY FOOD", "NF": "NON FOOD"}

# ------------------------------------------------------------------ stock monitoring item lists
items, meta = [], []
for lst, pattern in (("KVI", "1.KVI Stock Monitoring*.xlsx"), ("Own Brand", "2.OB Stock Monitoring*.xlsx"),
                     ("Makro Mail", "3.Mmail Stock Monitoring*.xlsx")):
    wb = openpyxl.load_workbook(find(pattern), read_only=True, data_only=True)
    for sh in ("FF", "DF", "NF"):
        ws = wb[sh]
        head, started, blanks = {}, False, 0
        for r in ws.iter_rows(max_col=13, values_only=True):
            if not started:
                if txt(r[8]):
                    head[txt(r[8])] = r[10]
                if txt(r[0]).startswith("Mmail #") and lst == "Makro Mail" and not any(m.get("period") for m in meta):
                    meta.append({"key": "Makro Mail period", "period": txt(r[0])})
                started = txt(r[1]) == "Art No"
                continue
            if r[1] is None:
                blanks += 1
                if blanks > 20:
                    break
                continue
            blanks = 0
            stock, oo = num(r[4]), num(r[6]) or 0
            status = "มีของ" if (stock or 0) > 0 else ("ขาด มี order" if oo > 0 else "ขาด ไม่มี order")
            items.append({"key": f"{lst}|{code(r[1])}", "list": lst, "division": DIV[sh], "dept": code(r[0]), "item": code(r[1]),
                          "desc": txt(r[2]), "dms": rnd(r[3], 2), "stock": rnd(stock, 1), "stock_day": rnd(r[5], 0), "on_order": rnd(oo, 0),
                          "reorder": txt(r[7]) if txt(r[7]) not in ("0", "") else "", "last_sale": day(r[8]), "last_del": day(r[9]),
                          "item_status": txt(r[10]), "pack": rnd(r[11], 0), "status": status})
# keys must be unique: an item listed twice in one sheet keeps its first row
seen, uniq = set(), []
for it in items:
    if it["key"] not in seen:
        seen.add(it["key"])
        uniq.append(it)
save("t2_items", uniq)
save("t2_meta", meta)

# KVI price-survey list (KVI file)
wb = openpyxl.load_workbook(find("1.KVI Stock Monitoring*.xlsx"), read_only=True, data_only=True)
ws = wb["New Price Survey (KVI) Lists"]
kvi, upd = [], ""
for i, r in enumerate(ws.iter_rows(max_col=17, values_only=True)):
    if i == 1:
        upd = txt(r[0])
    if i < 3 or r[4] is None or num(r[4]) is None:
        continue
    kvi.append({"key": code(r[4]), "div": txt(r[0]), "buyer": txt(r[1]), "class": f"{code(r[2])} {txt(r[3])}", "item": code(r[4]),
                "name_th": txt(r[5]), "name_en": txt(r[6]), "location": txt(r[7]), "scope": txt(r[8]), "kvi_type": txt(r[9]), "remark": txt(r[10])})
seen, kv2 = set(), []
for k in kvi:
    if k["key"] not in seen:
        seen.add(k["key"])
        kv2.append(k)
save("t2_kvi_list", kv2)
meta.append({"key": "KVI list updated", "period": upd})
save("t2_meta", meta)

# ------------------------------------------------------------------ summary sheet (all items vs store-order items)
wb = openpyxl.load_workbook(find("4.ใบสรุป KVI-OB-MMail*.xlsx"), data_only=True)
ws = wb["Summary"]
summ = []
LISTS = {"MMail": "Makro Mail", "KVI": "KVI", "Own Brand": "Own Brand"}
for r in range(1, ws.max_row + 1):
    b = txt(ws.cell(r, 2).value)
    lst = next((v for k, v in LISTS.items() if b.startswith(k)), None)
    if not lst or "Monitoring" not in b and not b.startswith("Own Brand"):
        continue
    first = next(rr for rr in range(r, r + 12) if txt(ws.cell(rr, 2).value) == "Item in Stock")
    for view, cols in (("ทุกรายการ", (4, 5, 6, 7)), ("Store Order", (9, 10, 11, 12))):
        for c, div in zip(cols, ("FRESH FOOD", "DRY FOOD", "NON FOOD", "Total")):
            ins, nno, no, tot = (num(ws.cell(first + k, c).value) for k in range(4))
            summ.append({"key": f"{lst}|{view}|{div}", "list": lst, "view": view, "division": div, "in_stock": ins,
                         "oos_not_on_order": nno, "oos_on_order": no, "total": tot,
                         "service_level": round(ins / tot * 100, 2) if tot else None})
save("t2_summary", summ)

# pack & component
pk = []
for r in list(wb["Pack"].iter_rows(min_row=2, values_only=True)):
    if r[3] is None:
        continue
    ps, cs = num(r[6]) or 0, num(r[10]) or 0
    # packs are mostly kept at zero stock; what matters is whether the component behind the pack has stock
    flag = "Pack มีของ" if ps > 0 else ("Component มีของ" if cs > 0 else "Component หมด")
    pk.append({"key": f"{code(r[3])}|{code(r[8])}", "group": txt(r[0]), "dept": code(r[1]), "class": code(r[2]), "pack_item": code(r[3]),
               "pack_desc": txt(r[5]), "pack_stock": rnd(ps, 1), "pack_price": rnd(r[7]), "comp_item": code(r[8]), "comp_desc": txt(r[9]),
               "comp_stock": rnd(cs, 1), "comp_price": rnd(r[11]), "dms": rnd(r[12], 2), "flag": flag})
seen, pk2 = set(), []
for p in pk:
    if p["key"] not in seen:
        seen.add(p["key"])
        pk2.append(p)
save("t2_pack", pk2)

save("t2_meta", meta)
