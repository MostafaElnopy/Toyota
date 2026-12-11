# -*- coding: utf-8 -*-
# work_tools.py - أدوات شغلي (قطع غيار تويوتا) - برنامج واحد فيه 4 تبويبات:
#   1) تحويل الفواتير  (كان mesh.py)
#   2) فصل الفواتير    (كان split.py + فصل_الفواتير.py)
#   3) طباعة الفواتير  (كان MESH3.py)  - ويندوز بس
#   4) قائمة الملفات   (كان FileLister.exe)
# تثبيت مرة واحدة:  pip install openpyxl xlrd
# تشغيل:            python work_tools.py
import os, re, csv, json, struct, zipfile, datetime, subprocess, threading, time
from pathlib import Path
from copy import copy
try:
    import openpyxl
    from openpyxl.styles import PatternFill, Font
    RED = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")
except Exception:
    openpyxl = None
try:
    import xlrd
except Exception:
    xlrd = None

# =====================================================================
# المنطق (من غير واجهة) - تقدر تشغّله وتختبره لوحده
# =====================================================================
def format_itemno(raw):
    """كود القطعة: شرطة بعد كل 5 حروف/أرقام"""
    s = str(raw).strip().replace("-", "").replace(" ", "")
    if not s:
        return s
    return "-".join(s[i:i + 5] for i in range(0, len(s), 5))

def fmt(v, dec):
    try:
        return f"{float(v):.{dec}f}"
    except Exception:
        return str(v)

def natural_key(s):
    return [int(c) if c.isdigit() else c.lower() for c in re.split(r'(\d+)', s)]

def need_openpyxl():
    if openpyxl is None:
        raise RuntimeError("لازم تثبّت openpyxl:  pip install openpyxl")

def read_excel(path):
    """يرجّع كل الصفوف (قايمة قوايم) من أول شيت. يقبل xls / xlsx / xlsm / csv"""
    low = path.lower()
    if low.endswith(".csv"):
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            return [row for row in csv.reader(f)]
    if low.endswith(".xls"):
        if xlrd is None:
            raise RuntimeError("لازم تثبّت xlrd علشان ملفات xls:  pip install xlrd")
        sh = xlrd.open_workbook(path).sheet_by_index(0)
        return [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)]
    need_openpyxl()
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb.active
    return [[c.value for c in row] for row in ws.iter_rows()]

def _get(vals, i):
    return vals[i] if (i is not None and i < len(vals)) else ""

def parse_company(path):
    """فاتورة الشركة: صف العناوين اللي فيه Part Number (غالباً صف 7)"""
    all_rows = read_excel(path)
    hdr = 6
    for i, r in enumerate(all_rows[:40]):
        if any(str(x).strip() == "Part Number" for x in r):
            hdr = i
            break
    if hdr >= len(all_rows):
        return "", []
    headers = [str(x).strip() if x is not None else "" for x in all_rows[hdr]]
    idx = {h: i for i, h in enumerate(headers) if h}
    def col(*names):
        for n in names:
            if n in idx:
                return idx[n]
        return None
    c_part = col("Part Number"); c_qty = col("Issued Quantity"); c_price = col("Unit Price")
    c_disc = col("Discount %"); c_inv = col("Invoice Number")
    rows = []; inv_no = ""
    for r in range(hdr + 1, len(all_rows)):
        vals = all_rows[r]
        if all(v in ("", None) for v in vals):
            continue
        if c_inv is not None and _get(vals, c_inv):
            inv_no = str(_get(vals, c_inv)).strip()
        part = _get(vals, c_part)
        if isinstance(part, float) and part.is_integer():
            part = str(int(part))
        else:
            part = str(part).strip() if part is not None else ""
        qty = _get(vals, c_qty); price = _get(vals, c_price); disc = _get(vals, c_disc)
        problems = []
        if not part:
            problems.append("كود القطعة FITEMNO فاضي")
        elif len(part) < 5:
            problems.append(f"كود القطعة {part} قصير جدا")
        try:
            q = float(qty)
            if q == 0: problems.append("الكمية FQTY = 0")
            elif q < 0: problems.append(f"الكمية FQTY بالسالب {qty}")
        except Exception:
            problems.append(f"الكمية FQTY مش رقم: {qty}")
        try:
            pr = float(price)
            if pr == 0: problems.append("السعر FPRICE = 0")
            elif pr < 0: problems.append(f"السعر FPRICE بالسالب {price}")
        except Exception:
            problems.append(f"السعر FPRICE مش رقم: {price}")
        try:
            d = float(disc)
            if d == 0: problems.append("الخصم (DISC) = 0 - هيترتك 0 في ملف الـ DBF - راجع فاتورة الشركة")
            elif d < 0: problems.append(f"الخصم FDISC بالسالب {disc}")
            elif d > 100: problems.append(f"الخصم FDISC أكبر من 100%: {disc}")
        except Exception:
            problems.append(f"الخصم FDISC مش رقم أو فاضي: {disc}")
        if not inv_no:
            problems.append("رقم الفاتورة فاضي")
        orig = {hn: vals[hi] for hi, hn in enumerate(headers) if hn and hi < len(vals)}
        rows.append({"FITEMNO": format_itemno(part), "FQTY": fmt(qty, 3), "FPRICE": fmt(price, 2),
                     "FDISC": fmt(disc, 2), "ملاحظة": " | ".join(problems), "_red": bool(problems),
                     "_inv": inv_no, "_orig": orig, "_headers": headers})
    return inv_no, rows

def parse_free(path):
    all_rows = read_excel(path)
    hdr_idx = 0
    for i, r in enumerate(all_rows):
        if any(v not in ("", None) for v in r):
            hdr_idx = i
            break
    if not all_rows:
        return "", []
    headers = [str(x).strip() if x not in (None, "") else f"COL{i}" for i, x in enumerate(all_rows[hdr_idx])]
    rows = []
    for r in all_rows[hdr_idx + 1:]:
        if all(v in ("", None) for v in r):
            continue
        d = {headers[i]: (str(r[i]).strip() if r[i] is not None else "") for i in range(min(len(headers), len(r)))}
        probs = [f"عمود {k} فاضي" for k, v in d.items() if v == ""]
        d["_red"] = bool(probs); d["ملاحظة"] = " | ".join(probs)
        rows.append(d)
    return "", rows

def write_xlsx(rows, headers, path, with_note=True):
    need_openpyxl()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Sheet"
    hs = headers + (["ملاحظة"] if with_note and rows and "ملاحظة" in rows[0] else [])
    ws.append(hs)
    for r in rows:
        ws.append([r.get(h, "") for h in hs])
        if r.get("_red"):
            for c in ws[ws.max_row]:
                c.fill = RED
    wb.save(path)

def write_dbf(rows, headers, path):
    """DBF حقيقي (dBase III) - الأعمدة الأربعة بس بدون ملاحظة، والنص بترميز cp1256"""
    dbf_headers = [h for h in headers if h != "ملاحظة" and not h.startswith("_")]
    spec = {"FITEMNO": ("C", 20, 0), "FQTY": ("N", 12, 3), "FPRICE": ("N", 12, 2), "FDISC": ("N", 10, 2)}
    fields = []; used = set()
    for h in dbf_headers:
        typ, length, dec = spec.get(h, ("C", 30, 0))
        safe = "".join(c for c in h if c.isascii() and (c.isalnum() or c == "_"))[:10].upper() or "FIELD"
        base, n = safe, 1
        while safe in used:
            n += 1; safe = base[:10 - len(str(n))] + str(n)
        used.add(safe)
        fields.append((safe, typ, length, dec, h))
    header_len = 32 + 32 * len(fields) + 1
    rec_len = 1 + sum(f[2] for f in fields)
    now = datetime.datetime.now()
    header = struct.pack('<BBBBIHH20x', 0x03, now.year - 1900, now.month, now.day, len(rows), header_len, rec_len)
    desc = b''
    for safe, typ, length, dec, _o in fields:
        desc += struct.pack('<11s c I B B 14x', safe.encode('ascii').ljust(11, b'\x00'), typ.encode('ascii'), 0, length, dec)
    desc += b'\x0D'
    with open(path, 'wb') as f:
        f.write(header); f.write(desc)
        for r in rows:
            f.write(b' ')
            for safe, typ, length, dec, orig in fields:
                v = r.get(orig, "")
                if typ == "N":
                    try: s = f"{float(v):.{dec}f}"
                    except Exception: s = "0"
                    if len(s) > length: s = "0"          # رقم أكبر من الحقل: بدل ما يتقطع غلط
                    f.write(s.encode('ascii').rjust(length, b' '))
                else:
                    f.write(str(v).encode('cp1256', errors='ignore')[:length].ljust(length, b' '))
        f.write(b'\x1A')

def convert_files(files, mode, out, want_xlsx=True, want_dbf=True, want_csv=False, merged=True, make_zip=False, log=lambda s: None):
    """تحويل الفواتير. يرجّع قاموس بالإحصائيات والصفوف الحمرا."""
    parsed = []; all_rows = []; errors = []
    for fp in files:
        base = os.path.splitext(os.path.basename(fp))[0]
        try:
            if mode == "company":
                inv, rows = parse_company(fp); headers = ["FITEMNO", "FQTY", "FPRICE", "FDISC"]
            else:
                inv, rows = parse_free(fp); headers = [h for h in (list(rows[0].keys()) if rows else []) if not h.startswith("_")]
        except Exception as e:
            errors.append(f"{base}: {e}"); log(f"❌ {base}: {e}"); continue
        if not rows:
            log(f"⚠️ {base}: مفيش صفوف"); continue
        parsed.append((base, headers, rows)); all_rows.extend(rows)
    seen = {}
    for r in all_rows:
        key = (r.get('_inv', ''), r.get('FITEMNO', ''))
        if key in seen and r.get('FITEMNO'):
            r['_red'] = True
            r['ملاحظة'] = (r.get('ملاحظة', '') + ' | ' if r.get('ملاحظة') else '') + f"كود القطعة {r.get('FITEMNO')} مكرر في نفس الفاتورة"
        else:
            seen[key] = 1
    red_rows = [r for r in all_rows if r.get("_red")]
    os.makedirs(out, exist_ok=True)
    for base, headers, rows in parsed:
        if want_xlsx: write_xlsx(rows, headers, os.path.join(out, base + ".xlsx"))
        if want_dbf: write_dbf(rows, headers, os.path.join(out, base + ".dbf"))
        if want_csv:
            with open(os.path.join(out, base + ".csv"), "w", newline="", encoding="utf-8-sig") as f:
                w = csv.DictWriter(f, fieldnames=headers); w.writeheader()
                for r in rows: w.writerow({h: r.get(h, "") for h in headers})
        log(f"✔ {base}: {len(rows)} صف - أحمر: {sum(1 for r in rows if r.get('_red'))}")
    all_headers = parsed[0][1] if parsed else []
    if merged and all_rows:
        if want_xlsx: write_xlsx(all_rows, all_headers, os.path.join(out, "ALL_INVOICES.xlsx"))
        if want_dbf: write_dbf(all_rows, all_headers, os.path.join(out, "ALL_INVOICES.dbf"))
    if red_rows:
        need_openpyxl()
        wb = openpyxl.Workbook(); ws = wb.active; ws.title = "الصفوف الحمرا"
        keys = []
        for r in red_rows:                       # كل أعمدة ملف الشركة (من كل الصفوف مش أول صف بس)
            for k in (r.get('_orig') or {}):
                if k not in keys: keys.append(k)
        ws.append(["رقم الفاتورة"] + keys + ["المشكلة"])
        for r in red_rows:
            o = r.get('_orig') or {}
            ws.append([r.get('_inv', '')] + [o.get(k, "") for k in keys] + [r.get('ملاحظة', '')])
        for row in ws.iter_rows(min_row=2):
            for c in row: c.fill = RED
        wb.save(os.path.join(out, "RED_ROWS_الصفوف_الحمرا.xlsx"))
        with open(os.path.join(out, "RED_ROWS.csv"), "w", newline="", encoding="utf-8-sig") as f:
            hs = all_headers + ["ملاحظة"]; w = csv.DictWriter(f, fieldnames=hs); w.writeheader()
            for r in red_rows: w.writerow({h: r.get(h, "") for h in hs})
    report = {"total_files": len(files), "converted": len(parsed), "total_rows": len(all_rows), "red_rows": len(red_rows), "errors": errors}
    with open(os.path.join(out, "report.json"), "w", encoding="utf-8") as f:
        json.dump(report, f, ensure_ascii=False, indent=2)
    lines = ["=" * 50, "تقرير التحويل", f"التاريخ: {datetime.datetime.now():%Y-%m-%d %H:%M}", "=" * 50,
             f"عدد الملفات: {len(files)}", f"عدد اللي اتحول: {len(parsed)}", f"عدد الصفوف: {len(all_rows)}",
             f"عدد الصفوف الحمرا: {len(red_rows)}", ""]
    if errors: lines += ["ملفات فيها مشاكل:"] + [" - " + e for e in errors] + [""]
    if red_rows:
        for i, r in enumerate(red_rows, 1):
            lines += ["=" * 60, f"صف أحمر رقم {i} - رقم الفاتورة: {r.get('_inv', '')}", "الصف كامل زي ما هو في ملف الشركة:"]
            for k, v in (r.get('_orig') or {}).items(): lines.append(f"    {k}: {v}")
            lines += [f"بعد التحويل: FITEMNO={r.get('FITEMNO','')} | FQTY={r.get('FQTY','')} | FPRICE={r.get('FPRICE','')} | FDISC={r.get('FDISC','')}",
                      f"المشكلة: {r.get('ملاحظة','')}", ""]
    else:
        lines.append("مفيش صفوف حمرا - كل الصفوف سليمة")
    for nm in ("تقرير.txt", "Report.txt"):
        with open(os.path.join(out, nm), "w", encoding="utf-8") as f: f.write("\n".join(lines))
    zp = ""
    if make_zip:
        zp = os.path.join(out, "converted.zip")
        with zipfile.ZipFile(zp, "w", zipfile.ZIP_DEFLATED) as z:
            for fn in os.listdir(out):
                if fn.endswith((".xlsx", ".dbf", ".csv", ".txt")): z.write(os.path.join(out, fn), fn)
    return {"report": report, "red_rows": red_rows, "all_rows": all_rows, "zip": zp}

# ---------- فصل الفواتير ----------
def clean_name(name):
    for ch in ["/", "\\", "?", "*", "[", "]", ":"]:
        name = name.replace(ch, "-")
    return name[:31]

def split_find_col(headers, names, exact_first=True):
    """يلاقي العمود: يدوّر على تطابق تام الأول وبعدين احتواء (علشان Price ماتمسكش Total Net Price)"""
    low = [h.lower() for h in headers]
    for n in names:
        if n.lower() in low:
            return low.index(n.lower())
    for n in names:
        for i, h in enumerate(low):
            if n.lower() in h:
                return i
    return None

def sheet_rows(path, sheet=None):
    """(قايمة أسماء الشيتات, الصفوف كقيم, ورقة openpyxl أو None)"""
    low = path.lower()
    if low.endswith(".xls"):
        if xlrd is None: raise RuntimeError("لازم تثبّت xlrd:  pip install xlrd")
        bk = xlrd.open_workbook(path); names = bk.sheet_names()
        sh = bk.sheet_by_name(sheet) if sheet else bk.sheet_by_index(0)
        return names, [[sh.cell_value(r, c) for c in range(sh.ncols)] for r in range(sh.nrows)], None
    need_openpyxl()
    wb = openpyxl.load_workbook(path, data_only=True)
    ws = wb[sheet] if sheet else wb.active
    return wb.sheetnames, [[c.value for c in row] for row in ws.iter_rows()], ws

def code_cmp_key(code):
    """ترتيب الكود: اللي بيبدأ برقم الأول، واللي بيبدأ بحرف في الآخر، وجوه كل مجموعة مقارنة نصية عادية"""
    s = str(code).strip().replace("-", "").replace(" ", "").upper()
    return (0 if s[:1].isdigit() else 1, s)

def find_header(rows, groups, limit=40):
    """يلاقي صف العناوين (أول 40 صف): أول صف فيه عمود من كل مجموعة أسماء"""
    for i, r in enumerate(rows[:limit]):
        hs = [str(x).strip() if x not in (None, "") else "" for x in r]
        if all(split_find_col(hs, g) is not None for g in groups): return i
    return 0

def _fmt_code(v):
    if v in (None, ""): return v
    if isinstance(v, float) and v.is_integer(): v = int(v)
    s = str(v).strip().replace("-", "").replace(" ", "")
    return format_itemno(s) if len(s) >= 6 else s

def _write_part_file(path, headers, lines, ws_src, wanted, col_item, add_cols):
    """يكتب ملف إكسيل واحد. add_cols=True: عمود م (تسلسل) + pn (كود بشرطة) وبعدهم الأعمدة الأصلية، والصفوف مترتبة بالكود"""
    need_openpyxl()
    wb = openpyxl.Workbook(); nws = wb.active; nws.title = clean_name(Path(path).stem)
    if add_cols and col_item is not None:
        lines = sorted(lines, key=lambda r: code_cmp_key(_get(r, col_item)))
        nws.append(["م", "pn"] + [headers[c] for c in wanted]); off = 2
    else:
        nws.append([headers[c] for c in wanted]); off = 0
    for c in range(1, len(wanted) + 1):
        if ws_src is not None:
            f0 = ws_src.cell(row=1, column=wanted[c - 1] + 1).font
            if f0: nws.cell(row=1, column=c + off).font = copy(f0)
    for i, r in enumerate(lines, start=1):
        line = []
        for c in wanted:
            v = _get(r, c)
            if c == col_item: v = _fmt_code(v)
            line.append(v)
        if off: line = [i, _fmt_code(_get(r, col_item))] + line
        nws.append(line)
    for col in nws.columns:
        ml = max((len(str(c.value)) if c.value is not None else 0) for c in col)
        nws.column_dimensions[col[0].column_letter].width = min(ml + 4, 30)
    wb.save(path)

def _unique(folder, name, ext=".xlsx"):
    p = Path(folder) / (name + ext); n = 2
    while p.exists():
        p = Path(folder) / f"{name} - {n}{ext}"; n += 1
    return p

def split_invoices(path, sheet=None, mode="four", log=lambda s: None, out_dir=None, prefix="", add_cols=True):
    """mode='four': الأعمدة الأربعة (FITEMNO,FQTY,FPRICE,FDISC) بشرطة، فولدر بتاريخ اليوم + الفواتير.txt/xlsx
       mode='all' : كل الأعمدة من غير عمود الفاتورة، فولدر Invoices
       mode='disc': ملف لكل نسبة خصم (الأعمدة الأربعة)
       out_dir: مكان الحفظ (الافتراضي جنب الملف) - prefix: اسم يتحط قبل اسم كل ملف
       add_cols: عمود م (تسلسل) وعمود pn (كود بشرطة) وترتيب بالكود من الصغير للكبير
       كل ملف اسمه فيه عدد الأصناف: «<اسم> (45 صنف).xlsx»"""
    _, rows, ws = sheet_rows(path, sheet)
    if not rows: raise RuntimeError("الشيت فاضي")
    h0 = find_header(rows, [["FITEMNO", "ITEMNO", "Part Number"]] + ([["FDISC", "Discount %", "DISC"]] if mode == "disc" else [["فاتورة", "invoice number", "invoice", "billing doc"]]))
    if h0 and ws is not None: ws = None            # الخطوط الأصلية بس لو العناوين في أول صف
    rows = rows[h0:]
    headers = [str(x).strip() if x not in (None, "") else "" for x in rows[0]]
    col_item = split_find_col(headers, ["FITEMNO", "ITEMNO", "Part Number"])
    inv_col = split_find_col(headers, ["فاتورة", "invoice number", "invoice", "billing doc"])
    col_qty = split_find_col(headers, ["FQTY", "Issued Quantity", "QTY"])
    col_price = split_find_col(headers, ["FPRICE", "Unit Price", "PRICE"])
    col_disc = split_find_col(headers, ["FDISC", "Discount %", "DISC"])
    if mode == "disc":
        if col_disc is None or col_item is None: raise RuntimeError("ملقيتش عمود الخصم أو الكود")
        wanted = sorted(c for c in [col_item, col_qty, col_price, col_disc] if c is not None)
        key_col = col_disc
    else:
        if inv_col is None:
            if mode == "four": raise RuntimeError("ملقيتش عمود فاتورة")
            inv_col = len(headers) - 1
        key_col = inv_col
        if mode == "four":
            wanted = sorted(c for c in [col_item, col_qty, col_price, col_disc] if c is not None)
            log(f"الصنف:{col_item} الكمية:{col_qty} السعر:{col_price} الخصم:{col_disc} الفاتورة:{inv_col}")
        else:
            wanted = [i for i in range(len(headers)) if i != inv_col]
            if col_item is None or col_item not in wanted: col_item = wanted[0] if wanted else None
    groups = {}
    for r in rows[1:]:
        v = _get(r, key_col)
        if v in (None, "") or str(v).strip() == "": continue
        if mode == "disc":
            try: v = round(float(v), 2)
            except Exception: v = str(v).strip()
            if isinstance(v, float) and v.is_integer(): v = int(v)
        elif isinstance(v, float) and v.is_integer(): v = int(v)
        groups.setdefault(str(v).strip(), []).append(r)
    if not groups: raise RuntimeError("مفيش بيانات في العمود ده")
    base = Path(out_dir) if out_dir else Path(path).parent
    if mode == "four":
        today = datetime.datetime.now().strftime("%d.%m.%Y")
        out_folder = base / today; n = 2
        while out_folder.exists():
            out_folder = base / f"{today} - {n}"; n += 1
    elif mode == "disc":
        out_folder = base / ("خصومات " + datetime.datetime.now().strftime("%d.%m.%Y")); n = 2
        while out_folder.exists():
            out_folder = base / f"خصومات {datetime.datetime.now():%d.%m.%Y} - {n}"; n += 1
    else:
        out_folder = base / "Invoices"
    out_folder.mkdir(parents=True, exist_ok=True)
    pre = (prefix.strip() + " ") if prefix and prefix.strip() else ""
    names = []; made = []
    items = groups.items()
    if mode == "disc": items = sorted(items, key=lambda kv: (float(kv[0]) if re.fullmatch(r"-?\d+(\.\d+)?", kv[0]) else 1e9))
    for key, rs in items:
        label = f"خصم {key}%" if mode == "disc" else key
        fname = clean_name_file(f"{pre}{label} ({len(rs)} صنف)")
        p = _unique(out_folder, fname)
        _write_part_file(p, headers, rs, ws, wanted, col_item, add_cols)
        names.append(key); made.append(p.name)
        log(f"عملت: {p.name}")
    if mode != "all":
        with open(out_folder / ("الفواتير.txt" if mode == "four" else "الخصومات.txt"), "w", encoding="utf-8") as f:
            f.write("\n".join(f"{n}  ({len(groups[n])} صنف)" for n in names) + f"\n\nالعدد: {len(names)}\n")
        if mode == "four":
            sw = openpyxl.Workbook(); s = sw.active; s.title = "الفواتير"; s.append(["رقم الفاتورة", "عدد الأصناف"])
            for nm in names: s.append([nm, len(groups[nm])])
            s.append([f"عدد الفواتير: {len(names)}"]); s.column_dimensions["A"].width = 25
            sw.save(out_folder / "الفواتير.xlsx")
    return len(names), str(out_folder)

def clean_name_file(name):
    for ch in '/\\?*:"<>|[]':
        name = name.replace(ch, "-")
    return name.strip()[:150]

# ---------- قائمة الملفات ----------
EXCEL_EXT = (".xlsx", ".xls", ".xlsm", ".csv")
def fmt_size(b):
    if b >= 1024 * 1024 * 1024: return f"{b / 1024 ** 3:.2f} GB"
    if b >= 1024 * 1024: return f"{b / 1024 ** 2:.1f} MB"
    return f"{b / 1024:.1f} KB"

def scan_files(folder, kind="all", recursive=True, progress=None, cancel=None, with_dirs=False):
    """يمسح الفولدر (أو درايف كامل). أي نوع ملفات. يرجّع (صفوف, عدد الفولدرات)
       الصف = (الاسم بدون الامتداد, الامتداد, الحجم بالبايت, التاريخ, المسار النسبي)"""
    out = []; ndirs = 0; folder = str(folder)
    stack = [folder]
    while stack:
        cur = stack.pop()
        if cancel and cancel(): break
        try:
            with os.scandir(cur) as it: ents = list(it)
        except Exception:
            continue                                   # ممنوع الدخول / System Volume Information
        rel = os.path.relpath(cur, folder); rel = "" if rel == "." else rel
        for e in sorted(ents, key=lambda x: natural_key(x.name)):
            try:
                if e.is_dir(follow_symlinks=False):
                    ndirs += 1
                    if recursive: stack.append(e.path)
                    continue
                if not e.is_file(follow_symlinks=False): continue
                nm, ext = os.path.splitext(e.name); low = e.name.lower()
                if kind == "pdf" and ext.lower() != ".pdf": continue
                if kind == "excel" and ext.lower() not in EXCEL_EXT: continue
                if kind == "image" and ext.lower() not in (".jpg", ".jpeg", ".png", ".gif", ".bmp", ".webp", ".tif", ".tiff", ".heic"): continue
                if kind == "word" and ext.lower() not in (".doc", ".docx", ".odt", ".rtf"): continue
                if kind == "zip" and ext.lower() not in (".zip", ".rar", ".7z", ".tar", ".gz"): continue
                stt = e.stat()
                out.append((nm, ext.lstrip(".").upper(), stt.st_size,
                            datetime.datetime.fromtimestamp(stt.st_mtime).strftime("%Y-%m-%d %H:%M"), rel))
            except Exception:
                continue
        if progress: progress(len(out), ndirs, cur)
    out.sort(key=lambda r: (natural_key(r[4]), natural_key(r[0])))
    return out, ndirs

def list_files(folder, kind="all"):
    """نسخة قديمة بسيطة (فولدر واحد) - للتوافق"""
    rows, _ = scan_files(folder, kind, recursive=False)
    return [(r[0], r[1], round(r[2] / 1024, 1), r[3]) for r in rows]

def export_file_list(rows, path, names_only=False):
    """rows من scan_files. اسماء فقط = عمود الاسم (مع الامتداد)"""
    need_openpyxl()
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = "قائمة الملفات"; ws.sheet_view.rightToLeft = True
    if names_only:
        ws.append(["اسم الملف"])
    else:
        ws.append(["م", "اسم الملف (بدون الامتداد)", "النوع", "الحجم", "تاريخ التعديل", "المسار"])
    for c in ws[1]:
        c.font = Font(bold=True, color="FFFFFF"); c.fill = PatternFill(start_color="0F172A", end_color="0F172A", fill_type="solid")
    for i, r in enumerate(rows, start=1):
        if names_only: ws.append([r[0] + ("." + r[1].lower() if r[1] else "")])
        else: ws.append([i, r[0], r[1], fmt_size(r[2]), r[3], r[4]])
    widths = (60,) if names_only else (6, 45, 10, 12, 20, 45)
    for col, w in zip("ABCDEF", widths): ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    wb.save(path)

def export_file_list_txt(rows, path, names_only=False):
    with open(path, "w", encoding="utf-8-sig") as f:
        for r in rows:
            nm = r[0] + ("." + r[1].lower() if r[1] else "")
            f.write(nm + "\n" if names_only else f"{os.path.join(r[4], nm) if r[4] else nm}\t{fmt_size(r[2])}\t{r[3]}\n")

# =====================================================================
# الواجهة
# =====================================================================
def run_gui():
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox, scrolledtext
    BG = "#F1F5F9"; DARK = "#0F172A"; BLUE = "#2563EB"; GREEN = "#16A34A"; ORANGE = "#F59E0B"; REDC = "#EF4444"; MUTED = "#64748B"

    root = tk.Tk(); root.title("أدوات شغلي - قطع غيار تويوتا"); root.geometry("1000x820"); root.configure(bg=BG)
    tk.Label(root, text="🧰 أدوات شغلي", font=("Arial", 18, "bold"), bg=DARK, fg="white", pady=10).pack(fill="x")
    nb = ttk.Notebook(root); nb.pack(fill="both", expand=True, padx=8, pady=8)
    ui = lambda fn, *a: root.after(0, lambda: fn(*a))          # تحديث الواجهة من أي خيط بأمان

    def btn(parent, text, cmd, bg, w=16, **kw):
        b = tk.Button(parent, text=text, command=cmd, bg=bg, fg="white", font=("Arial", 11, "bold"), relief="flat", padx=8, pady=8, width=w, cursor="hand2", **kw)
        return b

    # ---------------- تبويب 1: تحويل الفواتير ----------------
    t1 = tk.Frame(nb, bg=BG); nb.add(t1, text="🧾 تحويل الفواتير")
    st = {"files": [], "out": "", "dir": ""}
    mode = tk.StringVar(value="company")
    fx = {"xlsx": tk.BooleanVar(value=True), "dbf": tk.BooleanVar(value=True), "csv": tk.BooleanVar(value=False)}
    merged = tk.BooleanVar(value=True); mzip = tk.BooleanVar(value=False)
    mf = tk.Frame(t1, bg=BG); mf.pack(fill="x", padx=10, pady=8)
    for v, t in (("company", "🏢 فواتير الشركة (FITEMNO/FQTY/FPRICE/FDISC)"), ("free", "🔀 تحويل حر (الأعمدة زي ما هي)")):
        tk.Radiobutton(mf, text=t, variable=mode, value=v, bg=BG, font=("Arial", 11, "bold")).pack(side="left", padx=8)
    lb1 = tk.Listbox(t1, height=6, font=("Arial", 10)); lb1.pack(fill="x", padx=10)
    lg1 = scrolledtext.ScrolledText(t1, height=9, font=("Arial", 10), bg=DARK, fg="#E2E8F0")
    red_txt = scrolledtext.ScrolledText(t1, height=7, font=("Arial", 10), fg="#7F1D1D")
    stat1 = tk.Label(t1, text="جاهز", bg=BG, fg=GREEN, font=("Arial", 11, "bold"))
    def add1(paths):
        for p in paths:
            p = str(p).strip("{} ")
            if p and p not in st["files"] and p.lower().endswith((".xls", ".xlsx", ".xlsm", ".csv")):
                st["files"].append(p)
        lb1.delete(0, "end"); [lb1.insert("end", f) for f in st["files"]]
    def pick1():
        fs = filedialog.askopenfilenames(title="اختار ملفات الفواتير", filetypes=[("Excel/CSV", "*.xls *.xlsx *.xlsm *.csv")])
        if fs: add1(fs)
    def log1(s): ui(lambda: (lg1.insert("end", s + "\n"), lg1.see("end")))
    def go1():
        if not st["files"]: messagebox.showwarning("تنبيه", "اختار ملفات الأول"); return
        out = st["dir"] or filedialog.askdirectory(title="اختار فولدر الناتج")
        if not out: return
        st["out"] = out
        try:
            r = convert_files(st["files"], mode.get(), out, fx["xlsx"].get(), fx["dbf"].get(), fx["csv"].get(), merged.get(), mzip.get(), log1)
        except Exception as e:
            messagebox.showerror("خطأ", str(e)); return
        rep = r["report"]; red_txt.delete("1.0", "end")
        if not r["red_rows"]: red_txt.insert("end", "مفيش صفوف حمرا ✅\n")
        for x in r["red_rows"][:100]:
            red_txt.insert("end", f"🔴 فاتورة {x.get('_inv','')} | {x.get('FITEMNO','')} | المشكلة: {x.get('ملاحظة','')}\n")
        stat1.config(text=f"✅ خلص! {rep['converted']} ملف • {rep['total_rows']} صف • {rep['red_rows']} صف أحمر" + (f" • ❌ {len(rep['errors'])} ملف فيه مشكلة" if rep['errors'] else ""))
        messagebox.showinfo("خلص", f"الملفات في: {out}")
    def open_rep():
        p = os.path.join(st["out"], "تقرير.txt") if st["out"] else ""
        if p and os.path.exists(p):
            try: os.startfile(p)
            except Exception: messagebox.showinfo("التقرير", p)
        else: messagebox.showwarning("تنبيه", "حوّل الأول")
    bf = tk.Frame(t1, bg=BG); bf.pack(pady=6)
    btn(bf, "📂 اختار ملفات", pick1, BLUE).pack(side="left", padx=4)
    btn(bf, "⚡ حوّل الكل", go1, GREEN, 18).pack(side="left", padx=4)
    btn(bf, "📄 افتح التقرير", open_rep, DARK).pack(side="left", padx=4)
    btn(bf, "🗑 مسح القائمة", lambda: (st["files"].clear(), lb1.delete(0, "end")), MUTED).pack(side="left", padx=4)
    of1 = tk.Frame(t1, bg=BG); of1.pack(fill="x", padx=10, pady=2)
    out_lab1 = tk.Label(of1, text="مكان الحفظ: هيسألك وقت التحويل", bg=BG, fg=MUTED); 
    def pick_out1():
        d = filedialog.askdirectory(title="مكان الحفظ")
        if d: st["dir"] = d; out_lab1.config(text="مكان الحفظ: " + d, fg=DARK)
    def reset_out1(): st["dir"] = ""; out_lab1.config(text="مكان الحفظ: هيسألك وقت التحويل", fg=MUTED)
    btn(of1, "📍 مكان الحفظ", pick_out1, DARK, 14).pack(side="left"); btn(of1, "✖", reset_out1, MUTED, 3).pack(side="left", padx=3); out_lab1.pack(side="left", padx=6)
    ff = tk.Frame(t1, bg="white", padx=8, pady=6); ff.pack(fill="x", padx=10)
    tk.Label(ff, text="صيغ الناتج:", bg="white", font=("Arial", 11, "bold")).pack(side="left")
    for k, v in fx.items(): tk.Checkbutton(ff, text=k.upper(), variable=v, bg="white").pack(side="left", padx=6)
    tk.Checkbutton(ff, text="ALL_INVOICES (ملف مجمّع)", variable=merged, bg="white").pack(side="left", padx=8)
    tk.Checkbutton(ff, text="ZIP", variable=mzip, bg="white").pack(side="left")
    stat1.pack(pady=4); lg1.pack(fill="x", padx=10); tk.Label(t1, text="الصفوف الحمرا:", bg=BG, fg=REDC, font=("Arial", 11, "bold")).pack(anchor="w", padx=10)
    red_txt.pack(fill="x", padx=10, pady=2)

    # ---------------- تبويب 2: فصل الفواتير ----------------
    t2 = tk.Frame(nb, bg=BG); nb.add(t2, text="✂️ فصل الفواتير")
    sp = {"file": "", "dir": ""}; prefix_var = tk.StringVar(); cols_var = tk.BooleanVar(value=True); smode = tk.StringVar(value="four"); sheet_var = tk.StringVar()
    tk.Label(t2, text="ملف الفواتير المجمّع (xlsx / xlsm / xls) → ملف لكل فاتورة", bg=BG, font=("Arial", 12, "bold")).pack(pady=8)
    lab2 = tk.Label(t2, text="مفيش ملف متختار", bg=BG, fg=MUTED); lab2.pack()
    cb = ttk.Combobox(t2, textvariable=sheet_var, state="readonly", width=40); cb.pack(pady=4)
    tk.Radiobutton(t2, text="الأعمدة الأربعة (FITEMNO, FQTY, FPRICE, FDISC) + شرطة + فولدر بتاريخ اليوم + الفواتير.txt/xlsx", variable=smode, value="four", bg=BG).pack(anchor="w", padx=20)
    tk.Radiobutton(t2, text="كل الأعمدة من غير عمود الفاتورة + شرطة في أول عمود + فولدر Invoices", variable=smode, value="all", bg=BG).pack(anchor="w", padx=20)
    tk.Radiobutton(t2, text="ملف لكل نسبة خصم (الأعمدة الأربعة)  →  «خصم 10% (45 صنف).xlsx»", variable=smode, value="disc", bg=BG).pack(anchor="w", padx=20)
    o2 = tk.Frame(t2, bg=BG); o2.pack(fill="x", padx=20, pady=4)
    tk.Label(o2, text="اسم قبل كل ملف (اختياري):", bg=BG).pack(side="left"); tk.Entry(o2, textvariable=prefix_var, width=22).pack(side="left", padx=4)
    tk.Checkbutton(o2, text="ضيف عمود م (تسلسل) + pn (كود بشرطة) ورتّب بالكود", variable=cols_var, bg=BG).pack(side="left", padx=8)
    o2b = tk.Frame(t2, bg=BG); o2b.pack(fill="x", padx=20)
    out_lab2 = tk.Label(o2b, text="مكان الحفظ: جنب الملف الأصلي", bg=BG, fg=MUTED)
    def pick_out2():
        d = filedialog.askdirectory(title="مكان الحفظ")
        if d: sp["dir"] = d; out_lab2.config(text="مكان الحفظ: " + d, fg=DARK)
    def reset_out2(): sp["dir"] = ""; out_lab2.config(text="مكان الحفظ: جنب الملف الأصلي", fg=MUTED)
    btn(o2b, "📍 مكان الحفظ", pick_out2, DARK, 14).pack(side="left"); btn(o2b, "✖", reset_out2, MUTED, 3).pack(side="left", padx=3); out_lab2.pack(side="left", padx=6)
    lg2 = scrolledtext.ScrolledText(t2, height=14, font=("Arial", 10), bg=DARK, fg="#E2E8F0")
    def pick2():
        f = filedialog.askopenfilename(title="اختار ملف الفواتير", filetypes=[("Excel", "*.xlsx *.xlsm *.xls")])
        if not f: return
        sp["file"] = f; lab2.config(text=f)
        try:
            names = sheet_rows(f)[0]; cb["values"] = names; sheet_var.set(names[0])
        except Exception as e:
            messagebox.showerror("خطأ", str(e))
    def go2():
        if not sp["file"]: messagebox.showwarning("تنبيه", "اختار ملف الأول"); return
        lg2.delete("1.0", "end")
        try:
            n, folder = split_invoices(sp["file"], sheet_var.get() or None, smode.get(), lambda s: (lg2.insert("end", s + "\n"), lg2.see("end"), root.update_idletasks()), sp["dir"] or None, prefix_var.get(), cols_var.get())
        except Exception as e:
            messagebox.showerror("خطأ", str(e)); return
        messagebox.showinfo("خلصت ✅", f"عملت {n} ملف\n{folder}")
    row2 = tk.Frame(t2, bg=BG); row2.pack(pady=8)
    btn(row2, "📂 اختار الملف", pick2, BLUE).pack(side="left", padx=4); btn(row2, "✂️ افصل", go2, GREEN).pack(side="left", padx=4)
    lg2.pack(fill="both", expand=True, padx=10, pady=6)

    # ---------------- تبويب 3: طباعة الفواتير ----------------
    t3 = tk.Frame(nb, bg=BG); nb.add(t3, text="🖨 طباعة الفواتير")
    P = {"files": [], "printed": [], "pset": set(), "failed": [], "busy": False, "stop": False, "paused": False, "to": [], "idx": 0}
    is_win = os.name == "nt"
    wait_var = tk.IntVar(value=5); printer_var = tk.StringVar()
    tk.Label(t3, text="طباعة PDF بالترتيب الطبيعي (1, 2, 10) على الطابعة المختارة" + ("" if is_win else "  —  ⚠️ الطباعة بتشتغل على ويندوز بس"), bg=BG, font=("Arial", 11, "bold")).pack(pady=6)
    cur_lbl = tk.Label(t3, text="اللي بيطبع دلوقتي: -", bg="#FFE0B2", font=("Arial", 11, "bold")); cur_lbl.pack(fill="x", padx=10, pady=2)
    cnt_lbl = tk.Label(t3, text="عدد الملفات: 0", bg="#FFF3CD", font=("Arial", 11, "bold")); cnt_lbl.pack(fill="x", padx=10, pady=2)
    pf = tk.Frame(t3, bg=BG); pf.pack(pady=2)
    tk.Label(pf, text="الطابعة:", bg=BG).pack(side="left")
    pc = ttk.Combobox(pf, textvariable=printer_var, width=44, state="readonly"); pc.pack(side="left", padx=4)
    def get_printers():
        if not is_win: return []
        try:
            o = subprocess.check_output(['powershell', '-NoProfile', '-Command', 'Get-Printer | Select-Object -ExpandProperty Name'], text=True, encoding='utf-8', errors='ignore')
            return [x.strip() for x in o.splitlines() if x.strip()]
        except Exception: return []
    pl = get_printers(); pc["values"] = pl or ["مفيش طابعة متوصلة"]; pc.current(0)
    lb3 = tk.Listbox(t3, height=9, font=("Arial", 10), selectmode="extended"); lb3.pack(fill="x", padx=10, pady=4)
    lg3 = scrolledtext.ScrolledText(t3, height=7, font=("Arial", 9)); lg3.pack(fill="x", padx=10)
    rep_lbl = tk.Label(t3, text="", bg=BG, font=("Arial", 10, "bold")); rep_lbl.pack()
    def log3(s): ui(lambda: (lg3.insert("end", s + "\n"), lg3.see("end")))
    def refresh3():
        def _do():
            lb3.delete(0, "end")
            for i, p in enumerate(P["to"] or P["files"], 1):
                n = os.path.basename(p)
                mk = "✓" if n in P["printed"] else ("▶" if P["busy"] and i == P["idx"] else "○")
                lb3.insert("end", f"{mk} {i}. {n}")
            cnt_lbl.config(text=f"عدد الملفات: {len(P['files'])}")
        ui(_do)
    def win_order(folder):
        if not is_win: return None
        try:
            o = subprocess.check_output(['cmd', '/c', f'dir /b /on "{folder}\\*.pdf"'], text=True, encoding='utf-8', errors='ignore')
            names = [x.strip() for x in o.splitlines() if x.strip().lower().endswith('.pdf')]
            return names or None
        except Exception: return None
    def dedupe(paths):
        seen = set(); out = []
        for p in paths:
            k = os.path.basename(p).lower()
            if k not in seen: seen.add(k); out.append(p)
        return out
    def choose_folder():
        d = filedialog.askdirectory(title="اختار فولدر الفواتير")
        if not d: return
        names = win_order(d) or sorted([f for f in os.listdir(d) if f.lower().endswith(".pdf")], key=natural_key)
        P["files"] = dedupe([os.path.join(d, f) for f in names]); P["to"] = []
        refresh3(); log3(f"نزلت {len(P['files'])} ملف من: {d}")
    def choose_files():
        fs = filedialog.askopenfilenames(title="اختار ملفات PDF", filetypes=[("PDF", "*.pdf")])
        if not fs: return
        P["files"] = sorted(dedupe(P["files"] + [f for f in fs if f not in P["files"]]), key=lambda p: natural_key(os.path.basename(p)))
        refresh3(); log3(f"ضفت {len(fs)} ملف - الكلي: {len(P['files'])}")
    def clear3():
        if P["busy"]: P["stop"] = True
        P.update(files=[], printed=[], failed=[], to=[], idx=0, paused=False); P["pset"] = set()
        refresh3(); log3("مسحت الكل")
    def toggle_pause():
        P["paused"] = not P["paused"]
        pause_btn.config(text="كمل طباعة ▶" if P["paused"] else "إيقاف مؤقت ⏸")
        log3("⏸ وقفت مؤقت" if P["paused"] else "▶ كملت")
    def open_queue():
        pr = printer_var.get()
        if is_win and pr and "مفيش" not in pr: subprocess.Popen(['rundll32', 'printui.dll,PrintUIEntry', '/o', '/n', pr])
        else: messagebox.showinfo("الطابعة", "اختار طابعة الأول (ويندوز)")
    def clear_queue():
        if not is_win: messagebox.showinfo("تنبيه", "ويندوز بس"); return
        if not messagebox.askyesno("امسح الطابور؟", "هيمسح كل الأوامر الواقفة في الطابعة. تكمل؟"): return
        try:
            subprocess.run(['powershell', '-NoProfile', '-Command', 'Stop-Service Spooler -Force; Remove-Item "$env:SystemRoot\\System32\\spool\\PRINTERS\\*" -Force -Recurse -ErrorAction SilentlyContinue; Start-Service Spooler'], capture_output=True)
            log3("مسحت طابور الطابعة. اطفي الطابعة وشغلها تاني.")
        except Exception as e: messagebox.showerror("خطأ", str(e))
    def print_all(selected_only):
        if P["busy"]: log3("⚠️ بيطبع أصلاً! متدوسش تاني"); return
        sel = None
        if selected_only:
            sel = lb3.curselection()
            if not sel: messagebox.showinfo("اختار", "اختار الملفات من القايمة الأول"); return
            src = P["to"] or P["files"]; sel = [src[i] for i in sel]
        threading.Thread(target=worker, args=(selected_only, sel, printer_var.get(), max(1, int(wait_var.get() or 1))), daemon=True).start()
    def send_to_printer(path, printer):
        adobe = r"C:\Program Files (x86)\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe"
        if not os.path.exists(adobe): adobe = r"C:\Program Files\Adobe\Acrobat Reader DC\Reader\AcroRd32.exe"
        if os.path.exists(adobe):
            si = subprocess.STARTUPINFO(); si.dwFlags |= subprocess.STARTF_USESHOWWINDOW; si.wShowWindow = 0
            cmd = [adobe, "/h", "/t", path] + ([printer] if printer and "مفيش" not in printer else [])
            pr = subprocess.Popen(cmd, startupinfo=si, creationflags=subprocess.CREATE_NO_WINDOW)
            try: pr.wait(timeout=30)
            except Exception: pr.kill()
        else:
            os.startfile(path, "print")
    def worker(selected_only, sel, printer, wait):
        to = sorted(sel if selected_only else list(P["files"]), key=lambda p: natural_key(os.path.basename(p)))
        if not to: return
        P.update(busy=True, stop=False, paused=False, printed=[], failed=[], to=to); P["pset"] = set()
        log3(f"هطبع {len(to)} ملف على: {printer}"); refresh3(); idx = 0
        while idx < len(to):
            if not selected_only:
                new = [p for p in list(P["files"]) if p not in to]
                if new:
                    to = to[:idx] + sorted(to[idx:] + new, key=lambda p: natural_key(os.path.basename(p))); P["to"] = to
                    for p in new: log3(f"ضفت ملف جديد للطابور: {os.path.basename(p)}")
            path = to[idx]; idx += 1; P["idx"] = idx; refresh3()
            while P["paused"] and not P["stop"]: time.sleep(0.5)
            if P["stop"]: log3("وقفت الطباعة"); break
            name = os.path.basename(path)
            if name in P["pset"]: log3(f"⏭️ عدّيت {name} - اطبع قبل كده"); continue
            log3(f"بطبع {idx}/{len(to)}: {name}"); ui(cur_lbl.config, {"text": f"بيطبع ({idx}/{len(to)}): {name}"})
            try:
                if not is_win: raise RuntimeError("الطباعة بتشتغل على ويندوز بس")
                send_to_printer(path, printer)
                P["printed"].append(name); P["pset"].add(name)
            except Exception as e:
                log3(f"مشكلة في {name}: {e}"); P["failed"].append(name); continue
            refresh3()
            for s in range(wait, 0, -1):
                while P["paused"] and not P["stop"]: time.sleep(0.5)
                if P["stop"]: break
                time.sleep(1)
        rep = f"خلصت! الكلي: {len(to)} | اطبعوا: {len(P['printed'])} | فشلوا: {len(P['failed'])}"
        P["busy"] = False; P["paused"] = False
        ui(rep_lbl.config, {"text": rep}); ui(cur_lbl.config, {"text": rep}); ui(pause_btn.config, {"text": "إيقاف مؤقت ⏸"}); log3(rep); refresh3()
        ui(messagebox.showinfo, "التقرير", rep)
    def save_rep():
        if not P["printed"] and not P["failed"]: messagebox.showinfo("التقرير", "لسه مطبعتش حاجة"); return
        p = filedialog.asksaveasfilename(defaultextension=".txt", initialfile=f"تقرير_طباعة_{datetime.datetime.now():%Y-%m-%d_%H-%M}.txt")
        if p:
            with open(p, "w", encoding="utf-8") as f:
                f.write(f"تقرير طباعة الفواتير - {datetime.datetime.now()}\nاطبعوا: {len(P['printed'])}\nفشلوا: {len(P['failed'])}\n\n" + "\n".join(" - " + x for x in P["printed"]) + "\n\nاللي فشلوا:\n" + "\n".join(" - " + x for x in P["failed"]))
    def set_adobe():
        if not is_win: return
        subprocess.Popen(['powershell', '-NoProfile', '-Command', 'Start-Process ms-settings:defaultapps'])
        messagebox.showinfo("Adobe", "اكتب .pdf فوق واختار Adobe Acrobat Reader وتعيين الافتراضي.")
    b1 = tk.Frame(t3, bg=BG); b1.pack(pady=3)
    btn(b1, "اختار فولدر", choose_folder, BLUE, 14).pack(side="left", padx=3); btn(b1, "اختار ملفات", choose_files, "#9C27B0", 14).pack(side="left", padx=3)
    btn(b1, "امسح الكل", clear3, MUTED, 12).pack(side="left", padx=3)
    b2 = tk.Frame(t3, bg=BG); b2.pack(pady=3)
    btn(b2, "اطبع الكل ▶", lambda: print_all(False), GREEN, 16).pack(side="left", padx=3)
    btn(b2, "اطبع المختار بس", lambda: print_all(True), "#009688", 16).pack(side="left", padx=3)
    pause_btn = btn(b2, "إيقاف مؤقت ⏸", toggle_pause, ORANGE, 16); pause_btn.pack(side="left", padx=3)
    wf = tk.Frame(t3, bg=BG); wf.pack()
    tk.Label(wf, text="استنى بين كل ملف (ثانية):", bg=BG).pack(side="left")
    tk.Spinbox(wf, from_=1, to=30, textvariable=wait_var, width=4).pack(side="left", padx=4)
    b3 = tk.Frame(t3, bg=BG); b3.pack(pady=3)
    btn(b3, "افتح طابور الطابعة", open_queue, "#795548", 18).pack(side="left", padx=3); btn(b3, "امسح الطابور", clear_queue, "#D32F2F", 14).pack(side="left", padx=3)
    btn(b3, "احفظ التقرير", save_rep, "#607D8B", 14).pack(side="left", padx=3); btn(b3, "Adobe افتراضي", set_adobe, ORANGE, 14).pack(side="left", padx=3)

    # ---------------- تبويب 4: قائمة الملفات ----------------
    t4 = tk.Frame(nb, bg=BG); nb.add(t4, text="📁 قائمة الملفات")
    fl = {"folder": "", "rows": [], "ndirs": 0, "cancel": False, "busy": False}
    kind = tk.StringVar(value="all"); rec = tk.BooleanVar(value=True); names_only = tk.BooleanVar(value=False)
    tk.Label(t4, text="أسماء أي ملفات (PDF / صور / ورد / مضغوط / إكسيل ...) من فولدر أو درايف كامل", bg=BG, font=("Arial", 12, "bold")).pack(pady=6)
    lab4 = tk.Label(t4, text="مفيش فولدر متختار", bg=BG, fg=MUTED); lab4.pack()
    kf = tk.Frame(t4, bg=BG); kf.pack(pady=2)
    for v, t in (("all", "كل الملفات"), ("pdf", "PDF"), ("excel", "Excel"), ("image", "صور"), ("word", "Word"), ("zip", "مضغوط")): tk.Radiobutton(kf, text=t, variable=kind, value=v, bg=BG).pack(side="left", padx=5)
    of = tk.Frame(t4, bg=BG); of.pack()
    tk.Checkbutton(of, text="الفولدرات الداخلية كمان", variable=rec, bg=BG).pack(side="left", padx=8)
    tk.Checkbutton(of, text="أسماء فقط (من غير حجم وتاريخ)", variable=names_only, bg=BG, command=lambda: fill4()).pack(side="left", padx=8)
    prog4 = tk.Label(t4, text="", bg=BG, fg=BLUE, font=("Arial", 10, "bold")); prog4.pack()
    tv = ttk.Treeview(t4, columns=("n", "t", "s", "d", "p"), show="headings", height=14)
    for c, t, w in (("n", "اسم الملف", 330), ("t", "النوع", 60), ("s", "الحجم", 80), ("d", "تاريخ التعديل", 120), ("p", "الفولدر", 300)): tv.heading(c, text=t); tv.column(c, width=w)
    sb = ttk.Scrollbar(t4, orient="vertical", command=tv.yview); tv.configure(yscrollcommand=sb.set)
    def fill4():
        tv.delete(*tv.get_children())
        for r in fl["rows"][:5000]:
            tv.insert("", "end", values=(r[0], r[1], "" if names_only.get() else fmt_size(r[2]), "" if names_only.get() else r[3], r[4]))
        extra = len(fl["rows"]) - 5000
        prog4.config(text=f"✅ {len(fl['rows'])} ملف في {fl['ndirs']} فولدر" + (f"  (معروض أول 5000، والتصدير فيه الكل)" if extra > 0 else ""))
    def scan_thread(folder):
        def prog(n, d, cur): 
            if time.time() - fl.get("t", 0) > 0.15:
                fl["t"] = time.time(); ui(lambda t=f"⏳ بيمسح... {n} ملف • {d} فولدر  —  {os.path.basename(cur) or cur}": prog4.config(text=t))
        try:
            rows, nd = scan_files(folder, kind.get(), rec.get(), prog, lambda: fl["cancel"])
        except Exception as e:
            ui(messagebox.showerror, "خطأ", str(e)); rows, nd = [], 0
        def done():
            fl["rows"], fl["ndirs"], fl["busy"] = rows, nd, False
            go_btn.config(state="normal"); cancel_btn.config(state="disabled"); fill4()
            if fl["cancel"]: prog4.config(text=prog4.cget("text") + "  — اتوقف")
        ui(done)
    def start4():
        if not fl["folder"]: messagebox.showwarning("تنبيه", "اختار فولدر أو درايف الأول"); return
        if fl["busy"]: return
        fl["busy"] = True; fl["cancel"] = False; go_btn.config(state="disabled"); cancel_btn.config(state="normal")
        threading.Thread(target=scan_thread, args=(fl["folder"],), daemon=True).start()
    def pick4():
        d = filedialog.askdirectory(title="اختار الفولدر / الدرايف (مثلاً D:\\)")
        if d: fl["folder"] = d; lab4.config(text=d); start4()
    def export4(txt=False):
        if not fl["rows"]: messagebox.showwarning("تنبيه", "مفيش ملفات"); return
        ext = ".txt" if txt else ".xlsx"
        p = filedialog.asksaveasfilename(defaultextension=ext, initialfile=f"قائمة_{datetime.datetime.now():%d-%m-%Y}{ext}")
        if not p: return
        try:
            (export_file_list_txt if txt else export_file_list)(fl["rows"], p, names_only.get())
        except Exception as e:
            messagebox.showerror("خطأ", str(e)); return
        messagebox.showinfo("تم", f"تم تصدير {len(fl['rows'])} ملف\n{p}")
    row4 = tk.Frame(t4, bg=BG); row4.pack(pady=4)
    btn(row4, "📂 اختار الفولدر", pick4, BLUE, 15).pack(side="left", padx=3)
    go_btn = btn(row4, "🔄 امسح", start4, DARK, 8); go_btn.pack(side="left", padx=3)
    cancel_btn = btn(row4, "⛔ وقف", lambda: fl.update(cancel=True), REDC, 8); cancel_btn.pack(side="left", padx=3); cancel_btn.config(state="disabled")
    btn(row4, "📤 إكسيل", export4, GREEN, 10).pack(side="left", padx=3)
    btn(row4, "📝 TXT", lambda: export4(True), ORANGE, 8).pack(side="left", padx=3)
    sb.pack(side="right", fill="y", pady=4); tv.pack(fill="both", expand=True, padx=(10, 0), pady=4)

    root.mainloop()

if __name__ == "__main__":
    run_gui()
