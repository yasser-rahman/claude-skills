#!/usr/bin/env python3
"""Profile an Excel/CSV/TXT file and build a data catalog workbook.

  catalog.py profile INPUT -o profile.json [--sheet NAME] [--delimiter D] [--header-row N] [--encoding E]
  catalog.py build profile.json review.json -o catalog.xlsx [--csv catalog.csv]

Needs Python 3.8+ and openpyxl (plus xlrd only for legacy .xls files).
"""
import argparse, csv, json, os, re, sys
from collections import Counter
from datetime import date, datetime, time
from itertools import combinations

ROLES = ("Measure", "Dimension")
DETAILS = ("Additive", "Semi-additive", "Non-additive", "Identifier", "Date/Time", "Flag",
           "Category", "Ordinal", "Geography", "Name/Label", "Free text", "Unknown")
AGGS = ("SUM", "AVG", "MIN", "MAX", "COUNT", "COUNT DISTINCT", "LAST VALUE", "NONE")
NULLS = {"", "na", "n/a", "#n/a", "null", "none", "nan", "nat", "-", "--", "?",
         "#div/0!", "#ref!", "#value!", "#name?", "#num!", "#null!"}


def die(msg):
    sys.exit("ERROR: " + msg)


# ---------------------------------------------------------------- reading
def decode(path, enc):
    raw = open(path, "rb").read()
    if enc:
        return raw.decode(enc), enc, None
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return raw.decode("utf-16"), "utf-16", None
    try:
        return raw.decode("utf-8-sig"), "utf-8", None
    except UnicodeDecodeError:
        pass
    # Single-byte files carry no marker: runs of high bytes suggest Arabic, isolated ones Western text.
    high = sum(b >= 0xC0 for b in raw)
    runs = sum(len(m) for m in re.findall(rb"[\xc0-\xff]{3,}", raw))
    enc = "cp1256" if high and runs / high > 0.5 else "cp1252"
    return raw.decode(enc, errors="replace"), enc, \
        f"File is not UTF-8; encoding was guessed as {enc}. Check that accented or Arabic text reads correctly."


def sniff(text):
    lines = [l for l in text.splitlines()[:200] if l.strip()][:60]
    best, score = None, 0
    for d in (",", "\t", ";", "|"):
        widths = [len(r) for r in csv.reader(lines, delimiter=d)]
        if not widths:
            continue
        w, n = Counter(widths).most_common(1)[0]
        s = n / len(widths) * min(w, 6)
        if w > 1 and n / len(widths) >= 0.6 and s > score:
            best, score = d, s
    return best


def read_tables(path, a):
    ext = os.path.splitext(path)[1].lower()
    notes, tables = [], []
    if ext in (".csv", ".txt", ".tsv"):
        text, enc, warn = decode(path, a.encoding)
        if warn:
            notes.append(warn)
        if not text.strip():
            die("the file is empty.")
        d = {"tab": "\t", "\\t": "\t"}.get(a.delimiter, a.delimiter) or sniff(text)
        if d is None:
            if ext == ".csv":
                d = ","
            else:
                die("no consistent delimiter (comma, tab, semicolon, pipe) was found. The file may be free text or "
                    "fixed-width. Look at it, then rerun with --delimiter or convert it to CSV first.")
        csv.field_size_limit(10 ** 9)
        rows = list(csv.reader(text.splitlines(keepends=True), delimiter=d))
        name = {",": "comma", "\t": "tab", ";": "semicolon", "|": "pipe"}.get(d, repr(d))
        tables.append((os.path.splitext(os.path.basename(path))[0], rows, []))
        return tables, notes, f"{ext[1:].upper()}, {name}-delimited, {enc}"
    if ext in (".xlsx", ".xlsm"):
        import openpyxl
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        for ws in wb.worksheets:
            if a.sheet and ws.title != a.sheet:
                continue
            ws.reset_dimensions()
            hid = ["Sheet is hidden in the workbook."] if ws.sheet_state != "visible" else []
            tables.append((ws.title, [list(r) for r in ws.iter_rows(values_only=True)], hid))
    elif ext == ".xls":
        try:
            import xlrd
        except ImportError:
            die("legacy .xls needs the xlrd package: pip install xlrd")
        wb = xlrd.open_workbook(path)
        for ws in wb.sheets():
            if a.sheet and ws.name != a.sheet:
                continue
            rows = []
            for r in range(ws.nrows):
                out = []
                for c in ws.row(r):
                    v = c.value
                    if c.ctype == 3:
                        v = xlrd.xldate_as_datetime(v, wb.datemode)
                    elif c.ctype == 4:
                        v = bool(v)
                    elif c.ctype == 5:
                        v = "#N/A"
                    elif c.ctype == 2 and v == int(v):
                        v = int(v)
                    out.append(v)
                rows.append(out)
            tables.append((ws.name, rows, []))
    else:
        die(f"unsupported file type '{ext}'. Use .xlsx, .xlsm, .xls, .csv, .tsv or .txt.")
    if a.sheet and not tables:
        die(f"sheet '{a.sheet}' not found.")
    return tables, notes, ext[1:].upper() + " workbook"


def blank(v):
    return v is None or (isinstance(v, str) and not v.strip())


def split_header(rows, forced, excel):
    """Return header, body, notes. Title lines above a table have few filled cells, so skip them."""
    notes = []
    if forced:
        if forced > len(rows):
            die("--header-row is beyond the end of the data.")
        h = forced - 1
    else:
        fill = [sum(not blank(v) for v in r) for r in rows[:30]]
        typical = Counter(f for f in fill if f).most_common(1)[0][0]
        h = next(i for i, f in enumerate(fill) if f >= max(1, 0.7 * typical))
        skipped = sum(1 for f in fill[:h] if f)
        if skipped:
            notes.append(f"{skipped} title/note row(s) above the header were skipped; row {h + 1} was used as the header.")
    header = list(rows[h])
    data = [r for r in rows[h + 1:]]
    body = [r for r in data if any(not blank(v) for v in r)]
    if len(data) - len(body):
        notes.append(f"{len(data) - len(body)} fully blank row(s) were ignored.")
    while header and blank(header[-1]) and all(len(r) < len(header) or blank(r[len(header) - 1]) for r in body):
        header.pop()
    w = len(header)
    long_ = sum(any(not blank(v) for v in r[w:]) for r in body)
    short = sum(len(r) < w for r in body)
    if long_:
        notes.append(f"{long_} row(s) have more values than the header; the extra values were ignored. Check quoting and delimiters.")
    if short and not excel:
        notes.append(f"{short} row(s) have fewer values than the header; the missing cells were counted as nulls.")
    body = [(list(r) + [None] * (w - len(r)))[:w] for r in body]
    if header and not any(isinstance(v, str) and re.search(r"[^\W\d_]", v) for v in header):
        notes.append("The header row contains no text, so the file may have no header. Confirm the column names.")
    return header, body, notes


# ---------------------------------------------------------------- typing
CUR = re.compile(r"^(?:[$€£¥]|(?:USD|EUR|GBP|EGP|SAR|AED|LE)\b)\s*|\s*(?:[$€£¥]|\b(?:USD|EUR|GBP|EGP|SAR|AED|LE))$", re.I)
NUM = re.compile(r"^[+-]?(?:\d+|\d{1,3}(?:,\d{3})+)?(?:\.\d+)?(?:[eE][+-]?\d+)?$")
FMTS = ["%Y-%m-%d", "%Y/%m/%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%m-%Y", "%m-%d-%Y", "%d.%m.%Y", "%d/%m/%y", "%m/%d/%y",
        "%d-%b-%Y", "%d-%b-%y", "%d %b %Y", "%d %B %Y", "%b %d, %Y", "%B %d, %Y", "%b %Y", "%B %Y", "%Y-%m"]
TIMES = ["", " %H:%M", " %H:%M:%S", " %H:%M:%S.%f", " %I:%M %p", " %I:%M:%S %p", "T%H:%M:%S", "T%H:%M:%S.%f",
         "T%H:%M:%SZ", "T%H:%M:%S.%fZ", "T%H:%M:%S%z"]


def to_num(v):
    if isinstance(v, (int, float)):
        return v
    if not isinstance(v, str):
        return None
    s = v.strip()
    neg = s.startswith("(") and s.endswith(")")
    if neg:
        s = s[1:-1]
    sign = s.startswith("-")
    if sign:
        s = s[1:].strip()
    s = CUR.sub("", s).strip()
    pct = s.endswith("%")
    if pct:
        s = s[:-1].strip()
    if not s or not NUM.match(s) or not re.search(r"\d", s):
        return None
    f = float(s.replace(",", ""))
    f = -f if neg or sign else f
    if pct:
        return f / 100
    return int(f) if f == int(f) and "." not in s and abs(f) < 1e15 else f


def parse_dates(vals):
    """Best strict format(s) for a list of distinct strings -> (values, share, note)."""
    def tryp(s, f):
        try:
            d = datetime.strptime(s, f)
            return d.replace(tzinfo=None) if 1800 <= d.year <= 2200 else None
        except ValueError:
            return None
    sample = [v.strip() for v in vals[:: max(1, len(vals) // 200)]][:220]
    if not sample or sum(bool(re.search(r"\d", s)) for s in sample) < 0.7 * len(sample):
        return {}, 0, None
    live = {}
    for f in (d + t for d in FMTS for t in TIMES):
        n = sum(tryp(s, f) is not None for s in sample)
        if n:
            live[f] = n
    if not live or sum(any(tryp(s, f) for f in live) for s in sample) < 0.5 * len(sample):
        return {}, 0, None
    hits = {f: {v: d for v in vals if (d := tryp(v.strip(), f))} for f in live}
    order = sorted(hits, key=lambda f: -len(hits[f]))
    best, out, used = order[0], dict(hits[order[0]]), [order[0]]
    for f in order[1:]:
        new = {v: d for v, d in hits[f].items() if v not in out}
        if new:
            out.update(new)
            used.append(f)
    note = None
    swap = best.replace("%d", "\0").replace("%m", "%d").replace("\0", "%m")
    if len(used) > 1:
        note = f"Dates appear in {len(used)} formats ({', '.join(used[:4])}); min and max may be unreliable."
    elif swap != best and swap in hits and len(hits[swap]) == len(hits[best]) and hits[swap] != hits[best]:
        note = f"Day and month order is ambiguous: every value fits both {best} and {swap}. Shown as {best}."
    return out, len(out) / len(vals), note


# ---------------------------------------------------------------- naming cues
def tokens(name):
    s = re.sub(r"([a-z0-9])([A-Z])", r"\1 \2", str(name))
    s = re.sub(r"([A-Z]+)([A-Z][a-z])", r"\1 \2", s)
    # Drop the Arabic definite article so that a keyword matches with or without it
    return [t[2:] if t.startswith("ال") and len(t) > 4 else t for t in re.split(r"[\W_]+", s.lower()) if t]


W = lambda s: set(s.split())
ID_LAST = W("id ids key code no nr num number sku uuid guid barcode isbn ref reference كود رقم معرف")
DATE_PART = {"year": (1900, 2100), "yr": (1900, 2100), "month": (1, 12), "quarter": (1, 4), "qtr": (1, 4), "week": (1, 53),
             "weekday": (0, 7), "day": (1, 366), "hour": (0, 23), "سنة": (1900, 2100), "شهر": (1, 12)}
ORDINAL = W("rating rank level grade stage tier priority stars satisfaction class pclass severity")
GEO = W("country city state region province governorate district area address zip zipcode postal postcode latitude longitude "
        "lat lon lng continent territory location مدينة محافظة دولة منطقة عنوان")
RATIO = W("rate ratio pct percent percentage margin avg average mean median price age temperature temp score index gpa speed "
          "duration_avg height weight bmi share probability سعر نسبة متوسط عمر")
SEMI = W("balance stock inventory onhand headcount backlog outstanding رصيد مخزون")
ADD = W("amount total sum revenue sales qty quantity units cost costs profit count volume tax fee fees freight shipping spend "
        "spent budget income expense expenses value hours minutes days visits clicks impressions views orders salary payment paid "
        "discount production consumption generation output demand gdp population distance credit debit loss hrs مبلغ كمية اجمالي "
        "إجمالي مبيعات تكلفة ربح عدد")
MAY_NEG = W("profit change delta balance variance diff difference growth net margin return temperature temp latitude longitude "
            "lat lon lng loss adjustment gain credit debit")
CONTACT = {"email": "email", "mail": "email", "phone": "phone", "mobile": "phone", "tel": "phone", "telephone": "phone",
           "ssn": "government ID", "passport": "government ID", "iban": "bank account", "dob": "date of birth",
           "birthdate": "date of birth", "birthday": "date of birth", "address": "address", "عنوان": "address",
           "هاتف": "phone", "موبايل": "phone"}
PERSON = W("customer client employee student patient first last middle full user contact person passenger instructor teacher "
           "member manager owner driver")
EMAIL = re.compile(r"^[^@\s]+@[^@\s]+\.[a-z]{2,}$", re.I)


def personal(tk, vals):
    j = " ".join(tk)
    if vals and sum(bool(EMAIL.match(v)) for v in vals if isinstance(v, str)) > 0.5 * len(vals):
        return "email"
    if "national id" in j or "رقم قومي" in j:
        return "government ID"
    if "birth" in tk and "date" in tk:
        return "date of birth"
    if "ip" not in tk:
        for t in tk:
            if t in CONTACT:
                return CONTACT[t]
    if (("name" in tk and set(tk) & PERSON) or j in ("surname", "firstname", "lastname", "fullname")
            or (tk and tk[-1] in ("customer", "employee", "student", "patient", "passenger"))
            and vals and all(isinstance(v, str) and to_num(v) is None for v in vals[:50])):
        return "person name"
    return None


def mask(v):
    s = str(v)
    return s[:1] + "***"


def show(v):
    if isinstance(v, datetime):
        return v.strftime("%Y-%m-%d") if v.time() == time(0) else v.strftime("%Y-%m-%d %H:%M:%S")
    if isinstance(v, (date, time)):
        return v.isoformat()
    if isinstance(v, float):
        return round(v, 6)
    if isinstance(v, str):
        return v if len(v) <= 60 else v[:57] + "..."
    return v


def pctile(pairs, n, q):
    k, run = q * (n - 1), 0
    for v, c in pairs:
        run += c
        if run > k:
            return v
    return pairs[-1][0]


# ---------------------------------------------------------------- profiling
def profile_column(pos, name, col, nrows, excel):
    notes, issues = [], []
    raw_types, cnt, tok = Counter(), Counter(), Counter()
    for v, c in Counter((type(x), x) if not isinstance(x, str) else (str, x) for x in col).items():
        t, x = v
        if x is None or (t is str and x.strip().lower() in NULLS):
            if t is str and x.strip():
                tok[x.strip()] += c
            continue
        if t is bool:
            x = "TRUE" if x else "FALSE"
        elif t is date:
            x = datetime(x.year, x.month, x.day)
        cnt[x] += c
        raw_types[t] += c
    n = sum(cnt.values())
    nulls = nrows - n
    vals = list(cnt)
    tk = tokens(name) if not blank(name) else []
    last, ts = (tk[-1] if tk else ""), set(tk)
    if tok:
        issues.append(("Low", "Null placeholders", "Counted as nulls: " + ", ".join(f"'{k}' ({c:,})" for k, c in tok.most_common(4))))

    stored = "Text file (untyped)"
    if excel:
        nm = {str: "Text", int: "Number", float: "Number", bool: "Boolean", datetime: "Date", date: "Date", time: "Time"}
        ks = Counter()
        for t, c in raw_types.items():
            ks[nm.get(t, t.__name__)] += c
        stored = " + ".join(k for k, _ in ks.most_common()) or "Empty"

    # Inferred content type
    nums = {v: x for v in vals if (x := to_num(v)) is not None}
    nshare = sum(cnt[v] for v in nums) / n if n else 0
    dts = {v: v for v in vals if isinstance(v, datetime)}
    strs = [v for v in vals if isinstance(v, str)]
    lead0 = sum(cnt[v] for v in strs if re.match(r"^0\d+$", v.strip()))
    boolset = {str(v).strip().lower() for v in vals}
    if strs and nshare < 0.95:
        d, _, dnote = parse_dates(strs)
        if d:
            dts.update(d)
            if dnote and sum(cnt[v] for v in dts) / n >= 0.95:
                issues.append(("Medium", "Date format", dnote))
    if nshare >= 0.95 and ts & {"date", "تاريخ"} and all(re.match(r"^(19|20)\d{6}$", str(v).strip()) for v in vals):
        for v in vals:
            try:
                dts[v] = datetime.strptime(str(v).strip(), "%Y%m%d")
            except ValueError:
                pass
    dshare = sum(cnt[v] for v in dts) / n if n else 0
    mixed = False
    if not n:
        dtype = "Empty"
    elif boolset <= {"true", "false"} or boolset == {"yes", "no"} or boolset == {"y", "n"} or boolset == {"t", "f"}:
        dtype = "Boolean"
    elif dshare >= 0.95:
        dtype = "Date" if all(x.time() == time(0) for x in dts.values()) else "Datetime"
    elif all(isinstance(v, time) for v in vals):
        dtype = "Time"
    elif lead0:
        dtype = "Text"
        notes.append("Some values start with zero, so it is treated as a code; converting it to a number would lose the zeros.")
    elif nshare >= 0.95:
        dtype = "Integer" if all(float(x).is_integer() for x in nums.values()) else "Decimal"
    else:
        dtype = "Text"
        mixed = nshare >= 0.3 or dshare >= 0.3
    bad = n - sum(cnt[v] for v in (nums if dtype in ("Integer", "Decimal") else dts)) if dtype in ("Integer", "Decimal", "Date", "Datetime") else 0
    if bad:
        issues.append(("Medium", "Invalid values", f"{bad:,} value(s) do not parse as {dtype.lower()}; they were left out of min, max and mean."))
    if mixed:
        issues.append(("High", "Mixed types", f"{nshare:.0%} of values are numeric and {dshare:.0%} are dates; the rest are text."))
    if excel and raw_types[str] and dtype in ("Integer", "Decimal", "Date", "Datetime"):
        issues.append(("Medium", "Wrong data type", f"{raw_types[str]:,} {dtype.lower()} value(s) are stored as text in Excel."))

    distinct, uniq = len(cnt), (len(cnt) / n if n else 0)
    unique = n > 1 and distinct == n
    pii = personal(tk, strs or vals)

    # Role
    role, detail, conf, why, review = "Dimension", "Category", "High", "", ""
    numeric = dtype in ("Integer", "Decimal")
    xs = sorted(nums.values()) if numeric else []
    lo, hi = (xs[0], xs[-1]) if xs else (None, None)
    seq = dtype == "Integer" and unique and n >= 5 and hi - lo == n - 1
    pct_vals = any(isinstance(v, str) and v.strip().endswith("%") for v in vals)
    # Arabic puts the identifier word first ("رقم العميل")
    id_name = last in ID_LAST or (tk and tk[0] in ("رقم", "كود", "معرف")) or re.search(r"[a-z]ID$|_id$", str(name))
    geo_code = ts & W("zip zipcode postal postcode") or (last == "code" and ts & GEO)
    count_of = tk[:1] and tk[0] in ("number", "num", "no", "count") and len(tk) > 1
    part = next((t for t in tk if t in DATE_PART), None)
    if not n:
        detail, conf, why, review = "Unknown", "Low", "The column is empty.", "No values to judge the role from."
        if excel:
            notes.append("If this column holds formulas, open and re-save the file in Excel so the results are stored.")
    elif dtype in ("Date", "Datetime", "Time"):
        detail, why = "Date/Time", "Date or time values, used to group and filter."
    elif dtype == "Boolean":
        detail, why = "Flag", "Two-state yes/no values."
    elif id_name and not geo_code and not count_of and dtype != "Decimal":
        detail, why = "Identifier", "The name marks an identifier or code; it is counted, never summed."
        if last in ("num", "nr", "number", "no", "key", "ref", "reference"):
            conf = "High" if len(tk) > 1 and uniq > 0.5 and last != "num" else "Medium"
        if last in ("code", "كود") and distinct <= 50 and n > 100:
            detail = "Category"
            why = "A code with few repeated values, used to group."
    elif pii == "phone":
        detail, why = "Identifier", "Phone numbers are never summed."
    elif ts & GEO and not (ts & ADD and numeric):
        detail, why = "Geography", "Location attribute, used to group and filter."
    elif numeric and set(xs) == {0, 1}:
        detail, why = "Flag", "Only 0 and 1 occur."
        conf = "High" if ts & W("is has was active churn flag") else "Medium"
        if ts & (ADD | SEMI | RATIO):
            conf, review = "Low", "Holds only 0 and 1, but the name suggests a quantity. Confirm whether it is a flag or a count."
    elif numeric and dtype == "Integer" and part and not (ts & ADD) and DATE_PART[part][0] <= lo and hi <= DATE_PART[part][1]:
        detail, why = "Date/Time", f"Whole numbers in the range of a {part}, used to group."
    elif numeric and dtype == "Integer" and ts & ORDINAL and distinct <= 20:
        detail, why, conf = "Ordinal", "Ordered scale with few values, used to group.", "Medium"
        notes.append("AVG can be used if the scale steps are treated as equal.")
    elif numeric:
        role = "Measure"
        total = ts & W("total sum اجمالي إجمالي")
        ratio = pct_vals or "%" in str(name) or ts & W("unit per") or (ts & RATIO and not total) or ts & W("rate ratio pct percent percentage margin avg average")
        if ts & SEMI:
            detail, why = "Semi-additive", "A level at a point in time: do not sum it across dates."
        elif ratio:
            detail, why = "Non-additive", "A rate, price or average: summing it is meaningless."
        elif "discount" in ts and lo >= 0 and hi <= 1:
            detail, why = "Non-additive", "Discount values lie between 0 and 1, so it looks like a rate."
        elif ts & ADD or count_of:
            detail, why = "Additive", "Numeric quantity that can be summed."
        elif seq or (unique and dtype == "Integer" and n > 20 and len(str(abs(lo))) == len(str(abs(hi))) and lo > 999):
            role, detail, conf, why = "Dimension", "Identifier", "Medium", "Unique whole numbers in a sequence or of fixed length."
            review = "The values look like an identifier but the name does not say so."
        elif dtype == "Integer" and distinct <= 10 and n >= 30:
            role, detail, conf, why = "Dimension", "Category", "Low", f"Only {distinct} whole-number values repeat."
            review = "Could be a coded category or a small count. Confirm the meaning."
        else:
            detail = "Additive"
            conf = "Medium" if dtype == "Decimal" else "Low"
            why = "Numeric values vary widely, but the name does not confirm a metric."
            review = "Confirm that this is a quantity and that summing it makes sense."
    else:
        avg = sum(len(str(v)) * c for v, c in cnt.items()) / n
        shapes = {re.sub(r"[A-Za-z]", "A", re.sub(r"\d", "9", str(v))) for v in vals[:500]}
        if pii == "email":
            detail, why = "Identifier", "Email addresses identify a person."
        elif unique and n >= 5 and "name" not in ts and len(shapes) <= 3 and any("9" in s for s in shapes):
            detail, conf, why = "Identifier", "Medium", "Unique values that share one fixed pattern."
        elif "name" in ts or "title" in ts or pii == "person name":
            detail, why = "Name/Label", "Descriptive name, used to label and group."
        elif avg > 50 or ts & W("comment comments notes description review remarks feedback"):
            detail, why = "Free text", "Long text, not suited to grouping."
        elif uniq > 0.9 and n > 20:
            detail, conf, why = "Name/Label", "Medium", "Almost every value is different."
        else:
            detail, why = "Category", "Repeating text values, used to group and filter."
        if mixed:
            conf, review = "Low", "Numbers or dates are mixed with text. Clean the column, then reassess the role."
    if n and nulls / nrows > 0.8 and conf == "High":
        conf = "Medium"
    if blank(name):
        issues.append(("Medium", "Missing header", "The column has no name."))
        review = review or "The column has no header."
        conf = "Low"

    agg, additivity = "COUNT", ""
    if role == "Measure":
        agg = {"Additive": "SUM", "Semi-additive": "LAST VALUE", "Non-additive": "AVG"}[detail]
    elif detail == "Identifier":
        agg = "COUNT DISTINCT"
    elif detail in ("Unknown", "Free text"):
        agg = "NONE"

    # Values, statistics and quality
    pairs = sorted(((x, cnt[v]) for v, x in nums.items()), key=lambda p: p[0]) if numeric else []
    st = {"min": None, "max": None, "mean": None, "median": None}
    if pairs and detail != "Identifier":
        m = sum(c for _, c in pairs)
        st = {"min": show(lo), "max": show(hi)}
        st["mean"] = show(sum(x * c for x, c in pairs) / m) if role == "Measure" else None
        st["median"] = show(pctile(pairs, m, 0.5)) if role == "Measure" else None
        if role == "Measure" and m >= 20:
            q1, q3 = pctile(pairs, m, 0.25), pctile(pairs, m, 0.75)
            if q3 > q1:
                a, b = q1 - 3 * (q3 - q1), q3 + 3 * (q3 - q1)
                o = sum(c for x, c in pairs if x < a or x > b)
                if o:
                    issues.append(("Low", "Outliers", f"{o:,} value(s) lie more than 3 IQRs outside the quartiles ({show(a)} to {show(b)})."))
        neg = sum(c for x, c in pairs if x < 0)
        if neg and role == "Measure" and not ts & MAY_NEG:
            issues.append(("Medium", "Negative values", f"{neg:,} negative value(s). Confirm that they are returns or corrections, not errors."))
    elif dtype in ("Date", "Datetime") and dts:
        st["min"], st["max"] = show(min(dts.values())), show(max(dts.values()))
    if n and distinct == 1 and nrows > 1:
        issues.append(("Low", "Constant column", "Only one value occurs, so it adds nothing to analysis."))
    if nulls:
        p = nulls / nrows
        issues.append(("High" if p >= .4 else "Medium" if p >= .05 else "Low", "Missing values", f"{nulls:,} of {nrows:,} rows ({p:.1%}) are empty."))
    if dtype == "Text" and detail != "Free text":
        sp = sum(cnt[v] for v in strs if v != v.strip())
        if sp:
            issues.append(("Low", "Extra spaces", f"{sp:,} value(s) have leading or trailing spaces."))
        g = {}
        for v in strs:
            g.setdefault(re.sub(r"\s+", " ", v.strip()).casefold(), set()).add(v.strip())
        var = [sorted(s) for s in g.values() if len(s) > 1]
        if var and detail != "Identifier":
            ex = "" if pii else ": " + "; ".join(" / ".join(s[:3]) for s in var[:3])
            issues.append(("Medium", "Inconsistent categories", f"{len(var)} value(s) are written in more than one way{ex}."))
    if detail == "Identifier" and 0.95 <= uniq < 1 and n >= 20:
        issues.append(("Medium", "Repeated identifiers", f"{n - distinct:,} repeat(s) in a nearly unique identifier. Check for duplicate records."))
    ordered = [v for v, _ in cnt.most_common(3)]
    ex = [mask(v) for v in ordered] if pii else [show(dts.get(v, v)) if dtype in ("Date", "Datetime") else show(v) for v in ordered]
    if pii:
        st = dict.fromkeys(st)
        st.setdefault("mean", None)
    return dict(position=pos, name="" if blank(name) else str(name), data_type=dtype, stored_as=stored, role=role, role_detail=detail,
                aggregation=agg, confidence=conf, reason=why, review=review, key="", non_null=n, nulls=nulls,
                null_pct=round(nulls / nrows, 6) if nrows else 0, distinct=distinct, unique_pct=round(uniq, 6),
                min=st["min"], max=st["max"], mean=st.get("mean"), median=st.get("median"), examples=ex,
                value_set=[str(show(v)) for v, _ in cnt.most_common(12)] if role == "Dimension" and not pii and 0 < distinct <= 12 else [],
                personal_data=pii or "", notes=notes, issues=issues)


def profile_table(name, rows, notes, a, excel):
    if not any(any(not blank(v) for v in r) for r in rows):
        return None
    header, body, hn = split_header(rows, a.header_row, excel)
    notes = notes + hn
    if not body:
        return dict(table=name, skipped="Only a header row or a single line was found; there is no data to profile.",
                    header=[str(h) for h in header if not blank(h)])
    n = len(body)
    cols = [profile_column(i + 1, h, [r[i] for r in body], n, excel) for i, h in enumerate(header)]
    issues = [("Info", "Structure", "", x) for x in notes]
    dup = Counter(c["name"].strip().lower() for c in cols if c["name"])
    for k, c in dup.items():
        if c > 1:
            issues.append(("High", "Duplicate header", k, f"{c} columns share this name."))
    dr = n - len({tuple(map(repr, r)) for r in body})
    if dr:
        issues.append(("High", "Duplicate rows", "", f"{dr:,} row(s) are exact copies of another row."))
    uniq = [c for c in cols if n > 1 and c["distinct"] == n and c["role"] == "Dimension" and c["role_detail"] not in ("Free text",)]
    uniq.sort(key=lambda c: (c["role_detail"] != "Identifier", c["position"]))
    composite = []
    for i, c in enumerate(uniq):
        c["key"] = "Primary key candidate" if i == 0 else "Unique"
    if not uniq and dr:
        c = next((c for c in cols if c["role_detail"] == "Identifier" and not c["nulls"] and c["distinct"] == n - dr), None)
        if c:
            c["key"] = "Primary key candidate (once duplicate rows are removed)"
            uniq = [c]
    if not uniq and n > 1:
        cand = [c for c in cols if c["role"] == "Dimension" and not c["nulls"] and c["distinct"] > 1 and c["role_detail"] != "Free text"]
        cand = sorted(cand, key=lambda c: (c["role_detail"] != "Identifier", -c["distinct"]))[:10]
        for x, y in combinations(cand, 2):
            if x["distinct"] * y["distinct"] >= n and len({(repr(r[x["position"] - 1]), repr(r[y["position"] - 1])) for r in body}) == n:
                composite = [x["name"], y["name"]]
                x["key"] = y["key"] = "Part of composite key candidate"
                break
    for c in cols:
        if c["role_detail"] == "Identifier" and not c["key"] and c["distinct"] < 0.95 * max(1, c["non_null"]) \
                and tokens(c["name"])[-1:] and tokens(c["name"])[-1] in ("id", "key"):
            c["key"] = "Possible foreign key"
        issues += [(s, t, c["name"] or f"(column {c['position']})", d) for s, t, d in c.pop("issues")]
    if n < 30:
        issues.append(("Info", "Small sample", "", f"Only {n} rows: roles and keys inferred from the values are less certain."))
    order = {"High": 0, "Medium": 1, "Low": 2, "Info": 3}
    issues.sort(key=lambda i: order[i[0]])
    return dict(table=name, rows=n, columns=cols, duplicate_rows=dr, composite_key=composite,
                issues=[dict(zip(("severity", "issue", "column", "detail"), i)) for i in issues])


def cmd_profile(a):
    if not os.path.isfile(a.input):
        die(f"file not found: {a.input}")
    tables, notes, fmt = read_tables(a.input, a)
    excel = "workbook" in fmt
    out = [t for x in tables if (t := profile_table(x[0], x[1], x[2] + notes, a, excel))]
    if not any("columns" in t for t in out):
        die("no tabular data was found in the file.")
    prof = dict(source=os.path.basename(a.input), format=fmt, size_bytes=os.path.getsize(a.input),
                profiled_at=datetime.now().strftime("%Y-%m-%d %H:%M"), tables=out)
    with open(a.output, "w", encoding="utf-8") as f:
        json.dump(prof, f, ensure_ascii=False, indent=1, default=str)
    # Compact view for the reviewer
    print(f"{prof['source']} | {fmt}")
    for t in out:
        if "columns" not in t:
            print(f"\n## {t['table']}: SKIPPED - {t['skipped']}")
            continue
        print(f"\n## {t['table']}: {t['rows']:,} rows x {len(t['columns'])} columns | duplicate rows {t['duplicate_rows']:,}"
              + (f" | composite key candidate: {' + '.join(t['composite_key'])}" if t["composite_key"] else ""))
        for c in t["columns"]:
            rng = f" range[{c['min']}..{c['max']}]" if c["min"] is not None else ""
            print(f"{c['position']}. {c['name'] or '(no name)'} | {c['data_type']} | {c['role']}/{c['role_detail']} | {c['aggregation']} | "
                  f"{c['confidence']} | nulls {c['null_pct']:.1%} | distinct {c['distinct']:,}{rng} | e.g. {c['examples']}"
                  + (f" | {c['key']}" if c["key"] else "") + (f" | PERSONAL: {c['personal_data']}" if c["personal_data"] else "")
                  + (f" | REVIEW: {c['review']}" if c["review"] else ""))
        for i in t["issues"]:
            print(f"  [{i['severity']}] {i['issue']} {i['column']}: {i['detail']}")


# ---------------------------------------------------------------- building
def merge(prof, rev):
    errs = []
    by = {t.get("table"): t for t in rev.get("tables", [])}
    real = [t for t in prof["tables"] if "columns" in t]
    for x in set(by) - {t["table"] for t in real}:
        errs.append(f"review names an unknown table: {x!r}")
    for t in real:
        r = by.get(t["table"])
        if r is None:
            errs.append(f"table {t['table']!r} has no review")
            continue
        t["description"], t["grain"] = r.get("description", ""), r.get("grain", "")
        for k in ("description", "grain"):
            if not t[k]:
                errs.append(f"table {t['table']!r}: '{k}' is missing")
        rc = {c.get("position"): c for c in r.get("columns", [])}
        for p in set(rc) - {c["position"] for c in t["columns"]}:
            errs.append(f"{t['table']!r}: no column at position {p}")
        for c in t["columns"]:
            o = rc.get(c["position"])
            where = f"{t['table']!r} column {c['position']} ({c['name']})"
            if not o or not o.get("description"):
                errs.append(f"{where}: description is missing")
                continue
            if o.get("name", c["name"]) != c["name"]:
                errs.append(f"{where}: review calls it {o['name']!r}")
            c["description"] = o["description"]
            for k, ok in (("role", ROLES), ("role_detail", DETAILS), ("aggregation", AGGS), ("confidence", ("High", "Medium", "Low"))):
                if k in o:
                    if o[k] not in ok:
                        errs.append(f"{where}: {k} must be one of {', '.join(ok)}")
                    c[k] = o[k]
            for k in ("reason", "review", "key"):
                if k in o:
                    c[k] = o[k]
            if o.get("notes"):
                c["notes"] = c["notes"] + [o["notes"]]
            m = c["role_detail"] in DETAILS[:3]
            if m != (c["role"] == "Measure"):
                errs.append(f"{where}: role {c['role']} does not go with role_detail {c['role_detail']}")
            if c["role"] == "Dimension" and c["aggregation"] in ("SUM", "LAST VALUE"):
                errs.append(f"{where}: a dimension cannot have aggregation {c['aggregation']}")
            if c["role_detail"] == "Non-additive" and c["aggregation"] == "SUM":
                errs.append(f"{where}: a non-additive measure cannot have aggregation SUM")
    if errs:
        die("fix review.json:\n  - " + "\n  - ".join(errs))
    return real


FIELDS = [("Table", 18), ("#", 5), ("Column Name", 24), ("Business Description", 46), ("Analytics Role", 13), ("Role Detail", 15),
          ("Default Aggregation", 16), ("Data Type", 11), ("Stored As", 18), ("Key", 20), ("Null Count", 10), ("Null %", 9),
          ("Distinct Count", 10), ("Unique %", 9), ("Min", 13), ("Max", 13), ("Mean", 12), ("Median", 12), ("Example Values", 34),
          ("Value List", 34), ("Personal Data", 14), ("Confidence", 11), ("Role Reason", 40), ("Review Needed", 40), ("Notes", 40)]


def row_of(t, c):
    return [t["table"], c["position"], c["name"] or "(no name)", c["description"], c["role"], c["role_detail"], c["aggregation"],
            c["data_type"], c["stored_as"], c["key"], c["nulls"], c["null_pct"], c["distinct"], c["unique_pct"], c["min"], c["max"],
            c["mean"], c["median"], "; ".join(map(str, c["examples"])), "; ".join(c["value_set"]), c["personal_data"], c["confidence"],
            c["reason"], c["review"], " ".join(c["notes"])]


def cmd_build(a):
    from openpyxl import Workbook
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
    from openpyxl.utils import get_column_letter as L
    prof = json.load(open(a.profile, encoding="utf-8"))
    rev = json.load(open(a.review, encoding="utf-8"))
    tables = merge(prof, rev)
    wb = Workbook()
    F, dark = "Calibri", "1F3A5F"
    fill = lambda c: PatternFill("solid", fgColor=c)
    line = Border(bottom=Side(style="thin", color="D9DEE5"))

    def put(ws, r, c, v, bold=False, color="000000", bg=None, size=11, wrap=True, fmt=None):
        if isinstance(v, str):
            v = ILLEGAL_CHARACTERS_RE.sub("", v)
        x = ws.cell(r, c, v)
        if isinstance(v, str):
            x.data_type = "s"  # source text starting with "=" must never become a formula
        x.font = Font(name=F, bold=bold, color=color, size=size)
        x.alignment = Alignment(vertical="top", wrap_text=wrap)
        if bg:
            x.fill = fill(bg)
        if fmt:
            x.number_format = fmt
        return x

    def head(ws, r, names):
        for i, h in enumerate(names, 1):
            put(ws, r, i, h, True, "FFFFFF", dark)

    ws = wb.active
    ws.title = "Overview"
    ws.sheet_view.showGridLines = False
    put(ws, 1, 1, f"Data Catalog: {prof['source']}", True, dark, size=16, wrap=False)
    put(ws, 2, 1, f"{prof['format']}  |  Profiled {prof['profiled_at']}", color="5A6573", wrap=False)
    head(ws, 4, ["Table", "Description", "One row represents", "Rows", "Columns", "Measures", "Dimensions", "To review", "Duplicate rows", "Key candidate"])
    r = 5
    for t in tables:
        cs = t["columns"]
        key = next((c["name"] for c in cs if c["key"].startswith("Primary key candidate")), " + ".join(t["composite_key"]) or "None found")
        for i, v in enumerate([t["table"], t["description"], t["grain"], t["rows"], len(cs), sum(c["role"] == "Measure" for c in cs),
                               sum(c["role"] == "Dimension" for c in cs), sum(bool(c["review"]) for c in cs), t["duplicate_rows"], key], 1):
            put(ws, r, i, v, fmt="#,##0" if isinstance(v, int) else None).border = line
        r += 1
    for t in prof["tables"]:
        if "columns" not in t:
            put(ws, r, 1, t["table"]); put(ws, r, 2, "Not cataloged: " + t["skipped"], color="8A5A00"); r += 1
    r += 1
    put(ws, r, 1, "How to read this catalog", True, dark, size=12, wrap=False)
    for k, v in (("Measure", "A number you calculate with. Additive: sum freely. Semi-additive: do not sum across time. Non-additive: never sum; average or recompute it."),
                 ("Dimension", "An attribute you group, filter or label by. Includes identifiers, dates, flags and codes, even when they are stored as numbers."),
                 ("Observed", "Counts, percentages, ranges and value lists are computed from the file. Nulls are excluded from Distinct Count and Unique %."),
                 ("Inferred", "Descriptions, roles, keys and personal-data tags are interpretations. Confirm the rows with a note under Review Needed."),
                 ("Personal data", "Example values in columns tagged as personal data are masked.")):
        r += 1
        put(ws, r, 1, k, True)
        put(ws, r, 2, v)
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        ws.row_dimensions[r].height = 32
    for i, w in enumerate([22, 48, 34, 10, 10, 10, 12, 10, 11, 26], 1):
        ws.column_dimensions[L(i)].width = w

    ws = wb.create_sheet("Data Catalog")
    head(ws, 1, [f for f, _ in FIELDS])
    r = 2
    for t in tables:
        for c in t["columns"]:
            for i, v in enumerate(row_of(t, c), 1):
                h = FIELDS[i - 1][0]
                fmt = "0.0%" if h in ("Null %", "Unique %") else "#,##0" if h in ("Null Count", "Distinct Count") else \
                    ("General" if c["role"] == "Dimension" else "#,##0.##" if isinstance(v, float) and not float(v).is_integer() else "#,##0") if h in ("Min", "Max", "Mean", "Median") else None
                bg = {"Measure": "DDEBF7", "Dimension": "E8F3E4"}.get(v) if h == "Analytics Role" else \
                    "FFF1CC" if h == "Review Needed" and v else None
                put(ws, r, i, v, bold=h in ("Column Name", "Analytics Role"), bg=bg, fmt=fmt).border = line
            r += 1
    for i, (_, w) in enumerate(FIELDS, 1):
        ws.column_dimensions[L(i)].width = w
    ws.row_dimensions[1].height = 32
    ws.freeze_panes = "D2"
    ws.auto_filter.ref = f"A1:{L(len(FIELDS))}{r - 1}"

    ws = wb.create_sheet("Data Quality")
    head(ws, 1, ["Table", "Severity", "Issue", "Column", "Detail"])
    r = 2
    for t in tables:
        for i in t["issues"]:
            bg = {"High": "F8D7DA", "Medium": "FFF1CC"}.get(i["severity"])
            for k, v in enumerate([t["table"], i["severity"], i["issue"], i["column"], i["detail"]], 1):
                put(ws, r, k, v, bg=bg if k == 2 else None).border = line
            r += 1
    if r == 2:
        put(ws, 2, 1, "No issues were found by the automatic checks.", wrap=False)
    else:
        ws.auto_filter.ref = f"A1:E{r - 1}"
    for i, w in enumerate([22, 11, 24, 26, 90], 1):
        ws.column_dimensions[L(i)].width = w
    ws.freeze_panes = "A2"
    for ws in wb:
        ws.page_setup.orientation, ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = "landscape", 1, 0
        ws.sheet_properties.pageSetUpPr.fitToPage = True
    wb.save(a.output)
    if a.csv:
        safe = lambda v: "'" + v if isinstance(v, str) and v[:1] in "=+@" and v else v
        with open(a.csv, "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f)
            w.writerow([h for h, _ in FIELDS])
            w.writerows([safe(v) for v in row_of(t, c)] for t in tables for c in t["columns"])
    allc = [c for t in tables for c in t["columns"]]
    print(f"Saved {a.output}: {len(tables)} table(s), {len(allc)} columns, {sum(c['role'] == 'Measure' for c in allc)} measures, "
          f"{sum(c['role'] == 'Dimension' for c in allc)} dimensions, {sum(bool(c['review']) for c in allc)} to review")


p = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
s = p.add_subparsers(dest="cmd", required=True)
q = s.add_parser("profile")
q.add_argument("input"); q.add_argument("-o", "--output", required=True)
q.add_argument("--sheet"); q.add_argument("--delimiter"); q.add_argument("--encoding"); q.add_argument("--header-row", type=int)
q.set_defaults(f=cmd_profile)
q = s.add_parser("build")
q.add_argument("profile"); q.add_argument("review"); q.add_argument("-o", "--output", required=True); q.add_argument("--csv")
q.set_defaults(f=cmd_build)
if __name__ == "__main__":
    a = p.parse_args()
    a.f(a)
