# ----------------------------------------------------------------------------
#  tally_books.py  -  Tally-style Books Navigator (Streamlit)
#  Balance Sheet -> Group -> Ledger -> Monthly summary -> Vouchers -> Voucher
#  Inputs: "All Ledgers" export + "Trial Balance with groups" export
# ----------------------------------------------------------------------------
import io, os, re, json, glob, hashlib, pickle, datetime as dt
from collections import defaultdict
import numpy as np
import pandas as pd

APP_DIR = os.path.dirname(os.path.abspath(__file__))
SIDE_NAME = {"L": "Liabilities", "A": "Assets", "E": "Expenses", "I": "Income"}

# ------------------------------------------------------------------ master --
# (name, under, statement, side)  - roots have under == ""
ROOTS = [
    ("Shareholders' Funds", "BS", "L"), ("Non-Current Liabilities", "BS", "L"), ("Current Liabilities", "BS", "L"),
    ("Fixed Assets", "BS", "A"), ("Investments", "BS", "A"), ("Non-Current Assets", "BS", "A"), ("Current Assets", "BS", "A"),
    ("Revenue from Operations", "PL", "I"), ("Other Income", "PL", "I"), ("Closing Stock (SH)", "PL", "I"),
    ("Other Comprehensive Income", "PL", "I"),
    ("Opening Stock (SH)", "PL", "E"), ("PURCHASES (SH)", "PL", "E"),
    ("Changes in Inventories of Finished Goods, Work-in-Progress and Stock-in-Trade(GH)", "PL", "E"),
    ("Employee Benefit Expenses", "PL", "E"), ("Finance Costs", "PL", "E"),
    ("Depreciation and Amortization Expense(GH)", "PL", "E"), ("Other Expenses", "PL", "E"),
]
UNDER = {
    "Shareholders' Funds": ["SHARE CAPITAL (GH)", "RESERVES & SURPLUS (GH)", "Foreign Currency Fluctuation (SH)"],
    "Non-Current Liabilities": ["Secured (SH)"],
    "Current Liabilities": ["TRADE PAYABLES (MGH)", "OTHER CURRENT LIABILITIES (MGH)", "SHORT TERM PROVISIONS (MGH)", "Provisions"],
    "TRADE PAYABLES (MGH)": ["SUNDRY CREDITORS (GH).", "Trade Payables (Others)"],
    "SUNDRY CREDITORS (GH).": ["CREDITORS FOR PURCHASE (SH)", "CREDITORS FOR OTHERS (SH)."],
    "OTHER CURRENT LIABILITIES (MGH)": ["Advance from Customers (SH)", "TDS Payable (SH)", "Sales Tax Payable", "Unlaimed Dividend (SH)",
        "EPF (SH)", "ESI (SH)", "Revenue Billed But Not Due (SH)", "Inter Branch Transfers(GH)"],
    "Provisions": ["PROVISIONS (SH)", "Other Provisions (SH)", "Provision For Employee Benefit (SH)", "Provision for Expenses (SH)"],
    "Fixed Assets": ["Tangible Assets (SH)", "Tangible Assets-(SH)", "Tangible Assets R&D (SH)", "Accumulated Depreciation Reservce (SH)-1",
        "Intangible Assets (SH)", "Intangible Assets R&D (SH)", "Capital Work In Progress (SH)"],
    "Investments": ["INVESTMENTS(SGH)"],
    "Non-Current Assets": ["OTHER FINANCIAL ASSETS NON-CURRENT(SGH)", "OTHER NON CURRENT ASSETS (GH)", "DEPOSITS-ASSETS (SH)",
        "Deposits with Gov.,Public bodies and Others (SH)"],
    "Current Assets": ["INVENTORIES (GH)", "SUNDRY DEBTORS (SH)", "AMC RECEIVABLES (GH)", "Accrued AMC Income (SH)", "Cash & Bank Balances",
        "Loans & Advances", "Interest accrued on Fixed Deposits with Banks (SH)", "Other Current Assets (SH)",
        "Balance with VAT, Central Excise and Service tax (SH)", "Prepaid Expenses (SH)", "Prepaid Expenses- (SH)",
        "Advance Income Tax - (SH)", "Income Tax Refundable (GH)"],
    "Cash & Bank Balances": ["Cash on hand (SH)", "On Current Accounts (SH)", "FIXED DEPOSITS IB (SH)", "Balance with Banks for Unpaid Dividends (SH)"],
    "Loans & Advances": ["LOANS & ADVANCES-ASSET (GH)", "Other Loans And Advances - (SH)", "Loans And Advances To Employees (GH)",
        "Salary Advances (SH)", "Advance for Expenses (SH)", "Tour Advances"],
    "Revenue from Operations": ["SALE OF PRODUCTS (GH)", "Sales of Services (SH)"],
    "Other Income": ["Interest Income (SH)", "Misc. Income (SH)"],
    "Employee Benefit Expenses": ["Salaries, Wages and Bonus (SH)", "Salaries - Production (SH)", "Salaries and Benefits (SH)",
        "Staff Welfare Expenses (SH)", "Gratuity Expense (SH)", "Contribution to Provident and Other Funds (SH)", "Bonus And Incentives (SH)"],
    "Finance Costs": ["Interest Others(SH)", "BG Commission(SH)"],
    "Other Expenses": ["OTHER EXPENSES (SSH)", "ADMINISTRATIVE & GENERAL EXP (SH)", "Factory Maintenance(SH)",
        "System Installation & Maintenance (SH)", "Power and Fuel (SH)", "Spares & Stores (SH)", "Processing Charges(SH)",
        "Material Handling charges(SH)", "Training Charges(SH)", "Selling & Distribution Expenses (SH)", "Travel Expenses Production(SH)",
        "Bank Charges (SH)", "Office Maintenance (SSH)", "Rent (SSH)", "Rates & Taxes(SSH)", "Insurance (SSH)", "Professional Charges (SSH)",
        "Postage & Telephone (SSH)", "Printing and Stationery(SSH)", "Conveyance(SSH)", "Domestic Travel(SSH)", "Foreign Travel(SSH)",
        "Vehicle Maintenance(SSH)", "Electricity Charges General(SSH)", "Advertisement(SSH)", "Business Promotion(SSH)",
        "Exhibition Expenses(SSH)", "Freight Outward(SSH)", "Security Expenses (SSH)", "Donation CSR(SSH)", "Computer Maintenance(SSH)",
        "Rent on Mechinary(SSH)", "Statutory audit Fee(Net of GST)(SSH)"],
}

ZOHO_TYPES = ["Asset", "Other Asset", "Other Current Asset", "Bank", "Cash", "Fixed Asset", "Accounts Receivable", "Stock", "Payment Clearing Account",
              "Input Tax", "Prepaid Card", "Liability", "Other Current Liability", "Credit Card", "Long Term Liability", "Other Liability",
              "Accounts Payable", "Overseas Tax Payable", "Output Tax", "Equity", "Income", "Other Income", "Expense", "Cost Of Goods Sold", "Other Expense"]
ZT = {t.lower(): t for t in ZOHO_TYPES}

def default_master():
    rows = []
    for n, st_, sd in ROOTS:
        rows.append((n, "", st_, sd))
    for parent, kids in UNDER.items():
        for k in kids:
            rows.append((k, parent, "", ""))
    # parents that are neither roots nor listed as kids (virtual groups) already appear as kids of their parent
    return pd.DataFrame(rows, columns=["Group", "Under", "Statement", "Side"])

# ----------------------------------------------------------------- parsing --
def _rows(b):
    if b[:4] == b"PK\x03\x04":
        from openpyxl import load_workbook
        wb = load_workbook(io.BytesIO(b), read_only=True, data_only=True)
        ws = wb.worksheets[0]
        try: ws.reset_dimensions()
        except Exception: pass
        for r in ws.iter_rows(values_only=True):
            yield r
    elif b[:4] != b"\xd0\xcf\x11\xe0":   # CSV
        import csv
        for r in csv.reader(io.StringIO(b.decode("utf-8-sig", errors="replace"))):
            yield tuple(x.strip() if x.strip() != "" else None for x in r)
    else:   # genuine legacy .xls (needs xlrd)
        df = pd.read_excel(io.BytesIO(b), header=None, engine="xlrd")
        for r in df.itertuples(index=False):
            yield tuple(None if (isinstance(x, float) and x != x) else x for x in r)

def _num(x):
    try: return float(x)
    except (TypeError, ValueError): return 0.0

def _bal(s):
    if s is None: return 0.0
    s = str(s).strip().replace(",", ""); sg = 1
    if s.endswith("Dr"): s = s[:-2]
    elif s.endswith("Cr"): s = s[:-2]; sg = -1
    try: return sg * float(s)
    except ValueError: return 0.0

def _norm(h): return re.sub(r"[^a-z0-9#]+", " ", str(h if h is not None else "").lower()).strip()

def _hmap(row):
    m = {}
    for i, v in enumerate(row):
        t = _norm(v)
        if t in ("date", "transaction date"): m.setdefault("date", i)
        elif t in ("account", "account name", "ledger", "ledger name"): m.setdefault("acct", i)
        elif t == "account code": m["code"] = i
        elif t == "account type": m.setdefault("atype", i)
        elif t in ("account group", "account sub type"): m.setdefault("agrp", i)
        elif t == "transaction id": m.setdefault("tid", i)
        elif t == "entity number": m.setdefault("ent", i)
        elif t == "opening balance": m.setdefault("open", i)
        elif t in ("transaction details", "details", "description", "narration", "notes"): m.setdefault("det", i)
        elif t in ("transaction type", "type"): m.setdefault("ttype", i)
        elif t in ("transaction", "transaction#", "transaction number", "transaction no", "txn#", "voucher no", "voucher number"): m.setdefault("tno", i)
        elif t in ("reference number", "reference#", "reference", "ref no", "ref#", "reference no"): m.setdefault("ref", i)
        elif t in ("debit", "debit amount"): m["dr"] = i
        elif t in ("credit", "credit amount"): m["cr"] = i
        elif t == "amount": m["amt"] = i
        elif t == "closing balance": m.setdefault("close", i)
        elif t in ("balance", "running balance"): m["bal"] = i
    return m

def _s(v):
    if v is None: return ""
    if isinstance(v, float) and v.is_integer(): return str(int(v))
    s = str(v).strip(); return "" if s in (".", "nan", "None") else s

def _has_sfx(x): return bool(re.search(r"(dr|cr)\.?\s*$", str(x), re.I))

def _money(x):
    if x is None: return None
    if isinstance(x, (int, float)): return float(x)
    s = str(x).strip()
    if not s or s in ("-", "\u2014"): return None
    m = re.search(r"(dr|cr)\.?\s*$", s, re.I); sfx = m.group(1).lower() if m else ""
    neg = "(" in s or s.startswith("-") or s.startswith("\u2212")
    c = re.sub(r"[^\d.]", "", s)
    try: v = float(c)
    except ValueError: return None
    if neg: v = -v
    return -v if sfx == "cr" else v

_DFMT = ("%Y-%m-%d", "%d/%m/%Y", "%d-%m-%Y", "%d %b %Y", "%d-%b-%Y", "%d-%b-%y", "%d/%m/%y", "%b %d, %Y", "%B %d, %Y", "%d %B %Y", "%Y/%m/%d", "%d.%m.%Y")
def _pdate(x):
    if isinstance(x, (dt.datetime, dt.date)): return pd.Timestamp(x)
    if not isinstance(x, str): return None
    s = x.strip()
    if re.match(r"^\d{4}-\d{2}-\d{2}", s): return pd.Timestamp(s[:10])
    if not (re.match(r"^\d", s) or re.match(r"^[A-Za-z]{3,9}\s+\d{1,2},?\s+\d{4}", s)): return None
    s = re.split(r"\s+\d{1,2}:\d{2}", s)[0]
    for f in _DFMT:
        try: return pd.Timestamp(dt.datetime.strptime(s, f))
        except ValueError: pass
    return None

def _canon_type(s):
    s = re.sub(r"[\s_]+", " ", str(s or "")).strip()
    return ZT.get(s.lower(), s)

def parse_ledgers_funwork(rows):
    leds, tx, cur = [], [], -1
    for r in rows:
        if not r or all(v is None for v in r): continue
        r = tuple(r) + (None,) * max(0, 11 - len(r))
        if r[0] == "Voucher Number": continue
        if r[6] == "Opening Bal:":
            cur = len(leds); leds.append((str(r[0]), _bal(r[7]), "" if r[1] in (None, ".") else str(r[1]))); continue
        if r[0] is None or cur < 0: continue
        tx.append((cur, str(r[0]), r[1], r[2], r[3], r[4], _num(r[6]), _num(r[7]), r[9], r[10], None))
    return leds, tx

def parse_ledgers_zoho(rows):
    hm = None; leds = {}; order = []; tx = []; cur = None; grp = ""
    def acct(name, gh):
        if name not in leds: leds[name] = [len(order), None, "", gh]; order.append(name)
        elif gh and not leds[name][3]: leds[name][3] = gh
        return leds[name][0]
    for r in rows:
        if not r or all(v is None or str(v).strip() == "" for v in r): continue
        r = tuple(r); h = _hmap(r)
        if "date" in h and "dr" in h and "cr" in h: hm = h; continue
        if hm is None: continue
        g = lambda k: (r[hm[k]] if k in hm and hm[k] < len(r) else None)
        d = _pdate(g("date")); dr = _money(g("dr")); cr = _money(g("cr"))
        a = g("acct"); a = str(a).strip() if a not in (None, "") else ""
        texts = [str(v).strip() for v in r if v is not None and str(v).strip() != ""]; low = " ".join(texts).lower()
        gh = _canon_type(g("atype")) if g("atype") else grp
        if d is not None and (dr is not None or cr is not None):
            name = a or cur
            if not name: continue
            cur = name; i = acct(name, gh)
            ent = _s(g("ent")); tno = _s(g("tno")); ref = _s(g("ref")); det = _s(g("det")); tid = _s(g("tid"))
            vt = re.sub(r"[_\s]+", " ", _s(g("ttype"))).strip().title() or "Journal"
            tx.append((i, ent or tno or ref or det[:25] or "-", d, "", det, ref, dr or 0.0, cr or 0.0, vt, "", tid or None))
            continue
        if "opening balance" in low:
            name = a or cur
            if name:
                cur = name; i = acct(name, gh); v = None
                if dr is not None or cr is not None: v = (dr or 0.0) - (cr or 0.0)
                else:
                    for k in ("bal", "amt"):
                        if g(k) is not None and _has_sfx(g(k)): v = _money(g(k)); break
                if v is not None: leds[name][1] = v
            continue
        if re.match(r"^(closing balance|total|net |grand total)", low): continue
        if a and d is None and dr is None and cr is None and len(texts) <= 2: cur = a; continue
        if len(texts) == 1: cur = texts[0]
    out = [None] * len(order)
    for n, (i, ob, inf, gh) in leds.items(): out[i] = (n, ob, inf, gh)
    return out, tx

def parse_ledgers(b):
    rows = list(_rows(b))
    for r in rows[:80]:
        if r and (r[0] == "Voucher Number" or (len(r) > 6 and r[6] == "Opening Bal:")): return parse_ledgers_funwork(rows), "Funwork"
    return parse_ledgers_zoho(rows), "Zoho Books"

def _tb_finish(df):
    for c in ("OpeningDr", "OpeningCr", "ClosingDr", "ClosingCr"):
        df[c] = pd.to_numeric(df.get(c), errors="coerce").fillna(0.0)
    df["Account Name"] = df["Account Name"].astype(str); df["Group Name"] = df["Group Name"].astype(str)
    return df

def parse_tb_funwork(rows):
    h = None
    for i, r in enumerate(rows[:20]):
        if r and any(str(x).strip() == "Account Name" for x in r if x is not None): h = i; break
    cols = [str(x).strip() if x is not None else "" for x in rows[h]]
    df = pd.DataFrame([list(r) + [None] * (len(cols) - len(r)) for r in rows[h + 1:] if r and r[0] is not None], columns=cols)
    return _tb_finish(df)

ZROOTS = [("Shareholders' Funds", "BS", "L"), ("Non-Current Liabilities", "BS", "L"), ("Current Liabilities", "BS", "L"),
          ("Fixed Assets", "BS", "A"), ("Investments", "BS", "A"), ("Non-Current Assets", "BS", "A"), ("Current Assets", "BS", "A"),
          ("Revenue from Operations", "PL", "I"), ("Other Income", "PL", "I"),
          ("Cost Of Goods Sold", "PL", "E"), ("Employee Benefit Expenses", "PL", "E"), ("Finance Costs", "PL", "E"),
          ("Depreciation & Amortisation", "PL", "E"), ("Other Expenses", "PL", "E")]
_OCL = ("Current Liabilities", "Other Current Liabilities"); _OCA = ("Current Assets", "Other Current Assets")
Z_PATH = {"accounts receivable": ("Current Assets", "Trade Receivables"), "bank": ("Current Assets", "Cash & Bank Balances", "Bank Accounts"),
          "cash": ("Current Assets", "Cash & Bank Balances", "Cash-in-Hand"), "other current asset": _OCA, "stock": ("Current Assets", "Inventories"),
          "payment clearing account": _OCA, "payment clearing": _OCA, "input tax": _OCA, "prepaid card": _OCA, "asset": _OCA,
          "fixed asset": ("Fixed Assets",), "other asset": ("Non-Current Assets",),
          "accounts payable": ("Current Liabilities", "Trade Payables"), "other current liability": _OCL, "credit card": _OCL, "output tax": _OCL,
          "overseas tax payable": _OCL, "liability": _OCL, "long term liability": ("Non-Current Liabilities", "Long-term Borrowings"),
          "other liability": ("Non-Current Liabilities",), "equity": ("Shareholders' Funds", "Other Equity"),
          "income": ("Revenue from Operations",), "other income": ("Other Income",), "cost of goods sold": ("Cost Of Goods Sold",),
          "expense": ("Other Expenses",), "other expense": ("Other Expenses",)}
Z_NAME = {"advance tax": "other current asset", "employee advance": "other current asset", "prepaid expenses": "other current asset",
          "undeposited funds": "other current asset", "petty cash": "cash", "inventory asset": "stock", "furniture and equipment": "fixed asset",
          "tax payable": "other current liability", "unearned revenue": "other current liability", "opening balance adjustments": "other current liability",
          "retained earnings": "equity", "drawings": "equity", "owner's equity": "equity", "dividends paid": "equity", "distributions": "equity",
          "capital stock": "equity", "investments": "equity", "opening balance offset": "equity", "sales": "income", "discount": "income",
          "general income": "income", "late fee income": "income", "other charges": "income", "shipping charge": "income",
          "interest income": "other income", "cost of goods sold": "cost of goods sold", "labor": "cost of goods sold", "materials": "cost of goods sold",
          "subcontractor": "cost of goods sold", "job costing": "cost of goods sold", "merchandise": "cost of goods sold", "exchange gain or loss": "other expense"}

def _zguess(name, section):
    n, s = name.lower(), section.lower()
    if n in Z_NAME: return Z_NAME[n]
    if s.startswith("asset"):
        if re.search(r"equipment|furniture|machinery|computer|laptop|vehicle|building|\bland\b|software|depreciation|fixed asset|plant", n): return "fixed asset"
        if re.search(r"def+e?r+ed|long.?term", n): return "other asset"
        if re.search(r"\bbank\b|\bcash\b", n): return "bank"
        if re.search(r"receivable|debtor", n): return "accounts receivable"
        return "other current asset"
    if s.startswith("liab"):
        return "long term liability" if re.search(r"loan|mortgage|borrow|debenture|\bncd\b", n) else "other current liability"
    if s.startswith("equit"): return "equity"
    if s.startswith("income"): return "income"
    if s.startswith("expense"): return "expense"
    return "other current asset"

def _zpath(typ, name):
    n = name.lower(); p = Z_PATH.get(typ, _OCA)
    if typ == "equity":
        if re.search(r"share capital|capital stock|ccps|preference|equity share|paid.?up", n): return ("Shareholders' Funds", "Share Capital")
        if re.search(r"premium|retained|reserve|surplus|profit", n): return ("Shareholders' Funds", "Reserves & Surplus")
    if typ in ("expense", "other expense"):
        if re.search(r"salar|wage|bonus|staff|gratuity|provident|employee", n): return ("Employee Benefit Expenses",)
        if re.search(r"depreciation|amortis", n): return ("Depreciation & Amortisation",)
        if re.search(r"^interest|finance cost|bank fee|bank charge", n) and "late" not in n: return ("Finance Costs",)
    return p

def zoho_groups(tb, gltype):
    """Zoho trial balance hierarchy (indentation) + account types -> Tally-style groups.  Returns (group per ledger, master rows)."""
    names = list(tb["Account Name"]); n = len(names); idx = {x: i for i, x in enumerate(names)}
    par = [idx.get(p, -1) for p in tb["Parent"]]; sec = list(tb["Section"]); kids = list(tb["HasKids"])
    typ = [(gltype.get(x) or t or "").lower() for x, t in zip(names, tb["Type"])]
    for _ in range(4):
        for i in range(n):
            p = par[i]
            if p < 0: continue
            if not typ[p] and typ[i]: typ[p] = typ[i]
            if not typ[i] and typ[p]: typ[i] = typ[p]
    for i in range(n):
        if not typ[i]: typ[i] = _zguess(names[i], sec[i])
    reserved = {r[0] for r in ZROOTS} | {g for p in Z_PATH.values() for g in p} | {"Share Capital", "Reserves & Surplus", "Other Equity"}
    rows, seen = [], set()
    def add(g, under, stm="", side=""):
        if g not in seen: seen.add(g); rows.append((g, under, stm, side))
    for r, s_, sd in ZROOTS: add(r, "", s_, sd)
    gname = [x + " (A/c)" if (x in reserved and kids[i]) else x for i, x in enumerate(names)]
    top_group = {}
    def own_group(i):          # group that holds this account's own ledger / its children
        return gname[i] if kids[i] else None
    def parent_group(i):       # group the account (or its group) sits under
        if par[i] >= 0: return gname[par[i]]
        path = _zpath(typ[i], names[i])
        for k in range(1, len(path)): add(path[k], path[k - 1])
        return path[-1]
    groups = [""] * n
    for i in range(n):
        pg = parent_group(i)
        if kids[i]: add(gname[i], pg); groups[i] = gname[i]
        else: groups[i] = pg
    return groups, pd.DataFrame(rows, columns=["Group", "Under", "Statement", "Side"])

def parse_tb_zoho(rows):
    h = None; hm = {}
    for i, r in enumerate(rows[:40]):
        m = _hmap(r or ())
        if "acct" in m and "dr" in m and "cr" in m: h, hm = i, m; break
    if h is None: raise ValueError("Trial balance: could not find a header row with Account / Debit / Credit columns")
    comp = str(rows[0][0]).strip().split("\n")[0].strip() if rows and rows[0] and rows[0][0] else ""
    hasopen = "open" in hm and "close" in hm
    sec = ""; ctype = ""; stack = []; recs = []; seen = {}; kids = {}
    for r in rows[h + 1:]:
        if not r or all(v is None or str(v).strip() == "" for v in r): continue
        g = lambda k: (r[hm[k]] if k in hm and hm[k] < len(r) else None)
        raw = g("acct")
        if raw in (None, ""): continue
        raw = str(raw); ind = len(raw) - len(raw.lstrip(" \t\u00a0")); name = raw.strip(); low = name.lower()
        if low.startswith("total"): continue
        dr, cr, op, cl = _money(g("dr")), _money(g("cr")), _money(g("open")), _money(g("close"))
        if dr is None and cr is None and op is None and cl is None:       # heading row
            if re.sub(r"[\s_]+", " ", low) in ZT: ctype = ZT[re.sub(r"[\s_]+", " ", low)].lower()
            else: sec = name; ctype = ""
            stack = []; continue
        while stack and stack[-1][0] >= ind: stack.pop()
        parent = stack[-1][1] if stack else ""
        code = str(g("code") or "").strip()
        if name in seen: seen[name] += 1; name = f"{name} ({code})" if code else f"{name} #{seen[name]}"
        else: seen[name] = 1
        if parent: kids[parent] = True
        stack.append((ind, name))
        if not hasopen: cl = (dr or 0.0) - (cr or 0.0)
        recs.append((name, sec, parent, ctype, op if op is not None else 0.0, cl if cl is not None else 0.0))
    df = pd.DataFrame(recs, columns=["Account Name", "Section", "Parent", "Type", "_o", "_c"])
    df["HasKids"] = df["Account Name"].map(lambda x: bool(kids.get(x)))
    df["Group Name"] = ""
    df["OpeningDr"] = df["_o"].clip(lower=0); df["OpeningCr"] = (-df["_o"]).clip(lower=0)
    df["ClosingDr"] = df["_c"].clip(lower=0); df["ClosingCr"] = (-df["_c"]).clip(lower=0)
    df.attrs["closing_only"] = not hasopen; df.attrs["company"] = comp
    return df.drop(columns=["_o", "_c"])

def parse_tb(b):
    rows = list(_rows(b))
    for r in rows[:30]:
        c = [_norm(x) for x in (r or ())]
        if "account name" in c and "group name" in c: return parse_tb_funwork(rows)
    return parse_tb_zoho(rows)

def build_books(led_bytes, tb_bytes):
    (leds, tx), fmt = parse_ledgers(led_bytes)
    tb = parse_tb(tb_bytes); closing_only = bool(tb.attrs.get("closing_only")); company = tb.attrs.get("company", ""); hint = None
    if "Section" in tb.columns:      # Zoho trial balance: build groups from its hierarchy + account types
        gl_type = {ent[0]: ent[3] for ent in leds if len(ent) > 3 and ent[3]}
        tb["Group Name"], hint = zoho_groups(tb, gl_type)
    ntb = len(tb)
    names = list(tb["Account Name"]); group = list(tb["Group Name"])
    opening = list((tb["OpeningDr"] - tb["OpeningCr"]).astype(float)); info = [""] * len(names)
    idx = {n: i for i, n in enumerate(names)}
    fid = []
    glopen = {}
    for ent in leds:
        n, ob, inf = ent[0], ent[1], ent[2]; gh = ent[3] if len(ent) > 3 else ""
        if ob is not None: glopen[n] = ob
        if n not in idx:
            idx[n] = len(names); names.append(n); group.append(gh or "Unclassified (not in Trial Balance)"); opening.append(ob if ob is not None else 0.0); info.append(inf)
        else:
            info[idx[n]] = inf
        fid.append(idx[n])
    fid = np.array(fid)
    df = pd.DataFrame(tx, columns=["f", "vno", "date", "contra", "narr", "bill", "dr", "cr", "vtype", "branch", "vk"])
    df["lid"] = fid[df["f"].values]
    df["date"] = pd.to_datetime(df["date"], errors="coerce").fillna(pd.Timestamp("1900-01-01"))
    df["vk"] = np.where(df["vk"].notna(), df["vk"].astype(str), df["vno"].astype(str) + "|" + df["date"].dt.strftime("%Y-%m-%d"))
    df["vid"] = df.groupby(["vk", "vtype"], sort=False).ngroup()
    df = df.sort_values("lid", kind="stable").reset_index(drop=True)
    n = len(names)
    net = np.bincount(df["lid"].values, weights=(df["dr"] - df["cr"]).values, minlength=n)
    tbclose = (tb["ClosingDr"] - tb["ClosingCr"]).values
    if closing_only:        # Zoho TB has closing balances only: opening = General Ledger opening, else closing - movement
        for k in range(n):
            if names[k] in glopen: opening[k] = glopen[names[k]]
            elif k < ntb: opening[k] = tbclose[k] - net[k]
            else: opening[k] = 0.0
    calc = np.array(opening) + net
    mism = int((np.abs(calc[:ntb] - tbclose) > 0.5).sum())
    diag = f"{fmt} format  |  {n:,} ledgers  |  {len(df):,} ledger entries" + (f"  |  {mism} ledger(s) differ from the trial balance" if mism else "  |  ledgers agree with the trial balance")
    loff = np.searchsorted(df["lid"].values, np.arange(n + 1))
    vorder = np.argsort(df["vid"].values, kind="stable")
    voff = np.searchsorted(df["vid"].values[vorder], np.arange(df["vid"].max() + 2))
    d1 = df[df["dr"] > 0].groupby("vid").first()["lid"]
    vd = df.groupby("vid").agg(date=("date", "first"), vtype=("vtype", "first"), vno=("vno", "first"), dr=("dr", "sum"), cr=("cr", "sum"), lid=("lid", "first"))
    vd["part"] = d1.reindex(vd.index).fillna(vd["lid"]).astype(int)
    return dict(diag=diag, fmt=fmt, company=company, master_hint=hint, names=names, group=group, open=np.array(opening), info=info, loff=loff, vorder=vorder, voff=voff,
                lid=df["lid"].values, date=df["date"].values.astype("datetime64[ns]"), dr=df["dr"].values, cr=df["cr"].values,
                vno=df["vno"].values, vtype=df["vtype"].values, contra=df["contra"].values, narr=df["narr"].values,
                bill=df["bill"].values, branch=df["branch"].values, vid=df["vid"].values, vd=vd)

def load_books(led_bytes, tb_bytes):
    key = hashlib.md5(led_bytes[:2_000_000] + tb_bytes + str(len(led_bytes)).encode()).hexdigest() + "_v3"
    cdir = os.path.join(APP_DIR, ".tally_cache"); fp = os.path.join(cdir, key + ".pkl")
    if os.path.exists(fp):
        try:
            with open(fp, "rb") as f: return pickle.load(f)
        except Exception: pass
    B = build_books(led_bytes, tb_bytes)
    try:
        os.makedirs(cdir, exist_ok=True)
        with open(fp, "wb") as f: pickle.dump(B, f, protocol=4)
    except Exception: pass
    return B

# -------------------------------------------------------------------- tree --
def build_tree(master, B):
    m = master.fillna("").astype(str)
    parent, root_info, order = {}, {}, []
    for g, u, s, sd in m.itertuples(index=False):
        g = g.strip()
        if not g or g in parent: continue
        parent[g] = u.strip(); order.append(g)
        if not u.strip(): root_info[g] = (s or "BS", sd or "A")
    UN = "Unclassified (set in Group Master)"
    real = list(dict.fromkeys(B["group"]))
    missing = [g for g in real if g not in parent]
    if missing or UN in real:
        if UN not in parent: parent[UN] = ""; root_info[UN] = ("BS", "A"); order.append(UN)
        for g in missing:
            parent[g] = UN; order.append(g)
    for g in list(parent):                       # dangling parents -> unclassified
        if parent[g] and parent[g] not in parent:
            parent[g] = UN
            if UN not in parent: parent[UN] = ""; root_info[UN] = ("BS", "A"); order.append(UN)
    root_of = {}
    for g in parent:
        c, seen = g, set()
        while parent[c] and c not in seen: seen.add(c); c = parent[c]
        if parent[c]:   # cycle -> detach
            parent[g] = ""; root_info.setdefault(g, ("BS", "A")); c = g
        root_of[g] = c
    kids = defaultdict(list)
    for g in order:
        if parent[g]: kids[parent[g]].append(g)
    direct = defaultdict(list)
    for i, g in enumerate(B["group"]):
        direct[g if g in parent else UN].append(i)
    nm = B["names"]
    for g in direct: direct[g].sort(key=lambda i: nm[i].lower())
    desc = {}
    def walk(g):
        if g in desc: return desc[g]
        a = list(direct.get(g, []))
        for k in kids.get(g, []): a += walk(k)
        desc[g] = a; return a
    for g in order: walk(g)
    roots = [g for g in order if not parent[g]]
    stm = np.full(len(nm), "BS", dtype=object)
    for g in parent:
        for i in direct.get(g, []): stm[i] = root_info[root_of[g]][0]
    return dict(parent=parent, kids=kids, direct=direct, desc={g: np.array(v, dtype=int) for g, v in desc.items()},
                roots=roots, rinfo=root_info, root_of=root_of, stm=(stm == "PL"), order=order, ver=hashlib.md5(m.to_csv().encode()).hexdigest()[:8])

def path_of(T, g):
    p = []
    while g: p.append(g); g = T["parent"].get(g, "")
    return list(reversed(p))

# ------------------------------------------------------------------ format --
def inr(x):
    x = round(float(x), 2); neg = x < 0; x = abs(x)
    ip, dp = f"{x:.2f}".split(".")
    if len(ip) > 3:
        h, r, parts = ip[-3:], ip[:-3], []
        while len(r) > 2: parts.insert(0, r[-2:]); r = r[:-2]
        if r: parts.insert(0, r)
        ip = ",".join(parts + [h])
    return ("(-)" if neg else "") + ip + "." + dp
def amt(x): return "" if abs(x) < 0.005 else inr(x)
def drcr(x): return "" if abs(x) < 0.005 else inr(abs(x)) + (" Dr" if x > 0 else " Cr")
def dstr(d): return pd.Timestamp(d).strftime("%d-%b-%Y")

# -------------------------------------------------------------------- calc --
def calc(B, T, d_from, d_to):
    n = len(B["names"]); date = B["date"]; lid = B["lid"]
    t_to = np.datetime64(pd.Timestamp(d_to) + pd.Timedelta(days=1)); t_from = np.datetime64(pd.Timestamp(d_from))
    def s(mask, w): return np.bincount(lid[mask], weights=w[mask], minlength=n)
    m_to = date < t_to; m_pre = date < t_from; m_per = m_to & ~m_pre
    net = B["dr"] - B["cr"]
    op = B["open"]
    cum = op + s(m_to, net); pre = op + s(m_pre, net)
    pdr = s(m_per, B["dr"]); pcr = s(m_per, B["cr"]); pl = T["stm"]
    return dict(cum=cum, pre=pre, pdr=pdr, pcr=pcr, pl=pl,
                vo=np.where(pl, 0.0, pre), vc=np.where(pl, pdr - pcr, cum), per_net=pdr - pcr)

# ============================================================================
#  EXPENSE REPORT v2  -  pure functions (no Streamlit)   [merged from expense_v2.py]
#  Inputs are two DataFrames:
#    ledgers: name, group, is_pl, side (L/A/E/I), expense, party, control, gstin
#    entries: vid, ledger, date, vtype, vno, narr, bill, dr, cr
#  `control` marks Zoho control accounts, where the party name is in the transaction details.
#  Sign convention: amounts are Debit positive / Credit negative, except TDS which is Credit (deducted) positive.
# ============================================================================
HEADS = ["IGST", "CGST", "SGST/UTGST", "Cess"]
ROLES = ["input", "rcm", "tds_payable", "tds_receivable", "other_gst", "bank", "review", "none"]
ROLE_LABEL = {"input": "Input GST", "rcm": "RCM output GST", "tds_payable": "TDS payable", "tds_receivable": "TDS receivable (excluded)",
              "other_gst": "Other GST (output / cash / set-off)", "bank": "Bank / cash account",
              "review": "Needs review", "none": "Not a tax ledger"}

FIXED = ["Expense Ledger", "Date", "Particulars", "Party Name", "GSTIN", "Voucher Type", "Voucher No.", "Bill No.", "Narration", "Debit", "Credit",
         "IGST", "CGST", "SGST/UTGST", "Cess", "GST Ledger Names", "TDS Amount", "TDS Ledger Names", "TDS Status"]
FLAG = "Apportioned"
TAIL = [FLAG, "TDS Review"]
NUMERIC = ["Debit", "Credit", "IGST", "CGST", "SGST/UTGST", "Cess", "TDS Amount"]

_PARTY_GROUP = re.compile(r"creditor|debtor", re.I)
_BANK_GROUP = re.compile(r"\bbalance with banks\b|\bcurrent accounts?\b|\bcash on hand\b|\bcash[- ]in[- ]hand\b|\bbank accounts?\b|\bcash credit\b|\boverdraft\b|\bbank od\b|^bank$|^cash$", re.I)
# overdraft / cash-credit accounts often sit under loan groups, so the name is checked too
_BANK_NAME = re.compile(r"^(?=.*\bbank\b)(?=.*(\b(od|occ|eefc)\b|a/c|\baccount\b|card\s*(no|number)|\d{8,}))", re.I)
_NOT_BANK = re.compile(r"payable|receivable|interest|fixed deposit|\bloan|guarantee|charges|\btds\b", re.I)
_BRANCH = re.compile(r"inter[- ]?branch|\bbranch control", re.I)
_ROUND = re.compile(r"\bround(ed|ing)?\b", re.I)


# ------------------------------------------------------------ classification --
def tokens(s):
    """Whole words of a name; a trailing rate or number is split off (CGST9 -> cgst)."""
    return {re.sub(r"(?<=[a-z])\d+$", "", t) for t in re.split(r"[^a-z0-9]+", str(s).lower()) if t}


def _head(tk):
    if "igst" in tk: return "IGST"
    if "cgst" in tk: return "CGST"
    if tk & {"sgst", "utgst"}: return "SGST/UTGST"
    if "cess" in tk: return "Cess"
    return ""


def suggest(name, group="", is_pl=False, side="", party=False):
    """Suggested (role, head) for one ledger; ('none', '') for a ledger that is not tax-like."""
    tk, gk = tokens(name), tokens(group)
    head = _head(tk)
    gst = bool(tk & {"gst", "igst", "cgst", "sgst", "utgst", "cess", "rcm"})
    tds = "tds" in tk or "tds" in gk
    if "tcs" in tk or _PARTY_GROUP.search(group or ""):
        return "none", ""
    if not is_pl and not tds and not gst and (_BANK_GROUP.search(group or "") or (_BANK_NAME.search(name) and not _NOT_BANK.search(name))):
        return "bank", ''
    if tds and gst:
        return "review", head
    if tds:
        if is_pl: return "none", ""
        if "receivable" in tk or "receivable" in gk or side == "A": return "tds_receivable", ""
        if "payable" in tk or "payable" in gk or side == "L": return "tds_payable", ""
        return "review", ""
    if not gst or is_pl:
        return "none", ""
    if "cash" in tk or "electronic" in tk:
        return "other_gst", head
    inputish = bool(tk & {"input", "purchase", "purchases", "itc", "credit", "receivable"})
    outputish = bool(tk & {"output", "sale", "sales", "payable", "liability"})
    if tk & {"rcm", "reverse"}:
        if inputish and not outputish: return ("input", head) if head else ("review", "")
        if outputish and not inputish: return "rcm", head
        return "review", head
    if tk & {"output", "sale", "sales"}:
        return "other_gst", head
    if not head:
        return "review", ""
    if inputish: return "input", head
    if outputish: return "other_gst", head
    return ("input", head) if side == "A" else ("review", head)


def empty_mapping(company=""):
    return dict(version=1, company=company, tax={}, expense_include=[], expense_exclude=[], tds_rules=[])


def resolve(ledgers, mapping=None):
    """Apply the saved mapping over the suggestions.

    Returns (frame, unmapped): frame has role, head, section, selected (expense tick), taxlike;
    unmapped lists tax-like ledgers that the saved mapping has never seen.
    """
    m = mapping or empty_mapping()
    saved = m.get("tax", {})
    inc, exc = set(m.get("expense_include", [])), set(m.get("expense_exclude", []))
    df = ledgers.copy()
    role, head, sec, like, unmapped = [], [], [], [], []
    for r in df.itertuples(index=False):
        sr, sh = suggest(r.name, r.group, r.is_pl, r.side, r.party)
        t = sr != "none"
        if r.name in saved:
            v = saved[r.name]; sr, sh = v.get("role", "none"), v.get("head", "")
            sec.append(v.get("section", "")); t = True
        else:
            sec.append("")
            if t and sr != "bank": unmapped.append(r.name)
        role.append(sr); head.append(sh); like.append(t)
    df["role"], df["head"], df["section"], df["taxlike"] = role, head, sec, like
    df["selected"] = [(bool(e) or n in inc) and n not in exc for n, e in zip(df["name"], df["expense"])]
    return df, unmapped


# ------------------------------------------------------------------ report ----
def _allot(amount, weights, is_exp):
    """Share `amount` over lines in proportion to `weights`; return {line: share} for expense lines.

    The expense lines' total is rounded once and the rounding difference goes on the largest line.
    """
    tot = sum(weights.values())
    ex = [k for k in weights if is_exp[k]]
    if abs(tot) < 0.005 or not ex:
        return {}
    target = round(amount * sum(weights[k] for k in ex) / tot, 2)
    out = {k: round(amount * weights[k] / tot, 2) for k in ex}
    big = max(ex, key=lambda k: abs(weights[k]))
    out[big] = round(out[big] + target - sum(out.values()), 2)
    return out


def _clean_bill(b):
    s = "" if b is None else str(b).strip()
    return "" if s in (".", "", "nan", "None") else s


# ------------------------------------------------------------------ phase 2 helpers --
_NOREF = {"", "0", "00", "na", "nan", "none", "nil", "advance", "adv", "ref", "refno"}
_SUPPLIER = re.compile(r"creditor|payable|supplier|vendor", re.I)
RULE_COLS = ["Expense Ledger", "Section / Code", "Rate %", "Single Payment Threshold", "Annual Threshold", "Effective From", "Effective To"]
# Payments from this date fall under the Income-tax Act, 2025 (the user's brief); earlier ones under the 1961 Act.
ACT_2025_FROM = pd.Timestamp("2026-04-01")
EXC_COLS = ["Exception Type", "Date", "Voucher No.", "Party", "GSTIN", "Bill No.", "Taxable Value", "IGST", "CGST", "SGST/UTGST", "Cess", "Reason"]
UNL_COLS = ["Date", "Voucher Type", "Voucher No.", "TDS Ledger", "Section / Code", "Party Name", "Bill / Ref No.", "Narration", "TDS Amount", "Status",
            "Possible Match (vouchers)", "Reason"]


def act_of(d):
    return "Income-tax Act, 2025" if pd.Timestamp(d) >= ACT_2025_FROM else "Income-tax Act, 1961"


def _nref(s):
    return re.sub(r"[^a-z0-9]", "", str(s or "").lower())


def _nparty(s):
    s = re.sub(r"\((creditor|debtor|vendor|supplier)s?\)", "", str(s or ""), flags=re.I)
    return re.sub(r"[^a-z0-9]", "", s.lower())


def _fnum(x):
    try:
        v = float(x)
    except (TypeError, ValueError):
        return None
    return None if np.isnan(v) else v


def _dt(x):
    if x is None or (not isinstance(x, str) and pd.isna(x)) or str(x).strip() == "":
        return None
    try:
        return pd.Timestamp(x)
    except (ValueError, TypeError):
        return None


def rules_frame(mapping=None, rules=None):
    """The TDS rule table as a DataFrame (from a saved mapping, or from raw records)."""
    src = rules if rules is not None else (mapping or {}).get("tds_rules", [])
    df = src.copy() if isinstance(src, pd.DataFrame) else pd.DataFrame(list(src or []))
    for c in RULE_COLS:
        if c not in df.columns: df[c] = None
    return df[RULE_COLS].reset_index(drop=True)


def rules_to_json(df):
    out = []
    for r in df.to_dict("records"):
        if not str(r.get("Expense Ledger") or "").strip(): continue
        o = {"Expense Ledger": str(r["Expense Ledger"]).strip(), "Section / Code": str(r.get("Section / Code") or "").strip()}
        for c in ("Rate %", "Single Payment Threshold", "Annual Threshold"): o[c] = _fnum(r.get(c))
        for c in ("Effective From", "Effective To"):
            d = _dt(r.get(c)); o[c] = d.strftime("%Y-%m-%d") if d is not None else None
        out.append(o)
    return out


def check_rules(df, ledger_names=()):
    """Plain-language problems in a rule table (empty list = fine)."""
    msgs, seen = [], defaultdict(list)
    for i, r in enumerate(df.to_dict("records"), 1):
        led = str(r.get("Expense Ledger") or "").strip()
        if not led: continue
        if ledger_names and led not in set(ledger_names): msgs.append(f"Row {i}: '{led}' is not an expense ledger.")
        rate = _fnum(r.get("Rate %"))
        if rate is not None and not 0 <= rate <= 100: msgs.append(f"Row {i}: rate {rate} is outside 0-100.")
        f, t = _dt(r.get("Effective From")), _dt(r.get("Effective To"))
        if f is not None and t is not None and f > t: msgs.append(f"Row {i}: effective from is after effective to.")
        for a, b, j in seen[led]:
            if (f is None or b is None or f <= b) and (t is None or a is None or a <= t):
                msgs.append(f"Rows {j} and {i}: '{led}' has overlapping dates (the later start date is used).")
        seen[led].append((f, t, i))
    return msgs


def _rules_by_ledger(rules):
    out = defaultdict(list)
    for r in rules_frame(rules=rules).to_dict("records"):
        led = str(r["Expense Ledger"] or "").strip()
        if led:
            out[led].append(dict(section=str(r["Section / Code"] or "").strip(), rate=_fnum(r["Rate %"]), single=_fnum(r["Single Payment Threshold"]),
                                 annual=_fnum(r["Annual Threshold"]), frm=_dt(r["Effective From"]), to=_dt(r["Effective To"])))
    return out


def _pick(rl, ledger, date):
    best = None
    for r in rl.get(ledger, ()):
        if (r["frm"] is None or date >= r["frm"]) and (r["to"] is None or date <= r["to"]):
            if best is None or (r["frm"] or pd.Timestamp.min) > (best["frm"] or pd.Timestamp.min): best = r
    return best


def _fmt_d(d):
    return pd.Timestamp(d).strftime("%d-%b-%Y")


def _link_tds(rows, vrows, vinfo, entries, rl, tol):
    """Match TDS credits booked apart from the bill (journal / payment) to expense vouchers of the same party.

    Order of preference: party + bill reference (linked, TDS amount shared over the matched expense rows in proportion to their amounts);
    otherwise party + narration invoice number or party + amount, which are only possible matches (no TDS amount is filled in).
    A TDS entry is used once, and only if it fits inside the expense amount it is linked to.
    """
    vbase = {v: sum(rows[i]["_net"] for i in ix) for v, ix in vrows.items()}
    elig = [v for v, inf in vinfo.items() if not inf["tds_same"] and vrows.get(v)]
    idx_pr, by_party = defaultdict(set), defaultdict(list)
    for v in elig:
        for p in vinfo[v]["pn"]:
            by_party[p].append(v)
            for r in vinfo[v]["rn"]: idx_pr[(p, r)].add(v)
    linked_v, alloc = set(), []
    entries.sort(key=lambda x: (x["Date"], str(x["Voucher No."])))
    for E in entries:
        E.update(status="Unlinked", to="", cands=[], reason="")
        a = E["amount"]; s = 1 if a > 0 else -1
        refs = [r for r in E["rn"] if r not in _NOREF]
        if not E["pn"]:
            E["reason"] = "No party ledger in the voucher"; continue
        m = set()
        for p in E["pn"]:
            for r in refs: m |= idx_pr.get((p, r), set())
        m = {v for v in m if vbase[v] * s > 0}
        if m:
            ix = [i for v in sorted(m) for i in vrows[v] if rows[i]["_net"] * s > 0]
            W = {i: rows[i]["_net"] for i in ix}
            if abs(a) <= sum(abs(x) for x in W.values()) + tol:
                for i, share in _allot(a, W, {i: True for i in W}).items():
                    if not share: continue
                    rows[i]["_tds"][E["Ledger"]] = rows[i]["_tds"].get(E["Ledger"], 0.0) + share
                    lab = f"{E['Voucher No.']}, {_fmt_d(E['Date'])}"
                    if lab not in rows[i]["_link"]: rows[i]["_link"].append(lab)
                    alloc.append((E["vid"], E["Ledger"], rows[i]["_row"], share))
                linked_v |= m
                E["status"] = "Linked"; E["to"] = "; ".join(sorted({vinfo[v]["vno"] for v in m}))
                continue
            E["reason"] = "TDS is larger than the expense amount of the vouchers its reference points to"; continue
        E["reason"] = ("Reference not found among this party's vouchers in the financial year" if refs else "No usable bill reference in the journal")
    # possible matches, from what is still without TDS
    for E in entries:
        if E["status"] == "Linked" or E["reason"].startswith(("No party", "TDS is larger")): continue
        a = E["amount"]; s = 1 if a > 0 else -1
        refs = [r for r in E["rn"] if r not in _NOREF]; narr = _nref(E["Narration"]); cands, unrated = {}, set()
        for p in E["pn"]:
            for v in by_party.get(p, ()):
                if v in linked_v or vbase[v] * s <= 0 or vinfo[v]["date"] > E["Date"]: continue   # TDS cannot precede the invoice
                ix = [i for i in vrows[v] if rows[i]["_net"] * s > 0]
                B = sum(abs(rows[i]["_net"]) for i in ix)
                if not refs and any(len(r) >= 3 and r in narr for r in vinfo[v]["rn"]):
                    cands[v] = "invoice number in narration"; continue
                if abs(a) > B + tol: continue
                rated = [(rows[i]["_rate"], abs(rows[i]["_net"])) for i in ix if rows[i]["_rate"] is not None]
                if rated and abs(sum(r * b / 100.0 for r, b in rated) - abs(a)) > max(tol, 1.0): continue
                cands[v] = "party and amount"
                if not rated: unrated.add(v)
        note = ""
        if any(w == "invoice number in narration" for w in cands.values()):     # the narration names an invoice: that beats amount-only guesses
            cands = {v: w for v, w in cands.items() if w == "invoice number in narration"}; unrated = set()
        if len(unrated) > 1:        # no rule rate to test the amount against and several vouchers fit: too ambiguous to suggest
            for v in unrated: cands.pop(v, None)
            note = "; several earlier vouchers of this party fit the amount, add a TDS rule rate for the expense ledger to narrow it"
        if cands:
            E["status"] = "Possible match - review"; E["cands"] = sorted(cands, key=lambda v: (vinfo[v]["date"], vinfo[v]["vno"]))
            E["reason"] = "Matched on " + " / ".join(sorted(set(cands.values()))) + " only"
            for v in cands:
                for i in vrows[v]: rows[i]["_possible"] = True
        else:
            E["reason"] = ("No expense voucher of this party in the financial year" if not any(p in by_party for p in E["pn"])
                           else "No earlier voucher of this party fits the reference or the amount") + note
    return alloc


def tds_review(table_fy, rules, tol=1.0):
    """Threshold / short-deduction flags per (party, section, voucher), thresholds measured over the whole financial year.

    Returns (flag text per row index of table_fy, review-items DataFrame). These are prompts for review, not findings of default.
    """
    rl = _rules_by_ledger(rules)
    flags, items = {}, []
    if not rl or not len(table_fy):
        return flags, pd.DataFrame(columns=_ITEM_COLS)
    t = table_fy
    base = (t["Debit"].fillna(0) - t["Credit"].fillna(0)).to_numpy(float)
    tds = t["TDS Amount"].fillna(0).to_numpy(float)
    groups = defaultdict(list)
    for i, (led, d, party, vid) in enumerate(zip(t["Expense Ledger"], t["Date"], t["Party Name"], t["_vid"])):
        r = _pick(rl, led, d)
        if r is not None and abs(base[i]) > 0.004 and party:      # no party ledger = no identifiable deductee, so not assessed
            groups[(party, r["section"], vid)].append((i, r))
    order = sorted(groups, key=lambda k: (t["Date"].iloc[groups[k][0][0]], k[2]))
    cum = defaultdict(float)
    for key in order:
        party, section, vid = key; g = groups[key]
        gb = sum(base[i] for i, _ in g); gt = sum(tds[i] for i, _ in g)
        cum[(party, section)] += gb
        if gb <= 0.004: continue
        r0 = g[0][1]; exp_amt = sum(base[i] * r["rate"] / 100.0 for i, r in g if r["rate"] is not None)
        have_rate = any(r["rate"] is not None for _, r in g)
        crossed = (r0["single"] is not None and gb > r0["single"]) or (r0["annual"] is not None and cum[(party, section)] > r0["annual"]) \
            or (r0["single"] is None and r0["annual"] is None)
        if not crossed: continue
        possible = any(t["TDS Status"].iloc[i] == "Possible match - review" for i, _ in g)
        if abs(gt) < 0.005:
            kind = "Review: threshold crossed, no TDS" + (" (possible match pending)" if possible else "")
        elif have_rate and gt < exp_amt - max(tol, 1.0):
            kind = f"Review: short deduction (deducted {gt:,.2f}, expected {exp_amt:,.2f})"
        else:
            continue
        for i, _ in g: flags[i] = kind
        d0 = t["Date"].iloc[g[0][0]]
        items.append({"Review": kind.split(" (")[0], "Date": d0, "Party Name": party, "Section / Code": section, "Act": act_of(d0),
                      "Voucher No.": t["Voucher No."].iloc[g[0][0]], "Expense Ledger": "; ".join(sorted({t["Expense Ledger"].iloc[i] for i, _ in g})),
                      "Expense (excl. GST)": round(gb, 2), "TDS Deducted": round(gt, 2), "Expected TDS": round(exp_amt, 2) if have_rate else None,
                      "FY Cumulative Expense": round(cum[(party, section)], 2), "Single Payment Threshold": r0["single"], "Annual Threshold": r0["annual"],
                      "Rate %": r0["rate"], "_vid": vid, "_inper": bool(t["_inper"].iloc[g[0][0]])})
    return flags, pd.DataFrame(items, columns=_ITEM_COLS)


_ITEM_COLS = ["Review", "Date", "Party Name", "Section / Code", "Act", "Voucher No.", "Expense Ledger", "Expense (excl. GST)", "TDS Deducted", "Expected TDS",
              "FY Cumulative Expense", "Single Payment Threshold", "Annual Threshold", "Rate %", "_vid", "_inper"]


def tds_summaries(res, only_rules=True):
    """Party-wise and ledger-wise TDS summaries for the selected period (FY figures alongside, for the thresholds)."""
    rl = _rules_by_ledger(res["rules"])
    t, fy, items = res["table"].copy(), res["table_fy"], res["review_items"]
    if only_rules and rl:
        t = t[t["Expense Ledger"].isin(rl)]; fy = fy[fy["Expense Ledger"].isin(rl)]
    for d in (t, fy):
        d["_gross"] = d["Debit"].fillna(0) - d["Credit"].fillna(0); d["_tds"] = d["TDS Amount"].fillna(0)
        d["_none"] = d["TDS Amount"].isna() | (d["TDS Amount"].abs() < 0.005)
        d["Party Name"] = d["Party Name"].replace("", "(no party)")
    inp = items[items["_inper"]] if len(items) else items

    def build(key, label, extra=None):
        g = t.groupby(key).agg(**{"Rows": ("_row", "count"), "Gross Expense (excl. GST)": ("_gross", "sum"), "TDS Deducted": ("_tds", "sum"),
                                  "Rows Without TDS": ("_none", "sum")}).reset_index()
        g["Effective Rate %"] = np.where(g["Gross Expense (excl. GST)"] > 0, g["TDS Deducted"] / g["Gross Expense (excl. GST)"] * 100, np.nan)
        g["FY Gross Expense"] = g[key].map(fy.groupby(key)["_gross"].sum()).fillna(0.0)
        ikey = "Party Name" if key == "Party Name" else "Expense Ledger"
        for name, text in (("Threshold Crossed, No TDS", "Review: threshold crossed, no TDS"), ("Short Deduction", "Review: short deduction")):
            if len(inp):
                sub = inp[inp["Review"] == text]
                if ikey == "Expense Ledger": sub = sub.assign(**{"Expense Ledger": sub["Expense Ledger"].str.split("; ")}).explode("Expense Ledger")
                g[name] = g[key].map(sub.groupby(ikey).size()).fillna(0).astype(int)
            else:
                g[name] = 0
        g["Review"] = np.where((g["Threshold Crossed, No TDS"] + g["Short Deduction"]) > 0, "Review", "")
        if extra is not None: g = extra(g)
        return g.sort_values("Gross Expense (excl. GST)", ascending=False).reset_index(drop=True).rename(columns={key: label})

    def ledger_extra(g):
        sec = t.assign(_s=[(_pick(rl, l, d) or {}).get("section", "") for l, d in zip(t["Expense Ledger"], t["Date"])],
                       _a=[act_of(d) for d in t["Date"]])
        g.insert(1, "Section / Code", g["Expense Ledger"].map(sec.groupby("Expense Ledger")["_s"].agg(lambda s: "; ".join(sorted({x for x in s if x})))).fillna(""))
        g.insert(2, "Act", g["Expense Ledger"].map(sec.groupby("Expense Ledger")["_a"].agg(lambda s: "; ".join(sorted(set(s))))).fillna(""))
        return g

    def party_extra(g):
        pt = t.assign(_s=[(_pick(rl, l, d) or {}).get("section", "") for l, d in zip(t["Expense Ledger"], t["Date"])])
        g.insert(1, "Sections", g["Party Name"].map(pt.groupby("Party Name")["_s"].agg(lambda s: "; ".join(sorted({x for x in s if x})))).fillna(""))
        return g
    return build("Party Name", "Party Name", party_extra), build("Expense Ledger", "Expense Ledger", ledger_extra)


def exceptions(res, tol=1.0):
    """The five exception checks on input-GST vouchers of the selected period (duplicates use the whole financial year)."""
    v = res["vlist"]; out = []
    def add(kind, r, reason):
        out.append({"Exception Type": kind, "Date": r["Date"], "Voucher No.": r["Voucher No."], "Party": r["Party"], "GSTIN": r["GSTIN"], "Bill No.": r["Bill No."],
                    "Taxable Value": r["Taxable Value"], "IGST": r["IGST"], "CGST": r["CGST"], "SGST/UTGST": r["SGST/UTGST"], "Cess": r["Cess"], "Reason": reason,
                    "_vid": r["_vid"]})
    for r in v[v["_inper"] & v["_gst"]].to_dict("records"):
        if not r["GSTIN"]:
            add("GST entry with no GSTIN", r, "No party ledger in the voucher" if not r["Party"] else
                "The party has no GSTIN in the ledger info or in the uploaded GSTIN master")
        if abs(r["CGST"] - r["SGST/UTGST"]) > tol:
            add("CGST and SGST unequal", r, f"CGST {r['CGST']:,.2f} vs SGST/UTGST {r['SGST/UTGST']:,.2f}, difference {r['CGST'] - r['SGST/UTGST']:,.2f} (tolerance {tol:,.2f})")
        if abs(r["IGST"]) > 0.004 and (abs(r["CGST"]) > 0.004 or abs(r["SGST/UTGST"]) > 0.004):
            add("IGST with CGST/SGST in one voucher", r, f"IGST {r['IGST']:,.2f} together with CGST {r['CGST']:,.2f} / SGST {r['SGST/UTGST']:,.2f}")
        if _nref(r["Bill No."]) in _NOREF:
            add("GST entry with no bill number", r, "The reference column is blank" if not r["Bill No."] else f"The reference '{r['Bill No.']}' is not an invoice number")
    pos = v[v["_pos"] & (v["_gst"] | v["_sup"]) & (v["_refs"].map(len) > 0) & ((v["GSTIN"] != "") | (v["Party"] != ""))]
    members = defaultdict(set)
    for r in pos.to_dict("records"):
        for ref in r["_refs"]:
            for g in r["_gstins"]: members[("g", g, ref)].add(r["_vid"])
            for p in r["_pn"]: members[("p", p, ref)].add(r["_vid"])
    dupof = defaultdict(set)
    for key, ids in members.items():
        if len(ids) > 1:
            for i in ids: dupof[i] |= ids - {i}
    byvid = v.set_index("_vid")
    for r in v[v["_inper"] & v["_vid"].isin(dupof)].to_dict("records"):
        others = sorted(dupof[r["_vid"]], key=lambda i: (byvid.at[i, "Date"], byvid.at[i, "Voucher No."]))
        txt = "; ".join(f"{byvid.at[i, 'Voucher No.']} ({_fmt_d(byvid.at[i, 'Date'])})" for i in others[:6]) + (f" and {len(others) - 6} more" if len(others) > 6 else "")
        add("Duplicate supplier invoice number", r, f"Same supplier and invoice number also booked in: {txt}")
    df = pd.DataFrame(out, columns=EXC_COLS + ["_vid"])
    return df.sort_values(["Exception Type", "Date", "Voucher No."], kind="stable").reset_index(drop=True)


def build_report(entries, ledgers, mapping, d_from, d_to, gstin_master=None, rules=None, gst_tol=1.0, tds_tol=1.0):
    """Report for [d_from, d_to]. Everything is worked out over the whole financial year (TDS journals can sit in another month);
    rows, logs and checks are then cut to the selected period."""
    led, unmapped = resolve(ledgers, mapping)
    info = {r.name: r for r in led.itertuples(index=False)}
    master = {str(k).strip().lower(): str(v).strip().upper() for k, v in (gstin_master or {}).items() if str(v).strip()}
    rules = rules_frame(mapping, rules)
    rl = _rules_by_ledger(rules)
    t0, t1 = pd.Timestamp(d_from), pd.Timestamp(d_to) + pd.Timedelta(days=1)
    fy0 = pd.Timestamp(t0.year if t0.month >= 4 else t0.year - 1, 4, 1)
    fy1 = max(fy0 + pd.DateOffset(years=1), t1)
    e = entries[(entries["date"] >= fy0) & (entries["date"] < fy1)].reset_index(drop=True)

    kind = {}
    for n, r in info.items():
        if r.role in ("input", "rcm", "tds_payable"): k = {"input": "input", "rcm": "rcm", "tds_payable": "tds"}[r.role]
        elif r.role in ("other_gst", "tds_receivable", "review"): k = "taxother"
        elif r.role == "bank": k = "bank"
        elif r.selected: k = "exp"
        elif not r.is_pl and _BRANCH.search(f"{r.group} {n}"): k = "branch"
        elif r.party: k = "party"
        elif _ROUND.search(n): k = "round"
        else: k = "other"
        kind[n] = k

    lg, vd, vt, vn, na, bi = (e[c].tolist() for c in ("ledger", "date", "vtype", "vno", "narr", "bill"))
    dr, cr = e["dr"].to_numpy(float), e["cr"].to_numpy(float)
    groups = e.groupby("vid", sort=False).indices

    def gstin_of(name, ledger=None):
        g = master.get(str(name).strip().lower(), "")
        return g or (info[ledger].gstin if ledger else "")

    rows, other_long, gst_log, tds_raw, unbalanced = [], [], [], [], []
    vrows, vinfo, tds_entries, vlist = defaultdict(list), {}, [], []
    for vid, js in groups.items():
        js = [int(j) for j in js]
        vper = bool(t0 <= vd[js[0]] < t1)
        diff = round(float(dr[js].sum() - cr[js].sum()), 2)
        if vper and abs(diff) > 0.5:
            unbalanced.append(dict(Date=vd[js[0]], **{"Voucher Type": vt[js[0]], "Voucher No.": vn[js[0]], "Debit - Credit": diff}))
        k = {j: kind[lg[j]] for j in js}
        net = {j: float(dr[j] - cr[j]) for j in js}
        exp = [j for j in js if k[j] == "exp"]
        inl = [j for j in js if k[j] == "input"]
        tdl = [j for j in js if k[j] == "tds"]
        if not (exp or inl or tdl):
            continue
        is_exp = {j: k[j] == "exp" for j in js}
        paid = any(k[j] in ("bank", "branch") for j in js)
        # TDS: credits are deductions; debits are challans / branch transfers when a bank or branch account is involved, else reversals
        used_tds = [j for j in tdl if not (net[j] > 0 and paid)]
        gst_net = round(sum(net[j] for j in inl), 2)
        tds_net = round(sum(-net[j] for j in used_tds), 2)
        setoff = gst_net < 0 and any(k[j] == "taxother" and info[lg[j]].head for j in js)

        # the taxable base: debit lines (credit lines for a debit note / reversal), net of opposite lines on those same ledgers
        sign = np.sign(gst_net) if inl else np.sign(tds_net)
        if not sign:
            sign = np.sign(sum(net[j] for j in exp)) or 1.0
        pool = [j for j in js if k[j] in ("exp", "other") and abs(net[j]) > 0.004]
        same = [j for j in pool if np.sign(net[j]) == sign]
        same_led = {lg[j] for j in same}
        base = same + [j for j in pool if j not in same and lg[j] in same_led]
        w = {j: net[j] for j in base}
        if setoff or (inl and abs(gst_net) < 0.005):
            w_gst = {}
        else:
            w_gst = w

        g_row = defaultdict(lambda: defaultdict(float))
        per_led = defaultdict(float)
        for j in inl: per_led[lg[j]] += net[j]
        for name, amount in per_led.items():
            amount = round(amount, 2)
            shares = _allot(amount, w_gst, is_exp) if w_gst else {}
            in_rep = round(sum(shares.values()), 2)
            tot = sum(w_gst.values()) if w_gst else 0.0
            if abs(tot) >= 0.005:
                for j, v in shares.items():
                    if v: g_row[j][name] += v
                reason, non_exp, unalloc = "", round(amount - in_rep, 2), 0.0
            else:
                contra = any(k[j] in ("taxother", "rcm") and info[lg[j]].head for j in js)
                reason = "Set-off / transfer journal" if (setoff or abs(gst_net) < 0.005 or (not base and contra)) else "No taxable line in voucher"
                non_exp, unalloc = 0.0, amount
            if vper: gst_log.append((name, in_rep, non_exp, unalloc, reason, vid))

        # parties of the voucher (decided before the expense rows so TDS journals and GST vouchers can use them)
        parties = sorted([j for j in js if k[j] == "party"], key=lambda j: -abs(net[j]))
        names, gstins = [], []
        for j in parties:
            r = info[lg[j]]
            if r.control:
                nm_ = str(na[j] or "").strip() if vt[j] != "Journal" else ""
                g = gstin_of(nm_) if nm_ else ""
            else:
                nm_, g = lg[j], gstin_of(lg[j], lg[j])
            if nm_ and nm_ not in names: names.append(nm_)
            if g and g not in gstins: gstins.append(g)
        refs = list(dict.fromkeys(b for b in (_clean_bill(bi[j]) for j in js if k[j] in ("party", "exp", "other", "input")) if b))
        pn = {p for p in map(_nparty, names) if p}
        sup = any(_SUPPLIER.search(info[lg[j]].group or "") for j in parties)

        t_row = defaultdict(lambda: defaultdict(float))
        per_tds = defaultdict(float)
        for j in used_tds: per_tds[lg[j]] += -net[j]
        for name, amount in per_tds.items():
            amount = round(amount, 2)
            tot = sum(w.values())
            if abs(tot) >= 0.005:
                shares = _allot(amount, w, is_exp)
                for j, v in shares.items():
                    if v: t_row[j][name] += v
                in_rep = round(sum(shares.values()), 2)
                tds_raw.append((name, in_rep, round(amount - in_rep, 2), 0.0, vid, vper))
            else:
                tds_raw.append((name, 0.0, 0.0, amount, vid, vper))
                if abs(amount) > 0.004:
                    tds_entries.append(dict(vid=vid, Date=vd[js[0]], **{"Voucher Type": vt[js[0]], "Voucher No.": str(vn[js[0]])}, Ledger=name,
                                            Section=info[name].section, Party="; ".join(names), Refs="; ".join(refs), pn=pn,
                                            rn={_nref(r) for r in refs}, Narration=" | ".join(dict.fromkeys(str(na[j]).strip() for j in js if na[j] and str(na[j]).strip())),
                                            amount=amount, vper=vper))

        if w_gst and inl:
            heads = {h: 0.0 for h in HEADS}
            for j in inl: heads[info[lg[j]].head if info[lg[j]].head in HEADS else "Cess"] += net[j]
        else:
            heads = None
        if exp or heads:
            bsum = round(sum(w.values()), 2)
            vlist.append({"_vid": vid, "Date": vd[js[0]], "Voucher Type": vt[js[0]], "Voucher No.": str(vn[js[0]]), "Party": "; ".join(names), "GSTIN": "; ".join(gstins),
                          "Bill No.": refs[0] if refs else "", "Taxable Value": bsum, **{h: round((heads or {}).get(h, 0.0), 2) for h in HEADS},
                          "_gst": bool(heads), "_sup": sup, "_pos": bsum > 0.004, "_inper": vper, "_refs": [r for r in {_nref(x) for x in refs} if r not in _NOREF],
                          "_gstins": gstins, "_pn": sorted(pn)})

        if not exp:
            continue
        # other ledgers, shared over the expense lines in proportion to their amounts
        ws = {j: net[j] for j in exp}
        if abs(sum(ws.values())) < 0.5 * sum(abs(v) for v in ws.values()):
            ws = {j: abs(v) for j, v in ws.items()}
        if abs(sum(ws.values())) < 0.005:
            ws = {j: 1.0 for j in exp}
        oth = defaultdict(float)
        for j in js:
            if k[j] in ("rcm", "taxother", "bank", "branch", "round", "other"):
                oth[lg[j]] += net[j]
        o_row = defaultdict(dict)
        for name, amount in oth.items():
            for j, v in _allot(round(amount, 2), ws, is_exp).items():
                if v: o_row[j][name] = v

        for j in exp:
            opp = [q for q in js if lg[q] != lg[j] and ((cr[q] > 0) if dr[j] > 0 else (dr[q] > 0))] or [q for q in js if lg[q] != lg[j]]
            part = ""
            if opp:
                best = max(opp, key=lambda q: max(dr[q], cr[q])); more = len({lg[q] for q in opp}) - 1
                part = lg[best] + (f"  (+{more} more)" if more > 0 else "")
            g, t = g_row.get(j, {}), t_row.get(j, {})
            head_amt = {h: 0.0 for h in HEADS}
            for name, v in g.items():
                head_amt[info[name].head if info[name].head in HEADS else "Cess"] += v
            flags = []
            if (g or t) and len(base) > 1: flags.append("GST/TDS")
            if o_row.get(j) and len(exp) > 1: flags.append("Other ledgers")
            rule = _pick(rl, lg[j], vd[j])
            row = {"_row": j, "_vid": vid, "_net": net[j], "_inper": vper, "_tds": dict(t), "_link": [], "_possible": False,
                   "_rate": rule["rate"] if rule else None,
                   "Expense Ledger": lg[j], "Date": vd[j], "Particulars": part, "Party Name": "; ".join(names),
                   "GSTIN": "; ".join(gstins), "Voucher Type": vt[j], "Voucher No.": str(vn[j]), "Bill No.": _clean_bill(bi[j]),
                   "Narration": str(na[j] or "").strip(), "Debit": float(dr[j]) or None, "Credit": float(cr[j]) or None}
            for h in HEADS: row[h] = round(head_amt[h], 2) or None
            row["GST Ledger Names"] = "; ".join(sorted(g))
            row[FLAG] = " + ".join(flags)
            vrows[vid].append(len(rows)); rows.append(row)
            for name, v in o_row.get(j, {}).items():
                other_long.append((j, name, v))
        vinfo[vid] = dict(date=vd[js[0]], vno=str(vn[js[0]]), pn=pn, rn={r for r in (_nref(x) for x in refs) if r not in _NOREF}, tds_same=bool(per_tds))

    # TDS booked apart from the bill
    alloc = _link_tds(rows, vrows, vinfo, tds_entries, rl, tds_tol)
    for row in rows:
        t = row["_tds"]
        row["TDS Amount"] = round(sum(t.values()), 2) or None
        row["TDS Ledger Names"] = "; ".join(sorted(t))
        if row["_link"]: row["TDS Status"] = "Linked: " + "; ".join(row["_link"])
        elif t: row["TDS Status"] = "Same voucher"
        elif row["_possible"]: row["TDS Status"] = "Possible match - review"
        else: row["TDS Status"] = "No TDS found"

    cols = ["_row", "_vid", "_net", "_inper"] + FIXED + TAIL
    table_fy = pd.DataFrame(rows, columns=cols)
    for c in NUMERIC: table_fy[c] = pd.to_numeric(table_fy[c])
    table_fy = table_fy.sort_values(["Date", "Voucher No.", "_row"], kind="stable").reset_index(drop=True)
    flags, items = tds_review(table_fy, rules, tds_tol)
    table_fy["TDS Review"] = [flags.get(i, "") for i in range(len(table_fy))]
    table = table_fy.loc[table_fy["_inper"].astype(bool)].reset_index(drop=True)
    inrows = set(table["_row"])
    other = pd.DataFrame(other_long, columns=["_row", "ledger", "amount"])
    other = other[other["_row"].isin(inrows)]

    status = {(E["vid"], E["Ledger"]): E for E in tds_entries}
    tlog = []
    for name, in_rep, non_exp, unl, vid, vper in tds_raw:
        if not vper: continue
        E = status.get((vid, name)); lk = unl if (E and E["status"] == "Linked") else 0.0
        tlog.append((name, in_rep, non_exp, round(unl - lk, 2), lk, vid))
    ent_rows = []
    for E in tds_entries:
        if not E["vper"] or E["status"] == "Linked": continue
        ent_rows.append({"Date": E["Date"], "Voucher Type": E["Voucher Type"], "Voucher No.": E["Voucher No."], "TDS Ledger": E["Ledger"], "Section / Code": E["Section"],
                         "Party Name": E["Party"], "Bill / Ref No.": E["Refs"], "Narration": E["Narration"], "TDS Amount": round(E["amount"], 2), "Status": E["status"],
                         "Possible Match (vouchers)": "; ".join(f"{vinfo[v]['vno']} ({_fmt_d(vinfo[v]['date'])})" for v in E["cands"][:8]) + (f" and {len(E['cands']) - 8} more" if len(E["cands"]) > 8 else ""),
                         "Reason": E["reason"], "_vid": E["vid"]})
    unlinked = pd.DataFrame(ent_rows, columns=UNL_COLS + ["_vid"]).sort_values(["Date", "Voucher No."], kind="stable").reset_index(drop=True)
    ent_in = {E["vid"]: E for E in tds_entries}
    alloc_df = pd.DataFrame([(vid, name, j, v, bool(ent_in.get(vid, {}).get("vper")), j in inrows) for vid, name, j, v in alloc],
                            columns=["entry_vid", "ledger", "row", "amount", "entry_in_period", "row_in_period"])
    vl = pd.DataFrame(vlist, columns=["_vid", "Date", "Voucher Type", "Voucher No.", "Party", "GSTIN", "Bill No.", "Taxable Value"] + HEADS +
                      ["_gst", "_sup", "_pos", "_inper", "_refs", "_gstins", "_pn"])
    res = dict(table=table, table_fy=table_fy, other=other, entries=e[(e["date"] >= t0) & (e["date"] < t1)].reset_index(drop=True), entries_fy=e,
               ledgers=led, unmapped=unmapped, rules=rules, vlist=vl, alloc=alloc_df, unlinked=unlinked, review_items=items,
               gst_log=pd.DataFrame(gst_log, columns=["ledger", "in_report", "non_expense", "unallocated", "reason", "vid"]),
               tds_log=pd.DataFrame(tlog, columns=["ledger", "in_report", "non_expense", "unlinked", "linked", "vid"]),
               unbalanced=pd.DataFrame(unbalanced, columns=["Date", "Voucher Type", "Voucher No.", "Debit - Credit"]),
               period=(pd.Timestamp(d_from), pd.Timestamp(d_to)), fy=(fy0, fy1 - pd.Timedelta(days=1)), gst_tol=gst_tol, tds_tol=tds_tol)
    res["exceptions"] = exceptions(res, gst_tol)
    res["tds_party"], res["tds_ledger"] = tds_summaries(res)
    return res


def wide(res, rows=None):
    """The report in column order, one extra column per other ledger (only ledgers present in `rows`)."""
    t = res["table"] if rows is None else rows
    o = res["other"][res["other"]["_row"].isin(t["_row"])]
    if len(o):
        p = o.pivot_table(index="_row", columns="ledger", values="amount", aggfunc="sum")
        p = p[sorted(p.columns, key=str.lower)]
        p.columns = [c if c not in FIXED + TAIL else f"{c} (ledger)" for c in p.columns]
        t = t.join(p, on="_row")
        extra = list(p.columns)
    else:
        extra = []
    return t[FIXED + extra + TAIL].reset_index(drop=True)


def voucher_lines(res, vid):
    e = res["entries_fy"]
    v = e[e["vid"] == vid]
    return pd.DataFrame({"Ledger": v["ledger"], "Debit": v["dr"].where(v["dr"] != 0), "Credit": v["cr"].where(v["cr"] != 0),
                         "Bill No.": v["bill"].map(_clean_bill), "Narration": v["narr"].fillna("")}).reset_index(drop=True)


# ----------------------------------------------------------- reconciliation ---
def reconcile(res):
    """List of (heading, DataFrame). Differences are computed against the raw entries and always shown."""
    e, t, led = res["entries"], res["table"], res["ledgers"]
    mv = e.groupby("ledger")[["dr", "cr"]].sum()
    get = lambda n, c: float(mv[c].get(n, 0.0))
    out = []

    rep = t.groupby("Expense Ledger")[["Debit", "Credit"]].sum()
    sel = [n for n in led.loc[led["selected"], "name"] if n in mv.index]
    a = pd.DataFrame([{"Expense Ledger": n, "Report Debit": float(rep["Debit"].get(n, 0)), "Books Debit": get(n, "dr"),
                       "Report Credit": float(rep["Credit"].get(n, 0)), "Books Credit": get(n, "cr")} for n in sorted(sel, key=str.lower)],
                     columns=["Expense Ledger", "Report Debit", "Books Debit", "Report Credit", "Books Credit"])
    a["Debit Difference"] = (a["Report Debit"] - a["Books Debit"]).round(2)
    a["Credit Difference"] = (a["Report Credit"] - a["Books Credit"]).round(2)
    out.append(("1. Expense ledgers: report vs books", _total(a)))

    g = res["gst_log"]
    recs = []
    for r in led[led["role"] == "input"].itertuples(index=False):
        if r.name not in mv.index: continue
        x = g[g["ledger"] == r.name]
        rec = {"Input GST Ledger": r.name, "Tax": r.head, "Movement (Dr - Cr)": round(get(r.name, "dr") - get(r.name, "cr"), 2),
               "In report": x["in_report"].sum(), "On non-expense lines": x["non_expense"].sum(),
               "Unallocated: set-off / transfer": x.loc[x["reason"] == "Set-off / transfer journal", "unallocated"].sum(),
               "Unallocated: no taxable line": x.loc[x["reason"] == "No taxable line in voucher", "unallocated"].sum()}
        rec["Difference"] = round(rec["Movement (Dr - Cr)"] - rec["In report"] - rec["On non-expense lines"]
                                  - rec["Unallocated: set-off / transfer"] - rec["Unallocated: no taxable line"], 2)
        recs.append(rec)
    b = pd.DataFrame(recs, columns=["Input GST Ledger", "Tax", "Movement (Dr - Cr)", "In report", "On non-expense lines",
                                    "Unallocated: set-off / transfer", "Unallocated: no taxable line", "Difference"])
    out.append(("2. Input GST: ledger movement = report + non-expense lines + unallocated", _total(b)))

    h = pd.DataFrame([{"Tax": x, "Report column total": float(t[x].sum()), "Allocated to report rows": float(b.loc[b["Tax"] == x, "In report"].sum())}
                      for x in HEADS])
    h["Difference"] = (h["Report column total"] - h["Allocated to report rows"]).round(2)
    out.append(("3. Tax columns of the report vs allocation", _total(h)))

    log = res["tds_log"]
    paid_led = led.loc[(led["role"] == "bank") | (~led["is_pl"] & (led["group"].fillna("") + " " + led["name"]).str.contains(_BRANCH.pattern, case=False, regex=True)), "name"]
    paid_vids = set(e.loc[e["ledger"].isin(paid_led), "vid"])
    recs = []
    for r in led[led["role"] == "tds_payable"].itertuples(index=False):
        x = e[e["ledger"] == r.name]
        if not len(x): continue
        deb = x[x["dr"] > 0]
        challan = deb.loc[deb["vid"].isin(paid_vids), "dr"].sum()
        y = log[log["ledger"] == r.name]
        rec = {"TDS Payable Ledger": r.name, "Credits": x["cr"].sum(), "Reversals (debits)": deb["dr"].sum() - challan,
               "Challans / branch transfers (ignored)": challan, "Same voucher, in report": y["in_report"].sum(), "On non-expense lines": y["non_expense"].sum(),
               "Linked to expense rows": y["linked"].sum(), "Unlinked (incl. possible matches)": y["unlinked"].sum()}
        rec["Difference"] = round(rec["Credits"] - rec["Reversals (debits)"] - rec["Same voucher, in report"] - rec["On non-expense lines"]
                                  - rec["Linked to expense rows"] - rec["Unlinked (incl. possible matches)"], 2)
        recs.append(rec)
    c = pd.DataFrame(recs, columns=["TDS Payable Ledger", "Credits", "Reversals (debits)", "Challans / branch transfers (ignored)", "Same voucher, in report",
                                    "On non-expense lines", "Linked to expense rows", "Unlinked (incl. possible matches)", "Difference"])
    out.append(("4. TDS payable credits in the period = same voucher + non-expense + linked + unlinked (reversals deducted first)", _total(c)))

    al = res["alloc"]
    inp = lambda a_: float(a_["amount"].sum())
    same = float(log["in_report"].sum())
    parts = [("Same-voucher TDS on report rows", same),
             ("Linked: journal in the period, expense row in the period", inp(al[al["entry_in_period"] & al["row_in_period"]])),
             ("Linked: journal outside the period, expense row in the period", inp(al[~al["entry_in_period"] & al["row_in_period"]]))]
    d = pd.DataFrame(parts, columns=["Source of TDS on report rows", "Amount"])
    tot = round(float(d["Amount"].sum()), 2); col = round(float(t["TDS Amount"].sum()), 2)
    d = pd.concat([d, pd.DataFrame([{"Source of TDS on report rows": "Total of the sources", "Amount": tot},
                                    {"Source of TDS on report rows": "TDS Amount column of the report", "Amount": col},
                                    {"Source of TDS on report rows": "Difference", "Amount": round(col - tot, 2)}])], ignore_index=True)
    out.append(("4a. TDS Amount column of the report = its sources", d))
    ul = res["unlinked"]
    u = pd.DataFrame([{"Item": "Unlinked TDS sheet total", "Amount": round(float(ul["TDS Amount"].sum()), 2)},
                      {"Item": "Unlinked column of check 4", "Amount": round(float(log["unlinked"].sum()), 2)}])
    u.loc[len(u)] = ["Difference", round(float(u["Amount"].iloc[0] - u["Amount"].iloc[1]), 2)]
    out.append(("4b. Unlinked TDS sheet = unlinked TDS of check 4", u))

    out.append((f"5. Vouchers in the export where Debit and Credit differ by more than Rs 0.50 ({len(res['unbalanced'])})", res["unbalanced"]))
    return out


def _total(df):
    if not len(df): return df
    tot = {c: (round(float(df[c].sum()), 2) if pd.api.types.is_numeric_dtype(df[c]) else "") for c in df.columns}
    tot[df.columns[0]] = "Total"
    return pd.concat([df, pd.DataFrame([tot])], ignore_index=True)


def mapping_frame(res):
    led = res["ledgers"]
    m = led[led["selected"] | led["expense"] | led["taxlike"]]
    use = [ROLE_LABEL[r] if t else ("Expense: included" if s else "Expense: excluded") for r, t, s in zip(m["role"], m["taxlike"], m["selected"])]
    return pd.DataFrame({"Ledger": m["name"], "Group": m["group"], "Use": use, "Tax": m["head"], "TDS section / code": m["section"]}
                        ).sort_values(["Use", "Ledger"]).reset_index(drop=True)


# ------------------------------------------------------------------- excel ----
def _xl_book(company, period):
    """One Excel style for every register: returns (write-only workbook, sheet(title, sections, widths, freeze_cols))."""
    from openpyxl import Workbook
    from openpyxl.cell import WriteOnlyCell
    from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
    from openpyxl.styles import Alignment, Font, PatternFill
    from openpyxl.utils import get_column_letter

    wb = Workbook(write_only=True)
    hfill, hfont, bold = PatternFill("solid", fgColor="E6EFF7"), Font(bold=True, color="14507E"), Font(bold=True)
    right = Alignment(horizontal="right")

    def cell(ws, v, font=None, fill=None):
        if v is None or (not isinstance(v, str) and pd.isna(v)) or (isinstance(v, str) and v == ""):
            return None
        if isinstance(v, str):
            c = WriteOnlyCell(ws, ILLEGAL_CHARACTERS_RE.sub(" ", v)); c.data_type = "s"      # text stays text (GSTIN, bill no., "=...")
        elif isinstance(v, pd.Timestamp):
            c = WriteOnlyCell(ws, v.to_pydatetime()); c.number_format = "dd-mmm-yyyy"
        else:
            c = WriteOnlyCell(ws, float(v) if isinstance(v, (float, np.floating)) else int(v))
            if isinstance(v, (float, np.floating)): c.number_format = "#,##0.00;[Red]-#,##0.00"; c.alignment = right
        if font: c.font = font
        if fill: c.fill = fill
        return c

    def sheet(title, sections, widths, freeze_cols=0):
        ws = wb.create_sheet(title)
        single = len(sections) == 1
        ws.freeze_panes = f"{get_column_letter(freeze_cols + 1)}5" if single else "A4"
        for i, w in enumerate(widths, 1):
            ws.column_dimensions[get_column_letter(i)].width = w
        ws.append([cell(ws, title, Font(bold=True, size=14, color="14507E"))])
        ws.append([cell(ws, f"{company}   |   {period}")])
        ws.append([])
        row = 3
        for heading, df in sections:
            if heading: ws.append([cell(ws, heading, bold)]); row += 1
            ws.append([cell(ws, str(c), hfont, hfill) for c in df.columns]); row += 1
            if single: ws.auto_filter.ref = f"A{row}:{get_column_letter(max(1, len(df.columns)))}{row + len(df)}"
            for vals in df.itertuples(index=False, name=None):
                total = not single and vals and isinstance(vals[0], str) and vals[0] == "Total"
                ws.append([cell(ws, v, bold if total else None) for v in vals]); row += 1
            if not single: ws.append([]); row += 1

    return wb, sheet


def to_excel(res, company=""):
    wb, sheet = _xl_book(company, f"{res['period'][0]:%d-%b-%Y} to {res['period'][1]:%d-%b-%Y}")
    data = wide(res)
    wmap = {"Expense Ledger": 34, "Date": 12, "Particulars": 34, "Party Name": 34, "GSTIN": 18, "Narration": 50, "GST Ledger Names": 30,
            "TDS Ledger Names": 30, "Bill No.": 18, "Voucher No.": 18, "Voucher Type": 18, "TDS Status": 20}
    sheet("Expense Report", [("", data)], [wmap.get(c, 16) for c in data.columns], freeze_cols=1)
    ex = res["exceptions"][EXC_COLS]
    sheet("Exceptions", [("", ex)], [34, 12, 20, 34, 18, 20, 14, 12, 12, 12, 10, 90])
    pty, ldg = res["tds_party"], res["tds_ledger"]
    sheet("TDS Party Summary", [("", pty)], [40] + [18] * (len(pty.columns) - 1))
    sheet("TDS Ledger Summary", [("", ldg)], [40, 24, 24] + [18] * (len(ldg.columns) - 3))
    ul = res["unlinked"][UNL_COLS]
    sheet("Unlinked TDS", [("", ul)], [12, 18, 20, 42, 16, 36, 28, 50, 14, 24, 50, 70])
    ri = res["review_items"]; ri = ri[ri["_inper"]].drop(columns=["_vid", "_inper"]) if len(ri) else ri.drop(columns=["_vid", "_inper"])
    sheet("TDS Review Items", [("", ri)], [34, 12, 36, 18, 22, 20, 34] + [16] * 7)
    sheet("TDS Rules", [("", res["rules"])], [40, 22, 10, 22, 18, 16, 16])
    mf = mapping_frame(res)
    sheet("Ledger Mapping", [("", mf)], [55, 45, 34, 12, 22])
    sheet("Reconciliation", reconcile(res), [50] + [20] * 8)
    bio = io.BytesIO(); wb.save(bio)
    return bio.getvalue()

# ============================= end of Expense Report v2 pure functions ======

# ============================================================================
#  INCOME REGISTER  -  pure functions (no Streamlit)
#  Mirrors Expense Report v2 for the income side of the Profit & Loss account.
#  Same inputs as build_report. Sign convention: the sales side is positive, so
#    GST / TCS columns: Credit positive (a credit note shows negative); TDS receivable: Debit positive.
#    Other-ledger columns: Debit positive, Credit negative (book movement), as in the expense report.
#  The mapping lives in the same per-company file as the expense mapping but under its own key, mapping["income"]:
#    {tax: {ledger: {role, head}}, income_include: [...], income_exclude: [...]}
# ============================================================================
INC_ROLES = ["output", "tcs", "tds_receivable", "other_gst", "bank", "review", "none"]
INC_ROLE_LABEL = {"output": "Output GST", "tcs": "TCS", "tds_receivable": "TDS receivable",
                  "other_gst": "Other GST (input / RCM / cash / set-off)", "bank": "Bank / cash account",
                  "review": "Needs review", "none": "Not a tax ledger"}
INC_FIXED = ["Income Ledger", "Date", "Particulars", "Party Name", "GSTIN", "Voucher Type", "Voucher No.", "Bill / Invoice No.", "Narration", "Debit", "Credit",
             "IGST", "CGST", "SGST/UTGST", "Cess", "GST Ledger Names", "TDS/TCS Amount", "TDS/TCS Ledger Names"]
INC_TAIL = [FLAG]
INC_NUMERIC = ["Debit", "Credit", "IGST", "CGST", "SGST/UTGST", "Cess", "TDS/TCS Amount"]
_STOCK = re.compile(r"closing stock|opening stock", re.I)
_SERIES = re.compile(r"^(.*?)(\d+)(\D*)$")


def empty_income_mapping():
    return dict(tax={}, income_include=[], income_exclude=[])


def income_mapping(mapping):
    """The income block of a saved mapping (missing keys filled in)."""
    m = empty_income_mapping()
    m.update({k: v for k, v in ((mapping or {}).get("income") or {}).items() if k in m})
    return m


def suggest_income(name, group="", is_pl=False, side="", party=False):
    """Suggested (role, head) of one ledger for the Income Register."""
    if is_pl: return "none", ""
    tk = tokens(name)
    if "tcs" in tk: return "tcs", ""
    role, head = suggest(name, group, is_pl, side, party)
    if role == "other_gst":
        return ("other_gst", head) if tk & {"cash", "electronic"} else ("output", head)
    if role in ("rcm", "input"): return "other_gst", head          # input GST and RCM stay apart from output GST
    if role == "tds_payable": return "none", ""
    return role, head                                              # tds_receivable, bank, review, none


def resolve_income(ledgers, mapping=None):
    """Saved income mapping over the suggestions. Returns (frame with role, head, selected, taxlike, default_income; unmapped names)."""
    m = income_mapping(mapping); saved = m["tax"]
    inc, exc = set(m["income_include"]), set(m["income_exclude"])
    df = ledgers.copy()
    role, head, like, unmapped = [], [], [], []
    for r in df.itertuples(index=False):
        sr, sh = suggest_income(r.name, r.group, r.is_pl, r.side, r.party)
        t = sr != "none"
        if r.name in saved:
            v = saved[r.name]; sr, sh = v.get("role", "none"), v.get("head", ""); t = True
        elif t and sr != "bank":
            unmapped.append(r.name)
        role.append(sr); head.append(sh); like.append(t)
    df["role"], df["head"], df["taxlike"] = role, head, like
    df["default_income"] = [bool(p) and s == "I" and not _STOCK.search(f"{n} {g}") for n, g, p, s in zip(df["name"], df["group"], df["is_pl"], df["side"])]
    df["selected"] = [(d or n in inc) and n not in exc for n, d in zip(df["name"], df["default_income"])]
    return df, unmapped


def _inv_numbers(vno, refs):
    """Invoice numbers of a voucher: its bill references; the voucher number only when there is no reference (said so in the report)."""
    r = [x for x in {_nref(y) for y in refs} if x not in _NOREF]
    return (r, "bill reference") if r else ([x for x in [_nref(vno)] if x not in _NOREF], "voucher number")


def build_income_report(entries, ledgers, mapping, d_from, d_to, gstin_master=None, gst_tol=1.0):
    """Income Register for [d_from, d_to]. Worked out over the whole financial year (series and duplicates need it), then cut to the period."""
    led, unmapped = resolve_income(ledgers, mapping)
    info = {r.name: r for r in led.itertuples(index=False)}
    master = {str(k).strip().lower(): str(v).strip().upper() for k, v in (gstin_master or {}).items() if str(v).strip()}
    t0, t1 = pd.Timestamp(d_from), pd.Timestamp(d_to) + pd.Timedelta(days=1)
    fy0 = pd.Timestamp(t0.year if t0.month >= 4 else t0.year - 1, 4, 1)
    fy1 = max(fy0 + pd.DateOffset(years=1), t1)
    e = entries[(entries["date"] >= fy0) & (entries["date"] < fy1)].reset_index(drop=True)

    kind = {}
    for n, r in info.items():
        if r.role == "output": k = "output"
        elif r.role == "tcs": k = "tcs"
        elif r.role == "tds_receivable": k = "tdsr"
        elif r.role in ("other_gst", "review"): k = "taxother"
        elif r.role == "bank": k = "bank"
        elif r.selected: k = "inc"
        elif not r.is_pl and _BRANCH.search(f"{r.group} {n}"): k = "branch"
        elif r.party: k = "party"
        elif _ROUND.search(n): k = "round"
        else: k = "other"
        kind[n] = k

    lg, vd, vt, vn, na, bi = (e[c].tolist() for c in ("ledger", "date", "vtype", "vno", "narr", "bill"))
    dr, cr = e["dr"].to_numpy(float), e["cr"].to_numpy(float)
    groups = e.groupby("vid", sort=False).indices

    def gstin_of(name, ledger=None):
        g = master.get(str(name).strip().lower(), "")
        return g or (info[ledger].gstin if ledger else "")

    rows, other_long, gst_log, tcs_raw, unbalanced, vlist, seen = [], [], [], [], [], [], set()
    for vid, js in groups.items():
        js = [int(j) for j in js]
        vper = bool(t0 <= vd[js[0]] < t1)
        diff = round(float(dr[js].sum() - cr[js].sum()), 2)
        if vper and abs(diff) > 0.5:
            unbalanced.append(dict(Date=vd[js[0]], **{"Voucher Type": vt[js[0]], "Voucher No.": vn[js[0]], "Debit - Credit": diff}))
        k = {j: kind[lg[j]] for j in js}
        net = {j: float(cr[j] - dr[j]) for j in js}                    # credit positive
        inc = [j for j in js if k[j] == "inc"]
        outl = [j for j in js if k[j] == "output"]
        if not (inc or outl):
            continue
        seen.add(vid)
        is_inc = {j: k[j] == "inc" for j in js}
        gst_net = round(sum(net[j] for j in outl), 2)
        sign = np.sign(gst_net) if outl else np.sign(sum(net[j] for j in inc))
        if not sign: sign = np.sign(sum(net[j] for j in inc)) or 1.0
        pool = [j for j in js if k[j] in ("inc", "other") and abs(net[j]) > 0.004]
        same = [j for j in pool if np.sign(net[j]) == sign]
        same_led = {lg[j] for j in same}
        base = same + [j for j in pool if j not in same and lg[j] in same_led]
        w = {j: net[j] for j in base}
        w_gst = {} if (outl and abs(gst_net) < 0.005) else w

        g_row = defaultdict(lambda: defaultdict(float))
        per_led = defaultdict(float)
        for j in outl: per_led[lg[j]] += net[j]
        for name, amount in per_led.items():
            amount = round(amount, 2)
            shares = _allot(amount, w_gst, is_inc) if w_gst else {}
            in_rep = round(sum(shares.values()), 2)
            if abs(sum(w_gst.values()) if w_gst else 0.0) >= 0.005:
                for j, v in shares.items():
                    if v: g_row[j][name] += v
                reason, non_inc, unalloc = "", round(amount - in_rep, 2), 0.0
            else:
                contra = any(k[j] in ("taxother", "bank") for j in js)
                reason = "Set-off / transfer journal" if (abs(gst_net) < 0.005 or contra) else "No taxable line in voucher"
                non_inc, unalloc = 0.0, amount
            if vper: gst_log.append((name, in_rep, non_inc, unalloc, reason, vid))

        parties = sorted([j for j in js if k[j] == "party"], key=lambda j: -abs(net[j]))
        names, gstins = [], []
        for j in parties:
            r = info[lg[j]]
            if r.control:
                nm_ = str(na[j] or "").strip() if vt[j] != "Journal" else ""
                g = gstin_of(nm_) if nm_ else ""
            else:
                nm_, g = lg[j], gstin_of(lg[j], lg[j])
            if nm_ and nm_ not in names: names.append(nm_)
            if g and g not in gstins: gstins.append(g)
        refs = list(dict.fromkeys(b for b in (_clean_bill(bi[j]) for j in js if k[j] in ("party", "inc", "other", "output")) if b))
        pn = {p for p in map(_nparty, names) if p}

        t_row = defaultdict(lambda: defaultdict(float))
        per_t = defaultdict(float)
        for j in js:
            if k[j] == "tcs": per_t[lg[j]] += net[j]
            elif k[j] == "tdsr": per_t[lg[j]] += -net[j]
        for name, amount in per_t.items():
            amount = round(amount, 2)
            if abs(sum(w.values())) >= 0.005:
                shares = _allot(amount, w, is_inc)
                for j, v in shares.items():
                    if v: t_row[j][name] += v
                in_rep = round(sum(shares.values()), 2)
                if vper: tcs_raw.append((name, in_rep, round(amount - in_rep, 2), 0.0, vid))
            elif vper:
                tcs_raw.append((name, 0.0, 0.0, amount, vid))

        heads = None
        if w_gst and outl:
            heads = {h: 0.0 for h in HEADS}
            for j in outl: heads[info[lg[j]].head if info[lg[j]].head in HEADS else "Cess"] += net[j]
        bsum = round(sum(w.values()), 2)
        inv, src = _inv_numbers(vn[js[0]], refs)
        vlist.append({"_vid": vid, "Date": vd[js[0]], "Voucher Type": vt[js[0]], "Voucher No.": str(vn[js[0]]), "Party": "; ".join(names), "GSTIN": "; ".join(gstins),
                      "Bill No.": refs[0] if refs else "", "Taxable Value": bsum, **{h: round((heads or {}).get(h, 0.0), 2) for h in HEADS},
                      "_gst": bool(heads), "_pos": bsum > 0.004, "_inper": vper, "_inv": inv, "_invsrc": src})

        if not inc:
            continue
        ws = {j: net[j] for j in inc}
        if abs(sum(ws.values())) < 0.5 * sum(abs(v) for v in ws.values()):
            ws = {j: abs(v) for j, v in ws.items()}
        if abs(sum(ws.values())) < 0.005:
            ws = {j: 1.0 for j in inc}
        oth = defaultdict(float)
        for j in js:
            if k[j] in ("taxother", "bank", "branch", "round", "other"):
                oth[lg[j]] += -net[j]                                   # Debit positive
        o_row = defaultdict(dict)
        for name, amount in oth.items():
            for j, v in _allot(round(amount, 2), ws, is_inc).items():
                if v: o_row[j][name] = v

        for j in inc:
            opp = [q for q in js if lg[q] != lg[j] and ((dr[q] > 0) if cr[j] > 0 else (cr[q] > 0))] or [q for q in js if lg[q] != lg[j]]
            part = ""
            if opp:
                best = max(opp, key=lambda q: max(dr[q], cr[q])); more = len({lg[q] for q in opp}) - 1
                part = lg[best] + (f"  (+{more} more)" if more > 0 else "")
            g, t = g_row.get(j, {}), t_row.get(j, {})
            head_amt = {h: 0.0 for h in HEADS}
            for name, v in g.items():
                head_amt[info[name].head if info[name].head in HEADS else "Cess"] += v
            flags = []
            if (g or t) and len(base) > 1: flags.append("GST/TCS")
            if o_row.get(j) and len(inc) > 1: flags.append("Other ledgers")
            row = {"_row": j, "_vid": vid, "_net": net[j], "_inper": vper,
                   "Income Ledger": lg[j], "Date": vd[j], "Particulars": part, "Party Name": "; ".join(names), "GSTIN": "; ".join(gstins),
                   "Voucher Type": vt[j], "Voucher No.": str(vn[j]), "Bill / Invoice No.": _clean_bill(bi[j]), "Narration": str(na[j] or "").strip(),
                   "Debit": float(dr[j]) or None, "Credit": float(cr[j]) or None}
            for h in HEADS: row[h] = round(head_amt[h], 2) or None
            row["GST Ledger Names"] = "; ".join(sorted(g))
            row["TDS/TCS Amount"] = round(sum(t.values()), 2) or None
            row["TDS/TCS Ledger Names"] = "; ".join(sorted(t))
            row[FLAG] = " + ".join(flags)
            rows.append(row)
            for name, v in o_row.get(j, {}).items(): other_long.append((j, name, v))

    cols = ["_row", "_vid", "_net", "_inper"] + INC_FIXED + INC_TAIL
    table_fy = pd.DataFrame(rows, columns=cols)
    for c in INC_NUMERIC: table_fy[c] = pd.to_numeric(table_fy[c])
    table_fy = table_fy.sort_values(["Date", "Voucher No.", "_row"], kind="stable").reset_index(drop=True)
    table = table_fy.loc[table_fy["_inper"].astype(bool)].reset_index(drop=True)
    inrows = set(table["_row"])
    other = pd.DataFrame(other_long, columns=["_row", "ledger", "amount"])
    other = other[other["_row"].isin(inrows)]
    vl = pd.DataFrame(vlist, columns=["_vid", "Date", "Voucher Type", "Voucher No.", "Party", "GSTIN", "Bill No.", "Taxable Value"] + HEADS +
                      ["_gst", "_pos", "_inper", "_inv", "_invsrc"])
    res = dict(table=table, table_fy=table_fy, other=other, entries=e[(e["date"] >= t0) & (e["date"] < t1)].reset_index(drop=True), entries_fy=e,
               ledgers=led, unmapped=unmapped, vlist=vl, inc_vids=seen,
               gst_log=pd.DataFrame(gst_log, columns=["ledger", "in_report", "non_income", "unallocated", "reason", "vid"]),
               tcs_log=pd.DataFrame(tcs_raw, columns=["ledger", "in_report", "non_income", "unallocated", "vid"]),
               unbalanced=pd.DataFrame(unbalanced, columns=["Date", "Voucher Type", "Voucher No.", "Debit - Credit"]),
               period=(pd.Timestamp(d_from), pd.Timestamp(d_to)), fy=(fy0, fy1 - pd.Timedelta(days=1)), gst_tol=gst_tol)
    res["exceptions"] = income_exceptions(res, gst_tol)
    return res


def income_wide(res, rows=None):
    """The register in column order, one extra column per other ledger (only ledgers present in `rows`)."""
    t = res["table"] if rows is None else rows
    o = res["other"][res["other"]["_row"].isin(t["_row"])]
    if len(o):
        p = o.pivot_table(index="_row", columns="ledger", values="amount", aggfunc="sum")
        p = p[sorted(p.columns, key=str.lower)]
        p.columns = [c if c not in INC_FIXED + INC_TAIL else f"{c} (ledger)" for c in p.columns]
        t = t.join(p, on="_row"); extra = list(p.columns)
    else:
        extra = []
    return t[INC_FIXED + extra + INC_TAIL].reset_index(drop=True)


def series_gaps(e, vtypes, t0, t1, limit=12):
    """Gaps in the voucher-number series per voucher type. Numbers are split into prefix + digits + suffix; each prefix / suffix is its own series.
    The first number loaded is taken as the start of a series. Gaps are listed, never corrected."""
    out = []
    sub = e[e["vtype"].isin(vtypes)].drop_duplicates("vid")
    for vt_, g in sub.groupby("vtype"):
        series = defaultdict(dict)
        for vno, d, vid in zip(g["vno"], g["date"], g["vid"]):
            m = _SERIES.match(str(vno).strip())
            if m: series[(m.group(1), m.group(3))].setdefault(int(m.group(2)), (str(vno).strip(), d, vid, len(m.group(2))))
        for (pre, suf), nums in series.items():
            ks = sorted(nums)
            for a, b in zip(ks, ks[1:]):
                if b - a < 2: continue
                (na_, da, _, wd), (nb, db, vb, _) = nums[a], nums[b]
                if not (t0 <= da < t1 or t0 <= db < t1): continue
                miss = [f"{pre}{str(n).zfill(wd)}{suf}" for n in range(a + 1, min(b, a + 1 + limit))]
                more = (b - a - 1) - len(miss)
                out.append(dict(vt=vt_, a=na_, da=da, b=nb, db=db, vid=vb, n=b - a - 1, miss="; ".join(miss) + (f" and {more} more" if more > 0 else "")))
    return out


def income_exceptions(res, tol=1.0):
    """Checks on the income vouchers of the selected period: GST without GSTIN, CGST vs SGST, IGST mixed, duplicate invoice numbers, series gaps."""
    v = res["vlist"]; out = []
    def add(kind, r, reason):
        out.append({"Exception Type": kind, "Date": r["Date"], "Voucher No.": r["Voucher No."], "Party": r["Party"], "GSTIN": r["GSTIN"], "Bill No.": r["Bill No."],
                    "Taxable Value": r["Taxable Value"], "IGST": r["IGST"], "CGST": r["CGST"], "SGST/UTGST": r["SGST/UTGST"], "Cess": r["Cess"], "Reason": reason,
                    "_vid": r["_vid"]})
    for r in v[v["_inper"] & v["_gst"]].to_dict("records"):
        if not r["GSTIN"]:
            add("GST entry with no GSTIN", r, "No party ledger in the voucher" if not r["Party"] else
                "The party has no GSTIN in the ledger info or in the uploaded GSTIN master (expected for an unregistered customer, otherwise add it)")
        if abs(r["CGST"] - r["SGST/UTGST"]) > tol:
            add("CGST and SGST unequal", r, f"CGST {r['CGST']:,.2f} vs SGST/UTGST {r['SGST/UTGST']:,.2f}, difference {r['CGST'] - r['SGST/UTGST']:,.2f} (tolerance {tol:,.2f})")
        if abs(r["IGST"]) > 0.004 and (abs(r["CGST"]) > 0.004 or abs(r["SGST/UTGST"]) > 0.004):
            add("IGST with CGST/SGST in one voucher", r, f"IGST {r['IGST']:,.2f} together with CGST {r['CGST']:,.2f} / SGST {r['SGST/UTGST']:,.2f}")
    # invoice checks apply to the voucher types that are invoices: those where most income vouchers carry output GST (not bank receipts / journals)
    share = v.groupby("Voucher Type")["_gst"].mean() if len(v) else pd.Series(dtype=float)
    inv_types = set(share[share >= 0.5].index)
    members = defaultdict(set)
    for r in v[v["_pos"] & v["Voucher Type"].isin(inv_types)].to_dict("records"):
        for n in r["_inv"]: members[(r["Voucher Type"], n)].add(r["_vid"])
    dupof = defaultdict(set)
    for ids in members.values():
        if len(ids) > 1:
            for i in ids: dupof[i] |= ids - {i}
    byvid = v.set_index("_vid")
    for r in v[v["_inper"] & v["_vid"].isin(dupof) & v["Voucher Type"].isin(inv_types)].to_dict("records"):
        others = sorted(dupof[r["_vid"]], key=lambda i: (byvid.at[i, "Date"], byvid.at[i, "Voucher No."]))
        txt = "; ".join(f"{byvid.at[i, 'Voucher No.']} ({_fmt_d(byvid.at[i, 'Date'])})" for i in others[:6]) + (f" and {len(others) - 6} more" if len(others) > 6 else "")
        src = "the bill reference" if r["_invsrc"] == "bill reference" else "the voucher number (the export has no bill reference)"
        add("Duplicate invoice number", r, f"Same voucher type and invoice number ({src}) also in: {txt}")
    t0, t1 = res["period"][0], res["period"][1] + pd.Timedelta(days=1)
    for g in series_gaps(res["entries_fy"], sorted(inv_types), t0, t1):
        out.append({"Exception Type": "Gap in invoice number series", "Date": g["db"], "Voucher No.": f"{g['a']} to {g['b']}", "Party": "", "GSTIN": "", "Bill No.": "",
                    "Taxable Value": np.nan, "IGST": np.nan, "CGST": np.nan, "SGST/UTGST": np.nan, "Cess": np.nan, "_vid": g["vid"],
                    "Reason": f"{g['n']} number(s) missing between {g['a']} ({_fmt_d(g['da'])}) and {g['b']} ({_fmt_d(g['db'])}): {g['miss']}. "
                              f"Checked within the {g['vt']} voucher type only; may be deleted, cancelled or not in this export. Listed, not corrected."})
    df = pd.DataFrame(out, columns=EXC_COLS + ["_vid"])
    return df.sort_values(["Exception Type", "Date", "Voucher No."], kind="stable").reset_index(drop=True)


def income_reconcile(res):
    """List of (heading, DataFrame); differences are computed against the raw entries and always shown."""
    e, t, led = res["entries"], res["table"], res["ledgers"]
    mv = e.groupby("ledger")[["dr", "cr"]].sum()
    get = lambda n, c: float(mv[c].get(n, 0.0))
    out = []
    rep = t.groupby("Income Ledger")[["Debit", "Credit"]].sum()
    sel = [n for n in led.loc[led["selected"], "name"] if n in mv.index]
    a = pd.DataFrame([{"Income Ledger": n, "Report Debit": float(rep["Debit"].get(n, 0)), "Books Debit": get(n, "dr"),
                       "Report Credit": float(rep["Credit"].get(n, 0)), "Books Credit": get(n, "cr")} for n in sorted(sel, key=str.lower)],
                     columns=["Income Ledger", "Report Debit", "Books Debit", "Report Credit", "Books Credit"])
    a["Debit Difference"] = (a["Report Debit"] - a["Books Debit"]).round(2)
    a["Credit Difference"] = (a["Report Credit"] - a["Books Credit"]).round(2)
    out.append(("1. Income ledgers: register vs books", _total(a)))

    g = res["gst_log"]; recs = []
    for r in led[led["role"] == "output"].itertuples(index=False):
        if r.name not in mv.index: continue
        x = g[g["ledger"] == r.name]
        rec = {"Output GST Ledger": r.name, "Tax": r.head, "Movement (Cr - Dr)": round(get(r.name, "cr") - get(r.name, "dr"), 2),
               "In register": x["in_report"].sum(), "On non-income lines": x["non_income"].sum(),
               "Unallocated: set-off / transfer": x.loc[x["reason"] == "Set-off / transfer journal", "unallocated"].sum(),
               "Unallocated: no taxable line": x.loc[x["reason"] == "No taxable line in voucher", "unallocated"].sum()}
        rec["Difference"] = round(rec["Movement (Cr - Dr)"] - rec["In register"] - rec["On non-income lines"]
                                  - rec["Unallocated: set-off / transfer"] - rec["Unallocated: no taxable line"], 2)
        recs.append(rec)
    b = pd.DataFrame(recs, columns=["Output GST Ledger", "Tax", "Movement (Cr - Dr)", "In register", "On non-income lines",
                                    "Unallocated: set-off / transfer", "Unallocated: no taxable line", "Difference"])
    out.append(("2. Output GST: ledger movement = register + non-income lines + unallocated", _total(b)))

    h = pd.DataFrame([{"Tax": x, "Register column total": float(t[x].sum()), "Allocated to register rows": float(b.loc[b["Tax"] == x, "In register"].sum())} for x in HEADS])
    h["Difference"] = (h["Register column total"] - h["Allocated to register rows"]).round(2)
    out.append(("3. Tax columns of the register vs allocation", _total(h)))

    lg_ = res["tcs_log"]; ev = e; recs = []
    inc_vids = res["inc_vids"]
    for r in led[led["role"].isin(["tcs", "tds_receivable"])].itertuples(index=False):
        x = ev[ev["ledger"] == r.name]
        if not len(x): continue
        sgn = 1.0 if r.role == "tcs" else -1.0
        mvt = round(float(((x["cr"] - x["dr"]) * sgn).sum()), 2)
        outside = round(float(((x.loc[~x["vid"].isin(inc_vids), "cr"] - x.loc[~x["vid"].isin(inc_vids), "dr"]) * sgn).sum()), 2)
        y = lg_[lg_["ledger"] == r.name]
        rec = {"TCS / TDS Receivable Ledger": r.name, "Use": INC_ROLE_LABEL[r.role], "Movement (TCS Cr - Dr; TDS Dr - Cr)": mvt,
               "In register": y["in_report"].sum(), "On non-income lines": y["non_income"].sum(), "Unallocated": y["unallocated"].sum(),
               "In vouchers with no income / output GST line": outside}
        rec["Difference"] = round(mvt - rec["In register"] - rec["On non-income lines"] - rec["Unallocated"] - outside, 2)
        recs.append(rec)
    c = pd.DataFrame(recs, columns=["TCS / TDS Receivable Ledger", "Use", "Movement (TCS Cr - Dr; TDS Dr - Cr)", "In register", "On non-income lines", "Unallocated",
                                    "In vouchers with no income / output GST line", "Difference"])
    out.append(("4. TCS / TDS receivable: movement = register + non-income + unallocated + vouchers outside the register", _total(c)))
    out.append((f"5. Vouchers in the export where Debit and Credit differ by more than Rs 0.50 ({len(res['unbalanced'])})", res["unbalanced"]))
    return out


def income_mapping_frame(res):
    led = res["ledgers"]
    m = led[led["selected"] | led["default_income"] | led["taxlike"]]
    use = [INC_ROLE_LABEL[r] if t else ("Income: included" if s else "Income: excluded") for r, t, s in zip(m["role"], m["taxlike"], m["selected"])]
    return pd.DataFrame({"Ledger": m["name"], "Group": m["group"], "Use": use, "Tax": m["head"]}).sort_values(["Use", "Ledger"]).reset_index(drop=True)


def to_excel_income(res, company=""):
    """One workbook for the Income Register: Income Register, Exceptions, Ledger Mapping, Reconciliation (same style as the expense workbook)."""
    wb, sheet = _xl_book(company, f"{res['period'][0]:%d-%b-%Y} to {res['period'][1]:%d-%b-%Y}")
    data = income_wide(res)
    wmap = {"Income Ledger": 34, "Date": 12, "Particulars": 34, "Party Name": 34, "GSTIN": 18, "Narration": 50, "GST Ledger Names": 30, "TDS/TCS Ledger Names": 30,
            "Bill / Invoice No.": 20, "Voucher No.": 18, "Voucher Type": 18}
    sheet("Income Register", [("", data)], [wmap.get(c, 16) for c in data.columns], freeze_cols=1)
    sheet("Exceptions", [("", res["exceptions"][EXC_COLS])], [34, 12, 28, 34, 18, 20, 14, 12, 12, 12, 10, 100])
    sheet("Ledger Mapping", [("", income_mapping_frame(res))], [55, 45, 34, 12])
    sheet("Reconciliation", income_reconcile(res), [50] + [20] * 8)
    bio = io.BytesIO(); wb.save(bio)
    return bio.getvalue()
# ============================= end of Income Register pure functions ========

# ----------------------------------------------------------------- screens --
MENU = [("Balance Sheet", "go:bs"), ("Profit & Loss A/c", "go:pl"), ("Trial Balance", "go:tb"), ("Group Summary", "go:grps"),
        ("Ledger", "go:ledlist"), ("Day Book", "go:daybook"), ("Reports", "go:reports"), ("Expense Register", "go:expreg"), ("Expense Report v2", "go:expv2"),
        ("Group Master (edit hierarchy)", "go:master")]
REPORTS = [("Expense Register", "go:expreg"), ("Expense Register v2", "go:expv2"), ("Income Register", "go:increg")]

def R(t, c, k=None, lv=0): return dict(t=t, c=c, k=k, lv=lv)

class Ctx:
    def __init__(self, B, T, per, cfg, company, cap=8000, lview="std"):
        self.B, self.T, self.per, self.cfg, self.company, self.cap, self.lview = B, T, per, cfg, company, cap, lview
        self.c = calc(B, T, per[0], per[1])

def _base(x, title, sub="", **kw):
    d = dict(title=title, sub=sub, company=x.company, period=f"{dstr(x.per[0])} to {dstr(x.per[1])}", kind="table",
             pr=dict(f=str(x.per[0])[:10], t=str(x.per[1])[:10], min=str(x.per[2])[:10], max=str(x.per[3])[:10]),
             cfgopts=[dict(id="open", l="Show opening balance", v=x.cfg["open"]), dict(id="tx", l="Show transactions (Debit / Credit)", v=x.cfg["tx"]),
                      dict(id="nil", l="Show ledgers with no balance and no activity", v=x.cfg["nil"]),
                      dict(id="narr", l="Show narration in Ledger Vouchers", v=x.cfg.get("narr", False))])
    d["buttons"] = [dict(k="F2", l="Period", a="period"), dict(k="Alt+G", l="Go To", a="goto"), dict(k="F12", l="Configure", a="cfg"),
                    dict(k="Alt+E", l="Export Excel", a="export"), dict(k="Alt+P", l="Print", a="print"),
                    dict(k="Alt+H", l="Gateway", a="home"), dict(k="Esc", l="Back", a="back")]
    d.update(kw); return d

def _lbuttons(x):
    col = getattr(x, "lview", "std") == "col"
    return [dict(k="F2", l="Period", a="period"), dict(k="Alt+F2", l="Ledger Period", a="lperiod"),
            dict(k="Ctrl+H", l="Standard View" if col else "Columnar View", a="view"), dict(k="Alt+G", l="Go To", a="goto"),
            dict(k="F12", l="Configure", a="cfg"), dict(k="Alt+E", l="Export Excel", a="export"), dict(k="Alt+P", l="Print", a="print"),
            dict(k="Alt+H", l="Gateway", a="home"), dict(k="Esc", l="Back", a="back")]

def scr_gate(x):
    return _base(x, "Gateway of Tally", sub=x.B.get("diag", ""), kind="menu", id="gate", rows=[R("m", [n], k) for n, k in MENU], path="")

def scr_reports(x):
    return _base(x, "Reports", sub="Enter to open  |  Esc to go back", kind="menu", id="reports", rows=[R("m", [n], k) for n, k in REPORTS], path="Reports")

def _active(x, i):
    c = x.c
    return abs(c["vo"][i]) > .005 or c["pdr"][i] > .005 or c["pcr"][i] > .005 or abs(c["vc"][i]) > .005

def _sum_row(x, ids):
    c = x.c; return c["vo"][ids].sum(), c["pdr"][ids].sum(), c["pcr"][ids].sum(), c["vc"][ids].sum()

def _cells(x, name, o, d, cr, cl):
    r = [name]
    if x.cfg["open"]: r.append(drcr(o))
    if x.cfg["tx"]: r += [amt(d), amt(cr)]
    r.append(drcr(cl)); return r

def _hdr(x, first="Particulars"):
    h1 = [dict(t=first, r=2)]; h2 = []; al = ["l"]
    if x.cfg["open"]: h1.append(dict(t="Opening Balance", r=2, a="r")); al.append("r")
    if x.cfg["tx"]: h1.append(dict(t="Transactions", s=2, a="r")); h2 += [dict(t="Debit", a="r"), dict(t="Credit", a="r")]; al += ["r", "r"]
    h1.append(dict(t="Closing Balance", r=2, a="r")); al.append("r")
    return [h1, h2] if h2 else [h1], al

def scr_group(x, g):
    T, B = x.T, x.B; rows = []; allids = T["desc"].get(g, np.array([], int))
    show_nil = x.cfg["nil"]
    for k in T["kids"].get(g, []):
        ids = T["desc"][k]
        if not show_nil and not any(_active(x, i) for i in ids[:5000]) : continue
        rows.append(R("g", _cells(x, k, *_sum_row(x, ids)), "g:" + k))
    for i in T["direct"].get(g, []):
        if not show_nil and not _active(x, i): continue
        rows.append(R("l", _cells(x, B["names"][i], x.c["vo"][i], x.c["pdr"][i], x.c["pcr"][i], x.c["vc"][i]), f"l:{i}", 1))
    hdr, al = _hdr(x)
    rows.append(R("tot", _cells(x, "Grand Total", *_sum_row(x, allids))))
    return _base(x, "Group Summary", " > ".join(path_of(T, g)), id="grp", rows=rows, hdr=hdr, al=al, path=g)

def scr_grps(x):
    T = x.T; rows = []
    def add(g, lv):
        ids = T["desc"][g]
        if not x.cfg["nil"] and not any(_active(x, i) for i in ids[:5000]): return
        rows.append(R("g", _cells(x, g, *_sum_row(x, ids)), "g:" + g, lv))
        for k in T["kids"].get(g, []): add(k, lv + 1)
    for r in T["roots"]: add(r, 0)
    hdr, al = _hdr(x)
    return _base(x, "Group Summary", "Primary groups and all sub-groups (Enter to open)", id="grps", rows=rows, hdr=hdr, al=al, path="Groups")

def _two(x, title, sub, lrows, rrows, heads, **kw):
    n = max(len(lrows), len(rrows))
    pad = lambda r: r + [R("b", ["", ""])] * (n - len(r))
    return _base(x, title, sub, kind="two", left=pad(lrows), right=pad(rrows), heads=heads, heads2=["Amount", "Amount"], **kw)

def _roots_side(x, side, use_period):
    T, c = x.T, x.c; out = []; tot = 0.0
    for r in T["roots"]:
        stm, sd = T["rinfo"][r]
        if sd != side or (stm == "PL") != use_period: continue
        ids = T["desc"][r]
        net = c["per_net"][ids].sum() if use_period else c["cum"][ids].sum()
        v = net if side in ("A", "E") else -net
        if abs(v) < .005 and not x.cfg["nil"]: continue
        out.append(R("g", [r, inr(v)], "g:" + r)); tot += v
    return out, tot

def scr_bs(x):
    L, tl = _roots_side(x, "L", False); A, ta = _roots_side(x, "A", False)
    pm = x.T["stm"]; profit = -(x.c["cum"][pm] - x.B["open"][pm]).sum(); popen = -x.B["open"][pm].sum()
    pr = R("g", ["Profit & Loss A/c (Current Period)", inr(abs(profit))], "go:pl")
    if profit >= 0: L.append(pr); tl += profit
    else: pr.update(c=["Profit & Loss A/c (Current Period - Loss)", inr(abs(profit))]); A.append(pr); ta += abs(profit)
    if abs(popen) > .005:
        o = R("l", ["Opening balances in P&L-group ledgers", inr(abs(popen))])
        if popen > 0: L.append(o); tl += popen
        else: A.append(o); ta += -popen
    d = ta - tl
    if abs(d) > .005:
        (L if d > 0 else A).append(R("l", ["Difference in books (source data)", inr(abs(d))]))
        if d > 0: tl += d
        else: ta += -d
    L.append(R("tot", ["Total", inr(tl)])); A.append(R("tot", ["Total", inr(ta)]))
    return _two(x, "Balance Sheet", f"as at {dstr(x.per[1])}", L, A, ["Liabilities", "Assets"], id="bs", path="Balance Sheet")

def scr_pl(x):
    E, te = _roots_side(x, "E", True); I, ti = _roots_side(x, "I", True)
    p = ti - te
    if p >= 0: E.append(R("g", ["Nett Profit", inr(p)])); te += p
    else: I.append(R("g", ["Nett Loss", inr(-p)])); ti += -p
    E.append(R("tot", ["Total", inr(te)])); I.append(R("tot", ["Total", inr(ti)]))
    return _two(x, "Profit & Loss A/c", f"for the period {dstr(x.per[0])} to {dstr(x.per[1])}", E, I, ["Expenses", "Income"], id="pl", path="Profit & Loss A/c")

def scr_tb(x):
    T, c = x.T, x.c; rows = []; tot = np.zeros(6)
    def parts(v): return (v, 0.0) if v > 0 else (0.0, -v)
    for r in T["roots"]:
        ids = T["desc"][r]; vals = [c["pre"][ids].sum(), c["pdr"][ids].sum(), c["pcr"][ids].sum(), c["cum"][ids].sum()]
        if not x.cfg["nil"] and all(abs(v) < .005 for v in vals): continue
        o, cl = parts(vals[0]), parts(vals[3]); row = [*o, vals[1], vals[2], *cl]; tot += row
        rows.append(R("g", [r] + [amt(v) for v in row], "g:" + r))
    rows.append(R("tot", ["Grand Total"] + [amt(v) for v in tot]))
    hdr = [[dict(t="Particulars", r=2), dict(t="Opening Balance", s=2, a="r"), dict(t="Transactions", s=2, a="r"), dict(t="Closing Balance", s=2, a="r")],
           [dict(t=h, a="r") for h in ["Debit", "Credit"] * 3]]
    return _base(x, "Trial Balance", f"{dstr(x.per[0])} to {dstr(x.per[1])}", id="tb", rows=rows, hdr=hdr, al=["l"] + ["r"] * 6, path="Trial Balance")

def scr_ledlist(x):
    B = x.B; rows = []
    for i in sorted(range(len(B["names"])), key=lambda i: B["names"][i].lower()):
        if not x.cfg["nil"] and not _active(x, i): continue
        rows.append(R("l", [B["names"][i], B["group"][i], drcr(x.c["vc"][i])], f"l:{i}"))
    return _base(x, "List of Ledgers", "Type to find a ledger, Enter to open", id="ledlist", rows=rows,
                 hdr=[[dict(t="Ledger"), dict(t="Under"), dict(t="Closing Balance", a="r")]], al=["l", "l", "r"], path="Ledgers")

def _months(x):
    return list(pd.period_range(pd.Timestamp(x.per[0]), pd.Timestamp(x.per[1]), freq="M"))

def _slice(x, i):
    B = x.B; a, b = B["loff"][i], B["loff"][i + 1]; return np.arange(a, b)

def scr_lmon(x, i):
    B, c = x.B, x.c; idx = _slice(x, i); d = B["date"][idx]
    run = c["vo"][i]; rows = [R("l", ["Opening Balance", "", "", drcr(run)])]; td = tc = 0.0
    for p in _months(x):
        t0, t1 = np.datetime64(p.start_time), np.datetime64(p.end_time.normalize() + pd.Timedelta(days=1))
        lo, hi = max(t0, np.datetime64(pd.Timestamp(x.per[0]))), min(t1, np.datetime64(pd.Timestamp(x.per[1]) + pd.Timedelta(days=1)))
        m = (d >= lo) & (d < hi); dd, cc = B["dr"][idx][m].sum(), B["cr"][idx][m].sum(); run += dd - cc; td += dd; tc += cc
        rows.append(R("g", [p.strftime("%B %Y"), amt(dd), amt(cc), drcr(run)], f"m:{i}:{p.strftime('%Y-%m')}"))
    rows.append(R("tot", ["Grand Total (Enter: all vouchers of the period)", amt(td), amt(tc), drcr(run)], f"m:{i}:all"))
    info = B["info"][i]; sub = f"Group: {B['group'][i]}" + (f"   |   {info}" if info else "")
    return _base(x, "Ledger Monthly Summary: " + B["names"][i], sub, id="lmon", rows=rows,
                 hdr=[[dict(t="Particulars"), dict(t="Debit", a="r"), dict(t="Credit", a="r"), dict(t="Closing Balance", a="r")]], al=["l", "r", "r", "r"], path=B["names"][i], lper=True, buttons=_lbuttons(x))

def _vcon(x, j):
    B = x.B; v = B["vid"][j]; js = B["vorder"][B["voff"][v]:B["voff"][v + 1]]; me = B["lid"][j]
    opp = [k for k in js if B["lid"][k] != me and ((B["cr"][k] > 0) if B["dr"][j] > 0 else (B["dr"][k] > 0))]
    if not opp: opp = [k for k in js if B["lid"][k] != me]
    if not opp: return (B["narr"][j] or ""), None
    best = max(opp, key=lambda k: max(B["dr"][k], B["cr"][k])); n = len({B["lid"][k] for k in opp}); l = int(B["lid"][best])
    return B["names"][l] + (f"  (+{n - 1} more)" if n > 1 else ""), l

def _vrow(x, j): return _vcon(x, j)[0]

_GSTIN = re.compile(r"\b\d{2}[A-Z]{5}\d{4}[A-Z][1-9A-Z]Z[0-9A-Z]\b")

def _gstin(B, l):
    if l is None: return ""
    if "gstin" not in B:
        B["gstin"] = [(_GSTIN.search(str(inf or "").upper()) or _GSTIN.search(n.upper()) or [""])[0] for n, inf in zip(B["names"], B["info"])]
    return B["gstin"][l]

def _lsel(x, i, month):
    B = x.B; idx = _slice(x, i); d = B["date"][idx]
    p0 = pd.Timestamp(x.per[0]); p1 = pd.Timestamp(x.per[1]) + pd.Timedelta(days=1)
    if month == "all":
        lo, hi = np.datetime64(p0), np.datetime64(p1); label = f"{dstr(x.per[0])} to {dstr(x.per[1])}"
    else:
        p = pd.Period(month); lo = max(np.datetime64(p.start_time), np.datetime64(p0))
        hi = min(np.datetime64(p.end_time.normalize() + pd.Timedelta(days=1)), np.datetime64(p1)); label = p.strftime("%B %Y")
    mm = (d >= np.datetime64(p0)) & (d < lo)
    run = x.c["vo"][i] + B["dr"][idx][mm].sum() - B["cr"][idx][mm].sum()
    return idx, np.where((d >= lo) & (d < hi))[0], run, label

def scr_lvch(x, i, month):
    B = x.B; idx, sel, run, label = _lsel(x, i, month)
    rows = [R("l", ["", "Opening Balance", "", "", amt(run) if run > 0 else "", amt(-run) if run < 0 else ""])]
    td, tc = B["dr"][idx][sel].sum(), B["cr"][idx][sel].sum()
    for s_ in sel[:x.cap]:
        j = idx[s_]; dd, cc = B["dr"][j], B["cr"][j]
        rows.append(R("l", [dstr(B["date"][j]), _vrow(x, j), B["vtype"][j], B["vno"][j], amt(dd), amt(cc)], f"v:{B['vid'][j]}:{i}"))
        if x.cfg.get("narr") and B["narr"][j]: rows.append(R("n", ["      " + str(B["narr"][j]).strip()[:400]]))
    rows.append(R("tot", ["", "Current Total", "", "", amt(td), amt(tc)]))
    cl = run + td - tc
    rows.append(R("tot", ["", "Closing Balance", "", "", amt(cl) if cl > 0 else "", amt(-cl) if cl < 0 else ""]))
    note = f"   (first {x.cap:,} of {len(sel):,} vouchers shown; narrow the period with Alt+F2)" if len(sel) > x.cap else ""
    return _base(x, "Ledger Vouchers: " + B["names"][i], f"{label}   |   Group: {B['group'][i]}{note}", id="lvch", rows=rows,
                 hdr=[[dict(t="Date"), dict(t="Particulars"), dict(t="Vch Type"), dict(t="Vch No."), dict(t="Debit", a="r"), dict(t="Credit", a="r")]],
                 al=["l", "l", "l", "l", "r", "r"], path=f"{B['names'][i]} / {label}", lper=True, buttons=_lbuttons(x))

_GST_ORDER = ["CGST", "SGST/UTGST", "IGST", "Cess"]      # column order of the existing reports

def _v2_ledgers(x):
    """Ledger facts for expense_v2: group, statement side, default expense flag, party flag, GSTIN."""
    T, B = x.T, x.B
    if "v2led" not in T:
        n = len(B["names"]); side = [""] * n
        for g, ids in T["direct"].items():
            r = T["root_of"].get(g); s_ = T["rinfo"].get(r, ("", ""))[1] if r else ""
            for i in ids: side[i] = s_
        pm, pc = _party(x)
        T["v2led"] = pd.DataFrame(dict(name=B["names"], group=B["group"], is_pl=np.asarray(T["stm"], bool), side=side,
                                       expense=_exp_base(x), party=pm, control=pc, gstin=[_gstin(B, i) for i in range(n)]))
    return T["v2led"]

def _classes(x):
    """(GST column class per ledger or -1, TDS flag per ledger), from the saved ledger mapping (suggestions where unsaved)."""
    T = x.T
    if "cls" not in T:
        led, _ = resolve(_v2_ledgers(x), T.get("lmap"))
        g = np.full(len(led), -1); t = np.zeros(len(led), bool)
        for k, r in enumerate(led.itertuples(index=False)):
            if r.role in ("input", "rcm", "other_gst", "review") and r.head in _GST_ORDER: g[k] = _GST_ORDER.index(r.head)
            elif r.role == "tds_payable" or (r.role == "review" and "tds" in tokens(r.name + " " + r.group)): t[k] = True
        T["cls"] = (g, t)
    return T["cls"]

_PARTY_IN = re.compile(r"debtor|creditor|receivable|payable|advance|loan|deposit|customer|vendor|supplier|employee|sundry|borrow|secured|reimburse")
_PARTY_EX = re.compile(r"\btds\b|\bgst\b|\btax|duties|provision|\bepf\b|\besi\b|dividend|fixed deposit|\bbank|\bcash\b|prepaid|stock|inventor|depreciation|interest|\bround")
_PARTY_EXN = re.compile(r"fixed deposit|\bfd\b")

def _party(x):
    """Which ledgers are parties (debtors, creditors, advances, loans, deposits...) - decided from the group hierarchy."""
    T, B = x.T, x.B
    if "party" not in T:
        n = len(B["names"]); m = np.zeros(n, bool); ctrl = np.zeros(n, bool); zoho = B.get("fmt") == "Zoho Books"
        for i, (nm, g) in enumerate(zip(B["names"], B["group"])):
            if T["stm"][i]: continue                      # only Balance Sheet ledgers can be parties
            path = " > ".join(path_of(T, g)).lower()
            if _PARTY_IN.search(path) and not _PARTY_EX.search(g.lower()) and not _PARTY_EXN.search(nm.lower()): m[i] = True
            if zoho and g in ("Trade Receivables", "Trade Payables"): m[i] = ctrl[i] = True   # Zoho control accounts: party is in the transaction details
        T["party"] = (m, ctrl)
    return T["party"]

def scr_lcol(x, i, month):
    B = x.B; idx, sel, run, label = _lsel(x, i, month); gst, tds = _classes(x); nm = B["names"]; pm, pc = _party(x)
    data, tot = [], defaultdict(float)
    for s_ in sel[:x.cap]:
        j = idx[s_]; v = B["vid"][j]; js = B["vorder"][B["voff"][v]:B["voff"][v + 1]]; me = B["lid"][j]
        own = B["dr"][j] - B["cr"][j]; sg = -1.0 if own > 0 else 1.0; ex = []
        for k in js:
            l = B["lid"][k]
            if l == me: continue
            val = sg * (B["dr"][k] - B["cr"][k])
            key = ("G", int(l)) if gst[l] >= 0 else (("T", int(l)) if tds[l] else ("O", int(l)))
            if val < 0 and key[0] == "O": continue          # other parties / ledgers on the same side are not part of this entry
            ex.append((key, val))
        tot_ex = sum(v for _, v in ex)
        if tot_ex > abs(own) * 1.01 + 0.01:                 # multi-party voucher: share the opposite side in proportion
            f = abs(own) / tot_ex; ex = [(k, v * f) for k, v in ex]
        d = {}
        for key, val in ex:
            d[key] = d.get(key, 0.0) + val; tot[key] += abs(val)
        cand = [k for k in js if pm[B["lid"][k]]]; plid = None
        if cand:
            bk = max(cand, key=lambda k: max(B["dr"][k], B["cr"][k])); pl = int(B["lid"][bk]); more = len({B["lid"][k] for k in cand}) - 1
            pname = (str(B["narr"][bk] or "").strip() if B["vtype"][bk] != "Journal" else "") if pc[pl] else nm[pl]
            plid = None if pc[pl] else pl
            if pname and more > 0: pname += f"  (+{more} more)"
        else: pname = ""
        data.append((j, d, pname, plid))
    gall = sorted((k for k in tot if k[0] == "G"), key=lambda k: (gst[k[1]], -tot[k])); gk, grest = gall[:8], gall[8:]
    def top(kind, n):
        ks = sorted((k for k in tot if k[0] == kind), key=lambda k: -tot[k]); return ks[:n], ks[n:]
    tk, trest = top("T", 5); ok, orest = top("O", 8)
    cols = [(k, nm[k[1]]) for k in gk] + ([(("G", -1), "GST - other ledgers")] if grest else []) + [(k, nm[k[1]]) for k in tk] + ([(("T", -1), "TDS - other ledgers")] if trest else []) \
           + [(k, nm[k[1]]) for k in ok] + ([(("O", -1), "Other ledgers")] if orest else [])
    rest = {k: ("T", -1) for k in trest}; rest.update({k: ("O", -1) for k in orest}); rest.update({k: ("G", -1) for k in grest})
    colidx = {k: n for n, (k, _) in enumerate(cols)}; sums = np.zeros(len(cols))
    rows = [R("l", ["", "Opening Balance", "", "", "", "", "", "", amt(run) if run > 0 else "", amt(-run) if run < 0 else ""] + [""] * len(cols))]
    td = tc = 0.0
    for j, d, pname, plid in data:
        vals = [""] * len(cols); agg = defaultdict(float)
        for k, v in d.items(): agg[rest.get(k, k)] += v
        for k, v in agg.items():
            n = colidx[k]; sums[n] += abs(v); vals[n] = amt(abs(v))
        dd, cc = B["dr"][j], B["cr"][j]; td += dd; tc += cc
        bill = B["bill"][j]; bill = "" if bill in (None, ".") else str(bill)
        pn, pl_ = _vcon(x, j)
        rows.append(R("l", [dstr(B["date"][j]), pn, _gstin(B, plid), pname, B["vtype"][j], B["vno"][j], bill, str(B["narr"][j] or "").strip(), amt(dd), amt(cc)] + vals,
                      f"v:{B['vid'][j]}:{i}"))
    full_d, full_c = B["dr"][idx][sel].sum(), B["cr"][idx][sel].sum()
    rows.append(R("tot", ["", "Current Total", "", "", "", "", "", "", amt(full_d), amt(full_c)] + [amt(v) for v in sums]))
    cl = run + full_d - full_c
    rows.append(R("tot", ["", "Closing Balance", "", "", "", "", "", "", amt(cl) if cl > 0 else "", amt(-cl) if cl < 0 else ""] + [""] * len(cols)))
    note = f"   (first {x.cap:,} of {len(sel):,} vouchers shown; narrow the period with Alt+F2)" if len(sel) > x.cap else ""
    hdr = [[dict(t=h) for h in ["Date", "Particulars", "GSTIN", "Party Name", "Vch Type", "Vch No.", "Bill No.", "Narration"]] + [dict(t="Debit", a="r"), dict(t="Credit", a="r")]
           + [dict(t=n, a="r") for _, n in cols]]
    mw = [None, 300, None, 280, None, None, 170, 300] + [None] * (2 + len(cols))
    return _base(x, "Ledger Vouchers (Columnar): " + nm[i], f"{label}   |   Group: {B['group'][i]}{note}", id="lvch", rows=rows, hdr=hdr,
                 al=["l"] * 8 + ["r"] * (2 + len(cols)), mw=mw, path=f"{nm[i]} / {label} (columnar)", lper=True, buttons=_lbuttons(x))

def scr_vch(x, vid, lid=None):
    B = x.B; a, b = B["voff"][vid], B["voff"][vid + 1]; js = B["vorder"][a:b]
    js = sorted(js, key=lambda j: (B["dr"][j] <= 0, ))
    v = B["vd"].loc[vid]; rows = []; td = tc = 0.0; narr = []; refs = []
    for j in js:
        n = B["names"][B["lid"][j]]; dd, cc = B["dr"][j], B["cr"][j]; td += dd; tc += cc
        rows.append(R("l", ["Dr" if dd > 0 else "Cr", n, amt(dd), amt(cc)], f"l:{B['lid'][j]}"))
        if B["narr"][j] and B["narr"][j] not in narr: narr.append(str(B["narr"][j]).strip())
        r = str(B["bill"][j]) if B["bill"][j] not in (None, ".", "") else ""
        if r and r not in refs: refs.append(r)
    rows.append(R("tot", ["", "Total", amt(td), amt(tc)]))
    if abs(td - tc) > .005: rows.append(R("n", [f"Difference between Debit and Credit in source data: {inr(td - tc)}"]))
    rows.append(R("n", ["Narration: " + (" | ".join(narr) or "-")]))
    if refs: rows.append(R("n", ["Bill / Ref No.: " + ", ".join(refs)]))
    rows.append(R("n", ["Branch: " + str(B["branch"][js[0]] or "-")]))
    return _base(x, "Accounting Voucher Display", f"{v['vtype']}   No. {v['vno']}   |   {pd.Timestamp(v['date']).strftime('%A, %d-%b-%Y')}",
                 id="vch", rows=rows, hdr=[[dict(t=""), dict(t="Particulars"), dict(t="Debit", a="r"), dict(t="Credit", a="r")]],
                 al=["l", "l", "r", "r"], path=f"{v['vtype']} {v['vno']}",
                 buttons=[dict(k="PgUp", l="Prev. Voucher", a="prev"), dict(k="PgDn", l="Next Voucher", a="next"),
                          dict(k="Alt+G", l="Go To", a="goto"), dict(k="Alt+E", l="Export Excel", a="export"), dict(k="Alt+H", l="Gateway", a="home"), dict(k="Esc", l="Back", a="back")])

def _vsel(x):
    vd = x.B["vd"]; m = (vd["date"] >= pd.Timestamp(x.per[0])) & (vd["date"] < pd.Timestamp(x.per[1]) + pd.Timedelta(days=1)); return vd[m]

def scr_daybook(x):
    vd = _vsel(x); rows = []; g = vd.groupby(vd["date"].dt.to_period("M"))
    td = tc = 0.0; n = 0
    for p, d in g:
        isr = d["vtype"].str.contains("Receipt")
        dd, cc = d.loc[~isr, "dr"].sum(), d.loc[isr, "cr"].sum(); td += dd; tc += cc; n += len(d)
        rows.append(R("g", [p.strftime("%B %Y"), f"{len(d):,}", amt(dd), amt(cc)], "dm:" + p.strftime("%Y-%m")))
    rows.append(R("tot", ["Grand Total", f"{n:,}", amt(td), amt(tc)]))
    return _base(x, "Day Book", "Month-wise (Enter to see vouchers)", id="daybook", rows=rows,
                 hdr=[[dict(t="Particulars"), dict(t="Vouchers", a="r"), dict(t="Debit", a="r"), dict(t="Credit", a="r")]], al=["l", "r", "r", "r"], path="Day Book")

def scr_dbm(x, month):
    B = x.B; vd = _vsel(x); p = pd.Period(month); d = vd[vd["date"].dt.to_period("M") == p].sort_values(["date", "vno"]); rows = []
    for vid, r in d.head(x.cap).iterrows():
        rc = "Receipt" in r["vtype"]
        rows.append(R("l", [dstr(r["date"]), B["names"][int(r["part"])], r["vtype"], r["vno"], "" if rc else amt(r["dr"]), amt(r["cr"]) if rc else ""], f"v:{vid}"))
    note = f"   (first {x.cap:,} of {len(d):,} shown)" if len(d) > x.cap else ""
    return _base(x, "Day Book: " + p.strftime("%B %Y"), f"{len(d):,} vouchers{note}", id="dbm", rows=rows,
                 hdr=[[dict(t="Date"), dict(t="Particulars"), dict(t="Vch Type"), dict(t="Vch No."), dict(t="Debit", a="r"), dict(t="Credit", a="r")]],
                 al=["l", "l", "l", "l", "r", "r"], path="Day Book / " + p.strftime("%b-%y"))

# ----------------------------------------------------------- expense register --
def _exp_base(x):
    """Ledgers sitting under a Profit & Loss root whose side is Expenses (decided from the group hierarchy / Group Master)."""
    T = x.T
    if "exp" not in T:
        m = np.zeros(len(x.B["names"]), bool)
        for g, ids in T["direct"].items():
            r = T["root_of"].get(g)
            if r and tuple(T["rinfo"].get(r, ("", ""))) == ("PL", "E"):
                for i in ids: m[i] = True
        T["exp"] = m
    return T["exp"]

def _exp_mask(x):
    """Expense ledgers: the group default, with the ticks / unticks of the saved ledger mapping."""
    T = x.T
    if "expsel" not in T:
        m = _exp_base(x).copy(); lm = T.get("lmap") or {}
        inc, exc = set(lm.get("expense_include", [])), set(lm.get("expense_exclude", []))
        for i, n in enumerate(x.B["names"]):
            if n in inc: m[i] = True
            if n in exc: m[i] = False
        T["expsel"] = m
    return T["expsel"]

def scr_expreg(x):
    """Expense Register: one line per expense-ledger entry of the period, with party / GSTIN / refs and the GST ledgers of the same voucher."""
    B = x.B; nm = B["names"]; gst, _ = _classes(x); isexp = _exp_mask(x); pm, pc = _party(x)
    lid, dr, cr, date = B["lid"], B["dr"], B["cr"], B["date"]
    t0 = np.datetime64(pd.Timestamp(x.per[0])); t1 = np.datetime64(pd.Timestamp(x.per[1]) + pd.Timedelta(days=1))
    sel = np.where(isexp[lid] & (date >= t0) & (date < t1))[0]
    sel = sel[np.argsort(date[sel], kind="stable")]
    isgst = (gst >= 0) & ~x.T["stm"]                         # GST ledgers are taken from the Balance Sheet side only (assets / liabilities)
    vc = {}; recs = []; gtot = defaultdict(float)
    for j in sel:
        v = B["vid"][j]; inf = vc.get(v)
        if inf is None:
            js = B["vorder"][B["voff"][v]:B["voff"][v + 1]]
            ex = [k for k in js if isexp[lid[k]]]
            w = float(sum(abs(dr[k] - cr[k]) for k in ex)); ne = len(ex)
            gl = [(int(lid[k]), float(dr[k] - cr[k])) for k in js if isgst[lid[k]]]
            cand = [k for k in js if pm[lid[k]]]; pname = ""; pgst = ""
            if cand:
                bk = max(cand, key=lambda k: max(dr[k], cr[k])); pl = int(lid[bk]); more = len({lid[k] for k in cand}) - 1
                pname = (str(B["narr"][bk] or "").strip() if B["vtype"][bk] != "Journal" else "") if pc[pl] else nm[pl]
                pgst = "" if pc[pl] else _gstin(B, pl)
                if pname and more > 0: pname += f"  (+{more} more)"
            inf = vc[v] = (w, ne, gl, pname, pgst)
        w, ne, gl, pname, pgst = inf
        own = float(dr[j] - cr[j]); share = (abs(own) / w) if w > 0 else 1.0 / max(ne, 1)
        if not pname:                                       # no party ledger in the voucher: show the Particulars (contra ledger) instead
            pname, pl_ = _vcon(x, j); pgst = _gstin(B, pl_) if pl_ is not None else ""
        g = {}
        for l, net in gl:                                   # GST of the voucher is shared over its expense lines in proportion to their amounts
            val = net * share * (1.0 if own > 0 else -1.0)
            if abs(val) > .005: g[l] = g.get(l, 0.0) + val
        for l, val in g.items(): gtot[l] += val
        recs.append((j, g, pname, pgst))
    gcols = sorted(gtot, key=lambda l: (gst[l], nm[l].lower())); gi = {l: n for n, l in enumerate(gcols)}
    rows = []
    for j, g, pname, pgst in recs[:x.cap]:
        vals = [""] * len(gcols)
        for l, val in g.items(): vals[gi[l]] = amt(val)
        bill = B["bill"][j]; bill = "" if (bill is None or str(bill).strip() in (".", "", "nan", "None")) else str(bill)
        rows.append(R("l", [nm[lid[j]], dstr(date[j]), pname, pgst, str(B["vno"][j]), bill, str(B["narr"][j] or "").strip(), amt(dr[j]), amt(cr[j])] + vals,
                      f"v:{B['vid'][j]}:{int(lid[j])}"))
    td, tc = float(dr[sel].sum()), float(cr[sel].sum())
    rows.append(R("tot", ["Grand Total", "", "", "", "", "", "", amt(td), amt(tc)] + [amt(gtot[l]) for l in gcols]))
    note = f"   (first {x.cap:,} of {len(recs):,} entries shown; Export Excel gives all)" if len(recs) > x.cap else ""
    hdr = [[dict(t=h) for h in ["Ledger Name", "Date", "Party Name", "GSTIN", "Voucher No.", "Bill No.", "Narration"]] + [dict(t="Debit", a="r"), dict(t="Credit", a="r")]
           + [dict(t=nm[l], a="r") for l in gcols]]
    return _base(x, "Expense Register", f"All Profit & Loss expense ledgers  |  {len(recs):,} entries{note}", id="expreg", rows=rows, hdr=hdr,
                 al=["l"] * 7 + ["r"] * (2 + len(gcols)), mw=[300, None, 280, None, None, 170, 300] + [None] * (2 + len(gcols)), path="Expense Register")

# ---------------------------------------------------------- income register screens --
INC_SCREENS = ("increg", "incexc", "increc")

def _inc_res(x):
    """Income Register result for the period of `x`, kept on the tree until the period, mapping, GSTIN master or tolerance changes."""
    T = x.T; gm = T.get("gmaster") or {}; tol = float(T.get("inctol", 1.0))
    sig = (str(x.per[0])[:10], str(x.per[1])[:10], json.dumps(income_mapping(T.get("lmap")), sort_keys=True), hash(tuple(sorted(gm.items()))), len(x.B["lid"]), tol)
    c = T.get("incres")
    if c and c[0] == sig: return c[1]
    res = build_income_report(_v2_entries(x.B), _v2_ledgers(x), T.get("lmap"), x.per[0], x.per[1], gm, tol)
    T["incres"] = (sig, res); return res

def _inc_buttons(cur):
    b = [dict(k="F2", l="Period", a="period"), dict(k="Alt+G", l="Go To", a="goto")]
    for k, l, v in (("Alt+R", "Register", "increg"), ("Alt+X", "Exceptions", "incexc"), ("Alt+C", "Reconciliation", "increc")):
        if v != cur: b.append(dict(k=k, l=l, a="incpage:" + v))
    return b + [dict(k="Alt+S", l="Settings", a="incset"), dict(k="Alt+E", l="Export Excel (all sheets)", a="export"), dict(k="Alt+P", l="Print", a="print"),
                dict(k="Alt+H", l="Gateway", a="home"), dict(k="Esc", l="Back", a="back")]

def _inc_note(x, res):
    n = []
    if (x.T.get("lmap") or {}).get("income") is None: n.append("no income mapping saved yet, suggestions are used (Alt+S Settings)")
    elif res["unmapped"]: n.append(f"{len(res['unmapped'])} new tax-like ledger(s) are not in the saved income mapping")
    rv = int((res["ledgers"]["role"] == "review").sum())
    if rv: n.append(f"{rv} ledger(s) need review and are not counted as output GST")
    return ("   |   " + "; ".join(n)) if n else ""

def _cell(v, col):
    if v is None or (not isinstance(v, str) and pd.isna(v)): return ""
    if isinstance(v, pd.Timestamp): return dstr(v)
    if isinstance(v, (float, np.floating, int, np.integer)) and not isinstance(v, bool): return amt(float(v))
    return str(v)

def scr_increg(x):
    res = _inc_res(x); t = res["table"]
    wall = income_wide(res); w = wall.head(x.cap); vids = t["_vid"].head(x.cap).tolist()
    extra = [c for c in wall.columns if c not in INC_FIXED + INC_TAIL]
    keep = sorted(extra, key=lambda c: -wall[c].abs().sum())[:6]; rest = [c for c in extra if c not in keep]
    if rest:
        w = w.assign(**{"Other ledgers (rest)": w[rest].sum(axis=1, min_count=1)}); wall = wall.assign(**{"Other ledgers (rest)": wall[rest].sum(axis=1, min_count=1)})
    cols = [c for c in INC_FIXED if c not in HEADS or wall[c].notna().any()] + keep + (["Other ledgers (rest)"] if rest else []) + INC_TAIL
    num = set(INC_NUMERIC) | set(keep) | {"Other ledgers (rest)"}
    rows = [R("l", [_cell(v, c) for c, v in zip(cols, r)], f"v:{vid}:0") for r, vid in zip(w[cols].itertuples(index=False, name=None), vids)]
    tot = ["Grand Total"] + [""] * (len(cols) - 1)
    for i, c in enumerate(cols):
        if c in num: tot[i] = amt(float(wall[c].sum()))
    rows.append(R("tot", tot))
    capn = f"   (first {x.cap:,} of {len(t):,} rows shown; Export Excel gives all)" if len(t) > x.cap else ""
    sub = (f"Income ledgers of the Profit & Loss account  |  {len(t):,} entries{capn}  |  GST / TCS: credit positive, credit notes negative; "
           f"other-ledger columns: debit positive{_inc_note(x, res)}")
    mw = {"Income Ledger": 300, "Particulars": 260, "Party Name": 280, "Narration": 300, "GST Ledger Names": 220, "TDS/TCS Ledger Names": 200}
    return _base(x, "Income Register", sub, id="increg", rows=rows, hdr=[[dict(t=c, a="r" if c in num else None) if c in num else dict(t=c) for c in cols]],
                 al=["r" if c in num else "l" for c in cols], mw=[mw.get(c) for c in cols], path="Reports / Income Register", buttons=_inc_buttons("increg"))

def scr_incexc(x):
    res = _inc_res(x); ex = res["exceptions"]
    cnt = ex["Exception Type"].value_counts()
    rows = []
    for r in ex.head(x.cap).to_dict("records"):
        rows.append(R("l", [_cell(r[c], c) for c in EXC_COLS], f"v:{r['_vid']}:0"))
    summ = ", ".join(f"{k} {v:,}" for k, v in cnt.items()) or "none found"
    cap = f"   (first {x.cap:,} of {len(ex):,} shown; Export Excel gives all)" if len(ex) > x.cap else ""
    num = {"Taxable Value", "IGST", "CGST", "SGST/UTGST", "Cess"}
    return _base(x, "Income Register - Exceptions", f"Review items, not findings of default: {summ}{cap}. Invoice checks cover voucher types where most income vouchers carry output GST. "
                 "Enter opens the voucher.", id="incexc", rows=rows, hdr=[[dict(t=c, a="r") if c in num else dict(t=c) for c in EXC_COLS]],
                 al=["r" if c in num else "l" for c in EXC_COLS], mw=[None, None, 260, 260, None, None] + [None] * 5 + [620], path="Reports / Income Register / Exceptions",
                 buttons=_inc_buttons("incexc"))

def scr_increc(x):
    res = _inc_res(x); rows = []; width = 1
    for heading, df in income_reconcile(res):
        width = max(width, len(df.columns))
    for heading, df in income_reconcile(res):
        rows.append(R("n", [heading]))
        rows.append(R("g", [str(c) for c in df.columns] + [""] * (width - len(df.columns))))
        for r in df.itertuples(index=False, name=None):
            rows.append(R("tot" if (isinstance(r[0], str) and r[0] == "Total") else "l",
                          [(_cell(v, "") if i else ("" if v is None else _cell(v, "") if isinstance(v, pd.Timestamp) else str(v))) for i, v in enumerate(r)] + [""] * (width - len(r))))
        rows.append(R("b", [""]))
    return _base(x, "Income Register - Reconciliation", "Every difference column should be 0.00; amounts are always computed from the raw entries", id="increc", rows=rows,
                 hdr=[[dict(t="Check / item")] + [dict(t="", a="r") for _ in range(width - 1)]], al=["l"] + ["r"] * (width - 1), mw=[420] + [None] * (width - 1),
                 path="Reports / Income Register / Reconciliation", buttons=_inc_buttons("increc"))

def build_screen(x, f):
    v, a = f["v"], f["a"]
    if v == "gate": return scr_gate(x)
    if v == "bs": return scr_bs(x)
    if v == "pl": return scr_pl(x)
    if v == "tb": return scr_tb(x)
    if v == "grps": return scr_grps(x)
    if v == "grp": return scr_group(x, a["g"])
    if v == "ledlist": return scr_ledlist(x)
    if v == "lmon": return scr_lmon(x, a["l"])
    if v == "lvch": return (scr_lcol if getattr(x, "lview", "std") == "col" else scr_lvch)(x, a["l"], a["m"])
    if v == "vch": return scr_vch(x, a["v"])
    if v == "daybook": return scr_daybook(x)
    if v == "dbm": return scr_dbm(x, a["m"])
    if v == "expreg": return scr_expreg(x)
    if v == "reports": return scr_reports(x)
    if v == "increg": return scr_increg(x)
    if v == "incexc": return scr_incexc(x)
    if v == "increc": return scr_increc(x)
    return scr_gate(x)

NUM_RE = re.compile(r"^(\(-\))?(\d[\d,]*\.\d{2})( Dr| Cr)?$")

def to_xlsx(scr):
    from openpyxl import Workbook
    from openpyxl.styles import Font, Alignment, PatternFill, Border, Side
    from openpyxl.utils import get_column_letter
    wb = Workbook(); ws = wb.active; ws.title = (scr.get("title") or "Report")[:31].replace(":", "-").replace("/", "-")
    ws.append([scr.get("title", "")]); ws.append([scr.get("sub", "")]); ws.append([f"{scr.get('company', '')}   |   {scr.get('period', '')}"]); ws.append([])
    ws["A1"].font = Font(bold=True, size=14, color="14507E"); ws["A2"].font = Font(italic=True); ws["A3"].font = Font(color="445566")
    hfill = PatternFill("solid", fgColor="E6EFF7"); thin = Side(style="thin", color="556677"); dbl = Side(style="double", color="556677")
    F = {b: Font(bold=b) for b in (False, True)}; AL = {a_: Alignment(horizontal=a_) for a_ in ("left", "right")}
    TOPB = Border(top=thin, bottom=dbl)
    def put(r, vals, al, bold=False, top=False, ind=0):
        for c, v in enumerate(vals, 1):
            right = (al[c - 1] if c - 1 < len(al) else "l") == "r"; num = fmt = None
            if right and isinstance(v, str) and v:
                m = NUM_RE.match(v.strip())
                if m:
                    num = float(m.group(2).replace(",", "")) * (-1 if m.group(1) else 1)
                    fmt = '#,##0.00;[Red]-#,##0.00' + (' "Dr"' if m.group(3) == " Dr" else ' "Cr"' if m.group(3) == " Cr" else "")
            cell = ws.cell(row=r, column=c, value=num if num is not None else (v if v != "" else None))
            if fmt: cell.number_format = fmt
            if bold: cell.font = F[True]
            cell.alignment = Alignment(horizontal="right", indent=0) if right else (Alignment(horizontal="left", indent=ind) if (ind and c == 1) else AL["left"])
            if top: cell.border = TOPB
    r = 5
    if scr.get("kind") == "two":
        heads = scr["heads"]; al = ["l", "r", "l", "r"]; hdr_end = 6
        for c, h in enumerate([heads[0], "Amount", heads[1], "Amount"], 1):
            cell = ws.cell(row=r, column=c, value=h); cell.font = Font(bold=True, color="14507E"); cell.fill = hfill; cell.alignment = AL["right" if al[c - 1] == "r" else "left"]
        r += 1
        for a_, b_ in zip(scr["left"], scr["right"]):
            put(r, [*a_["c"], *b_["c"]], al, bold=a_["t"] in ("g", "tot") or b_["t"] in ("g", "tot"), top=a_["t"] == "tot"); r += 1
        ncol = 4
    else:
        ncol = len(scr["al"]); al = scr["al"]; busy = {}                     # busy[(row, col)] -> covered by an earlier row-span
        for hr in scr.get("hdr", []):
            c = 1
            for h in hr:
                while (r, c) in busy: c += 1
                cell = ws.cell(row=r, column=c, value=h["t"]); cell.font = Font(bold=True, color="14507E"); cell.fill = hfill
                cell.alignment = Alignment(horizontal="right" if h.get("a") == "r" else "left", vertical="center")
                rs, cs = h.get("r", 1), h.get("s", 1)
                if rs > 1 or cs > 1:
                    ws.merge_cells(start_row=r, start_column=c, end_row=r + rs - 1, end_column=c + cs - 1)
                    for dr_ in range(rs):
                        for dc_ in range(cs): busy[(r + dr_, c + dc_)] = 1
                c += cs
            r += 1
        hdr_end = r
        for row in scr["rows"]:
            if row["t"] == "b": r += 1; continue
            if row["t"] == "n":
                ws.cell(row=r, column=1, value=row["c"][0].strip()).font = Font(italic=True); r += 1; continue
            put(r, row["c"], al, bold=row["t"] in ("g", "tot"), top=row["t"] == "tot", ind=row.get("lv", 0)); r += 1
    ws.freeze_panes = ws.cell(row=hdr_end, column=1)
    for c in range(1, ncol + 1):
        mx = max((len(str(ws.cell(row=q, column=c).value or "")) for q in range(5, min(ws.max_row, 300) + 1)), default=10)
        ws.column_dimensions[get_column_letter(c)].width = min(max(12, mx + 2), 70)
    bio = io.BytesIO(); wb.save(bio); return bio.getvalue()

# ---------------------------------------------------------------- streamlit --
import streamlit as st
import streamlit.components.v1 as components

HTML = r'''<!doctype html><html><head><meta charset="utf-8"><style>
*{box-sizing:border-box}html,body{height:100%}
body{margin:0;font:13.5px/1.35 "Segoe UI",Arial,sans-serif;background:#d7e0e8;color:#12283a;user-select:none;outline:none}
#top{background:#17496f;color:#fff;display:flex;align-items:center;height:30px;padding:0 12px;gap:20px}
#top b{font-size:15px;letter-spacing:.4px;margin-right:10px}#top b i{font-style:normal;color:#ffd966}
#top span{font-size:12px;cursor:pointer;opacity:.92}#top span:hover{text-decoration:underline}#top u{text-decoration:underline}
#wrap{display:flex;height:calc(100% - 30px)}
#rep{flex:1;display:flex;flex-direction:column;margin:8px 0 8px 8px;background:#fff;border:1px solid #8ea5b9;min-width:0}
#rh{background:#e6eff7;border-bottom:1px solid #8ea5b9;padding:6px 12px;display:flex;justify-content:space-between;align-items:flex-start;gap:10px}
#ttl{font-weight:700;font-size:16px;color:#14507e}#sub{font-size:12px;color:#456}#co{font-size:12px;color:#456;text-align:right}
#fnd{display:inline-block;background:#fff3c4;border:1px solid #d9b94c;padding:0 6px;margin-left:8px;font-size:12px}
#bd{flex:1;overflow:auto;position:relative}
table{border-collapse:collapse;width:100%}
th{position:sticky;top:0;background:#f3f7fb;border-bottom:1px solid #8ea5b9;padding:4px 8px;font-weight:600;font-style:italic;color:#14507e;white-space:nowrap}
th.r,td.r{text-align:right}td{padding:2px 8px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:520px}td.r{font-variant-numeric:tabular-nums}
tr.g td{font-weight:700}tr.tot td{font-weight:700;border-top:1px solid #567;border-bottom:3px double #567;background:#f7fafc}
tr.n td{font-style:italic;color:#334;padding:3px 10px;white-space:normal;max-width:none}tr.mt td{background:#fff8d6}
tr.sel td{background:#ffd966!important;color:#000}tr.l,tr.g,tr.m{cursor:pointer}tr.l:hover td,tr.g:hover td{background:#fff3c4}
#two{display:flex;height:100%}.pane{flex:1;overflow:auto;border-right:1px solid #8ea5b9;min-width:0}.pane:last-child{border-right:0}
#menu{width:380px;margin:40px auto;border:1px solid #8ea5b9;background:#f7fafc}
#menu h4{margin:0;background:#17496f;color:#fff;text-align:center;padding:6px;font-weight:600}
#menu .it{padding:6px 24px;font-size:15px;cursor:pointer}#menu .it.sel{background:#ffd966}
#btns{width:178px;margin:8px;background:#e3ebf2;border:1px solid #8ea5b9;padding:6px;overflow:auto}
.bt{display:block;width:100%;text-align:left;margin-bottom:4px;background:#f7fafc;border:1px solid #a9bccd;padding:4px 8px;font:12.5px "Segoe UI",Arial;cursor:pointer;color:#12283a}
.bt:hover{background:#ffeaa0}.bt b{display:inline-block;min-width:44px;color:#14507e}
#mod{position:fixed;inset:0;background:rgba(10,30,50,.35);display:none;align-items:flex-start;justify-content:center;padding-top:70px;z-index:9}
#mb{background:#f7fafc;border:1px solid #14507e;min-width:380px;max-width:640px;box-shadow:0 8px 30px rgba(0,0,0,.35)}
#mb h4{margin:0;background:#17496f;color:#fff;padding:6px 12px;font-weight:600}#mc{padding:12px}
#mc label{display:block;margin:6px 0}#mc input[type=text],#mc input[type=date]{font:14px Arial;padding:4px 6px;border:1px solid #8ea5b9}
#mc input[type=text]{width:100%}#gl{max-height:300px;overflow:auto;margin-top:8px;border:1px solid #c5d3df;background:#fff}
#gl div{padding:3px 8px;cursor:pointer;font-size:13px}#gl div.sel{background:#ffd966}#gl small{color:#678;margin-left:6px}
.ok{margin-top:10px;padding:4px 18px;font:13px Arial;cursor:pointer}
#ft{border-top:1px solid #c5d3df;background:#f3f7fb;font-size:11px;color:#678;padding:2px 10px}
</style></head><body tabindex="0">
<div id="top"><b>Tally<i>-style</i> Books</b><span data-a="goto"><u>G</u>: Go To</span><span data-a="export"><u>E</u>: Export (Excel)</span><span data-a="print"><u>P</u>: Print</span><span data-a="home"><u>H</u>: Gateway</span><span id="cmp" style="margin-left:auto;opacity:.8"></span></div>
<div id="wrap"><div id="rep"><div id="rh"><div><div id="ttl"></div><div id="sub"></div></div><div id="co"></div></div><div id="bd"></div><div id="ft">type to find · ↑↓ move · Enter open · Esc back · Alt+F2 ledger period · Ctrl+H columnar view</div></div><div id="btns"></div></div>
<div id="mod"><div id="mb"><h4 id="mt"></h4><div id="mc"></div></div></div>
<script>
var A=null,S={fid:null,sel:[0,0],side:0,find:'',modal:null,gi:0,gl:[]},seq=0;
var $=function(i){return document.getElementById(i)};
function esc(s){return String(s==null?'':s).replace(/[&<>"]/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;'}[c]})}
function post(t,d){window.parent.postMessage(Object.assign({isStreamlitMessage:true,type:t},d||{}),'*')}
function emit(type,extra){post('streamlit:setComponentValue',{value:Object.assign({seq:Date.now()*1000+(++seq%1000),type:type,sel:S.sel.slice(),side:S.side},extra||{}),dataType:'json'})}
function scr(){return A&&A.screen}
function rowsOf(sd){var s=scr();if(!s)return[];if(s.kind==='two')return sd?s.right:s.left;return s.rows||[]}
function selb(r){return r&&(r.t==='g'||r.t==='l'||r.t==='m'||(r.t==='tot'&&r.k))}
function first(sd){var r=rowsOf(sd);for(var i=0;i<r.length;i++)if(selb(r[i]))return i;return -1}
function isMatch(r){return !S.find||(r.c&&String(r.c[0]).toLowerCase().indexOf(S.find.toLowerCase())>=0)}
function move(d){var r=rowsOf(S.side),i=S.sel[S.side],n=i;
 for(var k=i+d;k>=0&&k<r.length;k+=d){if(selb(r[k])&&isMatch(r[k])){n=k;break}}
 if(n!==i){S.sel[S.side]=n;draw(true)}}
function jump(t){var r=rowsOf(S.side);var i=t<0?first(S.side):(function(){for(var k=r.length-1;k>=0;k--)if(selb(r[k]))return k;return -1})();if(i>=0){S.sel[S.side]=i;draw(true)}}
function page(d){var r=rowsOf(S.side),i=S.sel[S.side],c=0,n=i;for(var k=i+d;k>=0&&k<r.length&&c<14;k+=d){if(selb(r[k])){n=k;c++}}S.sel[S.side]=n;draw(true)}
function drill(){var r=rowsOf(S.side)[S.sel[S.side]];if(r&&r.k)emit('drill',{key:r.k})}
function findFirst(){var r=rowsOf(S.side);for(var k=0;k<r.length;k++)if(selb(r[k])&&isMatch(r[k])){S.sel[S.side]=k;break}}
function rowHTML(r,i,sd,al,nc,cur,mw){mw=mw||[];
 if(r.t==='b')return'<tr class="b"><td colspan="'+nc+'">&nbsp;</td></tr>';
 if(r.t==='n')return'<tr class="n"><td colspan="'+nc+'">'+esc(r.c[0])+'</td></tr>';
 var cl=r.t+(cur?' sel':'')+(S.find&&isMatch(r)?' mt':'');
 return'<tr class="'+cl+'" data-i="'+i+'" data-s="'+sd+'">'+r.c.map(function(x,j){var st=(j===0&&r.lv?'padding-left:'+(8+r.lv*16)+'px;':'')+(mw[j]?'max-width:'+mw[j]+'px;':'');return'<td class="'+(al[j]||'l')+'"'+(st?' style="'+st+'"':'')+' title="'+esc(x)+'">'+esc(x)+'</td>'}).join('')+'</tr>'}
function hdrHTML(h){return(h||[]).map(function(r){return'<tr>'+r.map(function(c){return'<th colspan="'+(c.s||1)+'" rowspan="'+(c.r||1)+'" class="'+(c.a||'l')+'">'+esc(c.t)+'</th>'}).join('')+'</tr>'}).join('')}
function draw(keep){var s=scr();if(!s)return;
 $('ttl').textContent=s.title||'';$('sub').textContent=s.sub||'';$('co').innerHTML=esc(s.company||'')+'<br>'+esc(s.period||'');
 $('cmp').textContent=s.path||'';
 var h='';
 if(s.kind==='menu'){h='<div id="menu"><h4>'+esc(s.title)+'</h4>'+s.rows.map(function(r,i){return'<div class="it'+(i===S.sel[0]?' sel':'')+'" data-i="'+i+'" data-s="0">'+esc(r.c[0])+'</div>'}).join('')+'</div>'}
 else if(s.kind==='two'){h='<div id="two">'+[0,1].map(function(sd){var rs=sd?s.right:s.left;return'<div class="pane"><table><thead>'+hdrHTML([[{t:s.heads[sd],a:'l'},{t:s.heads2[sd],a:'r'}]])+'</thead><tbody>'+rs.map(function(r,i){return rowHTML(r,i,sd,['l','r'],2,sd===S.side&&i===S.sel[sd])}).join('')+'</tbody></table></div>'}).join('')+'</div>'}
 else{var al=s.al||[],nc=al.length;h='<table><thead>'+hdrHTML(s.hdr)+'</thead><tbody>'+(s.rows||[]).map(function(r,i){return rowHTML(r,i,0,al,nc,i===S.sel[0],s.mw)}).join('')+'</tbody></table>'}
 var t=$('bd').scrollTop,l=$('bd').scrollLeft;$('bd').innerHTML=h+(S.find?'':'')+'';
 if(S.find){$('sub').innerHTML=esc(s.sub||'')+'<span id="fnd">Find: '+esc(S.find)+'</span>'}
 var panes=$('bd').querySelectorAll('.pane');
 var el=$('bd').querySelector('tr.sel,.it.sel');
 if(keep){$('bd').scrollTop=t;$('bd').scrollLeft=l}
 if(el){var c=el.closest('.pane')||$('bd');var cr=c.getBoundingClientRect(),er=el.getBoundingClientRect();if(er.top<cr.top+30)c.scrollTop-=cr.top+40-er.top;else if(er.bottom>cr.bottom)c.scrollTop+=er.bottom-cr.bottom+8}
 $('btns').innerHTML=(s.buttons||[]).map(function(b){return'<button class="bt" data-a="'+b.a+'"><b>'+esc(b.k)+'</b>'+esc(b.l)+'</button>'}).join('');}
function render(a){A=a;var s=a.screen;
 if(S.fid!==s.fid){S.fid=s.fid;S.find='';S.side=s.side||0;S.sel=(s.sel||[null,null]).slice();for(var k=0;k<2;k++){if(S.sel[k]==null||S.sel[k]<0)S.sel[k]=first(k)}}
 else{for(var k=0;k<2;k++){var r=rowsOf(k);if(S.sel[k]>=r.length||!selb(r[S.sel[k]]))S.sel[k]=first(k)}}
 draw(false);post('streamlit:setFrameHeight',{height:Math.max(560,(window.parent.innerHeight||800)-40)});document.body.focus()}
function act(a){
 if(a==='period')openPeriod();else if(a==='goto')openGoto();else if(a==='cfg')openCfg();
 else if(a==='export')emit('act',{name:'xlsx'});else if(a==='lperiod')(scr().lper?openPeriod(true):openPeriod(false));else if(a==='view')emit('act',{name:'view'});else if(a==='print')window.print();else if(a==='home')emit('home');
 else if(a==='back')emit('back');else emit('act',{name:a})}
function showModal(t,h,ttl){S.modal=t;$('mt').textContent=ttl||({period:'Change Period',goto:'Go To',cfg:'Configuration'})[t];$('mc').innerHTML=h;$('mod').style.display='flex'}
function closeModal(){S.modal=null;$('mod').style.display='none';document.body.focus()}
S.led=false;function openPeriod(led){S.led=!!led;var p=scr().pr||{};showModal('period','<label>From <input type="date" id="pf" value="'+esc(p.f)+'" min="'+esc(p.min)+'" max="'+esc(p.max)+'"></label><label>To &nbsp;&nbsp;&nbsp;<input type="date" id="pt" value="'+esc(p.t)+'" min="'+esc(p.min)+'" max="'+esc(p.max)+'"></label><button class="ok" id="pok">Accept</button>'+(led?' <button class="ok" id="prs">Use company period</button>':''),led?'Ledger Period (this ledger only)':'Change Period');$('pok').onclick=okPeriod;if(led)$('prs').onclick=function(){closeModal();emit('period',{reset:true,ledger:true})};$('pf').focus()}
function okPeriod(){var f=$('pf').value,t=$('pt').value;if(f&&t&&f<=t){closeModal();emit('period',{from:f,to:t,ledger:S.led})}}
function openCfg(){var o=scr().cfgopts||[];showModal('cfg',o.map(function(x){return'<label><input type="checkbox" data-id="'+x.id+'"'+(x.v?' checked':'')+'> '+esc(x.l)+'</label>'}).join('')+'<button class="ok" id="cok">Accept</button>');$('cok').onclick=okCfg}
function okCfg(){var c={};$('mc').querySelectorAll('input[type=checkbox]').forEach(function(i){c[i.dataset.id]=i.checked});closeModal();emit('cfg',{cfg:c})}
function openGoto(){showModal('goto','<input type="text" id="gq" placeholder="Type ledger or group name…" autocomplete="off"><div id="gl"></div>');S.gi=0;fillGoto();$('gq').focus();$('gq').oninput=function(){S.gi=0;fillGoto()}}
function fillGoto(){var q=$('gq').value.toLowerCase().split(/\s+/).filter(Boolean),L=(A.goto||[]),o=[];
 for(var i=0;i<L.length&&o.length<60;i++){var n=L[i].n.toLowerCase(),ok=true;for(var j=0;j<q.length;j++)if(n.indexOf(q[j])<0){ok=false;break}if(ok)o.push(L[i])}
 S.gl=o;$('gl').innerHTML=o.map(function(x,i){return'<div data-i="'+i+'" class="'+(i===S.gi?'sel':'')+'">'+esc(x.n)+'<small>'+esc(x.g)+'</small></div>'}).join('');var e=$('gl').querySelector('.sel');if(e)e.scrollIntoView({block:'nearest'})}
function gotoPick(i){var x=S.gl[i];if(x){closeModal();emit('goto',{key:x.k})}}
function modalKey(e){var k=e.key;
 if(k==='Escape'){closeModal();e.preventDefault();return}
 if(S.modal==='goto'){if(k==='ArrowDown'){S.gi=Math.min(S.gi+1,S.gl.length-1);fillGoto();e.preventDefault()}else if(k==='ArrowUp'){S.gi=Math.max(S.gi-1,0);fillGoto();e.preventDefault()}else if(k==='Enter'){gotoPick(S.gi);e.preventDefault()}}
 else if(k==='Enter'){if(S.modal==='period')okPeriod();else okCfg();e.preventDefault()}}
document.addEventListener('keydown',function(e){
 if(S.modal){modalKey(e);return}
 var k=e.key,s=scr();if(!s)return;var h=true;
 if(e.altKey&&!e.ctrlKey){var l=k.toLowerCase();if(k==='F2')act('lperiod');else if(l==='g')act('goto');else if(l==='e')act('export');else if(l==='p')act('print');else if(l==='h')act('home');else{var bb=(s.buttons||[]).filter(function(b){return String(b.k).toLowerCase()==='alt+'+l});if(bb.length)act(bb[0].a);else h=false}}
 else if(e.ctrlKey&&!e.altKey&&k.toLowerCase()==='h'){if(s.id==='lvch'||s.id==='lmon')act('view');else h=false}
 else if(k==='F2')act('period');else if(k==='F12')act('cfg');
 else if(k==='ArrowDown')move(1);else if(k==='ArrowUp')move(-1);
 else if(k==='ArrowRight'||k==='ArrowLeft'){if(s.kind==='two'){var o=k==='ArrowRight'?1:0;if(rowsOf(o).length&&first(o)>=0){S.side=o;if(!selb(rowsOf(o)[S.sel[o]]))S.sel[o]=first(o);draw(true)}}else h=false}
 else if(k==='Home')jump(-1);else if(k==='End')jump(1);
 else if(k==='PageDown'){if(s.id==='vch')emit('act',{name:'next'});else page(1)}
 else if(k==='PageUp'){if(s.id==='vch')emit('act',{name:'prev'});else page(-1)}
 else if(k==='Enter')drill();
 else if(k==='Escape'){if(S.find){S.find='';draw(true)}else emit('back')}
 else if(k==='Backspace'){if(S.find){S.find=S.find.slice(0,-1);findFirst();draw(true)}else emit('back')}
 else if(k.length===1&&!e.ctrlKey&&!e.metaKey){S.find+=k;findFirst();draw(true)}
 else h=false;
 if(h)e.preventDefault()});
document.addEventListener('click',function(e){var t=e.target;
 var b=t.closest('[data-a]');if(b&&!t.closest('#mod')){act(b.dataset.a);return}
 var r=t.closest('tr[data-i],.it[data-i]');
 if(r&&!t.closest('#mod')){var sd=+r.dataset.s,i=+r.dataset.i;if(selb(rowsOf(sd)[i])){S.side=sd;S.sel[sd]=i;draw(true)}}
 var g=t.closest('#gl div');if(g)gotoPick(+g.dataset.i);document.body.focus()});
document.addEventListener('dblclick',function(e){if(e.target.closest('tr[data-i],.it[data-i]')&&!S.modal)drill()});
window.addEventListener('message',function(e){if(e.data&&e.data.type==='streamlit:render')render(e.data.args)});
post('streamlit:componentReady',{apiVersion:1});
</script></body></html>
'''
COMP_DIR = os.path.join(APP_DIR, "_tally_component")
os.makedirs(COMP_DIR, exist_ok=True)
_fp = os.path.join(COMP_DIR, "index.html")
if not os.path.exists(_fp) or open(_fp, encoding="utf-8").read() != HTML:
    open(_fp, "w", encoding="utf-8").write(HTML)
tally_ui = components.declare_component("tally_ui", path=COMP_DIR)
def _init_master(S, B):
    zoho = B.get("fmt") == "Zoho Books"
    fp = os.path.join(APP_DIR, "group_master_zoho.csv" if zoho else "group_master.csv")
    base = B["master_hint"] if (zoho and B.get("master_hint") is not None) else default_master()
    m = base
    if os.path.exists(fp):
        try:
            saved = pd.read_csv(fp).fillna("")
            m = pd.concat([saved, base[~base["Group"].isin(saved["Group"])]], ignore_index=True) if zoho else saved
        except Exception: pass
    S["master"], S["master_fp"], S["mfmt"], S["tree"] = m, fp, B.get("fmt"), None
    if B.get("company") and S["company"] in ("", "Company Books"): S["company"] = B["company"].title()

def _autodetect():
    led = tbf = None
    for p in glob.glob(os.path.join(APP_DIR, "*.xls*")) + glob.glob(os.path.join(APP_DIR, "*.csv")):
        n = os.path.basename(p).lower()
        if ("ledger" in n or "general" in n) and led is None: led = p
        elif ("tb" in n or "trial" in n) and tbf is None: tbf = p
    return led, tbf

@st.cache_resource(show_spinner=False)
def _books(led, tb): return load_books(led, tb)

def _css():
    st.markdown("""<style>header,footer,#MainMenu{display:none!important}.block-container{padding:0!important;max-width:100%!important}
    iframe{border:0!important}
    div[data-testid="stDownloadButton"]{position:fixed;top:2px;right:300px;z-index:1000;width:auto}
    div[data-testid="stDownloadButton"] button{min-height:26px;padding:0 14px;background:#ffd966;color:#12283a;border:1px solid #b8860b;border-radius:2px}</style>""", unsafe_allow_html=True)

def _push(S, v, a=None):
    S["uid"] += 1; S["nav"].append(dict(v=v, a=a or {}, sel=None, side=0, fid=S["uid"]))

def _open_key(S, k):
    t, _, r = k.partition(":")
    if t == "g": _push(S, "grp", dict(g=r))
    elif t == "l": _push(S, "lmon", dict(l=int(r)))
    elif t == "m": i, m = r.split(":"); _push(S, "lvch", dict(l=int(i), m=m))
    elif t == "dm": _push(S, "dbm", dict(m=r))
    elif t == "v":
        p = r.split(":"); sib = [int(q["k"].split(":")[1]) for q in S.get("rows", []) if (q.get("k") or "").startswith("v:")]
        _push(S, "vch", dict(v=int(p[0]), sib=sib))
    elif t == "go":
        if r in ("master", "expv2", "incset"): S["mode"] = r
        elif r == "gate": S["nav"] = [S["nav"][0]]
        else: _push(S, r)

def _swap(S, v):
    """Replace the current screen (Income Register pages are tabs of one report: Esc still goes back to the Reports list)."""
    S["uid"] += 1; S["nav"][-1] = dict(v=v, a={}, sel=None, side=0, fid=S["uid"])

def _handle(S, ev):
    top = S["nav"][-1]; top["sel"] = ev.get("sel"); top["side"] = ev.get("side", 0); ty = ev["type"]
    if not (ty == "act" and ev.get("name") == "xlsx"): S["xl"] = None
    if ty in ("drill", "goto"): S["rows"] = S.get("cur_rows", []); _open_key(S, ev["key"])
    elif ty == "back":
        if len(S["nav"]) > 1: S["nav"].pop()
    elif ty == "home": S["nav"] = [S["nav"][0]]
    elif ty == "period":
        lid = top["a"].get("l") if top["v"] in ("lmon", "lvch") else None
        if ev.get("ledger") and lid is not None:
            if ev.get("reset"): S["lper"].pop(lid, None)
            else: S["lper"][lid] = (pd.Timestamp(ev["from"]), pd.Timestamp(ev["to"]))
            if top["v"] == "lvch": top["a"]["m"] = "all"      # show the whole ledger period, not just the month opened earlier
        elif not ev.get("reset"): S["per"] = (pd.Timestamp(ev["from"]), pd.Timestamp(ev["to"]))
    elif ty == "cfg": S["cfg"].update(ev["cfg"])
    elif ty == "act" and ev.get("name") == "view": S["lview"] = "col" if S["lview"] == "std" else "std"
    elif ty == "act" and ev.get("name") == "xlsx": S["want_xl"] = True
    elif ty == "act" and str(ev.get("name", "")).startswith("incpage:"): _swap(S, ev["name"].split(":", 1)[1])
    elif ty == "act" and ev.get("name") == "incset": S["mode"] = "incset"
    elif ty == "act" and top["v"] == "vch":
        sib = top["a"].get("sib", []); cur = top["a"]["v"]
        if cur in sib:
            j = sib.index(cur) + (1 if ev["name"] == "next" else -1)
            if 0 <= j < len(sib): top["a"]["v"] = sib[j]

def _master_editor(S, B):
    st.markdown("### Group Master — where each Tally group sits (Under)")
    st.caption("Your files list only each ledger's own group, not the parent hierarchy. The default placement below follows Schedule III naming "
               "(GH/SH/SSH). Change **Under** to move a group; leave **Under** blank to make it a primary group (then set Statement BS/PL and Side L/A/E/I).")
    m = S["master"].copy()
    names = sorted(set(m["Group"]) | set(B["group"]))
    ed = st.data_editor(m, num_rows="dynamic", use_container_width=True, height=520, key="mst",
        column_config=dict(Under=st.column_config.SelectboxColumn(options=[""] + names), Statement=st.column_config.SelectboxColumn(options=["", "BS", "PL"]),
                           Side=st.column_config.SelectboxColumn(options=["", "L", "A", "E", "I"])))
    c1, c2, c3 = st.columns(3)
    if c1.button("Save and open Books", type="primary"):
        S["master"] = ed; S["tree"] = None
        try: ed.to_csv(S["master_fp"], index=False)
        except Exception: pass
        S["mode"] = "books"; st.rerun()
    if c2.button("Reset to default"):
        S["master"] = B["master_hint"] if (B.get("fmt") == "Zoho Books" and B.get("master_hint") is not None) else default_master(); S["tree"] = None; st.rerun()
    if c3.button("Back without saving"): S["mode"] = "books"; st.rerun()
    st.download_button("Download group_master.csv", ed.to_csv(index=False), "group_master.csv", "text/csv")
    T = build_tree(ed, B); un = [g for g in T["direct"] if g not in ed["Group"].values]
    if un: st.warning(f"{len(un)} group(s) not in the master yet, they will appear under 'Unclassified'.")

# --------------------------------------------------------- expense report v2 --
MAP_DIR = os.path.join(APP_DIR, "ledger_maps")
V2_SCREEN_ROWS = 2000

def _map_path(company):
    return os.path.join(MAP_DIR, (re.sub(r"[^\w]+", "_", company.lower()).strip("_") or "company") + ".json")

def _load_mapping(company):
    try:
        with open(_map_path(company), encoding="utf-8") as f: return json.load(f)
    except (OSError, ValueError): return None

def _set_mapping(S, m):
    """Use `m` from now on (all reports) and try to keep it on disk."""
    S["lmap"] = m; S["mapver"] += 1; S["tree"] = None; S["cache"] = None; S["xl"] = None
    try:
        os.makedirs(MAP_DIR, exist_ok=True)
        with open(_map_path(S["company"]), "w", encoding="utf-8") as f: json.dump(m, f, indent=1, ensure_ascii=False)
    except OSError:
        st.session_state["v2msg"] = "The mapping could not be written to disk. Download it to keep it."

def _read_gstin_master(f):
    df = pd.read_excel(f, dtype=str) if f.name.lower().endswith((".xlsx", ".xls")) else pd.read_csv(f, dtype=str)
    cols = {_norm(c): c for c in df.columns}
    if "ledger name" not in cols or "gstin" not in cols: raise ValueError("the file needs the columns 'Ledger Name' and 'GSTIN'")
    good, bad = {}, []
    for n, g in zip(df[cols["ledger name"]].fillna(""), df[cols["gstin"]].fillna("")):
        n, g = str(n).strip(), str(g).strip().upper()
        if not n or not g: continue
        if _GSTIN.fullmatch(g): good[n] = g
        else: bad.append(f"{n}: {g}")
    return good, bad

def _v2_entries(B):
    """Entries frame for the registers (built once per session and kept on the books dict; not part of the .tally_cache file)."""
    if "_v2e" not in B:
        nm = np.array(B["names"], dtype=object)
        B["_v2e"] = pd.DataFrame(dict(vid=B["vid"], ledger=nm[B["lid"]], date=B["date"], vtype=B["vtype"], vno=B["vno"], narr=B["narr"], bill=B["bill"],
                                      dr=B["dr"], cr=B["cr"]))
    return B["_v2e"]

def _gstin_form(S, ledgers, key):
    """Party GSTIN master: one store (S["gmaster"]) for every register."""
    st.caption("Your exports carry GSTIN only in ledger info or names. Upload a master to fill in the rest. An uploaded GSTIN replaces the one in the books. "
               "Where neither has a GSTIN the column stays blank.")
    missing = ledgers.loc[ledgers["party"] & (ledgers["gstin"] == ""), "name"]
    st.download_button(f"Download template ({len(missing):,} party ledgers without GSTIN)",
                       pd.DataFrame({"Ledger Name": missing, "GSTIN": ""}).to_csv(index=False).encode("utf-8-sig"), "party_gstin_master.csv", "text/csv", key=key + "dl")
    up = st.file_uploader("Party GSTIN master (Ledger Name, GSTIN)", type=["csv", "xlsx", "xls"], key=key)
    if up:
        try:
            good, bad = _read_gstin_master(up)
            S["gmaster"] = good; S["cache"] = None; st.success(f"{len(good):,} GSTINs loaded.")
            if bad: st.warning(f"{len(bad)} row(s) ignored, not a valid GSTIN: " + "; ".join(bad[:10]))
        except Exception as ex:
            st.error(f"Could not read the file: {ex}")
    elif S.get("gmaster"):
        st.info(f"{len(S['gmaster']):,} GSTINs from the last upload are in use.")

def _mapping_upload(S, key):
    up = st.file_uploader("Load a mapping file (.json) saved earlier", type=["json"], key=key)
    if up and st.button("Use this file", key=key + "go"):
        try:
            m = json.load(up)
            if not isinstance(m, dict) or not isinstance(m.get("tax"), dict): raise ValueError("not a ledger mapping file")
            _set_mapping(S, m); st.rerun()
        except (ValueError, UnicodeDecodeError) as ex:
            st.error(f"Could not read the mapping: {ex}")

def _vgrid(res, vid):
    r = res["entries_fy"]; r = r[r["vid"] == vid]
    if len(r):
        st.markdown(f"**{r['vtype'].iloc[0]} {r['vno'].iloc[0]}** — {r['date'].iloc[0]:%d-%b-%Y}")
        st.dataframe(voucher_lines(res, vid), hide_index=True, use_container_width=True,
                     column_config={c: st.column_config.NumberColumn(format="%.2f") for c in ("Debit", "Credit")})

def _pick_row(df, key, height=380, fmt=None):
    """Dataframe with single-row selection; returns the selected row (Series) or None."""
    cfg = {c: st.column_config.NumberColumn(format="%.2f") for c in df.columns if df[c].dtype.kind == "f"}
    for c in df.columns:
        if str(df[c].dtype).startswith("datetime"): cfg[c] = st.column_config.DateColumn(format="DD-MMM-YYYY")
    ev = st.dataframe(df.drop(columns=[c for c in df.columns if c.startswith("_")]), hide_index=True, use_container_width=True, height=height, column_config=cfg,
                      on_select="rerun", selection_mode="single-row", key=key)
    return df.iloc[ev.selection.rows[0]] if ev.selection.rows else None

def _expense_v2_screen(S, B, T):
    st.markdown("""<style>.block-container{padding:14px 22px!important}
    div[data-testid="stDownloadButton"]{position:static!important}</style>""", unsafe_allow_html=True)
    x = Ctx(B, T, (S["per"][0], S["per"][1], S["fy"][0], S["fy"][1]), S["cfg"], S["company"])
    ledgers = _v2_ledgers(x)
    led, unmapped = resolve(ledgers, S["lmap"])
    h1, h2 = st.columns([5, 1])
    h1.markdown(f"### Expense Report v2 — {S['company']}")
    if h2.button("Back to Gateway", use_container_width=True):
        S["mode"] = "books"; S["nav"] = [S["nav"][0]]; st.rerun()
    if st.session_state.get("v2msg"): st.warning(st.session_state.pop("v2msg"))
    if S["lmap"] is None or not S["lmap"].get("tax"):
        st.warning("No ledger mapping is saved for this company yet. The suggestions are being used: check the **Ledger mapping** tab and save it.")
    elif unmapped:
        st.warning(f"{len(unmapped)} new tax-like ledger(s) are not in your saved mapping (suggestions are used): " + ", ".join(unmapped[:15])
                   + (" …" if len(unmapped) > 15 else ""))
    review = led.loc[led["role"] == "review", "name"].tolist()
    if review:
        st.warning(f"{len(review)} ledger(s) need review and are not counted as input GST or TDS payable: " + ", ".join(review[:15]))
    tab_rep, tab_exc, tab_tds, tab_unl, tab_map, tab_gst, tab_rec = st.tabs(
        ["Report", "Exceptions", "TDS review", "Unlinked TDS", "Ledger mapping", "Party GSTIN", "Reconciliation"])

    with tab_map: _v2_mapping_tab(S, led)

    with tab_gst: _gstin_form(S, ledgers, "v2gst")

    rules = rules_frame(S["lmap"])
    with tab_rep:
        c1, c2, c3, c4 = st.columns([1, 1, 1, 1])
        lo, hi = S["fy"][0].date(), S["fy"][1].date()
        d_from = c1.date_input("From", S["per"][0].date(), min_value=lo, max_value=hi, format="DD-MM-YYYY", key="v2from")
        d_to = c2.date_input("To", S["per"][1].date(), min_value=lo, max_value=hi, format="DD-MM-YYYY", key="v2to")
        gtol = c3.number_input("GST tolerance (Rs)", 0.0, 1000.0, 1.0, 0.5, key="v2gtol", help="Used for CGST vs SGST in the exceptions")
        ttol = c4.number_input("TDS tolerance (Rs)", 0.0, 1000.0, 1.0, 0.5, key="v2ttol", help="Used to fit a TDS entry to an expense amount and for short deduction")
        only = st.multiselect("Show only these expense ledgers (screen only)", sorted(led.loc[led["selected"], "name"], key=str.lower), key="v2only")
        sig = (str(d_from), str(d_to), S["mapver"], T["ver"], hash(tuple(sorted((S.get("gmaster") or {}).items()))), len(B["lid"]), gtol, ttol,
               json.dumps(rules_to_json(rules), sort_keys=True))
        if st.button("Run report", type="primary"):
            if d_from > d_to: st.error("'From' is after 'To'.")
            else:
                with st.spinner("Building the report over the whole financial year..."):
                    S["v2res"] = (sig, build_report(_v2_entries(B), ledgers, S["lmap"], d_from, d_to, S.get("gmaster"), rules, gtol, ttol))
                    S["v2xl"] = None
    res = S["v2res"][1] if S.get("v2res") and S["v2res"][0] == sig else None
    if res is None and S.get("v2res"):
        with tab_rep: st.info("The settings changed since the last run (period, mapping, rules or tolerance). Press Run report to refresh the results.")

    with tab_rep:
        if res is None:
            st.info("Choose the period and press Run report.")
        else:
            t = res["table"]
            if only: t = t[t["Expense Ledger"].isin(only)]
            shown = t.head(V2_SCREEN_ROWS)
            view = wide(res, shown)
            view = view[[c for c in view.columns if c in FIXED + TAIL or view[c].notna().any()]]
            note = f"{len(t):,} rows"
            if len(t) > len(shown): note += f" — first {len(shown):,} shown; the Excel export has all of them"
            m1, m2, m3, m4 = st.columns(4)
            m1.metric("Debit", inr(t["Debit"].sum())); m2.metric("Credit", inr(t["Credit"].sum()))
            m3.metric("Input GST in these rows", inr(t[HEADS].sum().sum())); m4.metric("TDS in these rows", inr(t["TDS Amount"].sum()))
            st.caption(note + ". Select a row (box at the left) to see its voucher. TDS Status: " + ", ".join(
                f"{k} {v:,}" for k, v in t["TDS Status"].str.split(":").str[0].value_counts().items()))
            cfg = {c: st.column_config.NumberColumn(format="%.2f") for c in view.columns if view[c].dtype.kind == "f"}
            cfg["Date"] = st.column_config.DateColumn(format="DD-MMM-YYYY")
            ev = st.dataframe(view, hide_index=True, use_container_width=True, height=430, column_config=cfg,
                              on_select="rerun", selection_mode="single-row", key=f"v2grid{sig}{only}")
            if ev.selection.rows: _vgrid(res, shown.iloc[ev.selection.rows[0]]["_vid"])
            if st.button("Prepare Excel (all rows)"):
                with st.spinner("Writing the workbook (about a minute for a full year)..."):
                    S["v2xl"] = to_excel(res, S["company"])
            if S.get("v2xl"):
                st.download_button("⬇ Download Excel", S["v2xl"], f"Expense_Report_v2_{res['period'][0]:%d%b%y}_{res['period'][1]:%d%b%y}.xlsx",
                                   "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")

    with tab_exc:
        if res is None: st.info("Run the report first.")
        else:
            ex = res["exceptions"]
            st.caption(f"Input-GST vouchers of the selected period. Duplicate invoice numbers are looked for over the whole financial year "
                       f"{res['fy'][0]:%d-%b-%Y} to {res['fy'][1]:%d-%b-%Y} among vouchers with input GST or a creditor as party.")
            kinds = ex["Exception Type"].value_counts()
            pick = st.multiselect("Exception types", list(kinds.index), default=list(kinds.index), format_func=lambda k: f"{k} ({kinds[k]:,})", key="v2exk")
            r = _pick_row(ex[ex["Exception Type"].isin(pick)].reset_index(drop=True), f"v2exc{sig}{pick}")
            if r is not None: _vgrid(res, r["_vid"])

    with tab_tds: _v2_tds_tab(S, res, led, rules)

    with tab_unl:
        if res is None: st.info("Run the report first.")
        else:
            ul = res["unlinked"]
            st.caption("TDS credits of the selected period that could not be linked to an expense voucher. A possible match is a suggestion only; "
                       "no TDS amount is filled in on the report for it. Linking looked at the whole financial year.")
            if len(ul):
                s = ul.groupby("Status")["TDS Amount"].agg(["count", "sum"]).rename(columns={"count": "Entries", "sum": "TDS Amount"}).reset_index()
                st.dataframe(s, hide_index=True, column_config={"TDS Amount": st.column_config.NumberColumn(format="%.2f")})
            r = _pick_row(ul, f"v2unl{sig}")
            if r is not None: _vgrid(res, r["_vid"])

    with tab_rec:
        if res is None:
            st.info("Run the report first.")
        else:
            for heading, df in reconcile(res):
                st.markdown(f"**{heading}**")
                st.dataframe(df, hide_index=True, use_container_width=True,
                             column_config={c: st.column_config.NumberColumn(format="%.2f") for c in df.columns if df[c].dtype.kind == "f"})

def editor_frame(rules):
    """Rule table typed for st.data_editor: date columns datetime64 and number columns float, even when the table is empty
    (an empty column would otherwise be float / object and the date column editor refuses it)."""
    df = rules_frame(rules=rules).copy()
    for c in ("Effective From", "Effective To"): df[c] = pd.to_datetime(df[c], errors="coerce")
    for c in ("Rate %", "Single Payment Threshold", "Annual Threshold"): df[c] = pd.to_numeric(df[c], errors="coerce").astype(float)
    df["Expense Ledger"] = df["Expense Ledger"].astype(object).where(df["Expense Ledger"].notna(), None)
    df["Section / Code"] = df["Section / Code"].astype(object).where(df["Section / Code"].notna(), None)
    return df

def _v2_tds_tab(S, res, led, rules):
    st.markdown("**TDS rules** (nothing is built in: enter the section, rate and thresholds you want to review against)")
    st.caption("One row per expense ledger and period of validity. For payments from 1 April 2026 the Income-tax Act, 2025 applies (section 393 for non-salary TDS), "
               "earlier payments fall under the 1961 Act: add a row for each, with its own section / payment code and effective dates. "
               "The date used is the voucher date (the exports carry no payment date). Leave a threshold blank if it does not apply.")
    names = sorted(led.loc[led["selected"], "name"], key=str.lower)
    df = editor_frame(rules)
    ed = st.data_editor(df, num_rows="dynamic", hide_index=True, use_container_width=True, key=f"v2rules{S['mapver']}",
                        column_config={"Expense Ledger": st.column_config.SelectboxColumn(options=names, required=True),
                                       "Rate %": st.column_config.NumberColumn(min_value=0.0, max_value=100.0, step=0.01, format="%.4g"),
                                       "Single Payment Threshold": st.column_config.NumberColumn(min_value=0.0, format="%.2f"),
                                       "Annual Threshold": st.column_config.NumberColumn(min_value=0.0, format="%.2f"),
                                       "Effective From": st.column_config.DateColumn(format="DD-MM-YYYY"),
                                       "Effective To": st.column_config.DateColumn(format="DD-MM-YYYY")})
    for m in check_rules(ed, names): st.warning(m)
    if st.button("Save rules"):
        m = dict(S["lmap"] or empty_mapping(S["company"])); m["tds_rules"] = rules_to_json(ed)
        _set_mapping(S, m); st.rerun()
    if res is None:
        st.info("Run the report to see the summaries.")
        return
    if not len(res["rules"].dropna(subset=["Expense Ledger"])):
        st.info("No rules yet, so no threshold or short-deduction review is done. The summaries below still show expense, TDS and rows without TDS.")
    only = st.checkbox("Only expense ledgers that have a rule", True, key="v2onlyrules")
    pty, ldg = tds_summaries(res, only)
    st.markdown("**Ledger-wise**"); st.dataframe(ldg, hide_index=True, use_container_width=True,
        column_config={c: st.column_config.NumberColumn(format="%.2f") for c in ldg.columns if ldg[c].dtype.kind == "f"})
    st.markdown("**Party-wise**"); st.dataframe(pty, hide_index=True, use_container_width=True, height=360,
        column_config={c: st.column_config.NumberColumn(format="%.2f") for c in pty.columns if pty[c].dtype.kind == "f"})
    ri = res["review_items"]; ri = ri[ri["_inper"]] if len(ri) else ri
    st.markdown(f"**Items to review ({len(ri):,})**: prompts for a person to look at, not findings of default. Thresholds are measured over the whole financial year.")
    r = _pick_row(ri.reset_index(drop=True), f"v2rev{S['mapver']}{len(ri)}", 320)
    if r is not None: _vgrid(res, r["_vid"])

def _v2_mapping_tab(S, led):
    ver = S["mapver"]
    _mapping_upload(S, "v2map")

    st.markdown("**GST, TDS and bank / cash ledgers**")
    extra = st.multiselect("Add another ledger that the suggestions missed", sorted(led.loc[~led["taxlike"], "name"], key=str.lower), key=f"v2add{ver}")
    tax = led[led["taxlike"] | led["name"].isin(extra)]
    order = {r: i for i, r in enumerate(["review", "input", "rcm", "tds_payable", "other_gst", "tds_receivable", "bank", "none"])}
    tax = tax.assign(o=tax["role"].map(order)).sort_values(["o", "name"])
    grid = pd.DataFrame({"Ledger": tax["name"], "Group": tax["group"], "Use as": tax["role"].map(ROLE_LABEL), "Tax": tax["head"],
                         "TDS section / code": tax["section"]}).reset_index(drop=True)
    tax_ed = st.data_editor(grid, hide_index=True, use_container_width=True, height=360, disabled=["Ledger", "Group"], key=f"v2tax{ver}{len(extra)}",
                            column_config={"Use as": st.column_config.SelectboxColumn(options=list(ROLE_LABEL.values()), required=True),
                                           "Tax": st.column_config.SelectboxColumn(options=[""] + HEADS)})
    st.markdown("**Expense ledgers** (default: every ledger under a Profit & Loss expense group)")
    cand = led[led["is_pl"] & ((led["side"] == "E") | led["selected"])].sort_values(["group", "name"])
    egrid = pd.DataFrame({"Include": cand["selected"], "Ledger": cand["name"], "Group": cand["group"]}).reset_index(drop=True)
    exp_ed = st.data_editor(egrid, hide_index=True, use_container_width=True, height=360, disabled=["Ledger", "Group"], key=f"v2exp{ver}")

    label = {v: k for k, v in ROLE_LABEL.items()}
    m = empty_mapping(S["company"]); m["tds_rules"] = list((S["lmap"] or {}).get("tds_rules", []))
    if (S["lmap"] or {}).get("income"): m["income"] = S["lmap"]["income"]       # the Income Register keeps its own keys; never drop them here
    for r in tax_ed.to_dict("records"):
        m["tax"][r["Ledger"]] = dict(role=label[r["Use as"]], head=r["Tax"] or "", section=str(r["TDS section / code"] or "").strip())
    default = dict(zip(led["name"], led["expense"]))
    for inc, n in zip(exp_ed["Include"], exp_ed["Ledger"]):
        if inc and not default[n]: m["expense_include"].append(n)
        if not inc and default[n]: m["expense_exclude"].append(n)
    nohead = [n for n, v in m["tax"].items() if v["role"] in ("input", "rcm") and not v["head"]]
    c1, c2 = st.columns(2)
    if nohead: st.error("Choose IGST / CGST / SGST/UTGST / Cess for: " + ", ".join(nohead[:10]))
    if c1.button("Save mapping", type="primary", disabled=bool(nohead), use_container_width=True):
        _set_mapping(S, m); st.rerun()
    c2.download_button("Download mapping (.json)", json.dumps(m, indent=1, ensure_ascii=False), os.path.basename(_map_path(S["company"])),
                       "application/json", use_container_width=True)

def _income_settings(S, B, T):
    """Income Register settings: native forms only (mapping, GSTIN master, tolerance). The results stay in the HTML component."""
    st.markdown("""<style>.block-container{padding:14px 22px!important}div[data-testid="stDownloadButton"]{position:static!important}</style>""", unsafe_allow_html=True)
    x = Ctx(B, T, (S["per"][0], S["per"][1], S["fy"][0], S["fy"][1]), S["cfg"], S["company"])
    ledgers = _v2_ledgers(x); led, unmapped = resolve_income(ledgers, S["lmap"])
    h1, h2 = st.columns([5, 1])
    h1.markdown(f"### Income Register settings — {S['company']}")
    if h2.button("Back to the register", use_container_width=True):
        S["mode"] = "books"; S["cache"] = None; st.rerun()
    if st.session_state.get("v2msg"): st.warning(st.session_state.pop("v2msg"))
    st.caption("Saved in the same per-company mapping file as the expense mapping, under its own key ('income'). Saving here never changes the expense mapping.")
    t_map, t_gst, t_tol = st.tabs(["Ledger mapping", "Party GSTIN", "Tolerance"])
    with t_gst: _gstin_form(S, ledgers, "incgst")
    with t_tol:
        S["inctol"] = st.number_input("GST tolerance (Rs) for CGST vs SGST", 0.0, 1000.0, float(S.get("inctol", 1.0)), 0.5, key="inctolin")
    with t_map:
        _mapping_upload(S, "incmap")
        ver = S["mapver"]
        st.markdown("**Output GST, TCS, TDS receivable and bank / cash ledgers**")
        extra = st.multiselect("Add another ledger that the suggestions missed", sorted(led.loc[~led["taxlike"] & ~led["is_pl"], "name"], key=str.lower), key=f"incadd{ver}")
        tax = led[led["taxlike"] | led["name"].isin(extra)]
        order = {r: i for i, r in enumerate(["review", "output", "tcs", "tds_receivable", "other_gst", "bank", "none"])}
        tax = tax.assign(o=tax["role"].map(order)).sort_values(["o", "name"])
        grid = pd.DataFrame({"Ledger": tax["name"], "Group": tax["group"], "Use as": tax["role"].map(INC_ROLE_LABEL), "Tax": tax["head"]}).reset_index(drop=True)
        tax_ed = st.data_editor(grid, hide_index=True, use_container_width=True, height=360, disabled=["Ledger", "Group"], key=f"inctax{ver}{len(extra)}",
                                column_config={"Use as": st.column_config.SelectboxColumn(options=list(INC_ROLE_LABEL.values()), required=True),
                                               "Tax": st.column_config.SelectboxColumn(options=[""] + HEADS)})
        st.markdown("**Income ledgers** (default: every ledger under a Profit & Loss income group, except closing / opening stock)")
        cand = led[led["is_pl"] & ((led["side"] == "I") | led["selected"])].sort_values(["group", "name"])
        egrid = pd.DataFrame({"Include": cand["selected"].astype(bool), "Ledger": cand["name"], "Group": cand["group"]}).reset_index(drop=True)
        inc_ed = st.data_editor(egrid, hide_index=True, use_container_width=True, height=360, disabled=["Ledger", "Group"], key=f"incinc{ver}")
        label = {v: k for k, v in INC_ROLE_LABEL.items()}
        im = empty_income_mapping()
        for r in tax_ed.to_dict("records"):
            im["tax"][r["Ledger"]] = dict(role=label[r["Use as"]], head=r["Tax"] or "")
        default = dict(zip(led["name"], led["default_income"]))
        for inc, n in zip(inc_ed["Include"], inc_ed["Ledger"]):
            if inc and not default[n]: im["income_include"].append(n)
            if not inc and default[n]: im["income_exclude"].append(n)
        nohead = [n for n, v in im["tax"].items() if v["role"] == "output" and not v["head"]]
        if nohead: st.error("Choose IGST / CGST / SGST/UTGST / Cess for: " + ", ".join(nohead[:10]))
        c1, c2 = st.columns(2)
        if c1.button("Save income mapping", type="primary", disabled=bool(nohead), use_container_width=True):
            m = dict(S["lmap"] or empty_mapping(S["company"])); m["income"] = im
            _set_mapping(S, m); S["mode"] = "books"; st.rerun()
        full = dict(S["lmap"] or empty_mapping(S["company"])); full["income"] = im
        c2.download_button("Download mapping (.json)", json.dumps(full, indent=1, ensure_ascii=False), os.path.basename(_map_path(S["company"])), "application/json",
                           use_container_width=True)

def main():
    st.set_page_config(page_title="Books Navigator", layout="wide", initial_sidebar_state="collapsed")
    _css()
    S = st.session_state.setdefault("S", None)
    if S is None:
        S = st.session_state["S"] = dict(B=None, mode="books", uid=1, last_seq=0, cfg=dict(open=True, tx=True, nil=False, narr=False), tree=None, cache=None, lper={}, lview="std", xl=None, want_xl=False,
                                       nav=[dict(v="gate", a={}, sel=None, side=0, fid=1)], master=default_master(), company="Company Books")
    if S["B"] is None:
        st.markdown("<div style='padding:30px 40px'><h2>Tally-style Books Navigator</h2></div>", unsafe_allow_html=True)
        with st.container():
            c = st.columns([1, 6, 1])[1]
            led, tbf = _autodetect()
            c.caption("Works with Funwork exports and Zoho Books exports (format is detected automatically).")
            u1 = c.file_uploader("All Ledgers / General Ledger export (.xls / .xlsx / .csv)", type=["xls", "xlsx", "csv"])
            u2 = c.file_uploader("Trial Balance export (.xls / .xlsx / .csv)", type=["xls", "xlsx", "csv"])
            S["company"] = c.text_input("Company name (shown on screen)", S["company"])
            lb = u1.getvalue() if u1 else (open(led, "rb").read() if led else None)
            tbb = u2.getvalue() if u2 else (open(tbf, "rb").read() if tbf else None)
            if led and not u1: c.info(f"Found next to the app: {os.path.basename(led)}")
            if tbf and not u2: c.info(f"Found next to the app: {os.path.basename(tbf)}")
            if c.button("Open Books", type="primary", disabled=not (lb and tbb)):
                try:
                    with st.spinner("Reading ledgers and vouchers (first load takes about a minute, later loads are instant)..."):
                        S["B"] = _books(lb, tbb)
                    st.rerun()
                except Exception as ex:
                    st.error(f"Could not read these files: {ex}")
                    import itertools
                    for lab, data in (("All Ledgers / General Ledger", lb), ("Trial Balance", tbb)):
                        try:
                            with st.expander(f"First rows of the {lab} file (as read)"):
                                st.dataframe(pd.DataFrame([[("" if v is None else str(v)) for v in r] for r in itertools.islice(_rows(data), 15)]))
                        except Exception: pass
        return
    B = S["B"]
    if S.get("mfmt") != B.get("fmt") or "master_fp" not in S: _init_master(S, B)
    if S["mode"] == "master":
        _master_editor(S, B); return
    if "lmap" not in S: S["lmap"] = _load_mapping(S["company"]); S["mapver"] = 0
    if S["tree"] is None: S["tree"] = build_tree(S["master"], B)
    T = S["tree"]
    T["lmap"] = S["lmap"]
    T["gmaster"] = S.get("gmaster"); T["inctol"] = S.get("inctol", 1.0)
    if S["mode"] == "expv2":
        _expense_v2_screen(S, B, T); return
    if S["mode"] == "incset":
        _income_settings(S, B, T); return
    if "per" not in S:
        d = pd.Timestamp(B["date"].max()); d0 = d.normalize(); fy = pd.Timestamp(d0.year if d0.month >= 4 else d0.year - 1, 4, 1)
        S["fy"] = (fy, pd.Timestamp(fy.year + 1, 3, 31)); S["per"] = (fy, d0)
    per = (S["per"][0], S["per"][1], S["fy"][0], S["fy"][1])
    top = S["nav"][-1]
    lid = top["a"].get("l") if top["v"] in ("lmon", "lvch") else None
    if lid is not None and lid in S["lper"]: per = (S["lper"][lid][0], S["lper"][lid][1], per[2], per[3])
    def mk(cap): return Ctx(B, T, per, S["cfg"], S["company"], cap=cap, lview=S["lview"])
    sig = (top["fid"], json.dumps(top["a"], default=str), str(per), json.dumps(S["cfg"]), T["ver"], S["lview"])
    if S["cache"] is None or S["cache"][0] != sig:
        scr = build_screen(mk(8000), top); scr["fid"] = top["fid"]; scr["sel"] = top["sel"]; scr["side"] = top["side"]
        S["cache"] = (sig, scr)
    scr = S["cache"][1]; S["cur_rows"] = scr.get("rows", [])
    if S["want_xl"]:
        S["want_xl"] = False
        if top["v"] in INC_SCREENS:
            with st.spinner("Preparing the Income Register workbook..."):
                r_ = _inc_res(mk(8000))
                S["xl"] = (f"Income_Register_{r_['period'][0]:%d%b%y}_{r_['period'][1]:%d%b%y}.xlsx", to_excel_income(r_, S["company"]))
        elif scr.get("kind") != "menu":
            with st.spinner("Preparing Excel..."):
                full = build_screen(mk(10 ** 9), top)
                S["xl"] = (re.sub(r"[^\w]+", "_", scr.get("title", "report")).strip("_")[:60] + f"_{dt.date.today():%d%b%Y}.xlsx", to_xlsx(full))
    if S.get("xl"):
        try: st.download_button("⬇ Download Excel: " + S["xl"][0], S["xl"][1], S["xl"][0], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", on_click="ignore")
        except TypeError: st.download_button("⬇ Download Excel: " + S["xl"][0], S["xl"][1], S["xl"][0], "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    if "goto" not in S or S.get("goto_ver") != T["ver"]:
        nm = B["names"]
        S["goto"] = [dict(n=g, k="g:" + g, g="Group") for g in T["order"] if g in T["desc"]] + [dict(n=nm[i], k=f"l:{i}", g=B["group"][i]) for i in range(len(nm))]
        S["goto_ver"] = T["ver"]
    ev = tally_ui(screen=scr, goto=S["goto"], key="tally", default=None)
    if ev and ev.get("seq") != S["last_seq"]:
        S["last_seq"] = ev["seq"]; _handle(S, ev); st.rerun()

if __name__ == "__main__":
    main()
