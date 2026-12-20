import os, sys, io
import pandas as pd, numpy as np, pytest
sys.path[:0] = [os.path.dirname(os.path.abspath(__file__))]
import tally_books as tb
UP = "/mnt/user-data/uploads/"

def L(name, group, is_pl=False, side="L", expense=False, party=False, gstin=""):
    return dict(name=name, group=group, is_pl=is_pl, side=side, expense=expense, party=party, control=False, gstin=gstin)

def make_books(docs):
    """docs: list of dict(vno, date, party, gstin, bill, taxable, igst, cgst, sgst, vtype)"""
    leds = [L("Purchase A/c", "Purchase", True, "E", True), L("IGST-Input", "Duties", side="A"), L("CGST-Input", "Duties", side="A"), L("SGST-Input", "Duties", side="A")]
    ents = []
    for vid, d in enumerate(docs):
        p = d["party"]
        if not any(l["name"] == p for l in leds): leds.append(L(p, "SUNDRY CREDITORS", party=True, gstin=d.get("gstin", "")))
        sg = 1 if d.get("neg") is None else -1
        lines = [("Purchase A/c", d["taxable"]), ("IGST-Input", d.get("igst", 0)), ("CGST-Input", d.get("cgst", 0)), ("SGST-Input", d.get("sgst", 0))]
        tot = sum(a for _, a in lines)
        lines = [(n, a * sg) for n, a in lines if a] + [(p, -tot * sg)]
        for n, a in lines:
            ents.append(dict(vid=vid, ledger=n, date=pd.Timestamp(d["date"]), vtype=d.get("vtype", "Purchase"), vno=d["vno"], narr="", bill=d["bill"] if n == p else "", dr=max(a, 0), cr=max(-a, 0)))
    return pd.DataFrame(leds), pd.DataFrame(ents)

@pytest.fixture(scope="module")
def gdocs():
    b, _, _ = tb.parse_gstr_file("042025_x.xlsx", open(UP + "042025_36AAACZ0677K1ZY_GSTR2B_19122026_1.xlsx", "rb").read(), "GSTR-2B")
    a, _, _ = tb.parse_gstr_file("x.zip", open(UP + "36AAACZ0677K1ZY_R2A_EXL_042025_20261219.zip", "rb").read(), "GSTR-2A")
    return tb.g_frame(b), tb.g_frame(a)

def test_parse_counts_and_totals(gdocs):
    b, a = gdocs
    assert (b.section == "B2B").sum() == 1797 and (b.section == "CDNR").sum() == 174 and (a.section == "B2B").sum() == 1697
    cn = b[(b.section == "CDNR") & (b.doc_type == "Credit Note")]; assert len(cn) > 0 and (cn.total < 0).all()                      # credit notes are negative
    r = a[(a.inv_no == "3060")].iloc[0]                                   # three rate rows added up
    assert r.taxable == 14673.0 and abs(r.cgst - 1258.62) < .005

def test_keys():
    s, r = tb.g_inv_keys("SVE/25-26/0067")
    assert r == "sve67" and "sve67" in tb.g_inv_keys("SVE/25-26/67")[0] | {tb.g_inv_keys("SVE/25-26/67")[1]}
    assert tb.g_inv_keys("0045")[0] & tb.g_inv_keys("45")[0]

def test_books_vs_2b(gdocs):
    b2, _ = gdocs
    inv = b2[(b2.section == "B2B") & (b2.inv_date >= "2025-04-01")].reset_index(drop=True)
    pick = inv.sample(120, random_state=1).reset_index(drop=True)
    docs = []
    for i, r in pick.iterrows():
        d = dict(vno=f"P{i}", date=r.inv_date, party=f"Party {r.gstin}", gstin=r.gstin, bill=r.inv_no, taxable=r.taxable, igst=r.igst, cgst=r.cgst, sgst=r.sgst)
        docs.append(d)
    docs[0]["bill"] = " " + docs[0]["bill"].lower()                       # case / space
    docs[1]["taxable"] += 500; docs[1]["cgst"] += 45; docs[1]["sgst"] += 45                  # value difference
    docs[2]["bill"] = ""; docs[2]["vno"] = "NOREF1"                 # no supplier invoice no. in books: same gstin + amount -> probable
    docs[3]["gstin"] = ""; docs[3]["party"] = pick.loc[3, "party"]        # no gstin in books -> name match
    docs.append({**docs[4], "vno": "DUP"})             # duplicate booking
    docs.append(dict(vno="ONLY", date="2025-04-10", party="Unknown Co", gstin="36AAAAA0000A1Z5", bill="U-1", taxable=1000, cgst=90, sgst=90))   # only in books
    docs.append(dict(vno="OUT", date="2025-05-20", party="Late Co", gstin="36AAAAA0000A1Z6", bill="L-1", taxable=1000, cgst=90, sgst=90))      # outside the period
    leds, ents = make_books(docs)
    # fix party ledgers that should carry no gstin
    books = tb.build_gst_books(ents, leds, None, {})
    assert len(books) == len(docs)
    res = tb.build_gstr_report("gstr_2b_books", books, tb.g_frame(b2.to_dict("records")), (pd.Timestamp(2025, 4, 1), pd.Timestamp(2025, 4, 30)), tol=1.0)
    assert res["check"] == dict(a=0, b=0)
    F = res["frames"]
    assert len(F["match"]) >= 115
    assert any("500" in x for x in F["diff"]["Remarks"])
    assert len(F["probable"]) >= 1                                        # typo invoice
    assert "ONLY" in set(F["a_only"]["Voucher No."]) and "DUP" in set(F["a_only"]["Voucher No."])
    assert any("duplicate" in x.lower() for x in F["a_only"]["Remarks / Likely Reason"])
    assert res["ignored"]["outside"] == 1
    assert len(F["b_only"]) > 1500 and len(F["prev"]) > 100
    x = tb.g_to_excel(res)
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(x))
    for n in ("SUMMARY", "MATCHED INVOICES", "VALUE DIFFERENCE", "IN BOOKS NOT IN GSTR-2B", "IN GSTR-2B NOT IN BOOKS", "PREVIOUS PERIOD BILLS", "PARTY SUMMARY"):
        assert n in wb.sheetnames, n


# ---------------------------------------------------------------- stored returns, bill date, other-return pass --
GSTIN_ = "36AAACZ0677K1ZY"

def test_store_roundtrip(tmp_path, monkeypatch):
    monkeypatch.setattr(tb, "GSTR_DIR", str(tmp_path))
    name = "042025_%s_GSTR2B_19122026_1.xlsx" % GSTIN_
    data = open(UP + "042025_36AAACZ0677K1ZY_GSTR2B_19122026_1.xlsx", "rb").read()
    docs, meta, _ = tb.parse_gstr_file(name, data, "GSTR-2B")
    g, p = tb._g_detect(name, meta)
    assert g == GSTIN_ and p == (2025, 4)
    sdocs, _, _ = tb.parse_gstr_file("042025_x_summary.xlsx", open(UP + "042025_36AAACZ0677K1ZY_GSTR2B_19122026_summary.xlsx", "rb").read(), "GSTR-2B")
    assert sdocs == []                                                    # summary file has no invoice lines
    tb.gstr_store_save(g, "GSTR-2B", p, name, docs, meta)
    tb.gstr_store_save(g, "GSTR-2B", p, "again_" + name, docs, meta)     # same month stored twice (e.g. re-downloaded)
    lst = tb.gstr_store_list(g)
    assert len(lst) == 2 and tb.gstr_store_gstins() == [GSTIN_]
    df = tb.gstr_store_load(g, "GSTR-2B", ["2025-04"])
    assert len(df) == len(docs) and (df["ret"] == "2025-04").all()        # duplicates collapse
    assert len(tb.gstr_store_load(g, "GSTR-2B", ["2025-05"])) == 0
    tb.gstr_store_delete(lst[0]["path"]); assert len(tb.gstr_store_list(g)) == 1

def test_no_bare_value_expressions_in_block():
    """Streamlit prints a bare non-call expression statement ('None' lines on screen): none may exist in the GSTR block."""
    import ast
    src = open(tb.__file__, encoding="utf-8").read()
    blk = src[src.index("\n", src.index("GSTR-RECON-BLOCK-BEGIN")):src.rindex("\n", 0, src.index("GSTR-RECON-BLOCK-END"))]
    bad = [n.lineno for n in ast.walk(ast.parse(blk)) if isinstance(n, ast.Expr)
           and not isinstance(n.value, (ast.Call, ast.Constant, ast.Await, ast.Yield))]
    assert bad == []

def test_bill_date_is_used_for_books():
    leds, ents = make_books([dict(vno="V1", date="2026-05-30", party="P", gstin="36AAAAA0000A1Z5", bill="B-1", taxable=1000, cgst=90, sgst=90)])
    ents["bdate"] = pd.Timestamp("2026-05-09")
    bk = tb.build_gst_books(ents, leds, None, {})
    assert bk.inv_date.iloc[0] == pd.Timestamp("2026-05-09") and bk.vdate.iloc[0] == pd.Timestamp("2026-05-30")

def test_other_stored_returns_are_searched():
    leds, ents = make_books([dict(vno="V1", date="2026-06-12", party="P", gstin="36AAAAA0000A1Z5", bill="B-1", taxable=1000, cgst=90, sgst=90),     # supplier files late
                             dict(vno="V2", date="2026-06-15", party="Q", gstin="36AAAAA0000A1Z6", bill="B-2", taxable=2000, cgst=180, sgst=180),   # supplier filed early (May return)
                             dict(vno="V3", date="2026-06-20", party="R", gstin="36AAAAA0000A1Z7", bill="B-3", taxable=500, cgst=45, sgst=45)])    # nowhere
    bk = tb.build_gst_books(ents, leds, None, {})
    mk = lambda g, no, d, t, c, ret: tb._gdoc(src="GSTR-2B", section="B2B", gstin=g, inv_no=no, inv_date=pd.Timestamp(d), taxable=t, cgst=c, sgst=c, ret=ret)
    cur = tb.g_frame([mk("36AAAAA0000A1Z9", "Z-1", "2026-06-03", 100, 9, "2026-06")])
    oth = tb.g_frame([mk("36AAAAA0000A1Z5", "B-1", "2026-06-10", 1000, 90, "2026-07"), mk("36AAAAA0000A1Z6", "B-2", "2026-05-28", 2000, 180, "2026-05")])
    res = tb.build_gstr_report("gstr_2b_books", bk, cur, (pd.Timestamp(2026, 6, 1), pd.Timestamp(2026, 6, 30)), later=oth)
    F = res["frames"]
    assert res["check"] == dict(a=0, b=0)
    assert len(F["later"]) == 2 and list(F["a_only"]["Voucher No."]) == ["V3"] and len(F["b_only"]) == 1
    assert any("earlier" in x for x in F["later"]["Remarks"]) and any("later" in x for x in F["later"]["Remarks"])
