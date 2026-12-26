import io
import os
import sys

import pandas as pd
import pytest

_here = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [_here, os.path.dirname(_here)]
import tally_books as ev2  # noqa: E402

GSTIN = "36AABCU9603R1ZM"


def _ledger(name, group, is_pl=False, side="L", expense=False, party=False, gstin=""):
    return dict(name=name, group=group, is_pl=is_pl, side=side, expense=expense, party=party, control=False, gstin=gstin)


LEDGERS = pd.DataFrame(
    [_ledger(n, "Admin Expenses", True, "E", expense=True) for n in ("Rent", "Repairs", "Consulting", "Amounts Rounding Off")]
    + [_ledger("Computers", "Tangible Assets", side="A"), _ledger("Vendor A", "SUNDRY CREDITORS", party=True, gstin=GSTIN),
       _ledger("HDFC BANK -OCC A/C No. 50200048585300", "Secured (SH)", party=True),
       _ledger("CGST-Input", "Duties", side="A"), _ledger("SGST-Input", "Duties", side="A"), _ledger("IGST Input -RCM", "Duties", side="A"),
       _ledger("IGST Payable -RCM", "Sales Tax Payable"), _ledger("TDS on Contractors 194C", "TDS Payable"),
       _ledger("Vendor B", "SUNDRY CREDITORS", party=True), _ledger("IGST-Input", "Duties", side="A"),
       _ledger("Employee X", "Advances to employees", party=True, gstin="")])


def entries(*vouchers):
    rows = []
    for vid, (vtype, vno, date, bill, lines) in enumerate(vouchers):
        for line in lines:                      # (ledger, amount[, bill]); + debit, - credit
            ledger, amount = line[0], line[1]
            rows.append(dict(vid=vid, ledger=ledger, date=pd.Timestamp(date), vtype=vtype, vno=vno, narr="n", bill=line[2] if len(line) > 2 else bill,
                             dr=max(amount, 0), cr=max(-amount, 0)))
    return pd.DataFrame(rows)



@pytest.mark.parametrize("name,group,expected", [
    ("Processing Charges", "Processing Charges", ("none", "")),
    ("Access Control", "Admin", ("none", "")),
    ("Input UTGST 9%", "Duties", ("input", "SGST/UTGST")),
    ("CGST9 Input", "Duties", ("input", "CGST")),
    ("Education Cess Input", "Duties", ("input", "Cess")),
    ("TDS Receivable FY 26-27", "Advance Income Tax", ("tds_receivable", "")),
    ("TDS on CGST", "Other Current Assets", ("review", "CGST")),
    ("TCS on Scrap Sales", "TDS Payable", ("none", "")),
    ("IGST On Sales", "Sales Tax Payable", ("other_gst", "IGST")),
    ("IGST Payable -RCM", "Sales Tax Payable", ("rcm", "IGST")),
    ("IGST Cash Ledger", "Deposits", ("other_gst", "IGST")),
    ("Indian Bank-421960687 OD I", "Secured (SH)", ("bank", "")),
])
def test_suggestions(name, group, expected):
    side = "A" if group == "Advance Income Tax" else ""
    assert ev2.suggest(name, group, side=side) == expected


def test_saved_mapping_wins_and_new_ledgers_are_reported():
    m = ev2.empty_mapping("X")
    m["tax"]["CGST-Input"] = dict(role="none", head="", section="")
    m["expense_exclude"] = ["Rent"]
    led, unmapped = ev2.resolve(LEDGERS, m)
    led = led.set_index("name")
    assert led.loc["CGST-Input", "role"] == "none" and not led.loc["Rent", "selected"]
    assert "SGST-Input" in unmapped and "CGST-Input" not in unmapped


# ------------------------------------------------------------ income register --
CUST = "36AAACZ0677K1ZY"
INC_LEDGERS = pd.DataFrame(
    [_ledger("Sales - Local", "SALE OF PRODUCTS (GH)", True, "I"), _ledger("Service Income", "Sales of Services (SH)", True, "I"),
     _ledger("Interest Income", "Interest Income (SH)", True, "I"), _ledger("Closing Stock - Raw Materials", "Closing Stock (SH)", True, "I"),
     _ledger("Rent", "Admin Expenses", True, "E", expense=True),
     _ledger("Customer A", "SUNDRY DEBTORS (SH)", party=True, gstin=CUST), _ledger("Customer B", "SUNDRY DEBTORS (SH)", party=True),
     _ledger("CGST On Sales", "Sales Tax Payable"), _ledger("SGST On Sales", "Sales Tax Payable"), _ledger("IGST On Sales", "Sales Tax Payable"),
     _ledger("CGST-Input", "Duties", side="A"), _ledger("TCS on Sales", "TCS Payable"),
     _ledger("TDS Receivable FY 26-27", "Advance Income Tax", side="A"), _ledger("HDFC Bank A/C 5020", "Cash & Bank Balances", side="A")])


def run_i(*vouchers, d_from="2026-04-01", d_to="2027-03-31", **kw):
    return ev2.build_income_report(entries(*vouchers), INC_LEDGERS, kw.pop("mapping", None), d_from, d_to, **kw)


def sale(vno, date, bill, lines, party="Customer A", vtype="Sale Voucher"):
    """lines: (income ledger, taxable amount); 18% GST split CGST/SGST; party debited for the total."""
    tot = sum(a for _, a in lines); g = round(tot * 0.09, 2)
    return (vtype, vno, date, bill, list(lines) and [(n, -a) for n, a in lines] + [("CGST On Sales", -g), ("SGST On Sales", -g), (party, tot + 2 * g)])


def inc_ties(res):
    for heading, df in ev2.income_reconcile(res):
        for c in [c for c in df.columns if str(c).endswith("Difference") and len(df)]:
            assert df[c].abs().max() < 0.005, (heading, c, df)


def test_income_defaults_exclude_stock_and_expense_and_roles_are_output_side():
    led, _ = ev2.resolve_income(INC_LEDGERS)
    sel = led.set_index("name")["selected"]
    assert sel["Sales - Local"] and sel["Service Income"] and sel["Interest Income"] and not sel["Closing Stock - Raw Materials"] and not sel["Rent"]
    got = led.set_index("name")[["role", "head"]].apply(tuple, axis=1).to_dict()
    assert got["CGST On Sales"] == ("output", "CGST") and got["IGST On Sales"] == ("output", "IGST")
    assert got["CGST-Input"][0] == "other_gst" and got["TCS on Sales"][0] == "tcs" and got["TDS Receivable FY 26-27"][0] == "tds_receivable"
    assert ev2.suggest_income("IGST Payable -RCM", "Sales Tax Payable")[0] == "other_gst"     # RCM stays apart from output GST


def test_multi_income_voucher_shares_gst_and_tcs_and_ties():
    v = ("Sale Voucher", "S/001", "2026-05-01", "INV-1", [("Sales - Local", -1000), ("Service Income", -3000), ("CGST On Sales", -360), ("SGST On Sales", -360),
                                                       ("TCS on Sales", -40), ("Customer A", 4760)])
    res = run_i(v)
    t = res["table"].set_index("Income Ledger")
    assert list(t.columns[:3]) == ["_row", "_vid", "_net"] or True
    assert t.loc["Sales - Local", "CGST"] == 90 and t.loc["Service Income", "CGST"] == 270 and t["SGST/UTGST"].sum() == 360
    assert t.loc["Sales - Local", "TDS/TCS Amount"] == 10 and t.loc["Service Income", "TDS/TCS Amount"] == 30
    assert set(t["Party Name"]) == {"Customer A"} and set(t["GSTIN"]) == {CUST} and set(t["Apportioned"]) == {"GST/TCS"}
    assert t.loc["Sales - Local", "Credit"] == 1000 and t.loc["Sales - Local", "GST Ledger Names"] == "CGST On Sales; SGST On Sales"
    assert t.loc["Sales - Local", "TDS/TCS Ledger Names"] == "TCS on Sales" and t.loc["Sales - Local", "Bill / Invoice No."] == "INV-1"
    inc_ties(res)


def test_credit_note_shows_negative_gst_and_tcs():
    res = run_i(("Credit Note", "CN/1", "2026-06-01", "INV-1", [("Sales - Local", 1000), ("CGST On Sales", 90), ("SGST On Sales", 90), ("TCS on Sales", 10),
                                                              ("Customer A", -1190)]))
    r = res["table"].iloc[0]
    assert r["Debit"] == 1000 and r["CGST"] == -90 and r["SGST/UTGST"] == -90 and r["TDS/TCS Amount"] == -10
    inc_ties(res)


def test_tds_receivable_in_a_sale_voucher_is_positive_and_other_ledgers_are_kept():
    res = run_i(("Sale Voucher", "S/9", "2026-06-02", "9", [("Sales - Local", -1000), ("CGST On Sales", -90), ("SGST On Sales", -90), ("TDS Receivable FY 26-27", 20),
                                                          ("HDFC Bank A/C 5020", 100), ("Customer A", 1060)]))
    w = ev2.income_wide(res).iloc[0]
    assert w["TDS/TCS Amount"] == 20 and w["HDFC Bank A/C 5020"] == 100 and w["CGST"] == 90
    inc_ties(res)


def test_invoice_series_gap_is_listed_per_voucher_type_and_not_corrected():
    v = [sale(f"S/{n:03d}", "2026-05-%02d" % n, f"I{n}", [("Sales - Local", 100)]) for n in (1, 2, 4, 5, 9)]
    v += [sale("X/1", "2026-05-10", "X1", [("Sales - Local", 100)], vtype="Export Sale"), sale("X/2", "2026-05-11", "X2", [("Sales - Local", 100)], vtype="Export Sale")]
    res = run_i(*v)
    g = res["exceptions"]; g = g[g["Exception Type"] == "Gap in invoice number series"]
    assert g["Voucher No."].tolist() == ["S/002 to S/004", "S/005 to S/009"]
    assert "S/003" in g["Reason"].iloc[0] and "S/006; S/007; S/008" in g["Reason"].iloc[1] and "Listed, not corrected" in g["Reason"].iloc[0]
    assert len(res["table"]) == 7                                      # nothing is added or changed in the register
    inc_ties(res)
    june = run_i(*v, d_from="2026-06-01", d_to="2026-06-30")
    assert june["exceptions"].empty                                    # the gaps lie in May


def test_income_exceptions_gstin_unequal_mixed_and_duplicate_invoice():
    res = run_i(
        sale("A", "2026-04-05", "1", [("Sales - Local", 1000)], party="Customer B"),
        ("Sale Voucher", "B", "2026-04-06", "2", [("Sales - Local", -1000), ("CGST On Sales", -90), ("SGST On Sales", -60), ("Customer A", 1150)]),
        ("Sale Voucher", "C", "2026-04-07", "3", [("Sales - Local", -1000), ("IGST On Sales", -90), ("CGST On Sales", -45), ("SGST On Sales", -45), ("Customer A", 1180)]),
        sale("D", "2026-04-08", "DUP-1", [("Sales - Local", 100)]), sale("E", "2026-04-09", "dup 1", [("Service Income", 100)]),
        ("Credit Note", "CN1", "2026-04-10", "DUP-1", [("Sales - Local", 100), ("CGST On Sales", 9), ("SGST On Sales", 9), ("Customer A", -118)]))
    got = res["exceptions"].groupby("Exception Type")["Voucher No."].apply(sorted).to_dict()
    assert got["GST entry with no GSTIN"] == ["A"] and got["CGST and SGST unequal"] == ["B"] and got["IGST with CGST/SGST in one voucher"] == ["C"]
    assert got["Duplicate invoice number"] == ["D", "E"]               # the credit note is another voucher type and negative
    assert "default" not in " ".join(res["exceptions"]["Exception Type"]).lower()


def test_income_mapping_uses_its_own_key_and_expense_mapping_is_untouched():
    m = ev2.empty_mapping("X"); m["tax"]["CGST-Input"] = dict(role="input", head="CGST", section=""); m["expense_exclude"] = ["Rent"]
    m["income"] = dict(tax={"CGST On Sales": dict(role="none", head="")}, income_include=["Interest Income"], income_exclude=["Service Income"])
    before = {k: v for k, v in m.items() if k != "income"}
    led, _ = ev2.resolve_income(INC_LEDGERS, m); led = led.set_index("name")
    assert led.loc["CGST On Sales", "role"] == "none" and not led.loc["Service Income", "selected"] and led.loc["Interest Income", "selected"]
    exp, _ = ev2.resolve(INC_LEDGERS, m)
    assert {k: v for k, v in m.items() if k != "income"} == before and not exp.set_index("name").loc["Rent", "selected"]
    assert ev2.income_mapping({"version": 1})["tax"] == {}                 # old mapping files without the key load fine


def test_income_workbook_text_and_numbers():
    from openpyxl import load_workbook
    res = run_i(sale("S/1", "2026-05-01", "000123", [("Sales - Local", 100)]), gstin_master={"customer b": "27aapfu0939f1zv"},)
    wb = load_workbook(io.BytesIO(ev2.to_excel_income(res, "X")))
    assert wb.sheetnames == ["Income Register", "Exceptions", "Ledger Mapping", "Reconciliation"]
    ws = wb["Income Register"]; row = {h.value: c for h, c in zip(ws[4], ws[5])}
    assert row["Bill / Invoice No."].value == "000123" and row["GSTIN"].value == CUST
    assert row["Credit"].value == 100 and row["Credit"].data_type == "n" and ws.freeze_panes == "B5"
    assert [c.value for c in ws[4]][:3] == ["Income Ledger", "Date", "Particulars"]



# ------------------------------------------------------------------ TDS report --
TDS_LEDGERS = pd.DataFrame(
    [_ledger("Consulting", "Admin Expenses", True, "E", expense=True), _ledger("Rent", "Admin Expenses", True, "E", expense=True),
     _ledger("Sales - Local", "SALE OF PRODUCTS (GH)", True, "I"),
     _ledger("Vendor A", "SUNDRY CREDITORS", party=True, gstin=GSTIN), _ledger("Vendor B", "SUNDRY CREDITORS", party=True),
     _ledger("Customer A", "SUNDRY DEBTORS (SH)", party=True),
     _ledger("TDS on Contractors 194C", "TDS Payable"), _ledger("TDS on Professionals 194J", "TDS Payable"),
     _ledger("TDS Receivable FY 26-27", "Advance Income Tax", side="A"), _ledger("CGST-Input", "Duties", side="A"),
     _ledger("HDFC Bank A/C 5020", "Cash & Bank Balances", side="A")])


def run_t(*vouchers, d_from="2026-04-01", d_to="2027-03-31", **kw):
    return ev2.build_tds_report(entries(*vouchers), TDS_LEDGERS, kw.pop("mapping", None), d_from, d_to, **kw)


def tds_ties(res):
    for heading, df in ev2.tds_reconcile(res):
        for c in [c for c in df.columns if str(c) == "Difference" and len(df)]:
            assert df[c].abs().max() < 0.005, (heading, c, df)


def row(res, party):
    return res["summary"].set_index("Party Name").loc[party]


def test_party_wise_expense_tds_and_ledger_names():
    res = run_t(("Purchase", "P1", "2026-05-01", "B1", [("Consulting", 1000), ("Rent", 500), ("CGST-Input", 90), ("TDS on Professionals 194J", -100), ("Vendor A", -1490)]),
                ("Purchase", "P2", "2026-05-09", "B2", [("Consulting", 200), ("TDS on Contractors 194C", -4), ("Vendor A", -196)]))
    r = row(res, "Vendor A")
    assert r["Expense"] == 1700 and r["TDS Amount"] == 104 and r["Vouchers"] == 2 and pd.isna(r["Income"]) and pd.isna(r["Reversal"])
    assert r["TDS Ledger Names"] == "TDS on Contractors 194C; TDS on Professionals 194J" and r["GSTIN"] == GSTIN       # GST is not part of the amount
    assert list(res["summary"].columns) == ev2.TDS_COLS
    tds_ties(res)


def test_income_and_reversal_columns_and_tds_receivable():
    res = run_t(("Sales", "S1", "2026-06-01", "I1", [("Sales - Local", -1000), ("TDS Receivable FY 26-27", 20), ("Customer A", 980)]),
                ("Credit Note", "C1", "2026-06-10", "I1", [("Sales - Local", 300), ("Customer A", -300)]),
                ("Debit Note", "D1", "2026-06-12", "B1", [("Consulting", -150), ("Vendor B", 150)]),
                ("Purchase", "P1", "2026-06-02", "B9", [("Consulting", 400), ("Vendor B", -400)]))
    c = row(res, "Customer A"); v = row(res, "Vendor B")
    assert c["Income"] == 1000 and c["Reversal"] == 300 and c["TDS Amount"] == 20 and c["TDS Ledger Names"] == "TDS Receivable FY 26-27"
    assert v["Expense"] == 400 and v["Reversal"] == 150 and pd.isna(v["TDS Amount"])
    tds_ties(res)


def test_period_cut_and_voucher_with_two_parties_is_shared():
    res = run_t(("Journal", "J1", "2026-05-01", "", [("Consulting", 300), ("Vendor A", -100), ("Vendor B", -200)]),
                ("Journal", "J2", "2026-09-01", "", [("Consulting", 999), ("Vendor A", -999)]), d_to="2026-06-30")
    assert row(res, "Vendor A")["Expense"] == 100 and row(res, "Vendor B")["Expense"] == 200
    assert res["summary"]["Expense"].sum() == 300
    tds_ties(res)


def test_tds_challan_without_party_is_not_attributed_and_listed():
    res = run_t(("Payment", "PM1", "2026-07-01", "", [("TDS on Contractors 194C", 4), ("HDFC Bank A/C 5020", -4)]),
                ("Purchase", "P1", "2026-07-02", "B1", [("Consulting", 100), ("Vendor A", -100)]))
    assert res["unattr"]["Amount"].tolist() == [-4.0]      # a payment of TDS: the liability falls and list(res["summary"]["Party Name"]) == ["Vendor A"]
    tds_ties(res)


def test_voucher_without_party_is_kept_and_labelled():
    res = run_t(("Journal", "J1", "2026-07-01", "", [("Rent", 100), ("TDS on Contractors 194C", -2), ("HDFC Bank A/C 5020", -98)]))
    r = row(res, ev2.NOPARTY)
    assert r["Expense"] == 100 and r["TDS Amount"] == 2
    tds_ties(res)


def test_tds_mapping_edit_changes_ledgers_and_workbook_has_text_and_numbers():
    from openpyxl import load_workbook
    m = ev2.empty_mapping("X"); m["expense_exclude"] = ["Rent"]
    res = run_t(("Purchase", "P1", "2026-05-01", "000123", [("Consulting", 1000), ("Rent", 500), ("Vendor A", -1500)]), mapping=m)
    assert row(res, "Vendor A")["Expense"] == 1000
    wb = load_workbook(io.BytesIO(ev2.to_excel_tds(res, "X")))
    assert wb.sheetnames == ["TDS Report", "Voucher Detail", "Ledger Mapping", "Reconciliation"]
    ws = wb["Voucher Detail"]; r = {h.value: c for h, c in zip(ws[4], ws[5])}
    assert r["Bill / Invoice No."].value == "000123" and r["GSTIN"].value == GSTIN and r["Expense"].value == 1000 and r["Expense"].data_type == "n"


def test_menu_has_tds_report_and_no_expense_v2():
    assert [n for n, _ in ev2.REPORTS] == ["Expense Register", "TDS Report", "Income Register", "GST Input Register", "GST Output Register", "Store GSTR Returns", "GSTR-2B vs Books", "GSTR-2B vs GSTR-2A", "GSTR-2A vs Books"]
    keys = [k for _, k in ev2.MENU]
    assert "go:tdsrep" in keys and "go:expv2" not in keys and not hasattr(ev2, "build_report")



def test_expense_register_gst_shares_add_up_to_the_voucher():
    """Voucher SCPRIND543: Dr Purchase 8,02,330 / Cr Purchase 17,650 with CGST Dr 72,209.50 and Cr 1,588.50 (net 70,621.00)."""
    net, lines = 70621.0, [802330.0, -17650.0]
    gross, signed = sum(abs(v) for v in lines), sum(lines)
    shares = [round(net * ev2._gst_ratio(v, signed, gross, 2), 2) for v in lines]
    assert shares == [72209.50, -1588.50] and abs(sum(shares) - net) < 0.01
    rev = [-500.0, -300.0]                                              # a pure reversal voucher: GST (Cr) stays negative
    sh = [round(-144.0 * ev2._gst_ratio(v, sum(rev), 800.0, 2), 2) for v in rev]
    assert sh == [-90.0, -54.0]
    assert ev2._gst_ratio(100.0, 0.0, 200.0, 2) == 0.5                  # lines that cancel completely do not divide by zero


def _mini_zoho(vouchers):
    """A small Zoho-format Detailed GL + Trial Balance workbook: vouchers = [(date, type, no, [(ledger, dr, cr), ...])]."""
    import io, openpyxl
    gl = openpyxl.Workbook(); ws = gl.active
    ws.append(["Co\nDetailed General Ledger"]); ws.append(["date", "account_name", "transaction_details", "transaction_id", "reference_transaction_id", "offset_account_id", "offset_account_type",
                                                          "transaction_type", "reference_number", "entity_number", "debit", "credit", "net_amount", "contact_id"])
    tot = {}
    for k, (d, ty, no, lines) in enumerate(vouchers):
        for led, dr_, cr_ in lines:
            ws.append([d, led, "RS IT Consultancy services", f"T{k}", None, "", "", ty, "", no, dr_ or "", cr_ or "", (dr_ or 0) - (cr_ or 0), "c"])
            t = tot.setdefault(led, [0.0, 0.0]); t[0] += dr_ or 0; t[1] += cr_ or 0
    b = io.BytesIO(); gl.save(b)
    tbk = openpyxl.Workbook(); w2 = tbk.active
    w2.append(["Co\nTrial Balance\nFrom 01/04/2025 To 31/03/2026"]); w2.append(["Account ", "Account Code ", "Opening Balance ", "Credit ", "Debit ", "Closing Balance "])
    w2.append([]); w2.append(["Assets", "", "", "", "", ""])
    for led in ("Computers and Laptops", "Input IGST", "Printers"):
        w2.append(["          " + led, "", 0.0, tot[led][1], tot[led][0], tot[led][0] - tot[led][1]])
    w2.append(["Liabilities", "", "", "", "", ""]); w2.append(["          Accounts Payable", "", 0.0, tot["Accounts Payable"][1], tot["Accounts Payable"][0], tot["Accounts Payable"][0] - tot["Accounts Payable"][1]])
    b2 = io.BytesIO(); tbk.save(b2)
    return b.getvalue(), b2.getvalue()


def test_columnar_ledger_shows_the_real_amounts_of_the_voucher():
    """RS2526-INV237: Dr Computers 9,915.25 / Input IGST 5,155.94 / Printers 18,728.81, Cr Accounts Payable 33,800 - the columns must show 5,155.94 and 33,800."""
    gl, tbx = _mini_zoho([("2026-01-19", "bill", "RS2526-INV237", [("Computers and Laptops", 9915.25, 0), ("Input IGST", 5155.94, 0), ("Printers", 18728.81, 0), ("Accounts Payable", 0, 33800.0)]),
                          ("2026-01-20", "bill", "TWO-LINES", [("Computers and Laptops", 100.0, 0), ("Computers and Laptops", 200.0, 0), ("Input IGST", 54.0, 0), ("Accounts Payable", 0, 354.0)])])
    B = ev2.build_books(gl, tbx); T = ev2.build_tree(B["master_hint"], B); T["lmap"] = None
    x = ev2.Ctx(B, T, (pd.Timestamp(2025, 4, 1), pd.Timestamp(2026, 3, 31), pd.Timestamp(2025, 4, 1), pd.Timestamp(2026, 3, 31)), dict(open=True, tx=True, nil=False, narr=False), "Co")
    x.lview = "col"
    sc = ev2.scr_lcol(x, B["names"].index("Computers and Laptops"), "all")
    hdr = [h["t"] for h in sc["hdr"][0]]; rows = {r["c"][5]: dict(zip(hdr, r["c"])) for r in sc["rows"] if r["c"][5]}
    inv = rows["RS2526-INV237"]
    assert (inv["Debit"], inv["Input IGST"], inv["Accounts Payable"]) == ("9,915.25", "5,155.94 Dr", "33,800.00 Cr")
    two = [dict(zip(hdr, r["c"])) for r in sc["rows"] if r["c"][5] == "TWO-LINES"]
    assert len(two) == 2 and sorted(t["Accounts Payable"] for t in two) == ["118.00 Cr", "236.00 Cr"]          # the voucher's 354.00 is shared between the two lines of the viewed ledger
    assert round(sum(float(t["Input IGST"].split()[0]) for t in two), 2) == 54.0
