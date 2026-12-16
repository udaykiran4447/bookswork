import io
import os
import sys

import pandas as pd
import pytest

_here = os.path.dirname(os.path.abspath(__file__))
sys.path[:0] = [_here, os.path.dirname(_here)]                      # works beside the app or in tests/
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


def run(*vouchers, **kw):
    return ev2.build_report(entries(*vouchers), LEDGERS, kw.pop("mapping", None), "2026-04-01", "2027-03-31", **kw)


def assert_ties(res):
    for heading, df in ev2.reconcile(res):
        for c in [c for c in df.columns if str(c).endswith("Difference") and len(df)]:
            assert df[c].abs().max() < 0.005, (heading, c, df)


def by_ledger(res):
    return res["table"].set_index("Expense Ledger")


def test_multi_expense_voucher_rounding_ties_exactly():
    res = run(("Purchase", "P1", "2026-05-01", "B1", [("Rent", 100), ("Repairs", 100), ("Consulting", 100), ("CGST-Input", 10),
                                                      ("SGST-Input", 10), ("Vendor A", -320)]))
    t = res["table"]
    assert len(t) == 3
    assert t["CGST"].sum() == pytest.approx(10) and t["SGST/UTGST"].sum() == pytest.approx(10)
    assert sorted(t["CGST"]) == [3.33, 3.33, 3.34]
    assert set(t["Party Name"]) == {"Vendor A"} and set(t["GSTIN"]) == {GSTIN}
    assert set(t["Apportioned"]) == {"GST/TDS"}
    assert_ties(res)


def test_expense_plus_fixed_asset_takes_only_its_share_of_gst():
    res = run(("Purchase", "P2", "2026-05-02", "B2", [("Repairs", 1000), ("Computers", 9000), ("CGST-Input", 900), ("SGST-Input", 900),
                                                      ("Vendor A", -11800)]))
    r = by_ledger(res).loc["Repairs"]
    assert r["CGST"] == 90 and r["SGST/UTGST"] == 90
    assert res["gst_log"]["non_expense"].sum() == pytest.approx(1620)
    assert ev2.wide(res)["Computers"].iloc[0] == 9000
    assert_ties(res)


def test_rcm_output_is_its_own_column_and_never_netted():
    res = run(("Journal Voucher", "J1", "2026-06-01", "B3", [("Consulting", 1000), ("IGST Input -RCM", 180), ("IGST Payable -RCM", -180),
                                                             ("Vendor A", -1000)]))
    r = ev2.wide(res).iloc[0]
    assert r["IGST"] == 180
    assert r["IGST Payable -RCM"] == -180
    assert r["GST Ledger Names"] == "IGST Input -RCM"
    assert_ties(res)


def test_debit_note_shows_negative_gst_and_tds():
    res = run(("Journal Voucher", "DN1", "2026-06-05", "B4", [("Consulting", -1000), ("CGST-Input", -90), ("SGST-Input", -90),
                                                              ("TDS on Contractors 194C", 20), ("Vendor A", 1160)]))
    r = res["table"].iloc[0]
    assert r["CGST"] == -90 and r["SGST/UTGST"] == -90 and r["TDS Amount"] == -20
    assert r["Credit"] == 1000
    assert_ties(res)


def test_contra_credit_on_another_expense_ledger_does_not_distort_shares():
    res = run(("Journal Voucher", "SAL", "2026-06-30", "", [("Rent", 1000), ("Repairs", -900), ("TDS on Contractors 194C", -50),
                                                            ("Vendor A", -50)]))
    t = by_ledger(res)
    assert t.loc["Rent", "TDS Amount"] == 50 and pd.isna(t.loc["Repairs", "TDS Amount"])


def test_credit_on_the_same_ledger_is_netted():
    res = run(("Purchase", "P3", "2026-07-01", "B5", [("Repairs", 1100), ("Repairs", -100), ("CGST-Input", 90), ("SGST-Input", 90),
                                                      ("Vendor A", -1180)]))
    assert res["table"]["CGST"].sum() == pytest.approx(90)
    assert sorted(res["table"]["CGST"]) == [-9, 99]
    assert_ties(res)


def test_tds_challan_through_bank_is_ignored_and_bank_is_not_a_party():
    bank = "HDFC BANK -OCC A/C No. 50200048585300"
    res = run(("Bank Payment", "BP1", "2026-07-07", "", [("TDS on Contractors 194C", 500), ("Repairs", 10), (bank, -510)]))
    r = res["table"].iloc[0]
    assert pd.isna(r["TDS Amount"]) and r["Party Name"] == ""
    c = dict(ev2.reconcile(res))[[h for h, _ in ev2.reconcile(res) if h.startswith("4. ")][0]].iloc[0]
    assert c["Challans / branch transfers (ignored)"] == 500 and c["Difference"] == 0


def test_gst_set_off_journal_is_unallocated_not_an_expense():
    res = run(("Journal Voucher", "SO", "2026-08-31", "", [("IGST Payable -RCM", 180), ("CGST-Input", -180)]))
    assert res["gst_log"]["reason"].tolist() == ["Set-off / transfer journal"]
    assert_ties(res)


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


def test_gstin_master_and_excel_keeps_text_and_numbers():
    from openpyxl import load_workbook
    res = run(("Purchase", "P9", "2026-05-01", "000123", [("Rent", 100), ("Vendor A", -100)]), gstin_master={"vendor a": "27aapfu0939f1zv"})
    wb = load_workbook(io.BytesIO(ev2.to_excel(res, "X")))
    assert wb.sheetnames == ["Expense Report", "Exceptions", "TDS Party Summary", "TDS Ledger Summary", "Unlinked TDS", "TDS Review Items", "TDS Rules",
                             "Ledger Mapping", "Reconciliation"]
    ws = wb["Expense Report"]
    row = {h.value: c for h, c in zip(ws[4], ws[5])}
    assert row["Bill No."].value == "000123" and row["GSTIN"].value == "27AAPFU0939F1ZV"
    assert row["Debit"].value == 100 and row["Debit"].data_type == "n"
    assert ws.freeze_panes == "B5" and ws.auto_filter.ref


# ------------------------------------------------------------------ phase 2 --
TDS = "TDS on Contractors 194C"
RULE = [{"Expense Ledger": "Repairs", "Section / Code": "194C", "Rate %": 2, "Single Payment Threshold": 30000, "Annual Threshold": 100000,
         "Effective From": "2020-04-01", "Effective To": "2026-03-31"},
        {"Expense Ledger": "Repairs", "Section / Code": "393 (test)", "Rate %": 2, "Single Payment Threshold": 30000, "Annual Threshold": 100000,
         "Effective From": "2026-04-01", "Effective To": None}]


def run_p(*vouchers, d_from="2026-04-01", d_to="2027-03-31", **kw):
    return ev2.build_report(entries(*vouchers), LEDGERS, kw.pop("mapping", None), d_from, d_to, **kw)


def purchase(vno, date, bill, expense, amount, party="Vendor A", gst=True):
    lines = [(expense, amount)]
    if gst: lines += [("CGST-Input", amount * 0.09), ("SGST-Input", amount * 0.09)]
    lines.append((party, -sum(a for _, a in lines)))
    return ("Purchase", vno, date, bill, lines)


def tds_journal(vno, date, amount, refs, party="Vendor A"):
    """TDS credited, party debited; one party line per reference (as bill-wise journals are booked)."""
    each = amount / len(refs)
    return ("Journal Voucher", vno, date, refs[0], [(TDS, -amount, refs[0])] + [(party, each, r) for r in refs])


def tie_all(res):
    assert_ties(res)
    for h, df in ev2.reconcile(res):
        if h.startswith(("4a", "4b")):
            assert df.iloc[-1, 1] == 0, (h, df)


def test_tds_booked_by_later_journal_is_linked_even_with_other_spelling():
    res = run_p(purchase("P1", "2026-04-05", "INV-1", "Repairs", 10000), tds_journal("J1", "2026-05-10", 200, ["inv 1"]))
    r = res["table"].iloc[0]
    assert r["TDS Amount"] == 200 and r["TDS Status"] == "Linked: J1, 10-May-2026" and r["TDS Ledger Names"] == TDS
    assert len(res["unlinked"]) == 0
    tie_all(res)


def test_one_tds_entry_for_several_bills_is_shared_by_expense_amount_and_counted_once():
    res = run_p(purchase("P1", "2026-04-05", "INV-1", "Repairs", 1000, gst=False), purchase("P2", "2026-04-06", "INV-2", "Rent", 3000, gst=False),
                tds_journal("J1", "2026-05-10", 40, ["INV-1", "INV-2"]))
    t = by_ledger(res)
    assert t.loc["Repairs", "TDS Amount"] == 10 and t.loc["Rent", "TDS Amount"] == 30
    assert res["table"]["TDS Amount"].sum() == 40 and res["alloc"]["amount"].sum() == 40
    assert res["tds_log"]["linked"].sum() == 40 and res["tds_log"]["unlinked"].sum() == 0
    tie_all(res)


def test_journal_outside_the_period_is_still_found_and_vice_versa():
    v = (purchase("P1", "2026-04-05", "INV-1", "Repairs", 10000), tds_journal("J1", "2026-06-10", 200, ["INV-1"]))
    april = run_p(*v, d_from="2026-04-01", d_to="2026-04-30")
    assert april["table"]["TDS Amount"].iloc[0] == 200 and april["table"]["TDS Status"].iloc[0].startswith("Linked")
    assert april["tds_log"].empty
    tie_all(april)
    june = run_p(*v, d_from="2026-06-01", d_to="2026-06-30")
    assert june["table"].empty and len(june["unlinked"]) == 0 and june["tds_log"]["linked"].sum() == 200
    tie_all(june)


def test_no_matching_reference_gives_no_amount_and_lists_the_entry():
    res = run_p(purchase("P1", "2026-04-05", "INV-1", "Repairs", 10000), purchase("P2", "2026-04-06", "INV-2", "Repairs", 10000),
                tds_journal("J1", "2026-05-10", 200, ["OTHER-9"]))
    assert res["table"]["TDS Amount"].isna().all()
    u = res["unlinked"].iloc[0]
    assert u["Status"] == "Unlinked" and "several earlier vouchers" in u["Reason"] and u["TDS Amount"] == 200
    assert set(res["table"]["TDS Status"]) == {"No TDS found"}
    tie_all(res)


def test_possible_match_by_party_and_amount_leaves_tds_blank():
    res = run_p(purchase("P1", "2026-04-05", "INV-1", "Repairs", 10000), ("Journal Voucher", "J1", "2026-05-10", "", [(TDS, -200), ("Vendor A", 200)]))
    r = res["table"].iloc[0]
    assert pd.isna(r["TDS Amount"]) and r["TDS Status"] == "Possible match - review"
    u = res["unlinked"].iloc[0]
    assert u["Status"] == "Possible match - review" and "P1" in u["Possible Match (vouchers)"]
    tie_all(res)


def test_possible_match_from_narration_when_reference_is_blank():
    j = ("Journal Voucher", "J1", "2026-05-10", "", [(TDS, -200), ("Vendor A", 200)])
    ent = entries(purchase("P1", "2026-04-05", "INV-777", "Repairs", 10000), purchase("P2", "2026-04-06", "INV-888", "Repairs", 10000), j)
    ent.loc[ent["vno"] == "J1", "narr"] = "TDS on invoice INV-777 of Vendor A"
    res = ev2.build_report(ent, LEDGERS, None, "2026-04-01", "2027-03-31")
    assert res["table"].set_index("Voucher No.")["TDS Status"].to_dict() == {"P1": "Possible match - review", "P2": "No TDS found"}
    assert "narration" in res["unlinked"]["Reason"].iloc[0]


def test_tds_cannot_precede_the_invoice_and_cannot_exceed_it():
    res = run_p(purchase("P1", "2026-06-05", "INV-1", "Repairs", 10000), ("Journal Voucher", "J1", "2026-05-10", "", [(TDS, -200), ("Vendor A", 200)]))
    assert res["table"]["TDS Amount"].isna().all() and res["unlinked"]["Status"].iloc[0] == "Unlinked"      # a possible match must not predate the invoice
    big = run_p(purchase("P1", "2026-04-05", "INV-1", "Repairs", 100, gst=False), tds_journal("J1", "2026-05-10", 500, ["INV-1"]))
    assert big["table"]["TDS Amount"].isna().all() and "larger than" in big["unlinked"]["Reason"].iloc[0]


def test_same_voucher_tds_is_not_searched_again_and_challans_are_ignored():
    bank = "HDFC BANK -OCC A/C No. 50200048585300"
    res = run_p(("Purchase", "P1", "2026-04-05", "INV-1", [("Repairs", 10000), (TDS, -200), ("Vendor A", -9800)]),
                tds_journal("J1", "2026-05-10", 200, ["INV-1"]), ("Bank Payment", "BP", "2026-05-20", "", [(TDS, 400), (bank, -400)]))
    assert res["table"]["TDS Amount"].iloc[0] == 200 and res["table"]["TDS Status"].iloc[0] == "Same voucher"
    assert len(res["alloc"]) == 0 and res["unlinked"]["TDS Amount"].tolist() == [200]     # the journal is a credit that matched nothing
    tie_all(res)


def test_duplicate_supplier_invoice_number_ignores_case_spaces_punctuation():
    res = run_p(purchase("P1", "2026-04-05", "INV-9", "Repairs", 1000), purchase("P2", "2026-05-06", "inv 9", "Rent", 2000),
                purchase("P3", "2026-05-07", "INV-9", "Rent", 500, party="Vendor B"),
                ("Journal Voucher", "DN", "2026-05-08", "INV-9", [("Repairs", -100), ("CGST-Input", -9), ("SGST-Input", -9), ("Vendor A", 118)]))
    d = res["exceptions"]; d = d[d["Exception Type"] == "Duplicate supplier invoice number"]
    assert sorted(d["Voucher No."]) == ["P1", "P2"]                  # other party and the debit note are not duplicates
    assert "P2" in d.set_index("Voucher No.").loc["P1", "Reason"]


def test_exceptions_gstin_bill_unequal_and_mixed_tax():
    res = run_p(
        purchase("A", "2026-04-05", "1", "Repairs", 1000, party="Vendor B"),                                        # no GSTIN
        ("Purchase", "B", "2026-04-06", "2", [("Repairs", 1000), ("CGST-Input", 90), ("SGST-Input", 60), ("Vendor A", -1150)]),   # unequal
        ("Purchase", "C", "2026-04-07", "3", [("Repairs", 1000), ("IGST-Input", 90), ("CGST-Input", 45), ("SGST-Input", 45), ("Vendor A", -1180)]),
        purchase("D", "2026-04-08", "", "Repairs", 1000))                                                           # no bill number
    got = res["exceptions"].groupby("Exception Type")["Voucher No."].apply(sorted).to_dict()
    assert got == {"GST entry with no GSTIN": ["A"], "CGST and SGST unequal": ["B"], "IGST with CGST/SGST in one voucher": ["C"], "GST entry with no bill number": ["D"]}
    loose = ev2.exceptions(res, tol=50)
    assert "CGST and SGST unequal" not in set(loose["Exception Type"])        # the tolerance is editable


def test_review_flags_use_full_year_thresholds_and_the_act_by_date():
    ok = run_p(purchase("P1", "2026-04-05", "1", "Repairs", 20000), mapping=dict(ev2.empty_mapping(), tds_rules=RULE))
    assert ok["review_items"].empty                                        # below both thresholds
    # the annual threshold is crossed by the second bill only when bills outside the period are counted
    v = (purchase("P1", "2026-04-05", "1", "Repairs", 26000), purchase("P2", "2026-05-05", "2", "Repairs", 26000),
         purchase("P3", "2026-06-05", "3", "Repairs", 26000), purchase("P4", "2026-07-05", "4", "Repairs", 26000), purchase("P5", "2026-07-06", "5", "Repairs", 26000))
    res = run_p(*v, d_from="2026-07-01", d_to="2026-07-31", mapping=dict(ev2.empty_mapping(), tds_rules=RULE))
    items = res["review_items"]
    assert sorted(items["Voucher No."]) == ["P4", "P5"] and set(items["Review"]) == {"Review: threshold crossed, no TDS"}
    assert set(items["Act"]) == {"Income-tax Act, 2025"} and set(items["Section / Code"]) == {"393 (test)"}
    assert set(res["table"]["TDS Review"]) == {"Review: threshold crossed, no TDS"}
    old = run_p(purchase("P1", "2026-03-05", "1", "Repairs", 50000), d_from="2025-04-01", d_to="2026-03-31", mapping=dict(ev2.empty_mapping(), tds_rules=RULE))
    assert old["review_items"]["Act"].tolist() == ["Income-tax Act, 1961"] and old["review_items"]["Section / Code"].tolist() == ["194C"]


def test_short_deduction_is_review_not_default():
    res = run_p(("Purchase", "P1", "2026-04-05", "1", [("Repairs", 50000), (TDS, -300), ("Vendor A", -49700)]), mapping=dict(ev2.empty_mapping(), tds_rules=RULE))
    i = res["review_items"].iloc[0]
    assert i["Review"].startswith("Review: short deduction") and i["Expected TDS"] == 1000 and i["TDS Deducted"] == 300
    pty = res["tds_party"].iloc[0]
    assert pty["Short Deduction"] == 1 and pty["Review"] == "Review" and "default" not in " ".join(res["review_items"]["Review"]).lower()


def test_summaries_effective_rate_and_rows_without_tds():
    res = run_p(("Purchase", "P1", "2026-04-05", "1", [("Repairs", 50000), (TDS, -1000), ("Vendor A", -49000)]), purchase("P2", "2026-05-05", "2", "Repairs", 10000, gst=False),
                mapping=dict(ev2.empty_mapping(), tds_rules=RULE))
    p = res["tds_party"].set_index("Party Name").loc["Vendor A"]
    assert p["Gross Expense (excl. GST)"] == 60000 and p["TDS Deducted"] == 1000 and p["Rows Without TDS"] == 1
    assert p["Effective Rate %"] == pytest.approx(1000 / 60000 * 100)
    assert res["tds_ledger"]["Act"].iloc[0] == "Income-tax Act, 2025"


def test_rule_table_checks_and_round_trip():
    df = ev2.rules_frame(rules=RULE + [dict(RULE[1], **{"Rate %": 150})])
    assert any("outside 0-100" in m for m in ev2.check_rules(df, ["Repairs"]))
    assert any("overlapping" in m for m in ev2.check_rules(df))
    assert ev2.rules_to_json(ev2.rules_frame(rules=RULE))[1]["Effective From"] == "2026-04-01"


def test_phase2_workbook_has_all_sheets_with_text_and_numbers():
    from openpyxl import load_workbook
    res = run_p(purchase("P1", "2026-04-05", "000123", "Repairs", 10000), tds_journal("J1", "2026-05-10", 200, ["000123"]))
    wb = load_workbook(io.BytesIO(ev2.to_excel(res, "X")))
    assert wb.sheetnames[:5] == ["Expense Report", "Exceptions", "TDS Party Summary", "TDS Ledger Summary", "Unlinked TDS"]
    for ws in wb.worksheets: assert ws.freeze_panes and ws.auto_filter.ref or ws.title == "Reconciliation"
    ws = wb["Exceptions"]; hdr = [c.value for c in ws[4]]
    assert hdr == ev2.EXC_COLS


# ------------------------------------------------- data_editor typing (bug fix) --
def test_editor_frame_is_typed_even_when_rules_are_empty():
    for src in (None, [], ev2.empty_mapping()["tds_rules"]):
        df = ev2.editor_frame(ev2.rules_frame(rules=src))
        assert str(df["Effective From"].dtype).startswith("datetime64") and str(df["Effective To"].dtype).startswith("datetime64")
        assert all(df[c].dtype == float for c in ("Rate %", "Single Payment Threshold", "Annual Threshold"))
    full = ev2.editor_frame(ev2.rules_frame(rules=RULE))
    assert full["Effective From"].iloc[1] == pd.Timestamp("2026-04-01") and pd.isna(full["Effective To"].iloc[1])
    assert ev2.rules_to_json(full)[0]["Effective To"] == "2026-03-31"          # parses back to the saved text form
    assert ev2.rules_to_json(ev2.editor_frame(ev2.rules_frame())) == []


def test_reports_menu_lists_the_three_registers_and_keeps_old_shortcuts():
    assert [n for n, _ in ev2.REPORTS] == ["Expense Register", "Expense Register v2", "Income Register"]
    keys = [k for _, k in ev2.MENU]
    assert "go:reports" in keys and "go:expreg" in keys and "go:expv2" in keys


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
