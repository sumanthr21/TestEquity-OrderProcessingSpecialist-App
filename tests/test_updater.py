import datetime as dt
import io
import os
import sys

import openpyxl

sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
import config  # noqa: E402
import op_updater as O  # noqa: E402


def test_rules_the_report_already_follows():
    assert O.map_terms("Net 30") == "Net 30 Order"
    assert O.map_terms("TE-Net 10") == "Net 10 Order"
    assert O.map_terms("Hisco-Net 30") == "Net 30 Order"
    assert O.map_terms("Guest Order-CC") == "CC Order"
    assert O.map_terms("Credit Card") == "CC Order"
    assert O.map_terms("CC Order") == "CC Order"
    assert O.task_for_standard("HISCO", "Net 30") == config.TASK_HISCO
    assert O.task_for_standard("TE ORDER", "TE-Net 10") == config.TASK_TEQUIPMENT
    assert O.task_for_standard("buyer@x.com", "TE-Net 10") == config.TASK_TEQUIPMENT
    assert O.task_for_standard("buyer@x.com", "Hisco-Net 30") == config.TASK_HISCO
    assert O.task_for_standard("buyer@x.com", "Guest Order-CC") == config.TASK_GUEST
    assert O.task_for_standard("buyer@x.com", "Net 30") == config.TASK_TESTEQUITY


def test_dates_names_files():
    assert O.week_label(dt.date(2026, 12, 9)) == "Week 2"
    assert O.next_working_day(dt.date(2026, 12, 11)) == dt.date(2026, 12, 14)        # Friday -> Monday
    assert O.canonical_agent("Gerald") == ("Gerald Gozar", True)
    assert O.canonical_agent("girlie mae ibañez") == ("Girlie Mae Ibañez", True)
    assert O.canonical_agent("Stranger") == ("Stranger", False)
    assert O.agent_from_filename("pankaj.xlsx") == "Pankaj"
    assert O.find_month_sheet(["Dec'2026", "July'2026", "Data"], dt.date(2026, 7, 6)) == "July'2026"
    assert O.output_filename("Test_Equity_-_OS_-_Order_Processing_Specialist__E-Commerce_Specialist_9-Dec-2026.xlsx",
                             dt.date(2026, 12, 10)) == \
        "Test_Equity_-_OS_-_Order_Processing_Specialist__E-Commerce_Specialist_10-Dec-2026.xlsx"


def _xlsx(rows):
    wb = openpyxl.Workbook()
    for r in rows:
        wb.active.append(r)
    b = io.BytesIO()
    wb.save(b)
    return b.getvalue()


def test_standard_eod_with_and_without_header():
    withh = O.parse_eod(_xlsx([["CONTACTS", "CONFIRMATION/PO #", "ORDER#", "PO TERMS", "NOTE", "Name"],
                               ["HISCO", "522100", "4246927", "Net 30", None, "Gerald"],
                               ["a@b.com", "WTE0515982", "4246749", "CC Order", "Line 4 lead time", "Gerald"]]), "Gerald.xlsx")
    assert not withh.errors and withh.layout == "standard" and withh.agent == "Gerald Gozar" and len(withh.rows) == 2
    assert withh.rows[0]["Task"] == config.TASK_HISCO and withh.rows[0]["Order"] == 4246927
    assert withh.rows[1]["Terms"] == "CC Order" and withh.rows[1]["Note"] is None and withh.warnings   # note not kept
    nohead = O.parse_eod(_xlsx([[None] * 5, ["TE ORDER", "P777632", "4247050", "TE-Net 10", "Windy"]]), "Windy.xlsx")
    assert nohead.layout == "standard" and nohead.agent == "Windy Anasarias"
    assert nohead.rows[0]["Task"] == config.TASK_TEQUIPMENT and nohead.rows[0]["Terms"] == "Net 10 Order"


def test_pdf_eod():
    r = O.parse_eod(_xlsx([["Contacts", "TEQUIPMENT/HISCO/TestEquity", "PO#", "Email Subject", "Order#", "Type of PO", "PO terms", "Note"],
                           [None] * 8,
                           ["a@b.edu", "Test Equity PO", "P2701681", "Re: PO", "4247492-00", "Purchase order", "Net 30", "Sent Ack", "Girlie"],
                           ["c@d.com", "Test Equity Revised PO", "77", "Fw: PO", "4247999-00", "Revised PO", "Credit Card", None, "Girlie"]]),
                    "Girlie.xlsx")
    assert not r.errors and r.layout == "pdf" and r.agent == "Girlie Mae Ibañez" and len(r.rows) == 2
    a, b = r.rows
    assert a["Task"] == "PDF - Purchase Order" and a["Terms"] == "Net 30 Order" and a["Order"] == "4247492-00"
    assert a["Task1"] == "Test Equity PO" and a["Subject"] == "Re: PO" and a["Note"] == "Sent Ack"
    assert b["Task"] == "PDF - Revised PO" and b["Terms"] == "CC Order"
    cells = O.build_cells({**a, "Agent": "Girlie Mae Ibañez"}, "Dec'26", dt.date(2026, 12, 9))
    assert cells[1] == ("s", "Dec'26") and cells[3] == ("s", "Week 2") and cells[10] == ("s", "4247492-00")
