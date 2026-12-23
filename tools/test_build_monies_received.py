"""PII safety checks for the Cash Flow Carnival publisher."""

from __future__ import annotations

import csv
import sys
import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))

from build_monies_received import load_csv_rows, load_rows, looks_sensitive

HEADERS = [
    "Mailbox",
    "Date Received (AZ)",
    "Customer",
    "Invoice #",
    "Invoice Amount",
    "Amount Received",
    "Deposit/Paid Date",
    "Method",
    "Source",
    "Subject",
]


def payment_row(**overrides) -> list:
    row = {
        "mailbox": "GC",
        "received": "2026-12-01 09:15",
        "customer": "Lake Pleasant",
        "invoice": "4533",
        "invoice_amount": 100.00,
        "amount": 100.00,
        "deposit": "12/01/2026",
        "method": "Check",
        "source": "Office",
        "subject": "Payment received",
    }
    row.update(overrides)
    return [
        row["mailbox"],
        row["received"],
        row["customer"],
        row["invoice"],
        row["invoice_amount"],
        row["amount"],
        row["deposit"],
        row["method"],
        row["source"],
        row["subject"],
    ]


def write_workbook(path: Path, gc_rows: list[list], wd_rows: list[list] | None = None) -> None:
    wb = Workbook()
    gc = wb.active
    gc.title = "GC"
    wd = wb.create_sheet("WD")
    gc.append(HEADERS)
    wd.append(HEADERS)
    for row in gc_rows:
        gc.append(row)
    for row in wd_rows or []:
        wd.append(row)
    wb.save(path)


def write_csv(path: Path, rows: list[list]) -> None:
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(HEADERS)
        writer.writerows(rows)


class LooksSensitiveTests(unittest.TestCase):
    def test_labeled_check_numbers_are_allowed(self):
        allowed = [
            "Check #1234567",
            "Check 1234567",
            "Chk #1234567",
            "Chk 1234567",
            "CHECK #1234567",
            "check #1234567",
            "Check#1234567",
            "Check # 1234567",
            "Check No. 1234567",
            "Check number 1234567890",
            "Check #123456",
            "Check #123456789",
            "Check #12345678901",
            "Check #118237 (branch deposit)",
            "Paid by Check #1234567",
        ]
        for blob in allowed:
            with self.subTest(blob=blob):
                self.assertFalse(looks_sensitive(blob), blob)

    def test_true_sensitive_numbers_are_rejected(self):
        blocked = [
            "1234567",
            "Account 1234567890",
            "acct 987654321",
            "021000021",
            "Routing 021000021",
            "123-45-6789",
            "SSN 123-45-6789",
            "12-3456789",
            "EIN 12-3456789",
            "123456789",
        ]
        for blob in blocked:
            with self.subTest(blob=blob):
                self.assertTrue(looks_sensitive(blob), blob)

    def test_labeled_check_does_not_hide_other_sensitive_numbers(self):
        mixed = [
            "Check #1234567 account 1234567890",
            "Check #1234567 routing 021000021",
            "Check #1234567 SSN 123-45-6789",
            "Check #1234567 EIN 12-3456789",
            "Check #123-45-6789",
            "Check #12-3456789",
        ]
        for blob in mixed:
            with self.subTest(blob=blob):
                self.assertTrue(looks_sensitive(blob), blob)

    def test_empty_and_short_values_are_allowed(self):
        self.assertFalse(looks_sensitive(""))
        self.assertFalse(looks_sensitive("Check"))
        self.assertFalse(looks_sensitive("QuickBooks payment"))
        self.assertFalse(looks_sensitive("Invoice 4533"))


class PublisherRowTests(unittest.TestCase):
    def test_gc_method_labeled_check_number_is_published(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(path, [payment_row(method="Check #1234567")])
            rows = load_rows(path)
            self.assertEqual(len(rows), 1)
            self.assertEqual(rows[0]["method"], "Check #1234567")
            self.assertEqual(rows[0]["co"], "GC")

    def test_subject_and_customer_labeled_checks_are_published(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(
                path,
                [payment_row(
                    customer="Paid by Check #1234567",
                    method="Chk #7654321",
                    subject="Deposit Check 1234567890",
                )],
            )
            rows = load_rows(path)
            self.assertEqual(rows[0]["method"], "Chk #7654321")
            self.assertEqual(rows[0]["subject"], "Deposit Check 1234567890")

    def test_method_account_number_is_still_refused(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(path, [payment_row(method="Account 1234567890")])
            with self.assertRaises(SystemExit) as raised:
                load_rows(path)
            self.assertIn("GC row 2 method", str(raised.exception))
            self.assertIn("possible account, routing, SSN, or EIN", str(raised.exception))

    def test_unlabeled_long_digits_in_method_are_refused(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(path, [payment_row(method="1234567")])
            with self.assertRaises(SystemExit) as raised:
                load_rows(path)
            self.assertIn("method", str(raised.exception))

    def test_routing_ssn_and_ein_are_refused(self):
        cases = [
            ("method", "021000021"),
            ("source", "SSN 123-45-6789"),
            ("subject", "EIN 12-3456789"),
            ("customer", "Account 987654321"),
        ]
        for field, value in cases:
            with self.subTest(field=field, value=value):
                with tempfile.TemporaryDirectory() as tmp:
                    path = Path(tmp) / "Monies_Received_2026.xlsx"
                    write_workbook(path, [payment_row(**{field: value})])
                    with self.assertRaises(SystemExit) as raised:
                        load_rows(path)
                    self.assertIn(field, str(raised.exception))
                    self.assertIn("possible account, routing, SSN, or EIN", str(raised.exception))

    def test_outgoing_zelle_rows_are_not_published(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(
                path,
                [
                    payment_row(customer="Jim Bohlander", amount=2081.58, subject="We received your mobile check deposit"),
                    payment_row(
                        customer="Bank of America",
                        amount=4061.57,
                        method="Bank of America",
                        source="Bank deposit alert",
                        subject="Zelle payment of $4,061.57 to Gila Cabinet and Stone has been sent",
                    ),
                    payment_row(
                        customer="Bank of America",
                        amount=302.70,
                        method="Bank of America",
                        source="Bank deposit alert",
                        subject="Zelle payment of $302.70 to Gila Cabinet and Stone has been sent",
                    ),
                    payment_row(
                        customer="Bank of America",
                        amount=270.57,
                        method="Bank of America",
                        source="Bank deposit alert",
                        subject="Zelle payment of $270.57 to Gila Cabinet and Stone has been sent",
                    ),
                ],
            )
            rows = load_rows(path)
            self.assertEqual([row["customer"] for row in rows], ["Jim Bohlander"])
            self.assertEqual(rows[0]["i"], 0)

    def test_owner_distribution_and_early_notice_are_not_published(self):
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            write_workbook(
                path,
                [
                    payment_row(
                        customer="Amy Grulke, PLLC",
                        amount=1187.90,
                        source="BILL",
                        subject="Your payment from Amy Grulke, PLLC deposited; memo Inv IN-10034HZ",
                    ),
                    payment_row(
                        customer="Bank of America",
                        amount=7500.00,
                        method="Bank of America",
                        source="Bank deposit alert",
                        subject="NOBLE WINDOWS DOORS LLC sent you $7,500.00",
                    ),
                    payment_row(
                        customer="BANK OF AMERICA",
                        amount=1187.90,
                        method="BANK OF AMERICA",
                        source="Bank deposit alert",
                        subject="Amy Grulke, PLLC sent you a payment arriving Dec 21",
                    ),
                ],
            )
            rows = load_rows(path)
            self.assertEqual([row["customer"] for row in rows], ["Amy Grulke, PLLC"])
            self.assertEqual(rows[0]["amountCents"], 118790)

    def test_csv_loader_allows_labeled_check_and_refuses_account(self):
        with tempfile.TemporaryDirectory() as tmp:
            gc_ok = Path(tmp) / "gc.csv"
            wd_ok = Path(tmp) / "wd.csv"
            write_csv(gc_ok, [payment_row(method="Check #1234567")])
            write_csv(wd_ok, [payment_row(mailbox="WD", method="Chk 1234567")])
            rows = load_csv_rows(gc_ok, wd_ok)
            self.assertEqual([row["method"] for row in rows], ["Check #1234567", "Chk 1234567"])

            gc_bad = Path(tmp) / "gc-bad.csv"
            write_csv(gc_bad, [payment_row(method="Account 1234567890")])
            with self.assertRaises(SystemExit) as raised:
                load_csv_rows(gc_bad, wd_ok)
            self.assertIn("GC row 2 method", str(raised.exception))


if __name__ == "__main__":
    unittest.main()
