"""Parser and Outlook-store checks for the office-PC Cash Flow Carnival update.

No live mailboxes are read. Fake Outlook objects stand in for classic COM.
"""

from __future__ import annotations

import io
import os
import sys
import tempfile
import unittest
from contextlib import redirect_stdout
from datetime import datetime
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import patch
from zoneinfo import ZoneInfo

import cash_flow_update
from cash_flow_update import (
    GC_ADDRESS,
    WD_ADDRESS,
    bank_key,
    check_setup,
    fingerprint,
    gmail_consent,
    is_new,
    parse_message,
    read_outlook,
    store_for_address,
)

AZ = ZoneInfo("America/Phoenix")
WHEN = datetime(2026, 11, 24, 9, 15, tzinfo=AZ)
SINCE = datetime(2026, 11, 20, tzinfo=AZ)
ROOT = Path(__file__).resolve().parents[1]


class FakeItems(list):
    def Sort(self, *_args, **_kwargs) -> None:
        self.sort(key=lambda item: item.ReceivedTime, reverse=True)


class FakeMail:
    def __init__(self, subject: str, body: str, received: datetime, unread: bool = True):
        self.Subject = subject
        self.Body = body
        self.HTMLBody = ""
        self.ReceivedTime = received
        self.UnRead = unread
        self.saved = False
        self.moved = False
        self.deleted = False
        self.sent = False

    def Save(self) -> None:
        self.saved = True

    def Move(self, *_args, **_kwargs) -> None:
        self.moved = True

    def Delete(self) -> None:
        self.deleted = True

    def Send(self) -> None:
        self.sent = True


class FakeFolder:
    def __init__(self, items: list[FakeMail], children: list | None = None):
        self.Items = FakeItems(items)
        self.Folders = children or []


class FakeStore:
    def __init__(self, display_name: str, inbox: FakeFolder):
        self.DisplayName = display_name
        self._inbox = inbox

    def GetDefaultFolder(self, folder_id: int) -> FakeFolder:
        if folder_id != 6:
            raise AssertionError(f"unexpected folder {folder_id}")
        return self._inbox


class FakeAccount:
    def __init__(self, smtp: str, store: FakeStore):
        self.SmtpAddress = smtp
        self.DisplayName = smtp
        self.DeliveryStore = store


class FakeNamespace:
    def __init__(self, accounts=None, stores=None, folders=None):
        self.Accounts = accounts or []
        self.Stores = stores or []
        self.Folders = folders or []


def payment_mail(invoice: str, amount: str, txn: str, received: datetime = WHEN) -> FakeMail:
    return FakeMail(
        f"Payment received: Invoice #{invoice}-(WD Customer)",
        f"You received a payment of ${amount}\nTransaction ID {txn}\nInvoice #{invoice}",
        received,
    )


class ParseTests(unittest.TestCase):
    def test_payment_received_is_kept(self):
        item = parse_message(
            "Payment received: Invoice #4533-(26-KB-Mark Kampf remodel-222)",
            "You received a payment of $4,750.00\nTransaction ID ABC123XYZ\nInvoice #4533",
            WHEN,
            "GC",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["invoice"], "4533")
        self.assertEqual(item["amount_cents"], 475000)
        self.assertEqual(item["qb_id"], "ABC123XYZ")
        self.assertIn("222", item["subject"])
        self.assertEqual(item["deposit"], "11/24/2026")
        self.assertEqual(item["received"][:10], "2026-11-24")

    def test_wd_payment_is_tagged_wd(self):
        item = parse_message(
            "Payment received: Invoice #1291-(GREG FOX)",
            "You received a payment of $2,251.93\nTransaction ID WD123456\nInvoice #1291",
            WHEN,
            "WD",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["co"], "WD")
        self.assertEqual(fingerprint(item)[0], "WD")

    def test_money_on_its_way_is_ignored(self):
        self.assertIsNone(parse_message(
            "Your money's on its way",
            "Payment received $4,750.00 and $1,325.00 will be deposited",
            WHEN,
            "GC",
        ))

    def test_pending_avidpay_is_ignored(self):
        self.assertIsNone(parse_message(
            "AvidPay deposit alert",
            "AvidPay CK6531 for $50,000.00 is pending and will arrive",
            WHEN,
            "GC",
        ))

    def test_posted_bank_deposit_is_kept(self):
        item = parse_message(
            "Bank of America deposit posted",
            "A posted deposit of $50,000.00 from AvidPay CK6531",
            WHEN,
            "GC",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["kind"], "bank")
        self.assertEqual(item["amount_cents"], 5_000_000)
        self.assertEqual(item["deposit"], "11/24/2026")

    def test_outgoing_zelle_alert_is_ignored(self):
        self.assertIsNone(parse_message(
            "Zelle® payment of $795.00 to B&E GRANITE COUNTERTOP LLC has been sent",
            "Zelle® payment of $795.00 to B&E GRANITE COUNTERTOP LLC has been sent\nBank of America",
            WHEN,
            "GC",
        ))

    def test_withdrawal_alert_is_ignored(self):
        self.assertIsNone(parse_message(
            "A withdrawal was made over the limit you set",
            "A withdrawal was made over the limit you set\nAmount $7,642.81\nBank of America",
            WHEN,
            "GC",
        ))

    def test_payment_confirmation_alert_is_ignored(self):
        self.assertIsNone(parse_message(
            "Payment Confirmation",
            "Payment Confirmation\n$286.23\nBANK OF AMERICA",
            WHEN,
            "GC",
        ))

    def test_non_deposit_bofa_alert_is_ignored(self):
        self.assertIsNone(parse_message(
            "Bank of America alert",
            "Bank of America\nYour available balance is $1,234.56",
            WHEN,
            "GC",
        ))

    def test_internal_noble_transfer_is_ignored(self):
        self.assertIsNone(parse_message(
            "NOBLE WINDOWS DOORS LLC sent you $7,500.00",
            "NOBLE WINDOWS DOORS LLC sent you $7,500.00\nBank of America",
            WHEN,
            "GC",
        ))
        self.assertIsNone(parse_message(
            "Noble General Contracting sent you $1,200.00",
            "Noble General Contracting sent you $1,200.00\nBank of America",
            WHEN,
            "WD",
        ))

    def test_houzz_invoice_payment_is_kept(self):
        item = parse_message(
            "Payment received: Invoice #IN-10037HZ-(Therapez)",
            " $722.50\nPayment has been received\n Customer name Therapez \n Invoice no. IN-10037HZ \n"
            " Invoice amount $722.50 \n Authorization ID 13aq3zju6590 \n",
            WHEN,
            "GC",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["customer"], "Therapez")
        self.assertEqual(item["invoice"], "IN-10037HZ")
        self.assertEqual(item["amount_cents"], 72250)
        self.assertEqual(item["qb_id"], "13aq3zju6590")

    def test_partial_payment_records_amount_received_only(self):
        item = parse_message(
            "Payment received: Invoice #1450-(Michele Andreasen)",
            " $2654.53\nPayment has been received\n Customer name Michele Andreasen \n Invoice no. 1450 \n"
            " Invoice amount $4424.22 \n Invoice total $2654.53 \n Outstanding balance $1769.69 \n"
            " Authorization ID 14aq9yrugu5i \n",
            WHEN,
            "WD",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["amount_cents"], 265453)
        self.assertEqual(item["invoice_amount"], 4424.22)
        self.assertEqual(item["qb_id"], "14aq9yrugu5i")
        self.assertFalse(is_new(item, {"14AQ9YRUGU5I"}, set(), set()))

    def test_bianca_brown_rent_zelle_is_ignored(self):
        self.assertIsNone(parse_message(
            "BIANCA S BROWN sent you $688.00",
            "BIANCA S BROWN sent you $688.00\nMemo: rent\nBank of America",
            WHEN,
            "GC",
        ))

    def test_sugey_moreno_rent_zelle_is_ignored(self):
        self.assertIsNone(parse_message(
            "SUGEY MORENO sent you $1,400.00",
            "SUGEY MORENO sent you $1,400.00\nMemo: house\nBank of America",
            WHEN,
            "GC",
        ))
        self.assertIsNone(parse_message(
            "Zelle payment received",
            "Sugey Moreno sent you $1,400.00 for house\nBank of America deposit alert",
            WHEN,
            "GC",
        ))

    def test_incoming_customer_bofa_payment_is_kept(self):
        item = parse_message(
            "Amy Grulke, PLLC sent you a payment",
            "Amy Grulke, PLLC sent you a payment of $1,187.90\nBank of America",
            WHEN,
            "GC",
        )
        self.assertIsNotNone(item)
        self.assertEqual(item["kind"], "bank")
        self.assertEqual(item["amount_cents"], 118790)
        self.assertEqual(item["customer"], "Arbor Therapy (Amy Grulke, PLLC)")
        self.assertIn("Rep: George (007)", item["subject"])

    def test_duplicate_quickbooks_id_is_not_new(self):
        item = parse_message(
            "Payment received: Invoice #4534-(Mark Kampf-222)",
            "Payment of $1,325.00\nTransaction ID SAMEID1",
            WHEN,
            "GC",
        )
        self.assertFalse(is_new(item, {"SAMEID1"}, set(), set()))

    def test_bank_dedupe_uses_date_amount_and_customer(self):
        item = parse_message(
            "Deposit posted",
            "Customer: Argo Marina\nA posted deposit of $50,000.00 AvidPay",
            WHEN,
            "GC",
        )
        self.assertFalse(is_new(item, set(), set(), {bank_key(item)}))
        self.assertEqual(fingerprint(item)[0], "GC")

    def test_renamed_avidpay_row_still_dedupes(self):
        item = parse_message(
            "Deposit posted",
            "Customer: AvidPay\nA posted deposit of $39,997.45 AvidPay",
            WHEN,
            "GC",
        )
        self.assertIsNotNone(item)
        self.assertFalse(is_new(item, set(), set(), {("2026-11-24", item["amount_cents"], "avidpay")}))


class OutlookStoreTests(unittest.TestCase):
    def test_store_found_by_account_smtp(self):
        store = FakeStore(GC_ADDRESS, FakeFolder([]))
        namespace = FakeNamespace(accounts=[FakeAccount(GC_ADDRESS, store)])
        self.assertIs(store_for_address(namespace, GC_ADDRESS), store)

    def test_store_found_by_classic_store_display_name(self):
        store = FakeStore(f"Store: {WD_ADDRESS}", FakeFolder([]))
        namespace = FakeNamespace(stores=[store])
        self.assertIs(store_for_address(namespace, WD_ADDRESS), store)

    def test_store_found_by_root_folder_name(self):
        store = FakeStore(WD_ADDRESS, FakeFolder([]))
        folder = SimpleNamespace(Name=f"Store: {WD_ADDRESS}", Store=store)
        namespace = FakeNamespace(folders=[folder])
        self.assertIs(store_for_address(namespace, WD_ADDRESS), store)

    def test_read_outlook_reads_gc_and_wd_stores(self):
        gc_mail = payment_mail("4533", "4,750.00", "GCMAIL01")
        wd_mail = payment_mail("1291", "2,251.93", "WDMAIL01")
        gc_store = FakeStore(f"Store: {GC_ADDRESS}", FakeFolder([gc_mail]))
        wd_store = FakeStore(f"Store: {WD_ADDRESS}", FakeFolder([wd_mail]))
        namespace = FakeNamespace(stores=[gc_store, wd_store])
        found = read_outlook(SINCE, namespace=namespace)
        by_box = {item["co"]: item for item in found}
        self.assertEqual(set(by_box), {"GC", "WD"})
        self.assertEqual(by_box["GC"]["qb_id"], "GCMAIL01")
        self.assertEqual(by_box["WD"]["qb_id"], "WDMAIL01")
        self.assertEqual(by_box["WD"]["amount_cents"], 225193)

    def test_read_outlook_uses_same_inbox_pattern_for_wd_subfolder(self):
        nested = payment_mail("1400", "100.00", "WDNEST01")
        inbox = FakeFolder([], children=[FakeFolder([nested])])
        gc_store = FakeStore(GC_ADDRESS, FakeFolder([]))
        wd_store = FakeStore(WD_ADDRESS, inbox)
        namespace = FakeNamespace(
            accounts=[FakeAccount(GC_ADDRESS, gc_store), FakeAccount(WD_ADDRESS, wd_store)]
        )
        found = read_outlook(SINCE, namespace=namespace)
        self.assertEqual(len(found), 1)
        self.assertEqual(found[0]["co"], "WD")
        self.assertEqual(found[0]["qb_id"], "WDNEST01")

    def test_old_mail_is_skipped(self):
        old = payment_mail("1100", "50.00", "OLDMAIL1", datetime(2026, 11, 1, 8, 0, tzinfo=AZ))
        gc_store = FakeStore(GC_ADDRESS, FakeFolder([old]))
        wd_store = FakeStore(WD_ADDRESS, FakeFolder([]))
        namespace = FakeNamespace(stores=[gc_store, wd_store])
        self.assertEqual(read_outlook(SINCE, namespace=namespace), [])

    def test_reading_mail_does_not_mutate_messages(self):
        gc_mail = payment_mail("4533", "4,750.00", "GCMAIL01")
        wd_mail = payment_mail("1291", "2,251.93", "WDMAIL01")
        namespace = FakeNamespace(stores=[
            FakeStore(GC_ADDRESS, FakeFolder([gc_mail])),
            FakeStore(WD_ADDRESS, FakeFolder([wd_mail])),
        ])
        read_outlook(SINCE, namespace=namespace)
        for mail in (gc_mail, wd_mail):
            self.assertTrue(mail.UnRead)
            self.assertFalse(mail.saved)
            self.assertFalse(mail.moved)
            self.assertFalse(mail.deleted)
            self.assertFalse(mail.sent)

    def test_missing_wd_store_is_an_error(self):
        namespace = FakeNamespace(stores=[FakeStore(GC_ADDRESS, FakeFolder([]))])
        with self.assertRaises(RuntimeError) as raised:
            read_outlook(SINCE, namespace=namespace)
        self.assertIn(WD_ADDRESS, str(raised.exception))

    def test_wd_batch_mail_is_still_ignored(self):
        batch = FakeMail(
            "Your money's on its way",
            "Payment received $2,251.93 will be deposited",
            WHEN,
        )
        namespace = FakeNamespace(stores=[
            FakeStore(GC_ADDRESS, FakeFolder([])),
            FakeStore(WD_ADDRESS, FakeFolder([batch])),
        ])
        self.assertEqual(read_outlook(SINCE, namespace=namespace), [])


class SetupTests(unittest.TestCase):
    def test_gmail_oauth_files_are_not_required(self):
        source = Path(cash_flow_update.__file__).read_text(encoding="utf-8")
        self.assertNotIn("gmail-token.json", source)
        self.assertNotIn("gmail-client.json", source)
        self.assertNotIn("read_gmail", source)
        self.assertFalse(hasattr(cash_flow_update, "GMAIL_TOKEN"))
        self.assertFalse(hasattr(cash_flow_update, "read_gmail"))

    def test_deprecated_gmail_consent_explains_outlook(self):
        buffer = io.StringIO()
        with redirect_stdout(buffer):
            gmail_consent()
        text = buffer.getvalue()
        self.assertIn("no longer needed", text)
        self.assertIn(WD_ADDRESS, text)
        self.assertIn("classic Outlook", text)

    def test_check_passes_without_gmail_setup(self):
        gc_store = FakeStore(f"Store: {GC_ADDRESS}", FakeFolder([]))
        wd_store = FakeStore(f"Store: {WD_ADDRESS}", FakeFolder([]))
        namespace = FakeNamespace(stores=[gc_store, wd_store])
        fake_win32 = SimpleNamespace(client=SimpleNamespace())
        with tempfile.TemporaryDirectory() as tmp:
            workbook = Path(tmp) / "Monies_Received_2026.xlsx"
            workbook.write_bytes(b"xlsx")
            repo = Path(tmp) / "repo"
            (repo / "tools").mkdir(parents=True)
            (repo / "tools" / "build_monies_received.py").write_text("# stub\n", encoding="utf-8")
            env = {"FIELD_LEDGER_PASSCODE": "set-but-not-printed"}
            buffer = io.StringIO()
            with patch.dict(os.environ, env, clear=False), \
                    patch.object(cash_flow_update, "WORKBOOK", workbook), \
                    patch.object(cash_flow_update, "REPO", repo), \
                    patch.dict(sys.modules, {"win32com": fake_win32, "win32com.client": fake_win32.client}), \
                    patch.object(cash_flow_update, "outlook_namespace", return_value=namespace), \
                    redirect_stdout(buffer):
                self.assertEqual(check_setup(), 0)
            output = buffer.getvalue()
            self.assertIn("Setup looks ready", output)
            self.assertNotIn("Gmail", output)
            self.assertNotIn("set-but-not-printed", output)

    def test_check_reports_missing_wd_store(self):
        namespace = FakeNamespace(stores=[FakeStore(GC_ADDRESS, FakeFolder([]))])
        fake_win32 = SimpleNamespace(client=SimpleNamespace())
        with tempfile.TemporaryDirectory() as tmp:
            workbook = Path(tmp) / "Monies_Received_2026.xlsx"
            workbook.write_bytes(b"xlsx")
            repo = Path(tmp) / "repo"
            (repo / "tools").mkdir(parents=True)
            (repo / "tools" / "build_monies_received.py").write_text("# stub\n", encoding="utf-8")
            buffer = io.StringIO()
            with patch.dict(os.environ, {"FIELD_LEDGER_PASSCODE": "x"}, clear=False), \
                    patch.object(cash_flow_update, "WORKBOOK", workbook), \
                    patch.object(cash_flow_update, "REPO", repo), \
                    patch.dict(sys.modules, {"win32com": fake_win32, "win32com.client": fake_win32.client}), \
                    patch.object(cash_flow_update, "outlook_namespace", return_value=namespace), \
                    redirect_stdout(buffer):
                self.assertEqual(check_setup(), 1)
            self.assertIn(WD_ADDRESS, buffer.getvalue())

    def test_installer_and_readme_drop_gmail_oauth(self):
        installer = (ROOT / "tools" / "install_cash_flow_task.ps1").read_text(encoding="utf-8")
        readme = (ROOT / "README.md").read_text(encoding="utf-8")
        self.assertNotIn("--gmail-consent", installer)
        self.assertNotIn("google-auth", installer)
        self.assertNotIn("OAuth desktop client", installer)
        self.assertIn("does not use Gmail OAuth", installer)
        self.assertIn(WD_ADDRESS, installer)
        self.assertIn("Classic Outlook", installer)
        self.assertIn("does not use Gmail OAuth", readme)


class WorkbookAppendTests(unittest.TestCase):
    def test_append_keeps_existing_columns_and_month_of_receipt(self):
        from openpyxl import Workbook, load_workbook

        from cash_flow_update import append_rows

        item = parse_message(
            "Payment received: Invoice #1291-(GREG FOX)",
            "You received a payment of $2,251.93\nTransaction ID WD123456\nInvoice #1291",
            WHEN,
            "WD",
        )
        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            wb = Workbook()
            gc = wb.active
            gc.title = "GC"
            wd = wb.create_sheet("WD")
            headers = [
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
            gc.append(headers)
            wd.append(headers)
            wb.save(path)
            append_rows(path, [item])
            saved = load_workbook(path)
            try:
                self.assertEqual([cell.value for cell in saved["WD"][1]], headers)
                self.assertEqual(saved["WD"].max_column, 10)
                row = [cell.value for cell in saved["WD"][2]]
                self.assertEqual(row[0], "WD")
                self.assertEqual(row[1], "2026-11-24 09:15")
                self.assertEqual(row[6], "11/24/2026")
                self.assertEqual(saved["GC"].max_row, 1)
            finally:
                saved.close()

    def test_rep_overrides_write_subject_marker(self):
        from openpyxl import Workbook, load_workbook

        from cash_flow_update import apply_rep_overrides

        with tempfile.TemporaryDirectory() as tmp:
            path = Path(tmp) / "Monies_Received_2026.xlsx"
            wb = Workbook()
            gc = wb.active
            gc.title = "GC"
            wd = wb.create_sheet("WD")
            headers = [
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
            gc.append(headers)
            wd.append(headers)
            gc.append(["GC", "2026-12-15 19:43", "Sartorio", "4540", 275, 275, "12/15/2026", "QuickBooks payment", "Office", "Payment received"])
            wb.save(path)
            override = Path(tmp) / "rep-overrides.json"
            override.write_text(
                '{"overrides":[{"co":"GC","when":"2026-12-15T19:43","customer":"Sartorio","invoice":"4540","amountCents":27500,"rep":"George"}]}',
                encoding="utf-8",
            )
            self.assertEqual(apply_rep_overrides(path, override), 1)
            saved = load_workbook(path)
            try:
                self.assertIn("Rep: George (007)", saved["GC"].cell(2, 10).value)
            finally:
                saved.close()
            self.assertEqual(apply_rep_overrides(path, override), 0)


if __name__ == "__main__":
    unittest.main()
