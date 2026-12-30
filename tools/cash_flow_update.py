#!/usr/bin/env python3
"""Append new payments on Kelly's PC and publish a sealed Cash Flow Carnival page.

Reads individual QuickBooks "Payment received" mail from classic desktop
Outlook for both mgr@noblegcllc.com (GC) and mgr@noblewandd.com (WD), plus
posted bank-deposit alerts. Mail is read only: nothing is moved, marked,
deleted, or sent. Batched "money on its way" mail is ignored. When nothing
new is found, this exits without committing. The passcode is read from
FIELD_LEDGER_PASSCODE and is never printed.

This does not install the scheduled task. Run tools/install_cash_flow_task.ps1
on NobleOfficeMgr for that.
"""

from __future__ import annotations

import argparse
import html
import json
import os
import re
import shutil
import subprocess
import sys
from datetime import datetime, timedelta
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path
from zoneinfo import ZoneInfo

AZ = ZoneInfo("America/Phoenix")
GC_ADDRESS = "mgr@noblegcllc.com"
WD_ADDRESS = "mgr@noblewandd.com"
MAILBOXES = (("GC", GC_ADDRESS), ("WD", WD_ADDRESS))
FIRST_SINCE = datetime(2026, 11, 20, tzinfo=AZ)
OL_FOLDER_INBOX = 6

WORKBOOK = Path(os.environ.get(
    "CASH_FLOW_WORKBOOK",
    r"C:\Users\kelly\OneDrive\Desktop\Monies_Received_2026.xlsx",
))
REPO = Path(os.environ.get(
    "CASH_FLOW_REPO",
    r"C:\Users\kelly\NobleOfficeMgr\noble-rep-payments",
))
LOG_PATH = Path(os.environ.get(
    "CASH_FLOW_LOG",
    r"C:\Users\kelly\NobleOfficeMgr\logs\cash-flow-carnival.log",
))
STATE_PATH = Path(os.environ.get(
    "CASH_FLOW_STATE",
    r"C:\Users\kelly\NobleOfficeMgr\cash-flow-carnival\state.json",
))
OVERRIDE_PATH = Path(os.environ.get(
    "CASH_FLOW_REP_OVERRIDES",
    r"C:\Users\kelly\OneDrive\Documents\Cash Flow Carnival\rep-overrides.json",
))

BATCH_MAIL = re.compile(
    r"money on its way|moneys on its way|money['’]s on its way",
    re.IGNORECASE,
)
PENDING_MAIL = re.compile(
    r"\b(pending|scheduled to arrive|will be deposited|will arrive|not yet posted)\b",
    re.IGNORECASE,
)
PAYMENT_RECEIVED = re.compile(r"payment received", re.IGNORECASE)
MONEY = re.compile(r"\$\s*([0-9]{1,3}(?:,[0-9]{3})*|[0-9]+)\.(\d{2})")
INVOICE = re.compile(
    r"(?i)Invoice\s*(?:no\.?|number|#)?\s*[:.]?\s*#?\s*([A-Z]{1,8}-?\d{3,8}[A-Z0-9]*|\d{3,6})"
)
SUBJECT_CUSTOMER = re.compile(
    r"Invoice\s*#\s*[A-Z0-9-]+\s*[-–]\s*\((.+)\)\s*$",
    re.IGNORECASE,
)
LABELED_LINE = re.compile(
    r"(?im)^\s*(?:customer(?:\s+name)?|paid by)\s*[:\-]?\s*(.+?)\s*$"
)
TXN = re.compile(
    r"(?i)(?:(?:transaction|payment)\s*(?:id|number|#)|authorization\s*id)\s*[:#]?\s*([A-Z0-9]{6,})"
)
RECEIVED_AMOUNT = re.compile(
    r"(?i)(?:you received(?: a payment of)?|payment of|amount received|deposit(?: of| amount)?)\s*\$\s*([0-9,]+\.\d{2})"
)
PAID_AMOUNT = re.compile(
    r"(?is)\$\s*([0-9,]+\.\d{2})\s*Payment has been received"
)
INVOICE_AMOUNT = re.compile(
    r"(?i)invoice\s+amount\s*\$\s*([0-9,]+\.\d{2})"
)
PAYMENT_METHOD = re.compile(r"(?im)^\s*payment method\s+(.+?)\s*$")
BANK_HINT = re.compile(
    r"(?i)\b(avidpay|bank of america|bofa|deposit (?:alert|received|posted)|posted deposit)\b"
)
# Outgoing or non-deposit Bank of America alerts are not monies received.
OUTGOING_BANK_ALERT = re.compile(
    r"(?i)("
    r"has been sent|"
    r"withdrawal was made|"
    r"withdrawal over the limit|"
    r"payment confirmation|"
    r"you've added .+ as a zelle recipient|"
    r"zelle recipient"
    r")"
)
INCOMING_BANK_DEPOSIT = re.compile(
    r"(?i)("
    r"deposit (?:alert|received|posted)|"
    r"posted deposit|"
    r"sent you|"
    r"deposit of"
    r")"
)
BOFA_ALERT = re.compile(r"(?i)\b(bank of america|bofa)\b")
# Incoming Sugey Moreno and Bianca S Brown Zelles are rent payments, not customer receipts.
RENT_ZELLE = re.compile(r"(?i)\b(sugey\s+moreno|bianca\s+s\.?\s+brown)\b")
# Amy Grulke, PLLC payments are Arbor Therapy and belong to George.
ARBOR_GRULKE = re.compile(r"(?i)\b(amy\s+grulke|arbor\s+therap(?:y|ies)|arbor\s+therepy)\b")
ARBOR_CUSTOMER = "Arbor Therapy (Amy Grulke, PLLC)"
# Owner draws and transfers between Noble GC and Noble Windows and Doors.
INTERNAL_TRANSFER = re.compile(
    r"(?i)\b("
    r"noble windows(?:\s+and|\s*&)?\s+doors(?:\s+llc)?|"
    r"noble windows doors(?:\s+llc)?|"
    r"noble gc|"
    r"noble general contracting(?:\s+llc)?|"
    r"noble drywall(?:\s*(?:&|and)\s*interior)?(?:\s+llc)?"
    r")\b"
)


def money_cents(value: str) -> int:
    quantized = Decimal(value.replace(",", "")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)
    return int(quantized * 100)


def plain_text(value: str) -> str:
    value = re.sub(r"(?is)<(script|style)\b.*?>.*?</\1>", " ", value or "")
    value = re.sub(r"(?s)<[^>]+>", " ", value)
    value = html.unescape(value)
    return re.sub(r"[ \t\r\f\v]+", " ", value)


def norm_name(value: str) -> str:
    return re.sub(r"\s+", " ", (value or "").strip()).casefold()


def log_line(message: str) -> None:
    LOG_PATH.parent.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now(AZ).strftime("%Y-%m-%d %H:%M:%S %Z")
    with LOG_PATH.open("a", encoding="utf-8") as handle:
        handle.write(f"{stamp} {message}\n")


def load_state() -> dict:
    if not STATE_PATH.exists():
        return {"qb_ids": [], "pending_publish": False, "pending_summary": []}
    return json.loads(STATE_PATH.read_text(encoding="utf-8"))


def save_state(state: dict) -> None:
    STATE_PATH.parent.mkdir(parents=True, exist_ok=True)
    STATE_PATH.write_text(json.dumps(state, indent=2), encoding="utf-8")


def since_when(state: dict) -> datetime:
    raw = state.get("last_success")
    if not raw:
        return FIRST_SINCE
    parsed = datetime.fromisoformat(raw)
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=AZ)
    return parsed.astimezone(AZ) - timedelta(days=2)


def parse_message(subject: str, body: str, received: datetime, mailbox: str) -> dict | None:
    """Return one payment, or None when the message is not a received payment."""
    subject = subject or ""
    body = plain_text(body or "")
    combined = f"{subject}\n{body}"
    if BATCH_MAIL.search(combined):
        return None
    if PENDING_MAIL.search(combined):
        return None
    if RENT_ZELLE.search(combined):
        return None
    if received.tzinfo is None:
        received = received.replace(tzinfo=AZ)
    received = received.astimezone(AZ)
    if PAYMENT_RECEIVED.search(subject) or PAYMENT_RECEIVED.search(body[:500]):
        return _quickbooks_payment(subject, body, received, mailbox)
    if OUTGOING_BANK_ALERT.search(combined):
        return None
    if BANK_HINT.search(combined):
        return _bank_deposit(subject, body, received, mailbox)
    return None


def _amount(subject: str, body: str) -> int | None:
    paid = PAID_AMOUNT.search(body)
    if paid:
        return money_cents(paid.group(1))
    labeled = RECEIVED_AMOUNT.search(f"{subject}\n{body}")
    if labeled:
        return money_cents(labeled.group(1))
    amounts = [money_cents(whole + "." + cents) for whole, cents in MONEY.findall(body)]
    unique = list(dict.fromkeys(amounts))
    if len(unique) == 1:
        return unique[0]
    return None


def _invoice_amount(body: str) -> float | None:
    match = INVOICE_AMOUNT.search(body)
    if not match:
        return None
    return float(Decimal(match.group(1).replace(",", "")).quantize(Decimal("0.01"), rounding=ROUND_HALF_UP))


def _payment_method(body: str, txn: str) -> str:
    match = PAYMENT_METHOD.search(body)
    method = re.sub(r"\s+", " ", match.group(1)).strip() if match else "QuickBooks payment"
    if txn and txn.casefold() not in method.casefold():
        return f"{method} (txn {txn})"
    return method


def _customer(subject: str, body: str) -> str:
    named = SUBJECT_CUSTOMER.search(subject.strip())
    if named:
        return re.sub(r"\s+", " ", named.group(1)).strip()
    labeled = LABELED_LINE.search(body)
    if labeled:
        return re.sub(r"\s+", " ", labeled.group(1)).strip()
    return ""


def _invoice(subject: str, body: str) -> str:
    match = INVOICE.search(subject) or INVOICE.search(body)
    return match.group(1) if match else ""


def _txn(subject: str, body: str) -> str:
    match = TXN.search(f"{subject}\n{body}")
    return match.group(1) if match else ""


def _quickbooks_payment(subject: str, body: str, received: datetime, mailbox: str) -> dict | None:
    amount = _amount(subject, body)
    if amount is None:
        return None
    txn = _txn(subject, body)
    customer = _customer(subject, body)
    invoice = _invoice(subject, body)
    if not customer and not invoice and not txn:
        return None
    method = _payment_method(body, txn)
    record = _record(
        mailbox=mailbox,
        received=received,
        customer=customer,
        invoice=invoice,
        amount=amount,
        method=method,
        source="QuickBooks Payments",
        subject=re.sub(r"\s+", " ", subject).strip()[:240],
        qb_id=txn,
        kind="qb",
    )
    record["invoice_amount"] = _invoice_amount(body)
    return apply_arbor_grulke(record)


def _bank_deposit(subject: str, body: str, received: datetime, mailbox: str) -> dict | None:
    if PAYMENT_RECEIVED.search(subject):
        return None
    combined = f"{subject}\n{body}"
    if OUTGOING_BANK_ALERT.search(combined):
        return None
    if INTERNAL_TRANSFER.search(combined):
        return None
    if RENT_ZELLE.search(combined):
        return None
    # A Bank of America alert is kept only when it is an incoming deposit.
    if BOFA_ALERT.search(combined) and not INCOMING_BANK_DEPOSIT.search(combined):
        return None
    amounts = [money_cents(whole + "." + cents) for whole, cents in MONEY.findall(body)]
    unique = list(dict.fromkeys(amounts))
    if len(unique) != 1:
        return None
    labeled = BANK_HINT.search(subject) or BANK_HINT.search(body)
    label = re.sub(r"\s+", " ", labeled.group(0)).strip() if labeled else "Bank deposit"
    customer = _customer(subject, body) or label
    return apply_arbor_grulke(_record(
        mailbox=mailbox,
        received=received,
        customer=customer,
        invoice="",
        amount=unique[0],
        method=label,
        source="Bank deposit alert",
        subject=re.sub(r"\s+", " ", subject).strip()[:240],
        qb_id="",
        kind="bank",
    ))


def apply_arbor_grulke(item: dict) -> dict:
    blob = f"{item.get('customer') or ''} {item.get('subject') or ''}"
    if not ARBOR_GRULKE.search(blob):
        return item
    item["customer"] = ARBOR_CUSTOMER
    subject = item.get("subject") or ""
    if "Rep: George (007)" not in subject:
        item["subject"] = f"{subject}; Rep: George (007)".strip("; ")
    return item


def _record(**fields) -> dict:
    received = fields["received"]
    day = received.strftime("%Y-%m-%d")
    clock = received.strftime("%H:%M")
    received_text = day if clock == "00:00" else f"{day} {clock}"
    return {
        "co": fields["mailbox"],
        "received": received_text,
        "customer": fields["customer"],
        "invoice": fields["invoice"],
        "invoice_amount": None,
        "amount_cents": fields["amount"],
        "deposit": received.strftime("%m/%d/%Y"),
        "method": fields["method"],
        "source": fields["source"],
        "subject": fields["subject"],
        "qb_id": fields["qb_id"],
        "kind": fields["kind"],
    }


def fingerprint(item: dict) -> tuple:
    return (
        item["co"],
        norm_name(item["customer"]),
        item["invoice"],
        item["amount_cents"],
        item["received"][:10],
    )


def bank_key(item: dict) -> tuple:
    return (item["received"][:10], item["amount_cents"], norm_name(item["customer"]))


def workbook_keys(path: Path) -> tuple[set[str], set[tuple], set[tuple]]:
    from openpyxl import load_workbook

    qb_ids: set[str] = set()
    prints: set[tuple] = set()
    banks: set[tuple] = set()
    wb = load_workbook(path, data_only=True, read_only=True)
    try:
        for sheet in ("GC", "WD"):
            ws = wb[sheet]
            for values in ws.iter_rows(min_row=2, max_col=10, values_only=True):
                if not values or all(value is None for value in values):
                    continue
                mailbox, received, customer, invoice, _invoice_amount, amount, _deposit, method, _source, subject = values
                blob = f"{method or ''}\n{subject or ''}"
                for txn in TXN.findall(blob):
                    qb_ids.add(txn.upper())
                txn_short = re.findall(r"(?i)(?:txn|authorization\s*id)\s+([A-Z0-9]{6,})", blob)
                qb_ids.update(item.upper() for item in txn_short)
                cents = money_cents(f"{Decimal(str(amount)):.2f}") if amount not in (None, "") else None
                day = str(received or "")[:10].replace("/", "-")
                if re.fullmatch(r"\d{2}-\d{2}-\d{4}", day):
                    month, dom, year = day.split("-")
                    day = f"{year}-{month}-{dom}"
                if cents is not None:
                    prints.add((str(mailbox), norm_name(str(customer or "")), str(invoice or ""), cents, day))
                    if "bank deposit" in str(_source or "").casefold() or "avidpay" in blob.casefold():
                        banks.add((day, cents, norm_name(str(customer or ""))))
                        if "avidpay" in blob.casefold():
                            banks.add((day, cents, "avidpay"))
    finally:
        wb.close()
    return qb_ids, prints, banks


def is_new(item: dict, qb_ids: set[str], prints: set[tuple], banks: set[tuple]) -> bool:
    if item["qb_id"] and item["qb_id"].upper() in qb_ids:
        return False
    if fingerprint(item) in prints:
        return False
    if item["kind"] == "bank" and bank_key(item) in banks:
        return False
    if item["kind"] == "bank" and "avidpay" in f"{item['customer']} {item['method']} {item['subject']}".casefold():
        if (item["received"][:10], item["amount_cents"], "avidpay") in banks:
            return False
    return True


def _override_when(value: str) -> str:
    text = str(value or "").replace("T", " ")
    return text[:16]


def apply_rep_overrides(workbook: Path, override_path: Path) -> int:
    """Write saved page rep edits into workbook Subject markers. Returns rows changed."""
    if not override_path.exists():
        return 0
    sys.path.insert(0, str(REPO / "tools"))
    from build_monies_received import ALLOWED_REPS, subject_rep, write_rep_marker
    from openpyxl import load_workbook

    payload = json.loads(override_path.read_text(encoding="utf-8"))
    overrides = payload.get("overrides") if isinstance(payload, dict) else payload
    if not isinstance(overrides, list):
        raise RuntimeError("rep-overrides.json is not a list of assignments")

    wb = load_workbook(workbook)
    changed = 0
    try:
        for item in overrides:
            if not isinstance(item, dict):
                raise RuntimeError("rep-overrides.json has a bad assignment")
            mailbox = str(item.get("co") or "")
            rep = str(item.get("rep") or "")
            if mailbox not in {"GC", "WD"} or rep not in ALLOWED_REPS:
                raise RuntimeError("rep-overrides.json has an unknown mailbox or rep")
            when = _override_when(item.get("when") or "")
            customer = str(item.get("customer") or "")
            invoice = str(item.get("invoice") or "")
            amount_cents = int(item.get("amountCents"))
            sheet = wb[mailbox]
            matches = []
            for excel_row in range(2, sheet.max_row + 1):
                received = str(sheet.cell(excel_row, 2).value or "")
                row_customer = str(sheet.cell(excel_row, 3).value or "")
                invoice_value = sheet.cell(excel_row, 4).value
                row_invoice = "" if invoice_value in (None, "") else str(invoice_value)
                amount = sheet.cell(excel_row, 6).value
                if amount in (None, ""):
                    continue
                cents = int((Decimal(str(amount)) * 100).quantize(Decimal("1"), rounding=ROUND_HALF_UP))
                if (
                    _override_when(received) == when
                    and row_customer == customer
                    and row_invoice == invoice
                    and cents == amount_cents
                ):
                    matches.append(excel_row)
            if len(matches) != 1:
                raise RuntimeError(
                    f"Could not match one workbook row for {mailbox} {when} {customer} {amount_cents}"
                )
            excel_row = matches[0]
            subject = str(sheet.cell(excel_row, 10).value or "")
            if subject_rep(subject) == rep:
                continue
            sheet.cell(excel_row, 10).value = write_rep_marker(subject, rep)
            changed += 1
        if changed:
            stamp = datetime.now(AZ).strftime("%Y-%m-%d_%H%M")
            backup = workbook.with_name(f"Monies_Received_2026_BACKUP_before_rep_edit_{stamp}.xlsx")
            shutil.copy2(workbook, backup)
            wb.save(workbook)
    finally:
        wb.close()
    return changed


def append_rows(path: Path, items: list[dict]) -> None:
    from openpyxl import load_workbook

    wb = load_workbook(path)
    for item in items:
        sheet = wb[item["co"]]
        amount = Decimal(item["amount_cents"]) / Decimal(100)
        sheet.append([
            item["co"],
            item["received"],
            item["customer"],
            item["invoice"],
            item["invoice_amount"],
            float(amount),
            item["deposit"],
            item["method"],
            item["source"],
            item["subject"],
        ])
    wb.save(path)


def outlook_namespace():
    import win32com.client

    outlook = win32com.client.Dispatch("Outlook.Application")
    return outlook.GetNamespace("MAPI")


def _com_items(collection) -> list:
    if collection is None:
        return []
    try:
        return list(collection)
    except TypeError:
        count = int(getattr(collection, "Count", 0) or 0)
        return [collection.Item(index) for index in range(1, count + 1)]


def _label_matches(value: str, address: str) -> bool:
    text = re.sub(r"\s+", " ", (value or "").strip()).casefold()
    wanted = address.casefold()
    if not text or not wanted:
        return False
    return text == wanted or text == f"store: {wanted}" or wanted in text


def store_for_address(namespace, address: str):
    """Return the Outlook store for one signed-in mailbox, or None."""
    for account in _com_items(getattr(namespace, "Accounts", None)):
        smtp = str(getattr(account, "SmtpAddress", "") or "")
        display = str(getattr(account, "DisplayName", "") or "")
        if _label_matches(smtp, address) or _label_matches(display, address):
            store = getattr(account, "DeliveryStore", None)
            if store is not None:
                return store
    for store in _com_items(getattr(namespace, "Stores", None)):
        name = str(getattr(store, "DisplayName", "") or "")
        if _label_matches(name, address):
            return store
    for folder in _com_items(getattr(namespace, "Folders", None)):
        name = str(getattr(folder, "Name", "") or getattr(folder, "DisplayName", "") or "")
        if _label_matches(name, address):
            store = getattr(folder, "Store", None)
            return store if store is not None else folder
    return None


def _received_when(item) -> datetime | None:
    received = getattr(item, "ReceivedTime", None)
    if received is None:
        return None
    try:
        return datetime(
            received.year, received.month, received.day,
            received.hour, received.minute, tzinfo=AZ,
        )
    except Exception:
        if hasattr(received, "timestamp"):
            return datetime.fromtimestamp(received.timestamp(), AZ)
        return None


def read_store_mail(store, since: datetime, mailbox: str) -> list[dict]:
    """Read Inbox and its child folders. Does not move, mark, delete, or send."""
    inbox = store.GetDefaultFolder(OL_FOLDER_INBOX)
    found: list[dict] = []
    folders = [inbox, *_com_items(getattr(inbox, "Folders", None))]
    for folder in folders:
        items = folder.Items
        items.Sort("[ReceivedTime]", True)
        count = 0
        for item in items:
            count += 1
            if count > 400:
                break
            when = _received_when(item)
            if when is None:
                continue
            if when < since:
                break
            subject = str(getattr(item, "Subject", "") or "")
            body = str(getattr(item, "Body", "") or "") or str(getattr(item, "HTMLBody", "") or "")
            parsed = parse_message(subject, body, when, mailbox)
            if parsed:
                found.append(parsed)
    return found


def read_outlook(since: datetime, namespace=None) -> list[dict]:
    if namespace is None:
        namespace = outlook_namespace()
    found: list[dict] = []
    for mailbox, address in MAILBOXES:
        store = store_for_address(namespace, address)
        if store is None:
            raise RuntimeError(
                f"Outlook is signed in, but {address} is not one of the accounts or stores"
            )
        found.extend(read_store_mail(store, since, mailbox))
    return found


def gmail_consent() -> None:
    print(
        "Gmail consent is no longer needed. Cash Flow Carnival reads "
        f"{WD_ADDRESS} from classic Outlook on this PC."
    )


def git(*args: str, cwd: Path) -> str:
    result = subprocess.run(
        ["git", *args],
        cwd=cwd,
        check=True,
        capture_output=True,
        text=True,
    )
    return result.stdout


def publish(repo: Path, added: int) -> None:
    status = git("status", "--porcelain", cwd=repo)
    dirty = [line for line in status.splitlines() if line.strip() and not line.endswith(" received.html")]
    if any(not line.startswith("??") and "received.html" not in line for line in status.splitlines()):
        raise RuntimeError("The repo has other changes, so this run will not publish")
    if dirty:
        raise RuntimeError("The repo has other changes, so this run will not publish")
    git("add", "--", "received.html", cwd=repo)
    staged = subprocess.run(
        ["git", "diff", "--cached", "--quiet", "--", "received.html"],
        cwd=repo,
    )
    if staged.returncode == 0:
        return
    sealed = (repo / "received.html").read_text(encoding="utf-8")
    if "AES-GCM" not in sealed or "const PAYMENTS" in sealed:
        raise RuntimeError("received.html is not sealed, so it was not committed")
    git("commit", "-m", f"Seal Cash Flow Carnival update ({added} payments)", cwd=repo)
    git("push", "origin", "HEAD:main", cwd=repo)


def prepare_repo(repo: Path) -> None:
    git("checkout", "main", cwd=repo)
    git("pull", "--ff-only", "origin", "main", cwd=repo)


def build(repo: Path, workbook: Path) -> None:
    sys.path.insert(0, str(repo / "tools"))
    from build_monies_received import seal_workbook

    seal_workbook(workbook, repo / "received.html", repo / "data" / "rep-customer-map.csv")


def check_setup() -> int:
    problems = []
    if not os.environ.get("FIELD_LEDGER_PASSCODE"):
        problems.append("FIELD_LEDGER_PASSCODE is not set for this Windows user")
    if not WORKBOOK.exists():
        problems.append(f"Workbook not found: {WORKBOOK}")
    if not (REPO / "tools" / "build_monies_received.py").exists():
        problems.append(f"Repo not found: {REPO}")
    try:
        import win32com.client  # noqa: F401
    except Exception:
        problems.append("pywin32 is not installed, so Outlook cannot be read")
    else:
        try:
            namespace = outlook_namespace()
        except Exception:
            problems.append("Classic Outlook could not be opened")
        else:
            for _mailbox, address in MAILBOXES:
                if store_for_address(namespace, address) is None:
                    problems.append(
                        f"Classic Outlook is signed in, but {address} is not one of the stores"
                    )
    if problems:
        for problem in problems:
            print(problem)
        return 1
    print("Setup looks ready. The passcode is set and was not printed.")
    return 0


def run() -> int:
    state = load_state()
    since = since_when(state)
    try:
        applied = apply_rep_overrides(WORKBOOK, OVERRIDE_PATH)
        if applied:
            state["pending_publish"] = True
            save_state(state)
            log_line(f"OK applied {applied} rep assignment(s) from {OVERRIDE_PATH}")
        incoming = read_outlook(since)
        qb_ids, prints, banks = workbook_keys(WORKBOOK)
        qb_ids.update(item.upper() for item in state.get("qb_ids", []))
        fresh = []
        seen: set[tuple] = set()
        for item in incoming:
            key = (item["qb_id"].upper(), fingerprint(item), bank_key(item) if item["kind"] == "bank" else None)
            if key in seen or not is_new(item, qb_ids, prints, banks):
                continue
            seen.add(key)
            fresh.append(item)
            if item["qb_id"]:
                qb_ids.add(item["qb_id"].upper())
            prints.add(fingerprint(item))
            if item["kind"] == "bank":
                banks.add(bank_key(item))
        if fresh:
            append_rows(WORKBOOK, fresh)
            state["pending_publish"] = True
            state["pending_summary"] = [
                {
                    "co": item["co"],
                    "received": item["received"],
                    "customer": item["customer"],
                    "invoice": item["invoice"],
                    "amount": f"{item['amount_cents'] / 100:.2f}",
                }
                for item in fresh
            ]
            state["qb_ids"] = sorted(qb_ids)
            save_state(state)
        if not state.get("pending_publish"):
            log_line("OK nothing new")
            state["last_success"] = datetime.now(AZ).isoformat(timespec="seconds")
            save_state(state)
            return 0
        prepare_repo(REPO)
        build(REPO, WORKBOOK)
        added = len(state.get("pending_summary") or [])
        publish(REPO, added)
    except Exception as err:
        log_line(f"FAIL {err}")
        return 1
    lines = ["OK added " + str(len(state.get("pending_summary") or [])) + " and pushed the sealed page"]
    for item in state.get("pending_summary") or []:
        lines.append(
            f"  {item['co']} {item['received']} invoice {item['invoice'] or '-'} "
            f"${item['amount']} {item['customer']}"
        )
    log_line("\n".join(lines))
    state["pending_publish"] = False
    state["pending_summary"] = []
    state["last_success"] = datetime.now(AZ).isoformat(timespec="seconds")
    save_state(state)
    return 0


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--gmail-consent",
        action="store_true",
        help="Deprecated. WD mail is read from classic Outlook; Gmail OAuth is unused.",
    )
    parser.add_argument("--check", action="store_true")
    args = parser.parse_args()
    if args.gmail_consent:
        gmail_consent()
        return
    if args.check:
        raise SystemExit(check_setup())
    raise SystemExit(run())


if __name__ == "__main__":
    main()
