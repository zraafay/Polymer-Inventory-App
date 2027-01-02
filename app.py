"""Polymer & plastic granules trading: inventory, credit ledgers, bank and expenses.

Run with:  streamlit run app.py
All money is in PKR unless an account is set to another currency. All rates are per kg.
"""

from __future__ import annotations

import hashlib
import hmac
import html
import io
import ipaddress
import json
import math
import os
import re
import secrets
import socket
import sqlite3
import sys
from bisect import bisect_right
from contextlib import contextmanager
from contextvars import ContextVar
from datetime import date, datetime, time, timedelta
from time import monotonic, time as epoch
from pathlib import Path

import pandas as pd
import streamlit as st
from streamlit import config as st_config
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Alignment, Font
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.hyperlink import Hyperlink

BASE_DIR = Path(__file__).resolve().parent
DB_PATH = BASE_DIR / "inventory.db"
BACKUP_DIR = BASE_DIR / "backups"
KEEP_BACKUPS = 25      # newest snapshots, one per change
KEEP_DAILY_DAYS = 30   # plus the first snapshot of each of these days
PIN_ITERATIONS = 600_000
PIN_MIN_LENGTH = 4
PORT = 8501
TS_FORMAT = "%Y-%m-%d %H:%M:%S"
EPS = 0.001  # kg / money tolerance

CURRENCIES = ["PKR", "USD", "AED"]
ACCOUNT_TYPES = ["Bank", "Cash", "Mobile Wallet"]
CHARGE_TYPES = ["Duty", "Freight", "Transport"]
METHODS = ["Cash", "Bank Transfer", "Cheque", "Online", "Other"]
INDENT = "\u2003↳"  # marks a detail row under a combined entry
# fields that belong to a whole invoice / purchase: changing one line changes all of them
SHARED_FIELDS = ["created_at", "party_id", "payment_method", "account_id", "cheque_no", "reference_no"]
CREDIT = "Credit / On Account"
DIRECTIONS = ["To Receive", "To Pay"]
BANK_METHODS = ("Bank Transfer", "Online", "Cheque")  # cannot use a Cash account
WASTE_REASONS = ["Torn Bag", "Moisture/Damage", "Short Weight", "Spillage", "Other"]
DEAL_METHODS = [CREDIT, *METHODS]
# Brought-forward stock: a lot with a cost and a supplier for reference, but no money and no ledger entry.
# Its supplier is kept in purchases.source_party_id; party_id stays empty, so no ledger can pick it up.
OPENING = "Opening Stock"
NEW_POLYMER = "+ New Polymer"
ORIGIN_SUPPLIERS = ["Local", "Import"]  # ready-made Supplier choices for Opening Stock
# Containers wait here until cleared at the warehouse; local purchases and opening stock never do.
PENDING = "Pending"
CLEARED = "Cleared"
BANK_CHARGES = "Bank Charges"  # built in: added to older databases at start-up
DEFAULT_CATEGORIES = ["Rent", "Salaries", "Utilities", "Transport", "Office", "Miscellaneous", BANK_CHARGES]
NONE = "— none —"

# Party balance: + means they owe us, - means we owe them.
# Container partnerships: Party Payments with a partner_type. The payout is one entry and one cash movement;
# partner_profit is its profit-share part and the rest of the amount is capital returned.
PARTNER_INVEST = "Partnership Investment Received"
PARTNER_PAYOUT = "Partnership Payout (Capital Return + Profit Share)"
PARTNER_SHARED = "Shared Expense (Partner Share)"
PARTNER_TYPES = {"investment": PARTNER_INVEST, "payout": PARTNER_PAYOUT, "shared_expense": PARTNER_SHARED}
PROFIT_TAG = "[Profit Share — No Payable Change]"
# A shared expense is a ledger adjustment: the whole cost is already an Expense, so no money moves again. It is
# stored with this method and no account. (Shared expenses saved with an account did move cash and stay as they are.)
ADJUSTMENT = "Ledger Adjustment (No Cash Outflow)"
MONEY_RECEIVED = ("Payment Received", PARTNER_INVEST)
MONEY_PAID = ("Payment Paid", PARTNER_PAYOUT, PARTNER_SHARED)
PARTY_SIGN = {PARTNER_INVEST: -1, PARTNER_PAYOUT: 1, PARTNER_SHARED: 1,
              "Opening (To Receive)": 1, "Opening (To Pay)": -1, "Sale": 1, "Purchase": -1, "Payment Received": -1, "Payment Paid": 1,
              "Sales Return": -1, "Purchase Return": 1}


# =====================================================================
# Network addresses
# =====================================================================
def lan_addresses() -> list[str]:
    """Private IPv4 addresses of this computer, the one in active use first."""
    found = []
    try:
        with socket.socket(socket.AF_INET, socket.SOCK_DGRAM) as probe:
            probe.connect(("192.0.2.1", 9))  # picks the outgoing interface; nothing is sent
            found.append(probe.getsockname()[0])
    except OSError:
        pass
    try:
        found += socket.gethostbyname_ex(socket.gethostname())[2]
    except OSError:
        pass
    usable = []
    for ip in found:
        address = ipaddress.ip_address(ip)
        if address.is_private and not address.is_loopback and not address.is_link_local and ip not in usable:
            usable.append(ip)
    return usable


def print_urls() -> None:
    ips = lan_addresses()
    print("=" * 60)
    print(f"  On this computer:         http://localhost:{PORT}")
    if ips:
        print(f"  On the same Wi-Fi:        http://{ips[0]}:{PORT}")
        for other in ips[1:]:
            print(f"  If that does not open:    http://{other}:{PORT}")
        print("  Without a PIN lock, anyone on this Wi-Fi with the address can view and change your data.")
        print("  Set one (sidebar, 'PIN lock') BEFORE you share the address.")
    else:
        print("  No Wi-Fi / network address found. Connect to Wi-Fi and restart.")
    print("=" * 60, flush=True)


# =====================================================================
# Database: connections, backups, transactions
# =====================================================================
def now_ts() -> str:
    return datetime.now().strftime(TS_FORMAT)


def connect() -> sqlite3.Connection:
    conn = sqlite3.connect(DB_PATH, timeout=5, isolation_level=None)
    conn.row_factory = sqlite3.Row
    conn.execute("PRAGMA foreign_keys = ON")
    conn.execute("PRAGMA busy_timeout = 5000")
    return conn


def query(sql: str, params: tuple = ()) -> list[dict]:
    conn = connect()
    try:
        return [dict(r) for r in conn.execute(sql, params).fetchall()]
    finally:
        conn.close()


def one(sql: str, params: tuple = ()) -> dict | None:
    rows = query(sql, params)
    return rows[0] if rows else None


def make_backup() -> Path | None:
    """Consistent snapshot of the database as it was before the current change."""
    if not DB_PATH.exists() or DB_PATH.stat().st_size == 0:
        return None
    BACKUP_DIR.mkdir(exist_ok=True)
    target = BACKUP_DIR / f"inventory_{datetime.now():%Y%m%d_%H%M%S_%f}.db"
    source = connect()
    dest = sqlite3.connect(target)
    try:
        source.backup(dest)
    finally:
        dest.close()
        source.close()
    return target


def backups_to_keep(files: list[Path], today: date) -> set[Path]:
    """The newest KEEP_BACKUPS snapshots, plus the first snapshot of each of the last KEEP_DAILY_DAYS days.
    A snapshot holds the data before a change, so a day's first one is the state that day started with."""
    files = sorted(files)
    keep = set(files[-KEEP_BACKUPS:])
    oldest = f"{today - timedelta(days=KEEP_DAILY_DAYS - 1):%Y%m%d}"
    days = set()
    for f in files:
        match = re.fullmatch(r"inventory_(\d{8})_\d{6}_\d{6}\.db", f.name)
        if not match:
            keep.add(f)  # not one of ours: never delete it
        elif match[1] >= oldest and match[1] not in days:
            days.add(match[1])
            keep.add(f)
    return keep


def prune_backups() -> None:
    files = list(BACKUP_DIR.glob("inventory_*.db"))
    for old in set(files) - backups_to_keep(files, date.today()):
        old.unlink(missing_ok=True)


class Overdraft(ValueError):
    """A change would take an account further below zero and has not been confirmed."""

    def __init__(self, shortfalls: list[dict]):
        self.shortfalls = shortfalls
        super().__init__(" ".join(f"{a['name']} would be at PKR {a['after']:,.2f} on {a['date']}."
                                  for a in shortfalls) + " Nothing was saved.")


class NeedsConfirmation(ValueError):
    """Allowed, but only after the user ticks a box."""

    def __init__(self, token: str, messages: list[str], checkbox: str, button: str):
        self.token, self.messages, self.checkbox, self.button = token, messages, checkbox, button
        super().__init__(" ".join(messages) + " Nothing was saved.")


# Plain notices about the save just made, collected for showing after it.
NOTICES: ContextVar[list | None] = ContextVar("notices", default=None)


def checkpoint_notices(c, records_before: dict, balances_before: dict) -> list[str]:
    """One line per account whose Set Balance checkpoint is later than a bank entry this save touched."""
    money = lambda r: r and (r["account_id"], r["created_at"], r["direction"], r["amount"], r["is_void"])
    accounts = {r["id"]: dict(r) for r in c.execute(
        "SELECT * FROM bank_accounts WHERE id IN (SELECT entity_id FROM audit_log WHERE entity_type='bank_reset')")}
    early = set()
    for r in c.execute("SELECT * FROM bank_transactions"):
        old, new = records_before["bank_transactions"].get(r["id"]), dict(r)
        if money(old) == money(new):
            continue
        for row in (old, new):
            account = accounts.get(row["account_id"]) if row and not (row is old and row["is_void"]) else None
            if account and row["created_at"] < (account["opening_balance_set_at"] or ""):
                early.add(account["id"])
    now, notes = balances(c), []
    for key in sorted(early):
        a = accounts[key]
        same = key in balances_before and abs(now[key]["balance"] - balances_before[key]["balance"]) < 0.005
        effect = ("so this entry dated before it does not move the current balance" if same
                  else "so an entry now dated before it no longer counts in the current balance")
        notes.append(f"{a['account_name']}: the balance set on {a['opening_balance_set_at'][:10]} anchors this "
                     f"account, {effect}.")
    return notes


# The warnings the user has accepted, for the save in progress.
CONFIRMED: ContextVar[frozenset] = ContextVar("confirmed", default=frozenset())


def check_date_rules(c, before: dict) -> None:
    """No new or re-dated entry after today, and no money before its account's opening balance."""
    after, now = audit_snapshot(c), today().isoformat()
    for table, rows in after.items():
        fields = {"bank_accounts": ("opening_balance_date", "opening_balance_set_at"),
                  "parties": ("opening_balance_date",)}.get(table, ("created_at",))
        for key, new in rows.items():
            old = before[table].get(key)
            if new.get("is_void"):
                continue
            for f in fields:
                if new[f] and (not old or old[f] != new[f]) and new[f][:10] > now:
                    raise ValueError(f"The date {new[f][:10]} is after today ({now}). Future-dated entries are not "
                                     "allowed. Nothing was saved.")

    money = ("created_at", "account_id", "amount", "direction")
    for key, t in after["bank_transactions"].items():
        old = before["bank_transactions"].get(key)
        if t["is_void"] or (old and all(old[f] == t[f] for f in money)):
            continue
        a = after["bank_accounts"][t["account_id"]]
        opened, stamp = a["opening_balance_date"], a["opening_balance_set_at"] or ""
        if not opened or opened == CASH_START[:10]:
            continue
        if t["created_at"][:10] < opened:
            raise ValueError(f"{a['account_name']} opens on {opened}, so money dated {t['created_at'][:10]} cannot go "
                             "through it. First move the opening date earlier (Bank Accounts > Change an opening "
                             "balance date). Nothing was saved.")
        reset = c.execute("SELECT 1 FROM audit_log WHERE entity_type='bank_reset' AND entity_id=?",
                          (a["id"],)).fetchone()
        if not reset and t["created_at"] < stamp:  # same day, before the balance was taken: would not count
            raise ValueError(f"{a['account_name']}'s opening balance was taken at {stamp[11:16]} on {opened}, and this "
                             "entry is timed earlier, so it would not count. Use that time or later, or move the "
                             "opening date to an earlier day. Nothing was saved.")


def duplicate_check(c, before: dict) -> NeedsConfirmation | None:
    """Ask before saving a new entry that matches a saved one: same date, party / account and amount."""
    after = audit_snapshot(c)
    cents = lambda v: round(v or 0, 2)

    def entries(table, rows):
        """{matching key: description}; multi-line invoices and purchases count as one entry."""
        live = [r for r in rows if not r["is_void"]]
        day = lambda r: r["created_at"][:10]
        if table in ("sales", "purchases"):
            column = "total_sale" if table == "sales" else "base_total_cost"
            groups: dict = {}
            for r in live:
                key = r["invoice_no"] if table == "sales" else r["container_id"] or -r["id"]
                groups.setdefault(key, []).append(r)
            what = "sale" if table == "sales" else "purchase"
            return [((day(g[0]), g[0]["party_id"] or g[0].get("source_party_id"), tuple(sorted({r["polymer_id"] for r in g})),
                      cents(sum(r[column] for r in g))),
                     f"A {what} of PKR {sum(r[column] for r in g):,.2f} with the same party and polymers on "
                     f"{day(g[0])}" + (f" ({g[0]['invoice_no']})" if table == "sales" else "")) for g in groups.values()]
        if table == "expenses":
            return [((day(r), r["account_id"], cents(r["amount"])),
                     f"An expense of PKR {r['amount']:,.2f} from the same account on {day(r)} ({r['title']})")
                    for r in live]
        if table == "payments":
            return [((day(r), r["party_id"], r["direction"], r["account_id"], cents(r["amount"]), r["partner_type"]),
                     f"A shared expense adjustment of PKR {r['amount']:,.2f} for this party on {day(r)}"
                     if is_adjustment(r) else
                     f"A payment {r['direction'].lower()} of PKR {r['amount']:,.2f} for this party and account on "
                     f"{day(r)}") for r in live if not r["reference_type"]]
        if table == "import_charges":
            return [((day(r), r["charge_type"], r["account_id"], cents(r["amount_pkr"])),
                     f"A {r['charge_type']} charge of PKR {r['amount_pkr']:,.2f} from the same account on {day(r)}")
                    for r in live]
        return [((day(r), r["polymer_id"], r["purchase_id"], cents(r["bags_wasted"])),
                 f"A wastage of {r['bags_wasted']:,.2f} bags from the same source on {day(r)}") for r in live]

    found = []
    for table in ("sales", "purchases", "expenses", "payments", "import_charges", "wastages"):
        new = [r for k, r in after[table].items() if k not in before[table]]
        if not new:
            continue
        saved: dict = {}
        for key, text in entries(table, before[table].values()):
            saved[key] = text
        found += [(table, key, saved[key]) for key, _ in entries(table, new) if key in saved]
    repeated = paid_on_deal(before, after)
    if not found and not repeated:
        return None
    seen = repr(([(t, k) for t, k, _ in found], repeated))
    token = "duplicate:" + hashlib.sha256(seen.encode()).hexdigest()[:16]
    return NeedsConfirmation(token, [f"{text} is already saved. Save again?" for *_, text in found] + repeated,
                             "Save duplicate anyway", "Save")


def paid_on_deal(before: dict, after: dict) -> list[str]:
    """Warnings for a new or changed Party Payment whose amount is already recorded, for the same party and day,
    on a sale (money received) or a purchase (money paid)."""
    money = lambda r: (r["party_id"], r["direction"], round(r["amount"], 2), r["created_at"][:10])
    out = []
    for key, new in after["payments"].items():
        old = before["payments"].get(key)
        if new["is_void"] or new["reference_type"] or new["partner_type"] or (old and money(old) == money(new)):
            continue
        party, direction, amount, day = money(new)
        kind = "sale" if direction == "Received" else "purchase"
        deals: dict = {}  # invoice / purchase -> the amounts paid on it that day
        for r in before["payments"].values():
            if r["is_void"] or r["reference_type"] != kind or r["party_id"] != party or r["created_at"][:10] != day:
                continue
            line = before[f"{kind}s"].get(r["reference_id"])
            if line:
                deal = line["invoice_no"] if kind == "sale" else line["container_id"] or -line["id"]
                deals.setdefault(deal, []).append(round(r["amount"], 2))
        for deal, amounts in deals.items():
            if amount in amounts or amount == round(sum(amounts), 2):
                name = f"sale {deal}" if kind == "sale" else "a purchase"
                out.append(f"PKR {amount:,.2f} is already recorded as {direction.lower()} on {name} for this party "
                           f"on {day}. Saving this Party Payment as well would count the money twice.")
                break
    return out


def refund_check(before: dict, after: dict) -> NeedsConfirmation | None:
    """A change that takes away money a refund was paid out of."""
    worse = [(key, v) for key, v in after.items() if v["excess"] > before.get(key, {"excess": 0})["excess"] + 0.005]
    if not worse:
        return None
    token = "refund:" + hashlib.sha256(repr([(k, round(v["excess"], 2)) for k, v in worse]).encode()).hexdigest()[:16]
    return NeedsConfirmation(token, [
        f"A refund of PKR {v['refunded']:,.2f} is linked to {v['label']}. After this change only PKR {v['paid']:,.2f} "
        "of payments would stand behind it, and the refund stays recorded."
        + (" This party would now be both a customer and a supplier, so an opening advance no longer counts "
           "towards it." if v.get("both") and not before.get(key, {}).get("both", False) else "")
        for key, v in worse],
        "I understand the refund stays paid out; go ahead anyway", "Confirm")


def early_refunds(c) -> dict:
    """Money refunds dated before the money they return: per deal and refund date, the part that is only
    covered by money dated later (a refund with no money behind it at all is the refund check's job)."""
    out = {}
    overall = refund_excess(c)
    rows = c.execute("SELECT DISTINCT r.kind, r.party_id, substr(p.created_at,1,10) AS day FROM returns r "
                     "JOIN payments p ON p.reference_id=r.id AND p.reference_type=r.kind || '_return' "
                     "WHERE r.is_void=0 AND p.is_void=0").fetchall()
    for kind, party, day in rows:
        for key, g in party_dues(c, kind, party, day).items():
            if not g["refunded"]:
                continue
            late = max(g["refunded"] - g["paid"], 0.0) - overall.get((kind, party, key), {"excess": 0.0})["excess"]
            if late > 0.005:
                out[(kind, party, key, day)] = {"late": late, "paid": g["paid"], "refunded": g["refunded"],
                                                "label": deal_label(c, kind, g["line"])}
    return out


def early_refund_check(before: dict, after: dict) -> NeedsConfirmation | None:
    worse = [(key, v) for key, v in after.items() if v["late"] > before.get(key, {"late": 0})["late"] + 0.005]
    if not worse:
        return None
    token = "early:" + hashlib.sha256(repr([(k, round(v["late"], 2)) for k, v in worse]).encode()).hexdigest()[:16]
    return NeedsConfirmation(token, [
        f"The refund on {v['label']} is dated {key[3]}, before the money it returns: by that date the payments "
        f"behind it were PKR {v['paid']:,.2f} against PKR {v['refunded']:,.2f} refunded." for key, v in worse],
        "I understand the refund is dated before the money; save anyway", "Save anyway")


PAYOUT_DAYS = 30


def payout_check(c, before: dict) -> NeedsConfirmation | None:
    """Ask before a Party Payment that may pay out a return a second time: money Paid to a party with a recent
    sales return, or money Received from a party with a recent purchase return."""
    money = lambda r: (r["party_id"], r["direction"], round(r["amount"], 2), r["created_at"][:10])
    found = []
    for r in c.execute("SELECT * FROM payments WHERE is_void=0 AND reference_type IS NULL AND partner_type IS NULL ORDER BY id").fetchall():
        old = before["payments"].get(r["id"])
        if old and money(old) == money(r):
            continue
        kind = "sale" if r["direction"] == "Paid" else "purchase"
        day = date.fromisoformat(r["created_at"][:10])
        for back in c.execute(
                "SELECT t.*, (SELECT COALESCE(SUM(amount), 0) FROM payments p WHERE p.is_void=0 "
                "AND p.reference_type=t.kind || '_return' AND p.reference_id=t.id) AS refunded FROM returns t "
                "WHERE t.is_void=0 AND t.kind=? AND t.party_id=? ORDER BY t.created_at, t.id",
                (kind, r["party_id"])).fetchall():
            if abs((day - date.fromisoformat(back["created_at"][:10])).days) <= PAYOUT_DAYS:
                done = (f"PKR {back['refunded']:,.2f} already refunded" if back["refunded"]
                        else "settled on account, no money refunded")
                found.append((r["id"], money(r), back["id"],
                              f"{back['return_no']} ({kind} return of PKR {back['amount']:,.2f} on "
                              f"{back['created_at'][:10]}; {done}) is recorded for this party. Check that this "
                              f"payment of PKR {r['amount']:,.2f} is not paying it out a second time."))
    if not found:
        return None
    token = "payout:" + hashlib.sha256(repr([(m, b) for _, m, b, _ in found]).encode()).hexdigest()[:16]
    return NeedsConfirmation(token, [text for *_, text in found],
                             "I understand; this is not a second payout", "Save anyway")


STALE_MESSAGE = "This record was modified elsewhere—please refresh and try again. Nothing was saved."


class StaleRecord(ValueError):
    """The record changed after the form showing it was opened."""


# (rows the form shows, their fingerprint when it was opened) for the save in progress.
EXPECTED: ContextVar[tuple | None] = ContextVar("expected_version", default=None)
# Figures the app works out itself; a change in these alone is not someone else's edit.
RECALCULATED = {"updated_at", "remaining_bags", "effective_cost_per_kg", "cost_per_kg_at_sale", "gross_profit",
                "cost_per_kg_at_wastage", "loss_pkr", "cost_per_kg", "duty_pkr", "freight_pkr", "transport_pkr",
                "total_cost", "current_bags", "avg_cost_per_kg", "polymer_type", "supplier", "customer"}


def fingerprint(c, refs: tuple) -> str:
    """Version stamp of the rows matched by refs = ((table, where, params), ...)."""
    seen = []
    for table, where, params in refs:
        for r in c.execute(f"SELECT * FROM {table} WHERE {where} ORDER BY id", params):
            skip = set(RECALCULATED)
            if table == "polymers":
                skip.discard("polymer_type")  # there it is the real name, not a copy
            if table == "expenses":
                skip.add("account_name")
            if "party_id" in r.keys() and r["party_id"]:
                skip.add("party_name")
            seen.append([table, {k: r[k] for k in r.keys() if k not in skip}])
    return hashlib.sha256(json.dumps(seen, sort_keys=True, default=str).encode()).hexdigest()


# The exact shortfalls the user has ticked to accept, for the save in progress.
OVERDRAFT_OK: ContextVar[frozenset] = ContextVar("overdraft_ok", default=frozenset())

BALANCE_SQL = """SELECT a.id, a.account_name AS name, a.account_type AS kind, a.currency,
    a.opening_balance + COALESCE(SUM(CASE WHEN t.direction='IN' THEN t.amount ELSE -t.amount END), 0) AS balance
    FROM bank_accounts a LEFT JOIN bank_transactions t ON t.account_id=a.id AND t.is_void=0
    AND t.created_at >= COALESCE(a.opening_balance_set_at, '') GROUP BY a.id ORDER BY a.id"""


def balances(c) -> dict[int, dict]:
    return {r["id"]: dict(r) for r in c.execute(BALANCE_SQL)}


def signature(shortfalls: list[dict]) -> frozenset:
    return frozenset((a["id"], round(a["after"], 2), a.get("date")) for a in shortfalls)


def signed_amount(t) -> float:
    return t["amount"] if t["direction"] == "IN" else -t["amount"]


def checkpoints_from(account, resets) -> list[tuple[str, float]]:
    """Every balance ever set for the account that was not replaced by a later reset, oldest first.
    `resets` are that account's bank_reset history rows, in the order they were made."""
    made = []
    for r in resets:
        old, new = json.loads(r["old_values_json"]), json.loads(r["new_values_json"])
        if not made:
            made.append((old["opening_balance_set_at"] or "", old["opening_balance"]))
        made.append((new["opening_balance_set_at"], new["opening_balance"]))
    made.append((account["opening_balance_set_at"] or "", account["opening_balance"]))
    kept: list[tuple[str, float]] = []
    for stamp, balance in made:
        kept = [k for k in kept if k[0] < stamp] + [(stamp, balance)]
    return kept


def start_day(account, txns: list) -> str:
    """The account holds 0.00 before this day: its opening balance date, or its first entry if earlier."""
    days = [d for d in (account["opening_balance_date"], txns[0]["created_at"][:10] if txns else None) if d]
    return min(days) if days else ""


def timelines(c) -> dict[int, dict]:
    """End-of-day running balance of every account: `days` (sorted) with the matching `values`."""
    resets: dict[int, list] = {}
    for r in c.execute("SELECT entity_id, old_values_json, new_values_json FROM audit_log "
                       "WHERE entity_type='bank_reset' ORDER BY id"):
        resets.setdefault(r["entity_id"], []).append(r)
    entries: dict[int, list] = {}
    for t in c.execute("SELECT account_id, created_at, direction, amount FROM bank_transactions "
                       "WHERE is_void=0 ORDER BY created_at, id"):
        entries.setdefault(t["account_id"], []).append(t)
    out = {}
    for a in c.execute("SELECT * FROM bank_accounts"):
        txns = entries.get(a["id"], [])
        points = checkpoints_from(a, resets.get(a["id"], []))
        first_stamp, first_balance = points[0]
        balance = first_balance - sum(signed_amount(t) for t in txns if t["created_at"] < first_stamp)
        daily = {start_day(a, txns): balance}
        events = [(stamp, 0, value) for stamp, value in points]
        events += [(t["created_at"], 1, signed_amount(t)) for t in txns]
        for stamp, kind, value in sorted(events, key=lambda e: e[:2]):
            balance = value if kind == 0 else balance + value
            daily[max(stamp[:10], start_day(a, txns))] = balance
        days = sorted(daily)
        out[a["id"]] = {"name": a["account_name"], "kind": a["account_type"], "currency": a["currency"],
                        "days": days, "values": [daily[d] for d in days]}
    return out


def on_day(line: dict | None, day: str) -> float:
    if not line:
        return 0.0
    i = bisect_right(line["days"], day)
    return line["values"][i - 1] if i else 0.0


def shortfalls_between(before: dict, after: dict) -> list[dict]:
    """For each account, the first day on which it now ends below zero and lower than it did."""
    out = []
    for key, a in after.items():
        was = before.get(key)
        for day in sorted(set(a["days"]) | set(was["days"] if was else [])):
            new, old = on_day(a, day), on_day(was, day)
            if new < -0.004 and new < old - 0.004:
                out.append({"id": key, "name": a["name"], "kind": a["kind"], "currency": a["currency"],
                            "before": old, "after": new, "date": day})
                break
    return out


# Tables whose edits and voids are recorded, and the name each gets in the history.
AUDITED = {"purchases": "purchase", "sales": "sale", "payments": "payment", "wastages": "wastage",
           "import_charges": "charge", "expenses": "expense", "parties": "party", "containers": "container",
           "bank_transactions": "bank entry", "bank_accounts": "account", "returns": "return"}
# Values the app works out itself (or copies), so a change in them is not a user's edit.
DERIVED = {"updated_at", "duty_pkr", "freight_pkr", "transport_pkr", "total_cost", "remaining_bags",
           "effective_cost_per_kg", "cost_per_kg_at_sale", "gross_profit", "cost_per_kg_at_wastage", "loss_pkr",
           "bank_transaction_id", "polymer_type", "supplier", "clearance_status", "cleared_date", "customer", "account_name_copy", "current_bags",
           "opening_balance_set_at", "cost_per_kg"}


def audit_snapshot(c) -> dict[str, dict[int, dict]]:
    return {t: {r["id"]: dict(r) for r in c.execute(f"SELECT * FROM {t}")} for t in AUDITED}


def log_change(c, entity: str, entity_id: int, action: str, summary: str, old: dict, new: dict) -> None:
    insert(c, "audit_log", {"created_at": now_ts(), "entity_type": entity, "entity_id": entity_id, "action": action,
                            "summary": summary, "old_values_json": json.dumps(old, ensure_ascii=False),
                            "new_values_json": json.dumps(new, ensure_ascii=False)})


def record_changes(c, before: dict) -> None:
    """One history row for every existing record this transaction edited or voided."""
    after = audit_snapshot(c)
    names = {"party_id": ("parties", "name"), "source_party_id": ("parties", "name"), "account_id": ("bank_accounts", "account_name"),
             "polymer_id": ("polymers", "polymer_type")}
    lookup = {field: {r["id"]: r[column] for r in c.execute(f"SELECT id, {column} FROM {table}")}
              for field, (table, column) in names.items()}

    def show(field, value):
        if value in (None, ""):
            return "blank"
        if field == "partner_type":
            return PARTNER_TYPES.get(value, value)
        return str(lookup[field].get(value, value)) if field in lookup else cell_text(field, value)

    for table, entity in AUDITED.items():
        for key, old in before[table].items():
            new = after[table].get(key)
            if not new:
                continue
            skip = set(DERIVED)
            if table == "bank_accounts":
                skip.add("opening_balance")  # balance resets are logged by set_balance
            if table == "expenses":
                skip.add("account_name")
            if table in ("payments", "bank_transactions") and new.get("party_id"):
                skip.add("party_name")
            changed = [f for f in old if f not in skip and old[f] != new[f]]
            if not changed:
                continue
            voided = not old.get("is_void") and new.get("is_void")
            label = entity
            if table == "bank_transactions":
                label = old.get("reference_type") if old.get("reference_type") in ("deposit", "transfer") else entity
            title = new.get("name") or new.get("title") or new.get("invoice_no") or new.get("return_no") or new.get("container_code")
            head = f"{label.capitalize()} #{key}" + (f" ({title})" if title else "")
            if voided:
                summary = f"{head} voided: {new.get('void_reason') or ''}"
            else:
                summary = head + ": " + "; ".join(f"{ {'source_party_id': 'supplier', 'partner_type': 'partnership type', 'partner_profit': 'profit share portion'}.get(f, f.replace('_', ' '))} {show(f, old[f])} → {show(f, new[f])}"
                                                  for f in changed)
            log_change(c, label, key, "VOID" if voided else "EDIT", summary, old, new)


# ---------- fiscal year rules ----------
def today() -> date:
    return date.today()


def editable_from() -> str:
    """First day that can still be changed: 1 January of last year."""
    return f"{today().year - 1}-01-01"


class LockedYear(ValueError):
    pass


def _locked(what: str) -> LockedYear:
    return LockedYear(f"{what} {today().year - 2} and earlier are read-only. Nothing was saved.")


# May change on a locked record: stock still being drawn from an old lot, and copies of names.
MAY_CHANGE = {"updated_at", "remaining_bags", "bank_transaction_id", "supplier", "customer", "party_name",
              "polymer_type", "account_name"}
CASH_START = "1970-01-01 00:00:00"


# Figures the replay works out, checked against what is stored for read-only years.
REPLAYED = {"sales": ("cost_per_kg_at_sale", "gross_profit"), "wastages": ("cost_per_kg_at_wastage", "loss_pkr"),
            "returns": ("cost_per_kg",), "purchases": ("effective_cost_per_kg",)}


def closed_year_mismatches() -> tuple[dict, list[str]]:
    """Replay a throwaway in-memory copy of the saved data and compare it with the stored figures of
    read-only years. Nothing on disk is written. Returns ({(table, id, field): (stored, replayed)}, problems)."""
    source, copy = connect(), sqlite3.connect(":memory:", isolation_level=None)
    try:
        source.backup(copy)
    finally:
        source.close()
    copy.row_factory = sqlite3.Row
    floor, found, problems = editable_from(), {}, []
    try:
        stored = {t: {r["id"]: dict(r) for r in copy.execute(f"SELECT * FROM {t} WHERE is_void=0 AND created_at<?",
                                                              (floor,))} for t in REPLAYED}
        ids = [r[0] for r in copy.execute("SELECT id FROM polymers")]
        for pid in ids:
            copy.execute("SAVEPOINT replay")
            try:
                recompute_polymer_stock(copy, pid)
            except ValueError as exc:
                copy.execute("ROLLBACK TO replay")
                problems.append(str(exc).replace(" Nothing was changed.", ""))
            copy.execute("RELEASE replay")
        for table, fields in REPLAYED.items():
            for r in copy.execute(f"SELECT * FROM {table} WHERE is_void=0 AND created_at<?", (floor,)):
                old = stored[table].get(r["id"])
                for f in fields:
                    if old and old[f] is not None and r[f] is not None and abs(old[f] - r[f]) > 0.005:
                        found[(table, r["id"], f)] = (old[f], r[f])
    finally:
        copy.close()
    return found, problems


def check_year_rules(c, before: dict) -> None:
    """Runs inside every guarded transaction, so no form or handler can bypass it."""
    floor, last = editable_from(), f"{today().year}-12-31"
    known = None  # mismatches that were already there before this change, worked out only if needed

    def differs(a, b):
        if isinstance(a, float) and isinstance(b, float):
            return abs(a - b) > 0.005
        return a != b

    for table, rows in audit_snapshot(c).items():
        for key, new in rows.items():
            old = before[table].get(key)
            if old == new:
                continue
            if table == "parties":  # only an opening balance is dated
                fields = ("opening_balance", "opening_balance_date", "opening_balance_direction")
                if old and not any(differs(old[f], new[f]) for f in fields):
                    continue
                for r in (old, new):
                    if r and r["opening_balance"] > 0 and (r["opening_balance_date"] or r["created_at"])[:10] < floor:
                        raise _locked("An opening balance cannot be dated or changed there:")
                continue
            if table == "bank_accounts":
                was, now = (old or {}).get("opening_balance_date"), new["opening_balance_date"]
                if was != now and any(d and d != CASH_START[:10] and d < floor for d in (was, now)):
                    raise _locked("An opening balance date cannot be set or changed there:")
                stamp = new["opening_balance_set_at"]
                changed = not old or old["opening_balance_set_at"] != stamp or old["opening_balance"] != new["opening_balance"]
                if changed and stamp and stamp != CASH_START and stamp[:10] < floor:
                    raise _locked("A balance cannot be dated there:")
                continue
            dates = [r["created_at"][:10] for r in (old, new) if r]
            require(dates[-1] <= last, "An entry cannot be dated in a future year. Nothing was saved.")
            if min(dates) >= floor:
                continue
            if not old:
                raise _locked("A new entry cannot be dated there:")
            changed = [f for f in old if f not in MAY_CHANGE and old[f] is not None and differs(old[f], new[f])]
            if not changed:
                continue
            if known is None:
                known = closed_year_mismatches()[0]
            # An old stored figure that already disagreed with its replay is kept exactly as stored.
            if all((table, key, f) in known and not differs(known[(table, key, f)][1], new[f]) for f in changed):
                c.execute(f"UPDATE {table} SET {', '.join(f'{f}=?' for f in changed)} WHERE id=?",
                          (*[old[f] for f in changed], key))
                continue
            raise _locked("This would change a record or its cost and profit in a closed year:")


@contextmanager
def transaction(guard: bool = True, refunds: bool = False):
    """BEGIN IMMEDIATE, snapshot, then COMMIT or ROLLBACK.

    Snapshots of operations that change nothing (or fail) are discarded so they
    do not push useful history out of the rolling window.
    """
    conn = connect()
    snapshot = None
    committed = False
    changed = False
    notes: list[str] = []
    try:
        conn.execute("BEGIN IMMEDIATE")
        expected = EXPECTED.get()
        if expected and fingerprint(conn, expected[0]) != expected[1]:
            raise StaleRecord(STALE_MESSAGE)
        snapshot = make_backup()
        schema_before = conn.execute("PRAGMA schema_version").fetchone()[0]
        balances_before = timelines(conn) if guard else {}
        records_before = audit_snapshot(conn) if guard else {}
        money_before = balances(conn) if guard else {}
        excess_before = refund_excess(conn) if refunds else {}
        early_before = early_refunds(conn) if guard else {}
        yield conn
        if guard:
            check_date_rules(conn, records_before)
            check_year_rules(conn, records_before)
            record_changes(conn, records_before)
            approved = CONFIRMED.get()
            refund_ask = refund_check(excess_before, refund_excess(conn)) if refunds else None
            extra_asks = [payout_check(conn, records_before),
                          early_refund_check(early_before, early_refunds(conn))]
            for ask in (duplicate_check(conn, records_before), refund_ask, *extra_asks):
                if ask and ask.token not in approved:
                    raise ask
            short = shortfalls_between(balances_before, timelines(conn))
            if short and signature(short) != OVERDRAFT_OK.get():
                raise Overdraft(short)
            for ask in (refund_ask, *extra_asks):  # the user ticked the box: record what was accepted
                if ask:
                    log_change(conn, "refund_override", 0, "CONFIRM",
                               "Confirmed despite refund warning: " + " ".join(ask.messages),
                               {}, {"warnings": ask.messages})
            notes = checkpoint_notices(conn, records_before, money_before)
        schema_after = conn.execute("PRAGMA schema_version").fetchone()[0]
        changed = conn.total_changes > 0 or schema_after != schema_before
        conn.execute("COMMIT")
        committed = True
        if NOTICES.get() is not None:
            NOTICES.get().extend(notes)
    except BaseException:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        raise
    finally:
        conn.close()
        if snapshot is not None:
            if committed and changed:
                prune_backups()
            else:
                snapshot.unlink(missing_ok=True)


# =====================================================================
# Schema and migrations
# =====================================================================
_VOID = {"is_void": "INTEGER NOT NULL DEFAULT 0", "void_reason": "TEXT", "updated_at": "TEXT"}
_ID = {"id": "INTEGER PRIMARY KEY AUTOINCREMENT", "created_at": "TEXT"}

SCHEMA: dict[str, dict[str, str]] = {
    "polymers": {
        **_ID,
        "polymer_type": "TEXT",
        "bag_weight_kg": "REAL NOT NULL DEFAULT 25.0",
        "current_bags": "REAL NOT NULL DEFAULT 0",
        "avg_cost_per_kg": "REAL NOT NULL DEFAULT 0",
    },
    "parties": {**_ID, "name": "TEXT", "phone": "TEXT", "notes": "TEXT",
                "opening_balance": "REAL NOT NULL DEFAULT 0.0", "opening_balance_date": "TEXT",
                "opening_balance_direction": "TEXT NOT NULL DEFAULT 'To Receive'"},
    "audit_log": {**_ID, "entity_type": "TEXT", "entity_id": "INTEGER", "action": "TEXT", "summary": "TEXT",
                  "old_values_json": "TEXT", "new_values_json": "TEXT"},
    "bank_accounts": {
        **_ID,
        "account_name": "TEXT",
        "account_type": "TEXT NOT NULL DEFAULT 'Bank'",
        "currency": "TEXT NOT NULL DEFAULT 'PKR'",
        "opening_balance": "REAL NOT NULL DEFAULT 0",
        "opening_balance_set_at": "TEXT",
        "opening_balance_date": "TEXT",
        "notes": "TEXT",
        "is_active": "INTEGER NOT NULL DEFAULT 1",
    },
    "purchases": {
        **_ID,
        "polymer_id": "INTEGER REFERENCES polymers(id)",
        "polymer_type": "TEXT",
        "party_id": "INTEGER REFERENCES parties(id)",
        "supplier": "TEXT",
        "bags_bought": "REAL NOT NULL DEFAULT 0",
        "bag_weight_kg": "REAL NOT NULL DEFAULT 25.0",
        "total_weight_kg": "REAL",
        "currency": "TEXT NOT NULL DEFAULT 'PKR'",
        "foreign_rate_per_kg": "REAL",
        "fx_rate_to_pkr": "REAL NOT NULL DEFAULT 1.0",
        "buy_price_per_kg": "REAL",
        "base_total_cost": "REAL",
        "duty_pkr": "REAL NOT NULL DEFAULT 0",
        "freight_pkr": "REAL NOT NULL DEFAULT 0",
        "transport_pkr": "REAL NOT NULL DEFAULT 0.0",
        "container_id": "INTEGER REFERENCES containers(id)",
        "source_party_id": "INTEGER REFERENCES parties(id)",
        "remaining_bags": "REAL",
        "effective_cost_per_kg": "REAL",
        "total_cost": "REAL",
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "payment_method": "TEXT", "cheque_no": "TEXT", "reference_no": "TEXT",
        **_VOID,
    },
    "containers": {**_ID, "currency": "TEXT NOT NULL DEFAULT 'PKR'", "fx_rate_to_pkr": "REAL NOT NULL DEFAULT 1",
                   "party_id": "INTEGER REFERENCES parties(id)", "notes": "TEXT",
                   # one row per purchase group: kind "container" or "local"; code = Container ID or LP-N
                   "kind": "TEXT NOT NULL DEFAULT 'container'", "container_code": "TEXT",
                   "clearance_status": "TEXT NOT NULL DEFAULT 'Cleared'", "cleared_date": "TEXT", **_VOID},
    "bank_transactions": {
        **_ID,
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "direction": "TEXT",
        "category": "TEXT",
        "amount": "REAL NOT NULL DEFAULT 0",
        "party_id": "INTEGER REFERENCES parties(id)",
        "party_name": "TEXT",
        "reference_type": "TEXT",
        "reference_id": "INTEGER",
        "transfer_group_id": "TEXT",
        "notes": "TEXT",
        "payment_method": "TEXT", "cheque_no": "TEXT", "reference_no": "TEXT",
        **_VOID,
    },
    "import_charges": {
        **_ID,
        "purchase_id": "INTEGER REFERENCES purchases(id)",
        "charge_type": "TEXT",
        "amount_pkr": "REAL NOT NULL DEFAULT 0",
        "container_id": "INTEGER REFERENCES containers(id)",
        "vendor_or_ref": "TEXT",
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "bank_transaction_id": "INTEGER REFERENCES bank_transactions(id)",
        "notes": "TEXT",
        **_VOID,
    },
    "sales": {
        **_ID,
        "polymer_id": "INTEGER REFERENCES polymers(id)",
        "polymer_type": "TEXT",
        "party_id": "INTEGER REFERENCES parties(id)",
        "customer": "TEXT",
        "bags_sold": "REAL NOT NULL DEFAULT 0",
        "bag_weight_kg": "REAL NOT NULL DEFAULT 25.0",
        "total_weight_kg": "REAL",
        "sell_price_per_kg": "REAL NOT NULL DEFAULT 0",
        "total_sale": "REAL",
        "cost_per_kg_at_sale": "REAL NOT NULL DEFAULT 0",
        "gross_profit": "REAL NOT NULL DEFAULT 0",
        "purchase_id": "INTEGER REFERENCES purchases(id)",
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "payment_method": "TEXT", "cheque_no": "TEXT", "reference_no": "TEXT",
        # rows of one invoice share invoice_no; parts of a line split over lots share line_no
        "invoice_no": "TEXT", "line_no": "INTEGER",
        **_VOID,
    },
    "payments": {
        **_ID,
        "party_id": "INTEGER REFERENCES parties(id)",
        "party_name": "TEXT",
        "direction": "TEXT",
        "amount": "REAL NOT NULL DEFAULT 0",
        "method": "TEXT",
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "notes": "TEXT",
        # set when the payment was created by "paid now" / "received now" on a deal
        "reference_type": "TEXT",
        "reference_id": "INTEGER", "payment_method": "TEXT", "cheque_no": "TEXT", "reference_no": "TEXT",
        "partner_type": "TEXT", "partner_profit": "REAL",
        **_VOID,
    },
    "expenses": {
        **_ID,
        "title": "TEXT",
        "category": "TEXT",
        "amount": "REAL NOT NULL DEFAULT 0",
        "account_id": "INTEGER REFERENCES bank_accounts(id)",
        "account_name": "TEXT",
        "paid_to": "TEXT",
        "payment_method": "TEXT",
        "reference_no": "TEXT",
        "notes": "TEXT",
        "extra_details": "TEXT NOT NULL DEFAULT '{}'",
        "bank_transaction_id": "INTEGER REFERENCES bank_transactions(id)",
        **_VOID,
    },
    "expense_categories": {**_ID, "name": "TEXT"},
    "wastages": {**_ID, "polymer_id": "INTEGER REFERENCES polymers(id)", "polymer_type": "TEXT",
                 "purchase_id": "INTEGER REFERENCES purchases(id)", "bags_wasted": "REAL NOT NULL DEFAULT 0",
                 "bag_weight_kg": "REAL", "weight_kg_wasted": "REAL", "cost_per_kg_at_wastage": "REAL NOT NULL DEFAULT 0",
                 "loss_pkr": "REAL NOT NULL DEFAULT 0", "reason": "TEXT", "notes": "TEXT", **_VOID},
    # kind "sale": goods back from a customer into the lot they were sold from.
    # kind "purchase": goods sent back to the supplier out of one lot.
    "returns": {**_ID, "kind": "TEXT", "return_no": "TEXT", "sale_id": "INTEGER REFERENCES sales(id)",
                "purchase_id": "INTEGER REFERENCES purchases(id)", "polymer_id": "INTEGER REFERENCES polymers(id)",
                "polymer_type": "TEXT", "party_id": "INTEGER REFERENCES parties(id)", "party_name": "TEXT",
                "bags": "REAL NOT NULL DEFAULT 0", "bag_weight_kg": "REAL", "weight_kg": "REAL",
                "price_per_kg": "REAL NOT NULL DEFAULT 0", "amount": "REAL NOT NULL DEFAULT 0",
                "cost_per_kg": "REAL NOT NULL DEFAULT 0", "payment_method": "TEXT",
                "account_id": "INTEGER REFERENCES bank_accounts(id)", "cheque_no": "TEXT", "reference_no": "TEXT",
                "reason": "TEXT", **_VOID},
    "settings": {**_ID, "name": "TEXT", "value": "TEXT"},
}

UNIQUE_NAMES = {
    "polymers": "polymer_type",
    "parties": "name",
    "bank_accounts": "account_name",
    "expense_categories": "name",
}


# Dates and links the screens and reports search by. Every entry's date is its created_at column.
INDEXES = [(t, c) for t, cols in {
    "sales": ("created_at", "party_id", "polymer_id", "invoice_no", "purchase_id"),
    "purchases": ("created_at", "party_id", "polymer_id", "container_id", "account_id"),
    "bank_transactions": ("created_at", "account_id, created_at", "party_id", "reference_type, reference_id",
                          "transfer_group_id"),
    "payments": ("created_at", "party_id", "account_id", "reference_type, reference_id"),
    "expenses": ("created_at", "account_id"),
    "import_charges": ("created_at", "container_id", "purchase_id"),
    "wastages": ("created_at", "polymer_id", "purchase_id"),
    "returns": ("created_at", "party_id", "polymer_id", "sale_id", "purchase_id"),
    "audit_log": ("entity_type, entity_id",),
}.items() for c in cols]


def migrate() -> list[str]:
    """Create/upgrade the schema and backfill old rows. Safe to run any number of times."""
    warnings: list[str] = []
    with transaction(guard=False) as c:
        for table, cols in SCHEMA.items():
            body = ", ".join(f"{name} {ddl}" for name, ddl in cols.items())
            c.execute(f"CREATE TABLE IF NOT EXISTS {table} ({body})")
            existing = {r["name"] for r in c.execute(f"PRAGMA table_info({table})")}
            for name, ddl in cols.items():
                if name not in existing:
                    c.execute(f"ALTER TABLE {table} ADD COLUMN {name} {ddl}")
        for table, col in UNIQUE_NAMES.items():
            try:
                c.execute(
                    f"CREATE UNIQUE INDEX IF NOT EXISTS ux_{table}_{col} ON {table}({col} COLLATE NOCASE)"
                )
            except sqlite3.IntegrityError:
                warnings.append(f"Duplicate names exist in '{table}'. Please rename them; nothing was deleted.")
        _backfill(c, warnings)
        for table, columns in INDEXES:
            c.execute(f"CREATE INDEX IF NOT EXISTS ix_{table}_{columns.replace(', ', '_')} ON {table}({columns})")
    return warnings


def pkr_only_accounts(c) -> None:
    """Accounts are PKR only. Safe to repeat. An old foreign account that was ever used keeps its currency:
    relabelling it would turn dollars or dirhams into rupees. foreign_accounts() reports it instead."""
    c.execute("UPDATE bank_accounts SET currency='PKR' WHERE currency IS NOT 'PKR' AND "
              "UPPER(TRIM(COALESCE(currency,''))) IN ('', 'PKR')")
    c.execute("UPDATE bank_accounts SET currency='PKR' WHERE currency<>'PKR' AND opening_balance=0 AND NOT EXISTS "
              "(SELECT 1 FROM bank_transactions t WHERE t.account_id=bank_accounts.id)")


def foreign_accounts() -> list[dict]:
    """Old non-PKR accounts that still hold a balance, which Net Worth cannot include."""
    conn = connect()
    try:
        return [a for a in balances(conn).values() if a["currency"] != "PKR" and abs(a["balance"]) > 0.004]
    finally:
        conn.close()


def opening_dates(c: sqlite3.Connection) -> None:
    """Accounts from before this column: the date of the first balance ever set for them."""
    for a in c.execute("SELECT * FROM bank_accounts WHERE COALESCE(opening_balance_date,'')=''").fetchall():
        resets = c.execute("SELECT old_values_json, new_values_json FROM audit_log WHERE entity_type='bank_reset' "
                           "AND entity_id=? ORDER BY id", (a["id"],)).fetchall()
        stamp = checkpoints_from(a, resets)[0][0] or a["created_at"]
        c.execute("UPDATE bank_accounts SET opening_balance_date=? WHERE id=?", (stamp[:10], a["id"]))


def _backfill(c: sqlite3.Connection, warnings: list[str]) -> None:
    stamp = now_ts()
    for table in SCHEMA:
        c.execute(f"UPDATE {table} SET created_at=? WHERE created_at IS NULL OR created_at=''", (stamp,))
    c.execute("UPDATE bank_accounts SET opening_balance_set_at=created_at WHERE opening_balance_set_at IS NULL")

    pkr_only_accounts(c)
    cash_id(c)
    opening_dates(c)
    c.execute("UPDATE payments SET payment_method=method WHERE payment_method IS NULL")

    # Party records and links from free-text names.
    for table, col in (("purchases", "supplier"), ("sales", "customer"),
                       ("payments", "party_name"), ("bank_transactions", "party_name")):
        skip = "AND reference_type IS NULL" if table == "bank_transactions" else ""
        if table != "bank_transactions":
            if table == "purchases":
                skip += f" AND source_party_id IS NULL AND COALESCE(payment_method,'')<>'{OPENING}'"
            rows = c.execute(
                f"SELECT id, TRIM({col}) AS n FROM {table} WHERE party_id IS NULL "
                f"AND TRIM(COALESCE({col},'')) NOT IN ('', 'Opening Stock') {skip}"
            ).fetchall()
            for r in rows:
                pid = get_or_create_party(c, r["n"])
                c.execute(f"UPDATE {table} SET party_id=? WHERE id=?", (pid, r["id"]))

    # Polymer links.
    for table in ("purchases", "sales"):
        rows = c.execute(
            f"SELECT id, TRIM(polymer_type) AS n, bag_weight_kg FROM {table} "
            "WHERE polymer_id IS NULL AND TRIM(COALESCE(polymer_type,''))<>''"
        ).fetchall()
        for r in rows:
            found = c.execute("SELECT id FROM polymers WHERE polymer_type=? COLLATE NOCASE", (r["n"],)).fetchone()
            pid = found["id"] if found else c.execute(
                "INSERT INTO polymers(created_at, polymer_type, bag_weight_kg) VALUES(?,?,?)",
                (stamp, r["n"], r["bag_weight_kg"] or 25.0),
            ).lastrowid
            c.execute(f"UPDATE {table} SET polymer_id=? WHERE id=?", (pid, r["id"]))
        c.execute(
            f"UPDATE {table} SET polymer_type=(SELECT polymer_type FROM polymers WHERE id={table}.polymer_id) "
            "WHERE polymer_type IS NULL AND polymer_id IS NOT NULL"
        )

    # Derived purchase / sale amounts.
    c.execute("UPDATE purchases SET total_weight_kg=bags_bought*bag_weight_kg WHERE total_weight_kg IS NULL")
    c.execute(
        "UPDATE purchases SET buy_price_per_kg=COALESCE("
        " foreign_rate_per_kg*fx_rate_to_pkr,"
        " (total_cost-duty_pkr-freight_pkr)/NULLIF(total_weight_kg,0), 0) WHERE buy_price_per_kg IS NULL"
    )
    c.execute(
        "UPDATE purchases SET base_total_cost=COALESCE(total_cost-duty_pkr-freight_pkr,"
        " total_weight_kg*buy_price_per_kg) WHERE base_total_cost IS NULL"
    )
    c.execute("UPDATE purchases SET total_cost=base_total_cost+duty_pkr+freight_pkr+transport_pkr WHERE total_cost IS NULL")
    c.execute("UPDATE purchases SET foreign_rate_per_kg=buy_price_per_kg/fx_rate_to_pkr "
              "WHERE foreign_rate_per_kg IS NULL")
    c.execute("UPDATE sales SET total_weight_kg=bags_sold*bag_weight_kg WHERE total_weight_kg IS NULL")
    c.execute("UPDATE sales SET total_sale=total_weight_kg*sell_price_per_kg WHERE total_sale IS NULL")

    # Duty/freight stored on a purchase with no charge rows: create the rows so totals survive.
    for col, ctype in (("duty_pkr", "Duty"), ("freight_pkr", "Freight")):
        c.execute(
            f"INSERT INTO import_charges(created_at, purchase_id, charge_type, amount_pkr, notes) "
            f"SELECT created_at, id, ?, {col}, 'Carried over from earlier data' FROM purchases p "
            f"WHERE {col}>0 AND p.container_id IS NULL AND NOT EXISTS (SELECT 1 FROM import_charges i "
            "WHERE i.purchase_id=p.id AND i.charge_type=?)",
            (ctype, ctype),
        )

    # Stock that exists with no history at all becomes an opening-stock entry.
    orphans = c.execute(
        "SELECT * FROM polymers p WHERE current_bags>0 "
        "AND NOT EXISTS (SELECT 1 FROM purchases WHERE polymer_id=p.id) "
        "AND NOT EXISTS (SELECT 1 FROM sales WHERE polymer_id=p.id)"
    ).fetchall()
    for p in orphans:
        insert_purchase(c, p["created_at"], p["id"], None, p["current_bags"], p["bag_weight_kg"],
                        "PKR", p["avg_cost_per_kg"], 1.0, None, supplier_label="Opening Stock",
                        legacy=True)

    for name in DEFAULT_CATEGORIES:
        if not c.execute("SELECT 1 FROM expense_categories LIMIT 1").fetchone():
            c.executemany("INSERT INTO expense_categories(created_at, name) VALUES(?,?)",
                          [(stamp, n) for n in DEFAULT_CATEGORIES])
        break
    if not c.execute("SELECT 1 FROM expense_categories WHERE name=? COLLATE NOCASE", (BANK_CHARGES,)).fetchone():
        insert(c, "expense_categories", {"created_at": stamp, "name": BANK_CHARGES})

    # Payment method of older deals: taken from the account that was used, if any.
    for table in ("purchases", "sales"):
        opening = "OR COALESCE(supplier,'')<>'Opening Stock'" if table == "purchases" else "OR 1"
        c.execute(
            f"UPDATE {table} SET payment_method=CASE "
            f"WHEN account_id IS NULL THEN ? "
            f"WHEN (SELECT account_type FROM bank_accounts a WHERE a.id={table}.account_id)='Cash' THEN 'Cash' "
            f"ELSE 'Bank Transfer' END "
            f"WHERE payment_method IS NULL AND (account_id IS NOT NULL OR party_id IS NOT NULL {opening})",
            (CREDIT,),
        )
    # ... and of the bank entries linked to deals, payments and expenses.
    for ref, table, col in (("purchase", "purchases", "payment_method"), ("sale", "sales", "payment_method"),
                            ("payment", "payments", "method"), ("expense", "expenses", "payment_method")):
        c.execute(
            f"UPDATE bank_transactions SET payment_method="
            f"(SELECT {col} FROM {table} t WHERE t.id=bank_transactions.reference_id) "
            f"WHERE payment_method IS NULL AND reference_type=?", (ref,))

    group_identifiers(c)
    # Containers from before clearance tracking count as cleared on the day they were bought.
    c.execute("UPDATE containers SET cleared_date=COALESCE((SELECT MAX(substr(p.created_at,1,10)) FROM purchases p "
              "WHERE p.container_id=containers.id AND p.is_void=0), substr(created_at,1,10)) "
              "WHERE kind='container' AND clearance_status=? AND cleared_date IS NULL", (CLEARED,))
    combine_money(c, warnings)

    # Recalculate any sales that were never costed.
    stale = c.execute(
        "SELECT DISTINCT polymer_id FROM sales WHERE is_void=0 AND cost_per_kg_at_sale=0 "
        "AND gross_profit=0 AND total_sale>0 AND polymer_id IS NOT NULL"
    ).fetchall()
    for r in stale:
        c.execute("SAVEPOINT replay")
        try:
            recompute_polymer_stock(c, r["polymer_id"])
        except ValueError as exc:
            c.execute("ROLLBACK TO replay")
            warnings.append(f"Older data needs review: {exc}")
        c.execute("RELEASE replay")

    c.execute("CREATE VIEW IF NOT EXISTS container_lines AS SELECT * FROM purchases WHERE container_id IS NOT NULL")
    # Fill per-lot balances for rows that do not have them yet (legacy single purchases become direct lots).
    for r in c.execute("SELECT DISTINCT polymer_id FROM purchases WHERE is_void=0 AND remaining_bags IS NULL "
                       "AND polymer_id IS NOT NULL").fetchall():
        c.execute("SAVEPOINT lots")
        try:
            recompute_polymer_stock(c, r["polymer_id"])
        except ValueError as exc:
            c.execute("ROLLBACK TO lots")
            warnings.append(f"Older data needs review: {exc}")
        c.execute("RELEASE lots")


def group_identifiers(c) -> None:
    """Give containers, local purchases and sales their identifiers. Safe to run any number of times."""
    c.execute("UPDATE containers SET container_code=CAST(id AS TEXT) "
              "WHERE kind='container' AND TRIM(COALESCE(container_code,''))=''")
    for r in c.execute("SELECT id FROM purchases WHERE container_id IS NULL AND source_party_id IS NULL "
                       f"AND COALESCE(payment_method,'')<>'{OPENING}' "
                       "AND (party_id IS NOT NULL OR COALESCE(supplier,'')<>'Opening Stock') ORDER BY created_at, id"
                       ).fetchall():
        adopt_local(c, r["id"])
    # a header whose lines are all voided no longer holds its identifier
    c.execute("UPDATE containers SET is_void=1, void_reason=COALESCE(void_reason,'No active lines left') "
              "WHERE is_void=0 AND NOT EXISTS (SELECT 1 FROM purchases p WHERE p.container_id=containers.id "
              "AND p.is_void=0)")
    c.execute("UPDATE sales SET invoice_no='S-'||id, line_no=1 WHERE invoice_no IS NULL")
    c.execute("CREATE UNIQUE INDEX IF NOT EXISTS ux_containers_code ON containers(container_code COLLATE NOCASE) "
              "WHERE is_void=0")


def next_number(c, table: str, column: str, prefix: str) -> str:
    """LP-1, LP-2 ... / S-1, S-2 ... Numbers of voided records are never reused."""
    found = c.execute(f"SELECT MAX(CAST(SUBSTR({column}, ?) AS INTEGER)) FROM {table} WHERE {column} LIKE ?"
                      + (" AND kind='local'" if table == "containers" else ""),
                      (len(prefix) + 1, prefix + "%")).fetchone()[0]
    return f"{prefix}{(found or 0) + 1}"


def adopt_local(c, purchase_id: int) -> int:
    """Put a purchase that belongs to no group into its own Local Purchase, charges included."""
    p = get_row(c, "purchases", purchase_id)
    code = next_number(c, "containers", "container_code", "LP-")
    box = insert(c, "containers", {
        "created_at": p["created_at"], "kind": "local", "container_code": code, "currency": p["currency"],
        "fx_rate_to_pkr": p["fx_rate_to_pkr"], "party_id": p["party_id"], "is_void": p["is_void"],
        "void_reason": p["void_reason"]})
    c.execute("UPDATE purchases SET container_id=? WHERE id=?", (box, purchase_id))
    c.execute("UPDATE bank_transactions SET notes=REPLACE(notes, ' on deal #'||?, ' on '||?) "
              "WHERE reference_type='import_charge' AND reference_id IN "
              "(SELECT id FROM import_charges WHERE purchase_id=?) AND notes LIKE '% on deal #'||?",
              (purchase_id, code, purchase_id, purchase_id))
    c.execute("UPDATE import_charges SET container_id=?, purchase_id=NULL WHERE purchase_id=?", (box, purchase_id))
    return box


def source_name(code, kind) -> str:
    """'Container: MSCU123', 'Local Purchase: LP-3' or 'Opening Stock'."""
    if not code:
        return "Opening Stock"
    return f"{'Local Purchase' if kind == 'local' else 'Container'}: {code}"


LOT_SQL = ("SELECT p.*, b.container_code AS code, b.kind AS kind, b.clearance_status AS clearance_status, "
           "b.cleared_date AS cleared_date FROM purchases p "
           "LEFT JOIN containers b ON b.id=p.container_id")


def lot_map(c=None) -> dict[int, dict]:
    """Every purchase line (voided too) with its Container ID / LP number, keyed by internal id."""
    rows = [dict(r) for r in c.execute(LOT_SQL)] if c else query(LOT_SQL)
    return {r["id"]: r for r in rows}


def source_ids(lot: dict | None) -> dict:
    """Export columns for one purchase line (or container row)."""
    code, kind = (lot or {}).get("code"), (lot or {}).get("kind")
    return {"Container_ID": code if kind == "container" else None,
            "Local_Purchase_ID": code if kind == "local" else None}


def lot_name(c, lot_id: int) -> str:
    d = lot_map(c).get(lot_id)
    return f"{d['polymer_type']} from {source_name(d['code'], d['kind'])}" if d else "the chosen source"


# =====================================================================
# Business rules
# =====================================================================
def require(condition, message: str) -> None:
    if not condition:
        raise ValueError(message)


def positive(value, label: str) -> float:
    require(value is not None and math.isfinite(value) and value > 0, f"{label} must be greater than zero.")
    return float(value)


def get_or_create_party(c, name: str) -> int:
    row = c.execute("SELECT id FROM parties WHERE name=? COLLATE NOCASE", (name.strip(),)).fetchone()
    if row:
        return row["id"]
    return c.execute("INSERT INTO parties(created_at, name) VALUES(?,?)", (now_ts(), name.strip())).lastrowid


def party_name(c, party_id) -> str | None:
    if party_id is None:
        return None
    row = c.execute("SELECT name FROM parties WHERE id=?", (party_id,)).fetchone()
    require(row, "Party not found.")
    return row["name"]


def cash_id(c) -> int:
    """The PKR Cash account, created if missing."""
    row = c.execute("SELECT id FROM bank_accounts WHERE account_type='Cash' AND currency='PKR' "
                    "ORDER BY is_active DESC, id").fetchone()
    if row:
        return row["id"]
    taken = c.execute("SELECT 1 FROM bank_accounts WHERE account_name='Cash' COLLATE NOCASE").fetchone()
    return insert(c, "bank_accounts", {"created_at": now_ts(), "account_name": "Cash in Hand" if taken else "Cash",
                                       "account_type": "Cash", "opening_balance_set_at": CASH_START,
                                       "opening_balance_date": CASH_START[:10]})


def account_row(c, account_id, pkr_only: bool = True) -> sqlite3.Row:
    row = c.execute("SELECT * FROM bank_accounts WHERE id=?", (account_id,)).fetchone()
    require(row, "Account not found.")
    if pkr_only:
        require(row["currency"] == "PKR", "Amounts here are in PKR, so choose a PKR account.")
    return row


def polymer_row(c, polymer_id) -> sqlite3.Row:
    row = c.execute("SELECT * FROM polymers WHERE id=?", (polymer_id,)).fetchone()
    require(row, "Choose a polymer.")
    return row


def get_row(c, table: str, row_id: int) -> sqlite3.Row:
    row = c.execute(f"SELECT * FROM {table} WHERE id=?", (row_id,)).fetchone()
    require(row, "Record not found.")
    return row


def get_active(c, table: str, row_id: int) -> sqlite3.Row:
    row = get_row(c, table, row_id)
    require(not row["is_void"], "This record has been voided and can no longer be changed.")
    return row


def insert(c, table: str, values: dict) -> int:
    cols = ", ".join(values)
    marks = ", ".join("?" for _ in values)
    return c.execute(f"INSERT INTO {table} ({cols}) VALUES ({marks})", tuple(values.values())).lastrowid


def update(c, table: str, row_id: int, values: dict) -> None:
    values = {**values, "updated_at": now_ts()}
    sets = ", ".join(f"{k}=?" for k in values)
    c.execute(f"UPDATE {table} SET {sets} WHERE id=?", (*values.values(), row_id))


def void_row(c, table: str, row_id: int, reason: str) -> None:
    require(reason and reason.strip(), "Please enter a reason for voiding.")
    update(c, table, row_id, {"is_void": 1, "void_reason": reason.strip()})


def arrival(lot) -> str | None:
    """When a purchase line becomes sellable stock; None while its container is still in transit.
    A clearance on the purchase day keeps the purchase time, so same-day ordering does not change."""
    if lot["clearance_status"] == PENDING:
        return None
    day = lot["cleared_date"]
    return f"{day} 00:00:00" if day and day > lot["created_at"][:10] else lot["created_at"]


def recompute_polymer_stock(c, polymer_id: int, until: str | None = None) -> dict[int, float]:
    """Replay oldest-first. Sales/wastage with a lot use that lot's cost and bags; older entries without
    one keep the weighted-average cost and draw down the oldest lots not claimed by a lot entry.

    With `until` (YYYY-MM-DD) only entries up to that day are replayed and nothing is written.
    Returns the kg left in each lot."""
    polymer = polymer_row(c, polymer_id)
    lots, events, reserved, left = {}, [], {}, {}
    for r in c.execute(LOT_SQL + " WHERE p.polymer_id=? AND p.is_void=0", (polymer_id,)).fetchall():
        arrived = arrival(r)
        if arrived is None:  # in transit: no sellable bags, only its landed cost
            if not until:
                c.execute("UPDATE purchases SET remaining_bags=0, effective_cost_per_kg=? WHERE id=?",
                          (r["total_cost"] / r["total_weight_kg"], r["id"]))
            continue
        if until and arrived[:10] > until:
            continue
        lots[r["id"]] = r
        events.append((arrived, 0, r["id"], r))
    for kind, source, col in ((1, "sales", "total_weight_kg"), (2, "wastages", "weight_kg_wasted"),
                              (3, "returns WHERE kind='sale' AND", "weight_kg"),
                              (4, "returns WHERE kind='purchase' AND", "weight_kg")):
        where = f"{source} " if kind > 2 else f"{source} WHERE "
        for r in c.execute(f"SELECT * FROM {where}polymer_id=? AND is_void=0", (polymer_id,)):
            if until and r["created_at"][:10] > until:
                continue
            events.append((r["created_at"], kind, r["id"], r))
            if r["purchase_id"] and kind != 3:
                reserved[r["purchase_id"]] = reserved.get(r["purchase_id"], 0) + r[col]
    kg = avg = 0.0
    for when, kind, row_id, r in sorted(events, key=lambda e: e[:3]):
        if kind == 0:
            w = r["total_weight_kg"]
            if kg + w > 0:
                avg = (kg * avg + r["total_cost"]) / (kg + w)
            kg += w
            left[row_id] = w
            continue
        weight = r[{1: "total_weight_kg", 2: "weight_kg_wasted", 3: "weight_kg", 4: "weight_kg"}[kind]]
        what = {1: "sale", 2: "wastage", 3: "sales return", 4: "purchase return"}[kind]
        label = f"{polymer['polymer_type']} {what} #{row_id} dated {when[:16]}"
        if kind == 3:  # back into the lot it was sold from, at that lot's landed cost
            lot_id = r["purchase_id"]
            require(lot_id in left, f"{lot_name(c, lot_id)}, used by {label}, is voided or dated later. "
                                    "Nothing was changed.")
            cost = lots[lot_id]["total_cost"] / lots[lot_id]["total_weight_kg"]
            avg = (kg * avg + weight * cost) / (kg + weight)
            kg += weight
            left[lot_id] += weight
            if not until:
                c.execute("UPDATE returns SET cost_per_kg=? WHERE id=?", (cost, row_id))
            continue
        require(weight <= kg + EPS, f"Not enough stock for {label}: {max(kg, 0):,.2f} kg available. Nothing was changed.")
        lot_id = r["purchase_id"]
        if lot_id:
            if lot_id not in left:
                raise ValueError(f"{lot_name(c, lot_id)}, used by {label}, is voided, a different polymer or "
                                 "dated later. Nothing was changed.")
            if weight > left[lot_id] + EPS:
                raise ValueError(f"Not enough {lot_name(c, lot_id)} for {label}: {left[lot_id]:,.2f} kg left. "
                                 "Nothing was changed.")
            left[lot_id] -= weight
            reserved[lot_id] -= weight
            cost = lots[lot_id]["total_cost"] / lots[lot_id]["total_weight_kg"]
        else:
            cost, need = avg, weight
            for keep in (True, False):
                for i in left:
                    take = min(need, max(left[i] - (reserved.get(i, 0) if keep else 0), 0))
                    left[i] -= take
                    need -= take
        if kind == 4:
            if not until:
                c.execute("UPDATE returns SET cost_per_kg=? WHERE id=?", (cost, row_id))
            if kg - weight > EPS:
                avg = max((kg * avg - weight * cost) / (kg - weight), 0.0)
        elif until:
            pass
        elif kind == 2:
            c.execute("UPDATE wastages SET cost_per_kg_at_wastage=?, loss_pkr=? WHERE id=?",
                      (cost, weight * cost, row_id))
        else:
            profit = r["total_sale"] - weight * cost
            if abs(cost - r["cost_per_kg_at_sale"]) > 1e-9 or abs(profit - r["gross_profit"]) > 1e-9:
                c.execute("UPDATE sales SET cost_per_kg_at_sale=?, gross_profit=? WHERE id=?", (cost, profit, row_id))
        kg = max(kg - weight, 0.0)
    if until:
        return left
    total = value = 0.0
    for i, lot in lots.items():
        rest = left[i] if left[i] > EPS else 0.0
        unit = lot["total_cost"] / lot["total_weight_kg"]
        total += rest
        value += rest * unit
        c.execute("UPDATE purchases SET remaining_bags=?, effective_cost_per_kg=? WHERE id=?",
                  (rest / lot["bag_weight_kg"], unit, i))
    c.execute("UPDATE polymers SET current_bags=?, avg_cost_per_kg=? WHERE id=?",
              (total / polymer["bag_weight_kg"], value / total if total else avg, polymer_id))
    return left


# ---------- bank transaction helpers ----------
def add_bank_txn(c, account_id, direction, category, amount, when, party_id=None, name=None,
                 ref_type=None, ref_id=None, group=None, notes=None) -> int:
    return insert(c, "bank_transactions", {
        "created_at": when, "account_id": account_id, "direction": direction, "category": category,
        "amount": amount, "party_id": party_id, "party_name": name, "reference_type": ref_type,
        "reference_id": ref_id, "transfer_group_id": group, "notes": notes,
    })


def sync_bank_txn(c, ref_type: str, ref_id: int, wanted: dict | None, reason: str = "Updated") -> int | None:
    """Make the single bank entry linked to (ref_type, ref_id) match `wanted` (None = void it)."""
    row = c.execute(
        "SELECT id FROM bank_transactions WHERE reference_type=? AND reference_id=? AND is_void=0",
        (ref_type, ref_id),
    ).fetchone()
    if wanted is None:
        if row:
            void_row(c, "bank_transactions", row["id"], reason)
        return None
    if row:
        update(c, "bank_transactions", row["id"], wanted)
        return row["id"]
    return insert(c, "bank_transactions", {**wanted, "reference_type": ref_type, "reference_id": ref_id})


def is_adjustment(p) -> bool:
    return p["partner_type"] == "shared_expense" and not p["account_id"]


def split_text(p) -> str:
    """How a partnership payout divides, e.g. "Capital: 500,000.00 | Profit: 75,000.00"."""
    profit = p["partner_profit"] or 0.0
    return f"Capital: {p['amount'] - profit:,.2f} | Profit: {profit:,.2f}"


def payment_txn_values(p) -> dict:
    received = p["direction"] == "Received"
    p = dict(p)  # may be a database row
    kind, notes = p.get("partner_type"), p["notes"]
    if kind == "payout":
        notes = " · ".join(x for x in (split_text(p), notes) if x)
    return {
        "created_at": p["created_at"], "account_id": p["account_id"],
        "direction": "IN" if received else "OUT",
        "category": PARTNER_TYPES[kind] if kind else "Party Receipt" if received else "Party Payment",
        "amount": p["amount"], "party_id": p["party_id"], "party_name": p["party_name"], "notes": notes,
        "payment_method": p["method"], "cheque_no": p["cheque_no"], "reference_no": p["reference_no"],
    }


def check_account(c, method, account_id) -> int:
    """Every money movement names a PKR account. Cash with none named goes to the Cash account."""
    if method == "Cash" and not account_id:
        account_id = cash_id(c)
    require(account_id, f"Choose the account for this {str(method).lower()} entry.")
    kind = account_row(c, account_id)["account_type"]
    require(method not in BANK_METHODS or kind != "Cash", f"For {method}, choose a bank or wallet account.")
    return account_id


def require_party(party_id, who: str) -> None:
    require(party_id, f"Choose the {who}. It cannot be left blank.")


def is_opening_stock(row) -> bool:
    """Opening stock entered under Add Polymer (never part of a container or local purchase)."""
    return (not row["party_id"] and not row["container_id"]
            and (row["supplier"] == "Opening Stock" or bool(row["source_party_id"])
                 or row["payment_method"] == OPENING))


def settlement(c, method, account_id, party_id, opening_stock=False) -> tuple[str | None, int | None]:
    """Check the payment method against the account and party. Returns (method, account_id).

    Credit: nothing paid yet. Cheque without an account: not cleared, stays on the party's balance.
    Cash: the Cash account unless a bank or wallet is chosen. Every other method needs an account.
    """
    if method is None:  # not stated: follow the account
        if account_id:
            method = "Cash" if account_row(c, account_id)["account_type"] == "Cash" else "Bank Transfer"
        else:
            method = CREDIT
    require(method in DEAL_METHODS, "Choose a payment method.")
    if method == CREDIT or (method == "Cheque" and not account_id):
        require(party_id or opening_stock, f"Choose the party. A {method} entry is tracked on their balance.")
        return method, None
    return method, check_account(c, method, account_id)


def group_lines(c, kind: str, deal) -> list:
    """All rows (voided too) of the invoice, container or local purchase that `deal` belongs to."""
    table, column = ("purchases", "container_id") if kind == "purchase" else ("sales", "invoice_no")
    if not deal[column]:
        return [deal]
    return c.execute(f"SELECT * FROM {table} WHERE {column}=? ORDER BY id", (deal[column],)).fetchall()


def money_key(d) -> tuple:
    return tuple(d[f] for f in SHARED_FIELDS)


def money_buckets(kind: str, lines: list) -> list[list]:
    """Settled lines that are paid the same way share one payment. Unpaid or voided lines have none."""
    amount = "base_total_cost" if kind == "purchase" else "total_sale"
    buckets: dict[tuple, list] = {}
    for d in lines:
        method = d["payment_method"]
        settled = method not in (None, CREDIT, OPENING) and not (method == "Cheque" and not d["account_id"])
        if settled and not d["is_void"] and d[amount] > 0:
            buckets.setdefault(money_key(d), []).append(d)
    return list(buckets.values())


def money_entries(c, kind: str, ids: list[int]) -> tuple[list, list]:
    """Live payments and direct bank entries that belong to these lines."""
    marks = ",".join("?" * len(ids))
    where = f"reference_type=? AND is_void=0 AND reference_id IN ({marks}) ORDER BY id"
    return (c.execute(f"SELECT * FROM payments WHERE {where}", (kind, *ids)).fetchall(),
            c.execute(f"SELECT * FROM bank_transactions WHERE {where}", (kind, *ids)).fetchall())


def sync_deal_money(c, kind: str, deal_id: int, reason: str = "Entry updated") -> None:
    """Keep the one payment / bank entry of an invoice or purchase in step with its lines."""
    buying = kind == "purchase"
    deal = get_row(c, "purchases" if buying else "sales", deal_id)
    lines = group_lines(c, kind, deal)
    payments, directs = money_entries(c, kind, [d["id"] for d in lines])
    payments, directs = list(payments), list(directs)

    def reuse(pool, ids):
        for i, row in enumerate(pool):
            if row["reference_id"] in ids:
                return pool.pop(i)
        return None

    for bucket in money_buckets(kind, lines):
        head, ids = bucket[0], [d["id"] for d in bucket]
        amount = sum(d["base_total_cost" if buying else "total_sale"] for d in bucket)
        refs = {"cheque_no": head["cheque_no"], "reference_no": head["reference_no"]}
        if buying:
            box = c.execute("SELECT * FROM containers WHERE id=?", (head["container_id"],)).fetchone()
            label = source_name(box["container_code"], box["kind"]) if box else f"purchase #{head['id']}"
            note = f"Paid with {label}"
        else:
            note = f"Received with invoice {head['invoice_no']}"
        method, account_id = head["payment_method"], head["account_id"]
        if head["party_id"]:
            values = {
                "created_at": head["created_at"], "party_id": head["party_id"],
                "party_name": head["supplier" if buying else "customer"],
                "direction": "Paid" if buying else "Received", "amount": amount, "method": method,
                "account_id": account_id, "notes": note, "payment_method": method, **refs,
            }
            old = reuse(payments, ids)
            if old:
                payment_id = old["id"]
                update(c, "payments", payment_id, {**values, "reference_id": head["id"]})
            else:
                payment_id = insert(c, "payments", {**values, "reference_type": kind, "reference_id": head["id"]})
            sync_bank_txn(c, "payment", payment_id, payment_txn_values(values) if account_id else None, reason)
        elif account_id:
            values = {
                "created_at": head["created_at"], "account_id": account_id,
                "direction": "OUT" if buying else "IN", "category": "Purchase" if buying else "Sale",
                "amount": amount, "notes": note, "payment_method": method, **refs,
            }
            old = reuse(directs, ids)
            if old:
                update(c, "bank_transactions", old["id"], {**values, "reference_id": head["id"]})
            else:
                insert(c, "bank_transactions", {**values, "reference_type": kind, "reference_id": head["id"]})

    for p in payments:  # no longer needed
        void_row(c, "payments", p["id"], reason)
        sync_bank_txn(c, "payment", p["id"], None, reason)
    for t in directs:
        void_row(c, "bank_transactions", t["id"], reason)


def combine_money(c, warnings: list[str]) -> None:
    """Merge the per-line payments made by earlier versions. Totals are checked; safe to repeat."""
    for kind, table, column in (("sale", "sales", "invoice_no"), ("purchase", "purchases", "container_id")):
        groups = c.execute(f"SELECT {column} AS g, MIN(id) AS id FROM {table} WHERE {column} IS NOT NULL "
                           f"GROUP BY {column} HAVING COUNT(*)>1").fetchall()
        for group in groups:
            lines = group_lines(c, kind, get_row(c, table, group["id"]))
            payments, directs = money_entries(c, kind, [d["id"] for d in lines])
            buckets = money_buckets(kind, lines)
            if len(payments) + len(directs) <= len(buckets):
                continue
            amount = "base_total_cost" if kind == "purchase" else "total_sale"
            expected = sum(d[amount] for b in buckets for d in b)
            found = sum(r["amount"] for r in [*payments, *directs])
            if abs(expected - found) > 0.01:
                warnings.append(f"Payments of {kind} group {group['g']} do not match its lines, so they were "
                                "left as they are.")
                continue
            sync_deal_money(c, kind, group["id"], "Combined into one entry")


def share_changes(c, kind: str, old, line_id: int) -> set[int]:
    """Copy date / party / payment changes from the edited line to the other lines of its group.
    Returns the polymers that need replaying."""
    table = "purchases" if kind == "purchase" else "sales"
    new = get_row(c, table, line_id)
    changed = [f for f in SHARED_FIELDS if old[f] != new[f]]
    if "payment_method" in changed or "account_id" in changed:
        changed = list(dict.fromkeys([*changed, "payment_method", "account_id"]))
    if "party_id" in changed:
        changed.append("supplier" if kind == "purchase" else "customer")
    polymers = set()
    if not changed:
        return polymers
    for d in group_lines(c, kind, new):
        if d["id"] != line_id and not d["is_void"]:
            update(c, table, d["id"], {f: new[f] for f in changed})
            polymers.add(d["polymer_id"])
    if kind == "purchase" and new["container_id"]:
        update(c, "containers", new["container_id"], {f: new[f] for f in ("created_at", "party_id") if f in changed})
    return polymers


# ---------- purchases ----------
def check_rate(rate) -> float:
    """The one purchase-rate rule, for new and edited purchases and container lines alike."""
    return positive(rate, "Rate per kg")


def purchase_values(c, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx,
                    account_id, supplier_label=None, legacy=False) -> dict:
    polymer = polymer_row(c, polymer_id)
    bags = positive(bags, "Bags")
    bag_weight = positive(bag_weight, "Bag weight")
    require(currency in CURRENCIES, "Unknown currency.")
    if not legacy:  # stock carried over from very old data may have no recorded cost
        rate = check_rate(rate)
    fx = 1.0 if currency == "PKR" else positive(fx, "Exchange rate")
    weight = bags * bag_weight
    price = rate * fx
    return {
        "created_at": when, "polymer_id": polymer_id, "polymer_type": polymer["polymer_type"],
        "party_id": party_id, "supplier": party_name(c, party_id) or supplier_label,
        "bags_bought": bags, "bag_weight_kg": bag_weight, "total_weight_kg": weight,
        "currency": currency, "foreign_rate_per_kg": rate, "fx_rate_to_pkr": fx,
        "buy_price_per_kg": price, "base_total_cost": weight * price, "account_id": account_id,
    }


def insert_purchase(c, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx,
                    account_id, supplier_label=None, method=None, refs=None, legacy=False,
                    source_party_id=None) -> int:
    values = purchase_values(c, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx,
                             account_id, supplier_label, legacy)
    if source_party_id or method == OPENING:
        values.update(source_party_id=source_party_id, account_id=None, payment_method=OPENING)
    elif supplier_label != "Opening Stock" or party_id:
        method, account_id = settlement(c, method, account_id, party_id)
        values.update(account_id=account_id, payment_method=method)
    values.update(refs or {})
    values.update(duty_pkr=0.0, freight_pkr=0.0, transport_pkr=0.0, total_cost=values["base_total_cost"])
    purchase_id = insert(c, "purchases", values)
    sync_deal_money(c, "purchase", purchase_id)
    recompute_polymer_stock(c, polymer_id)
    return purchase_id


def add_purchase(when, polymer_id, party_id, bags, bag_weight, currency, rate, fx, account_id, method=None, refs=None):
    with transaction(refunds=True) as c:
        require_party(party_id, "supplier")
        return insert_purchase(c, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx, account_id,
                               method=method, refs=refs)


def edit_purchase(purchase_id, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx, account_id,
                  method=None, refs=None):
    with transaction(refunds=True) as c:
        old = get_active(c, "purchases", purchase_id)
        source = None
        if is_opening_stock(old) and (method == OPENING or old["payment_method"] == OPENING):
            if old["payment_method"] == OPENING:
                require_party(party_id, "supplier")
            source, party_id, account_id, method, refs = party_id, None, None, None, None
            currency, fx = "PKR", 1.0
        opening = is_opening_stock(old) and not party_id
        if not opening:
            require_party(party_id, "supplier")
        origin = source if source in ORIGIN_SUPPLIERS else None
        label = (origin or (party_name(c, source) if source else "Opening Stock")) if opening else None
        if old["container_id"]:
            box = get_row(c, "containers", old["container_id"])
            currency, fx = box["currency"], box["fx_rate_to_pkr"]
        values = purchase_values(c, when, polymer_id, party_id, bags, bag_weight, currency, rate, fx,
                                 account_id, label)
        values["total_cost"] = values["base_total_cost"] + old["duty_pkr"] + old["freight_pkr"] + old["transport_pkr"]
        if source:
            values.update(source_party_id=None if origin else source)
            method = OPENING
        elif not (opening and method in (None, CREDIT) and not account_id):
            method, account_id = settlement(c, method, account_id, party_id, opening)
        else:
            method = None
        values.update(account_id=account_id, payment_method=method, **(refs or {}))
        protect_returned(c, "purchase", old, values)
        if old["account_id"] and not account_id and old["party_id"]:
            require(not refund_position(c, purchase_id, "purchase")["refunded"],
                    "Money has been received back on this purchase, so it cannot be changed to unpaid. "
                    "Void the return first. Nothing was changed.")
        update(c, "purchases", purchase_id, values)
        # The history skips the supplier name, which for Local / Import is the only thing that changes.
        if source and not old["source_party_id"] and (origin or old["supplier"] in ORIGIN_SUPPLIERS) \
                and old["supplier"] != values["supplier"]:
            log_change(c, "purchase", purchase_id, "EDIT",
                       f"Purchase #{purchase_id}: supplier {old['supplier']} → {values['supplier']}", dict(old),
                       dict(get_row(c, "purchases", purchase_id)))
        if old["container_id"]:
            move_clearance(c, old["container_id"], old["created_at"][:10], str(when)[:10])
        box_id = old["container_id"] or (adopt_local(c, purchase_id) if party_id else None)
        others = share_changes(c, "purchase", old, purchase_id) if old["container_id"] else set()
        sync_deal_money(c, "purchase", purchase_id)
        refresh_lots(c, box_id, purchase_id, {old["polymer_id"], polymer_id} | others)
        check_returns(c)


def void_purchase(purchase_id, reason):
    with transaction(refunds=True) as c:
        row = get_active(c, "purchases", purchase_id)
        require(active_lines(c, row["container_id"]) < 2, SINGLE_LINE_VOID)
        require_no_returns(c, "purchase_id=?", purchase_id)
        void_row(c, "purchases", purchase_id, reason)
        charges = c.execute("SELECT id FROM import_charges WHERE purchase_id=? AND is_void=0",
                            (purchase_id,)).fetchall()
        for ch in charges:
            void_row(c, "import_charges", ch["id"], f"Purchase voided: {reason}")
            sync_bank_txn(c, "import_charge", ch["id"], None, f"Purchase voided: {reason}")
        sync_deal_money(c, "purchase", purchase_id, reason)
        refresh_lots(c, row["container_id"], purchase_id, {row["polymer_id"]})


SINGLE_LINE_VOID = ("One polymer line cannot be voided out of a container or local purchase with several lines: "
                    "its share of Duty, Freight and Transport would silently move onto the other lines. "
                    "Void the whole container / local purchase instead, then enter it again correctly.")


def active_lines(c, box_id) -> int:
    if not box_id:
        return 0
    return c.execute("SELECT COUNT(*) FROM purchases WHERE container_id=? AND is_void=0", (box_id,)).fetchone()[0]


def check_container_code(c, code, box_id=None) -> str:
    code = (code or "").strip()
    require(code, "Enter the Container ID / Number.")
    require(not re.fullmatch(r"LP-\d+", code, re.IGNORECASE), "LP numbers are kept for Local Purchases.")
    clash = c.execute("SELECT id FROM containers WHERE container_code=? COLLATE NOCASE AND is_void=0", (code,)).fetchone()
    require(not clash or clash["id"] == box_id, f"Container {code} already exists.")
    return code


def add_container(when, party_id, currency, fx, lines, account_id, method, refs, local=False, code=None):
    """One container or one local purchase, with any number of polymer lines. Returns its identifier."""
    with transaction(refunds=True) as c:
        require_party(party_id, "supplier")
        require(lines, "Add at least one polymer line.")
        fx = 1.0 if currency == "PKR" else positive(fx, "Exchange rate")
        code = next_number(c, "containers", "container_code", "LP-") if local else check_container_code(c, code)
        box = insert(c, "containers", {"created_at": when, "currency": currency, "fx_rate_to_pkr": fx,
                                       "party_id": party_id, "kind": "local" if local else "container",
                                       "container_code": code, "clearance_status": CLEARED if local else PENDING})
        for polymer_id, bags, weight, rate in lines:
            insert_purchase(c, when, polymer_id, party_id, bags, weight, currency, rate, fx, account_id,
                            method=method, refs={**(refs or {}), "container_id": box})
        if not local:
            log_change(c, "container", box, "CREATE", f"Container {code} entered, in transit until cleared", {},
                       dict(get_row(c, "containers", box)))
        return code


def clear_container(box_id, cleared_on):
    """Receive a whole in-transit container into stock. No money or ledger entry is touched."""
    with transaction() as c:
        box = get_active(c, "containers", box_id)
        require(box["kind"] == "container" and box["clearance_status"] == PENDING,
                "Only a container that is still in transit can be cleared.")
        require(cleared_on, "Enter the Clearance Date.")
        day = date.fromisoformat(str(cleared_on)[:10]).isoformat()
        lines = c.execute("SELECT * FROM purchases WHERE container_id=? AND is_void=0", (box_id,)).fetchall()
        require(lines, "This container has no active lines.")
        bought = max(p["created_at"][:10] for p in lines)
        require(day >= bought, f"The Clearance Date cannot be before the Purchase Date ({bought}).")
        require(day <= today().isoformat(), "The Clearance Date cannot be in the future.")
        if day < editable_from():
            raise _locked("A container cannot be cleared there:")
        values = {"clearance_status": CLEARED, "cleared_date": day}
        update(c, "containers", box_id, values)
        for pid in {p["polymer_id"] for p in lines}:
            recompute_polymer_stock(c, pid)
        log_change(c, "container", box_id, "CLEAR",
                   f"Container {box['container_code']} cleared to warehouse on {day}", dict(box),
                   dict(get_row(c, "containers", box_id)))
        return box["container_code"]


def move_clearance(c, box_id, old_day: str, new_day: str) -> None:
    """Keep the Clearance Date valid when a cleared container's Purchase Date is edited."""
    box = get_row(c, "containers", box_id)
    if box["kind"] != "container" or box["clearance_status"] != CLEARED or old_day == new_day:
        return
    if box["cleared_date"] == old_day:  # bought and cleared the same day (including migrated ones)
        update(c, "containers", box_id, {"cleared_date": new_day})
    else:
        require(new_day <= box["cleared_date"], f"The Purchase Date cannot be after the Clearance Date "
                                                f"({box['cleared_date']}). Nothing was changed.")


def change_container(box_id, currency=None, fx=None, void_reason=None, code=None):
    """Change the ID, currency or FX of a container / local purchase, or void it with all its lines and charges."""
    with transaction(refunds=True) as c:
        box = get_active(c, "containers", box_id)
        lines = c.execute("SELECT * FROM purchases WHERE container_id=? AND is_void=0", (box_id,)).fetchall()
        if void_reason is not None:
            for p in lines:
                require_no_returns(c, "purchase_id=?", p["id"])
            void_row(c, "containers", box_id, void_reason)
        else:
            fx = 1.0 if currency == "PKR" else positive(fx, "Exchange rate")
            values = {"currency": currency, "fx_rate_to_pkr": fx}
            if box["kind"] == "container" and code is not None:
                values["container_code"] = check_container_code(c, code, box_id)
            update(c, "containers", box_id, values)
        for p in lines:
            if void_reason is not None:
                void_row(c, "purchases", p["id"], void_reason)
            else:
                price = p["foreign_rate_per_kg"] * fx
                if abs(price - p["buy_price_per_kg"]) > 1e-9:
                    require_no_returns(c, "kind='purchase' AND purchase_id=?", p["id"])
                update(c, "purchases", p["id"], {"currency": currency, "fx_rate_to_pkr": fx, "buy_price_per_kg": price,
                                                 "base_total_cost": price * p["total_weight_kg"]})
        if lines:
            sync_deal_money(c, "purchase", lines[0]["id"])
        refresh_lots(c, box_id, extra={p["polymer_id"] for p in lines})


# ---------- duty & freight ----------
def refresh_lots(c, box_id, purchase_id=None, extra=()) -> None:
    """Re-split charges by weight over a group's active lines (or one opening-stock lot), then replay."""
    def charges(col, value):
        return dict(c.execute(f"SELECT charge_type, SUM(amount_pkr) FROM import_charges WHERE {col}=? "
                              "AND is_void=0 GROUP BY charge_type", (value,)).fetchall())

    where = "container_id=?" if box_id else "id=?"
    lines = c.execute(f"SELECT * FROM purchases WHERE {where} AND is_void=0", (box_id or purchase_id,)).fetchall()
    shared = charges("container_id", box_id) if box_id else {}
    if box_id and not lines:
        for ch in c.execute("SELECT id FROM import_charges WHERE container_id=? AND is_void=0", (box_id,)).fetchall():
            void_row(c, "import_charges", ch["id"], "No active lines left")
            sync_bank_txn(c, "import_charge", ch["id"], None, "No active lines left")
        c.execute("UPDATE containers SET is_void=1, void_reason='No active lines left' WHERE id=? AND is_void=0",
                  (box_id,))
    total = sum(p["total_weight_kg"] for p in lines)
    for p in lines:
        own = charges("purchase_id", p["id"])
        amounts = {f"{t.lower()}_pkr": own.get(t, 0) + shared.get(t, 0) * p["total_weight_kg"] / total
                   for t in CHARGE_TYPES}
        update(c, "purchases", p["id"], {**amounts, "total_cost": p["base_total_cost"] + sum(amounts.values())})
    for pid in {p["polymer_id"] for p in lines} | set(extra):
        recompute_polymer_stock(c, pid)


def target_name(c, kind: str, ref: int) -> str:
    if kind == "lot":
        return lot_name(c, ref)
    box = get_row(c, "containers", ref)
    return source_name(box["container_code"], box["kind"])


def save_charge(charge_id, target, when, charge_type, amount, vendor, account_id, notes):
    """target is ("container", group id) for a container or local purchase, or ("lot", purchase id)
    for opening stock."""
    with transaction() as c:
        require(charge_type in CHARGE_TYPES, "Choose Duty, Freight or Transport.")
        amount = positive(amount, "Amount")
        require(target, "Choose a container or local purchase.")
        kind, ref = target
        target_row = get_active(c, "containers" if kind == "container" else "purchases", ref)
        require(kind == "container" or target_row["payment_method"] != OPENING,
                "Opening Stock already includes its landed cost, so no charges can be added to it.")
        require(account_id, "Choose the Cash or bank account this charge was paid from.")
        account_row(c, account_id)
        values = {"created_at": when, "container_id": ref if kind == "container" else None,
                  "purchase_id": ref if kind == "lot" else None, "charge_type": charge_type,
                  "amount_pkr": amount, "vendor_or_ref": vendor, "account_id": account_id, "notes": notes}
        old = None
        if charge_id:
            old = get_active(c, "import_charges", charge_id)
            update(c, "import_charges", charge_id, values)
        else:
            charge_id = insert(c, "import_charges", values)
        wanted = {"created_at": when, "account_id": account_id, "direction": "OUT", "category": charge_type,
                  "amount": amount, "party_name": vendor,
                  "notes": notes or f"{charge_type} on {target_name(c, kind, ref)}"}
        txn_id = sync_bank_txn(c, "import_charge", charge_id, wanted)
        c.execute("UPDATE import_charges SET bank_transaction_id=? WHERE id=?", (txn_id, charge_id))
        if old:
            refresh_lots(c, old["container_id"], old["purchase_id"])
        refresh_lots(c, values["container_id"], values["purchase_id"])


def void_charge(charge_id, reason):
    with transaction() as c:
        row = get_active(c, "import_charges", charge_id)
        void_row(c, "import_charges", charge_id, reason)
        sync_bank_txn(c, "import_charge", charge_id, None, reason)
        refresh_lots(c, row["container_id"], row["purchase_id"])


# ---------- sales ----------
def sale_values(c, when, polymer_id, party_id, bags, bag_weight, price, account_id, method=None) -> dict:
    polymer = polymer_row(c, polymer_id)
    bags = positive(bags, "Bags")
    bag_weight = positive(bag_weight, "Bag weight")
    price = positive(price, "Selling price per kg")
    require_party(party_id, "customer")
    method, account_id = settlement(c, method, account_id, party_id)
    weight = bags * bag_weight
    return {
        "created_at": when, "polymer_id": polymer_id, "polymer_type": polymer["polymer_type"],
        "party_id": party_id, "customer": party_name(c, party_id), "bags_sold": bags,
        "bag_weight_kg": bag_weight, "total_weight_kg": weight, "sell_price_per_kg": price,
        "total_sale": weight * price, "account_id": account_id, "payment_method": method,
    }


def add_sale_invoice(when, party_id, lines, account_id, method=None, refs=None) -> str:
    """lines: (line_no, purchase_id, bags, price per kg). All rows are saved, or none."""
    with transaction(refunds=True) as c:
        require(lines, "Add at least one polymer line.")
        invoice = next_number(c, "sales", "invoice_no", "S-")
        polymers = set()
        for line_no, lot_id, bags, price in lines:
            require(lot_id, "Choose the polymers on every line.")
            lot = get_active(c, "purchases", lot_id)
            values = sale_values(c, when, lot["polymer_id"], party_id, bags, lot["bag_weight_kg"], price,
                                 account_id, method) | (refs or {})
            sale_id = insert(c, "sales", values | {"purchase_id": lot_id, "invoice_no": invoice, "line_no": line_no})
            sync_deal_money(c, "sale", sale_id)
            polymers.add(lot["polymer_id"])
        for pid in polymers:
            recompute_polymer_stock(c, pid)
        return invoice


def add_sale(when, polymer_id, party_id, bags, bag_weight, price, account_id, method=None, refs=None):
    with transaction(refunds=True) as c:
        values = sale_values(c, when, polymer_id, party_id, bags, bag_weight, price, account_id, method)
        sale_id = insert(c, "sales", values | (refs or {}) |
                         {"invoice_no": next_number(c, "sales", "invoice_no", "S-"), "line_no": 1})
        sync_deal_money(c, "sale", sale_id)
        recompute_polymer_stock(c, polymer_id)
        return sale_id


def edit_sale(sale_id, when, polymer_id, party_id, bags, bag_weight, price, account_id, method=None, refs=None):
    with transaction(refunds=True) as c:
        old = get_active(c, "sales", sale_id)
        values = sale_values(c, when, polymer_id, party_id, bags, bag_weight, price, account_id, method) | (refs or {})
        protect_returned(c, "sale", old, values)
        if old["account_id"] and not values.get("account_id"):
            require(not refund_position(c, sale_id)["refunded"],
                    "Money has been refunded on this invoice, so it cannot be changed to unpaid. "
                    "Void the return first. Nothing was changed.")
        update(c, "sales", sale_id, values)
        others = share_changes(c, "sale", old, sale_id)
        sync_deal_money(c, "sale", sale_id)
        for pid in {old["polymer_id"], polymer_id} | others:
            recompute_polymer_stock(c, pid)
        check_returns(c)


def void_sale(sale_id, reason):
    with transaction(refunds=True) as c:
        row = get_active(c, "sales", sale_id)
        require_no_returns(c, "sale_id=?", sale_id)
        void_row(c, "sales", sale_id, reason)
        sync_deal_money(c, "sale", sale_id, reason)
        recompute_polymer_stock(c, row["polymer_id"])


def void_invoice(invoice_no, reason):
    with transaction(refunds=True) as c:
        rows = c.execute("SELECT * FROM sales WHERE invoice_no=? AND is_void=0", (invoice_no,)).fetchall()
        require(rows, "Invoice not found.")
        for row in rows:
            require_no_returns(c, "sale_id=?", row["id"])
            void_row(c, "sales", row["id"], reason)
        sync_deal_money(c, "sale", rows[0]["id"], reason)
        for pid in {r["polymer_id"] for r in rows}:
            recompute_polymer_stock(c, pid)


# ---------- returns ----------
def require_no_returns(c, where: str, value) -> None:
    found = c.execute(f"SELECT return_no FROM returns WHERE is_void=0 AND {where}", (value,)).fetchone()
    if found:
        raise ValueError(f"Return {found['return_no']} depends on this entry. Void that return first. "
                         "Nothing was changed.")


def protect_returned(c, kind: str, old, values: dict) -> None:
    """A returned line keeps its goods, party and price. Payment details and charges can still change."""
    column = "sale_id" if kind == "sale" else "purchase_id"
    if not c.execute(f"SELECT 1 FROM returns WHERE is_void=0 AND kind=? AND {column}=?", (kind, old["id"])).fetchone():
        if kind == "purchase" and values["polymer_id"] != old["polymer_id"]:
            require_no_returns(c, "purchase_id=?", old["id"])
        return
    fields = ["polymer_id", "party_id", "bags_sold" if kind == "sale" else "bags_bought", "bag_weight_kg",
              "sell_price_per_kg" if kind == "sale" else "buy_price_per_kg"]
    if kind == "sale":
        fields.append("purchase_id")
    for f in fields:
        a, b = old[f], values.get(f, old[f])
        same = abs(a - b) < 1e-9 if isinstance(a, float) else a == b
        if not same:
            require_no_returns(c, f"{column}=?", old["id"])


def check_returns(c) -> None:
    """After an edit (which can also move sibling lines), no return may predate or mismatch its original."""
    for r in c.execute("SELECT r.return_no, r.created_at, r.party_id, s.created_at AS sold, s.party_id AS party "
                       "FROM returns r JOIN sales s ON s.id=r.sale_id WHERE r.is_void=0 AND r.kind='sale' "
                       "UNION ALL SELECT r.return_no, r.created_at, r.party_id, p.created_at, p.party_id "
                       "FROM returns r JOIN purchases p ON p.id=r.purchase_id "
                       "WHERE r.is_void=0 AND r.kind='purchase'").fetchall():
        require(r["created_at"] >= r["sold"] and r["party_id"] == r["party"],
                f"Return {r['return_no']} would no longer match its original entry (date or party). "
                "Void that return first. Nothing was changed.")


def returned_bags(c, kind: str, line_id: int) -> float:
    column = "sale_id" if kind == "sale" else "purchase_id"
    return c.execute(f"SELECT COALESCE(SUM(bags),0) FROM returns WHERE is_void=0 AND kind=? AND {column}=?",
                     (kind, line_id)).fetchone()[0]


def party_dues(c, kind: str, party: int, upto: str = "9999-12-31") -> dict:
    """Each invoice (kind "sale") or purchase of one party: its total, what was really paid on it, returns and
    money refunds. Payments recorded against the party (not a deal) are applied to the oldest dues first.
    With `upto` (YYYY-MM-DD), only money and returns dated by then are counted."""
    selling = kind == "sale"
    extra = {} if selling else billed_charges()
    groups: dict = {}
    group_of: dict[int, object] = {}
    table = "sales" if selling else "purchases"
    for r in c.execute(f"SELECT * FROM {table} WHERE party_id=? ORDER BY created_at, id", (party,)):
        key = r["invoice_no"] if selling else r["container_id"] or -r["id"]
        group_of[r["id"]] = key
        if r["is_void"]:
            continue
        g = groups.setdefault(key, {"total": 0.0, "paid": 0.0, "credited": 0.0, "refunded": 0.0, "line": r["id"]})
        g["total"] += r["total_sale"] if selling else r["base_total_cost"] + extra.get(r["id"], 0.0)
    for r in c.execute("SELECT reference_id, amount FROM payments WHERE is_void=0 AND party_id=? AND reference_type=? "
                       "AND substr(created_at,1,10)<=?", (party, kind, upto)):
        g = groups.get(group_of.get(r["reference_id"]))
        if g:
            g["paid"] += r["amount"]
    returned = {}
    for r in c.execute("SELECT * FROM returns WHERE is_void=0 AND kind=? AND party_id=? AND substr(created_at,1,10)<=?",
                       (kind, party, upto)):
        g = groups.get(group_of.get(r["sale_id" if selling else "purchase_id"]))
        if g:
            g["credited"] += r["amount"]
            returned[r["id"]] = g
    for r in c.execute("SELECT reference_id, amount FROM payments WHERE is_void=0 AND reference_type=?",
                       (f"{kind}_return",)):
        if r["reference_id"] in returned:
            returned[r["reference_id"]]["refunded"] += r["amount"]
    total = lambda sql: c.execute(sql, (party,)).fetchone()
    # General Party Payments stay on their own side: Received for sales, Paid for purchases. Someone who both buys
    # from and sells to us has two balances that are never netted here. For everyone else, money going the other
    # way is money handed back, and an advance held as the opening balance counts too.
    own, back = ("Received", "Paid") if selling else ("Paid", "Received")
    unlinked = lambda direction: c.execute(
        "SELECT COALESCE(SUM(amount), 0) FROM payments WHERE is_void=0 AND reference_type IS NULL AND partner_type IS NULL "
        "AND party_id=? AND direction=? AND substr(created_at,1,10)<=?", (party, direction, upto)).fetchone()[0]
    both_sides = total(f"SELECT 1 FROM {'purchases' if selling else 'sales'} WHERE party_id=? AND is_void=0 LIMIT 1")
    p = total("SELECT opening_balance, opening_balance_direction FROM parties WHERE id=?")
    sign = 1 if selling else -1
    opening = (p[0] or 0.0) * (-1 if p[1] == "To Pay" else 1) * sign  # + is what was still unpaid before the app
    pool = unlinked(own)
    if not both_sides:
        pool += max(-opening, 0.0) - unlinked(back)
    pool = max(pool - max(opening, 0.0), 0.0)
    for g in groups.values():
        take = min(max(g["total"] - g["paid"] - g["credited"] + g["refunded"], 0.0), pool)
        pool -= take
        g["paid"] += take
    return groups


def deal_label(c, kind: str, line_id: int) -> str:
    if kind == "sale":
        return f"invoice {get_row(c, 'sales', line_id)['invoice_no']}"
    box = c.execute("SELECT b.container_code, b.kind FROM purchases p JOIN containers b ON b.id=p.container_id "
                    "WHERE p.id=?", (line_id,)).fetchone()
    return source_name(box["container_code"], box["kind"]) if box else "this purchase"


def refund_position(c, line_id: int, kind: str = "sale") -> dict:
    line = get_row(c, "sales" if kind == "sale" else "purchases", line_id)
    key = line["invoice_no"] if kind == "sale" else line["container_id"] or -line["id"]
    g = party_dues(c, kind, line["party_id"])[key]
    return {"invoice": deal_label(c, kind, line_id), "total": g["total"], "paid": g["paid"],
            "refunded": g["refunded"], "refundable": round(max(g["paid"] - g["refunded"], 0.0), 2),
            "outstanding": round(max(g["total"] - g["credited"] - g["paid"] + g["refunded"], 0.0), 2)}


def refund_excess(c) -> dict:
    """For every deal with a money refund: how far the refunds exceed the money paid on it."""
    out = {}
    refunded = c.execute("SELECT DISTINCT r.kind, r.party_id FROM returns r JOIN payments p ON p.reference_id=r.id "
                         "AND p.reference_type=r.kind || '_return' WHERE r.is_void=0 AND p.is_void=0").fetchall()
    for kind, party in refunded:
        other = "purchases" if kind == "sale" else "sales"
        both = bool(c.execute(f"SELECT 1 FROM {other} WHERE party_id=? AND is_void=0 LIMIT 1", (party,)).fetchone())
        for key, g in party_dues(c, kind, party).items():
            if g["refunded"]:
                out[(kind, party, key)] = {"excess": max(g["refunded"] - g["paid"], 0.0), "refunded": g["refunded"],
                                           "paid": g["paid"], "label": deal_label(c, kind, g["line"]), "both": both}
    # A deal voided completely has no lines left, but nothing is refunded on it either (returns block that).
    return out


def default_refund(position_: dict, value: float) -> float:
    """Return value goes to what is still owed first; only the excess is offered back as money."""
    return round(min(max(value - position_["outstanding"], 0.0), position_["refundable"], value), 2)


def add_return(kind: str, when, line_id, bags, method, account_id, reason, refs=None, refund=None,
               override: bool = False) -> str:
    """Credit note (sales) or debit note (purchase), at the original price per kg."""
    with transaction() as c:
        selling = kind == "sale"
        require(line_id, "Choose the sale." if selling else "Choose the lot.")
        line = get_active(c, "sales" if selling else "purchases", line_id)
        if selling:
            require(line["purchase_id"], "This older sale has no source lot. Edit it and choose one first.")
        require(line["party_id"], "This stock is not on any supplier's account (opening stock), so it cannot be returned.")
        bags = positive(bags, "Bags returned")
        require(when >= line["created_at"], "A return cannot be dated before the original entry.")
        total = line["bags_sold" if selling else "bags_bought"]
        already = returned_bags(c, kind, line_id)
        require(bags <= total - already + 1e-6, f"Only {fmt(total - already)} bags can still be returned.")
        reason = (reason or "").strip()
        require(reason, "Enter the reason for the return.")
        require(method in DEAL_METHODS, "Choose how the return is settled.")
        price = line["sell_price_per_kg" if selling else "buy_price_per_kg"]
        weight = bags * line["bag_weight_kg"]
        value = weight * price
        money = 0.0
        if method != CREDIT:
            state = refund_position(c, line_id, kind)
            if refund is None:
                refund = default_refund(state, value)
            require(math.isfinite(refund) and -0.005 < refund <= value + 0.005,
                    f"The refund must be between 0 and the return value, PKR {fmt(value)}.")
            money = max(refund, 0.0)
            if money > state["refundable"] + 0.005 and not override:
                raise ValueError(f"Only PKR {fmt(state['refundable'])} paid on {state['invoice']} has not already been "
                                 "refunded. Refund no more than that, or tick the box to override. Nothing was saved.")
        if money < 0.005:  # nothing is handed back: a plain credit note
            method, account_id = CREDIT, None
        else:
            account_id = check_account(c, method, account_id)
        number = next_number(c, "returns", "return_no", "SR-" if selling else "PR-")
        refs = {"cheque_no": None, "reference_no": None, **(refs or {})}
        values = {"created_at": when, "kind": kind, "return_no": number, "sale_id": line_id if selling else None,
                  "purchase_id": line["purchase_id"] if selling else line_id, "polymer_id": line["polymer_id"],
                  "polymer_type": line["polymer_type"], "party_id": line["party_id"],
                  "party_name": party_name(c, line["party_id"]), "bags": bags,
                  "bag_weight_kg": line["bag_weight_kg"], "weight_kg": weight, "price_per_kg": price,
                  "amount": value, "payment_method": method, "account_id": account_id,
                  "reason": reason, **refs}
        return_id = insert(c, "returns", values)
        if method != CREDIT:  # money refunded now
            payment = {"created_at": when, "party_id": line["party_id"], "party_name": values["party_name"],
                       "direction": "Paid" if selling else "Received", "amount": money, "method": method,
                       "account_id": account_id, "notes": f"Refund on return {number}", "payment_method": method, **refs}
            payment_id = insert(c, "payments", {**payment, "reference_type": f"{kind}_return",
                                                "reference_id": return_id})
            sync_bank_txn(c, "payment", payment_id, payment_txn_values(payment))
        recompute_polymer_stock(c, line["polymer_id"])
        log_change(c, "return", return_id, "RETURN",
                   f"{number}: {fmt(bags)} bags of {line['polymer_type']}, PKR {fmt(values['amount'])}, "
                   f"{values['party_name']}. {reason}"
                   + (f" Money refunded: PKR {fmt(money)}" + (" (override)" if override else "") if money >= 0.005
                      else ""), {}, values)
        return number


def void_return(return_id, reason):
    with transaction() as c:
        row = get_active(c, "returns", return_id)
        void_row(c, "returns", return_id, reason)
        for p in c.execute("SELECT id FROM payments WHERE reference_type=? AND reference_id=? AND is_void=0",
                           (f"{row['kind']}_return", return_id)).fetchall():
            void_row(c, "payments", p["id"], reason)
            sync_bank_txn(c, "payment", p["id"], None, reason)
        recompute_polymer_stock(c, row["polymer_id"])


# ---------- renames ----------
def _rename(c, table: str, column: str, row_id, new_name: str, what: str) -> tuple[str, str]:
    new_name = (new_name or "").strip()
    require(row_id, f"Choose the {what}.")
    require(new_name, f"Enter the new {what} name.")
    old = get_row(c, table, row_id)[column]
    require(new_name != old, "That is already its name.")
    clash = c.execute(f"SELECT id FROM {table} WHERE {column}=? COLLATE NOCASE", (new_name,)).fetchone()
    require(not clash or clash["id"] == row_id, f"{new_name} already exists.")
    c.execute(f"UPDATE {table} SET {column}=? WHERE id=?", (new_name, row_id))
    return old, new_name


def rename_polymer(polymer_id, new_name):
    # guard=False: a rename moves no money, and gets one history row instead of one per record
    with transaction(guard=False) as c:
        old, new = _rename(c, "polymers", "polymer_type", polymer_id, new_name, "polymer")
        for table in ("purchases", "sales", "wastages", "returns"):
            c.execute(f"UPDATE {table} SET polymer_type=? WHERE polymer_id=?", (new, polymer_id))
        log_change(c, "polymer", polymer_id, "RENAME", f"Polymer renamed: {old} → {new}",
                   {"polymer_type": old}, {"polymer_type": new})


def rename_account(account_id, new_name):
    with transaction(guard=False) as c:
        old, new = _rename(c, "bank_accounts", "account_name", account_id, new_name, "account")
        c.execute("UPDATE expenses SET account_name=? WHERE account_id=?", (new, account_id))
        # the other side of a transfer names this account
        for leg, word in (("IN", "From "), ("OUT", "To ")):
            c.execute("UPDATE bank_transactions SET party_name=? WHERE reference_type='transfer' AND direction=? "
                      "AND transfer_group_id IN (SELECT transfer_group_id FROM bank_transactions "
                      "WHERE account_id=? AND direction<>?)", (word + new, leg, account_id, leg))
        log_change(c, "account", account_id, "RENAME", f"Account renamed: {old} → {new}",
                   {"account_name": old}, {"account_name": new})


# ---------- settings and PIN lock ----------
def get_setting(name: str, default: str = "") -> str:
    row = one("SELECT value FROM settings WHERE name=?", (name,))
    return row["value"] if row else default


def put_setting(c, name: str, value: str) -> None:
    c.execute("DELETE FROM settings WHERE name=?", (name,))
    insert(c, "settings", {"created_at": now_ts(), "name": name, "value": value})


def hash_pin(pin: str, salt: str | None = None, iterations: int = PIN_ITERATIONS) -> str:
    salt = salt or secrets.token_hex(16)
    digest = hashlib.pbkdf2_hmac("sha256", pin.encode(), bytes.fromhex(salt), iterations).hex()
    return f"{iterations}${salt}${digest}"


def pin_matches(pin: str, stored: str) -> bool:
    try:
        iterations, salt, _ = stored.split("$")
        return hmac.compare_digest(hash_pin(pin, salt, int(iterations)), stored)
    except ValueError:
        return False


def lock_hash() -> str:
    """The stored PIN hash while the lock is on, otherwise ''."""
    return get_setting("pin_hash") if get_setting("pin_enabled") == "1" else ""


PIN_TRIES, PIN_COOLDOWN = 5, 60


def check_current_pin(current_pin: str) -> None:
    """Verify the Current PIN box: 5 wrong tries lock it for 60 seconds, for every device.
    Written without transaction() so a wrong try is kept and does not use up backups."""
    conn = connect()
    try:
        conn.execute("BEGIN IMMEDIATE")
        stored = get_setting("pin_hash")
        wait = float(get_setting("pin_wait_until", "0")) - epoch()
        problem = None
        if stored and wait > 0:
            problem = f"Too many wrong tries. Wait {int(min(wait, PIN_COOLDOWN)) + 1} seconds, then try again."
        elif stored and not pin_matches(current_pin, stored):
            failed = int(get_setting("pin_failed", "0")) + 1
            problem = "The current PIN is not correct."
            if failed >= PIN_TRIES:
                failed = 0
                put_setting(conn, "pin_wait_until", str(epoch() + PIN_COOLDOWN))
                problem += f" {PIN_TRIES} wrong tries: wait {PIN_COOLDOWN} seconds."
            put_setting(conn, "pin_failed", str(failed))
        conn.execute("COMMIT")
    finally:
        if conn.in_transaction:
            conn.execute("ROLLBACK")
        conn.close()
    require(not problem, problem)


def save_pin(enabled: bool, new_pin: str | None = None, current_pin: str = "") -> None:
    check_current_pin(current_pin)
    with transaction(guard=False) as c:
        stored = get_setting("pin_hash")
        put_setting(c, "pin_failed", "0")
        put_setting(c, "pin_wait_until", "0")
        if new_pin is not None:
            require(PIN_MIN_LENGTH <= len(new_pin) <= 64, f"Use {PIN_MIN_LENGTH} to 64 characters.")
            put_setting(c, "pin_hash", hash_pin(new_pin))
        require(not enabled or new_pin is not None or stored, "Set a PIN first.")
        put_setting(c, "pin_enabled", "1" if enabled else "0")
        state = "on" if enabled else "off"
        log_change(c, "security", 0, "PIN", f"PIN lock {state}" + (", PIN changed" if new_pin and stored else ""),
                   {}, {"pin_lock": state})


def reset_pin() -> None:
    """For a forgotten PIN: run  python app.py --reset-pin  on the computer that holds the data."""
    migrate()
    with transaction(guard=False) as c:
        c.execute("DELETE FROM settings WHERE name IN ('pin_hash', 'pin_enabled')")
        log_change(c, "security", 0, "PIN", "PIN removed from this computer's command line", {}, {})


def save_business(name: str, contact: str) -> None:
    with transaction(guard=False) as c:
        put_setting(c, "business_name", (name or "").strip())
        put_setting(c, "business_contact", (contact or "").strip())


# ---------- wastage ----------
def save_wastage(wid, when, polymer_id, purchase_id, bags, reason, notes):
    with transaction() as c:
        old = get_active(c, "wastages", wid) if wid else None
        require(purchase_id, "Choose the source (container or local purchase).")
        polymer = polymer_row(c, polymer_id)
        bags = positive(bags, "Bags wasted")
        weight = get_row(c, "purchases", purchase_id)["bag_weight_kg"] if purchase_id else polymer["bag_weight_kg"]
        require(reason in WASTE_REASONS, "Choose a reason.")
        values = {"created_at": when, "polymer_id": polymer_id, "polymer_type": polymer["polymer_type"],
                  "purchase_id": purchase_id, "bags_wasted": bags, "bag_weight_kg": weight,
                  "weight_kg_wasted": bags * weight, "reason": reason, "notes": notes}
        if wid:
            update(c, "wastages", wid, values)
        else:
            insert(c, "wastages", values)
        for pid in {polymer_id, old["polymer_id"] if old else polymer_id}:
            recompute_polymer_stock(c, pid)


def void_wastage(wid, reason):
    with transaction() as c:
        row = get_active(c, "wastages", wid)
        void_row(c, "wastages", wid, reason)
        recompute_polymer_stock(c, row["polymer_id"])


# ---------- polymers and parties ----------
def add_polymer(name, bag_weight, opening_bags, opening_rate, party_id, opening_at=None, account_id=None, method=None,
                refs=None, polymer_id=None):
    """A new polymer and / or a lot of it. With `polymer_id` the lot goes to that existing polymer.
    With method OPENING the lot is brought-forward stock: `party_id` only records where it came from."""
    with transaction() as c:
        opening = method == OPENING
        require(opening_bags is not None and opening_bags >= 0, "Opening bags cannot be negative.")
        if polymer_id:
            pid = polymer_row(c, polymer_id)["id"]
            bag_weight = positive(bag_weight, "Bag weight")
            require(opening_bags > 0, "Enter the opening bags.")
        else:
            name = (name or "").strip()
            require(name, "Enter the polymer type.")
            bag_weight = positive(bag_weight, "Bag weight")
            require(not c.execute("SELECT 1 FROM polymers WHERE polymer_type=? COLLATE NOCASE", (name,)).fetchone(),
                    f"{name} already exists. Choose it in the Polymer list.")
            pid = insert(c, "polymers", {"created_at": now_ts(), "polymer_type": name, "bag_weight_kg": bag_weight})
        require(opening or not party_id or opening_bags > 0, "Enter the bags bought from this party.")
        if opening_bags <= 0:
            return
        positive(opening_rate, "Rate per kg")
        if opening:
            require_party(party_id, "supplier")
            origin = party_id if party_id in ORIGIN_SUPPLIERS else None
            purchase_id = insert_purchase(c, opening_at or now_ts(), pid, None, opening_bags, bag_weight, "PKR",
                                          opening_rate, 1.0, None,
                                          supplier_label=origin or party_name(c, party_id), method=OPENING,
                                          source_party_id=None if origin else party_id)
            row = dict(get_row(c, "purchases", purchase_id))
            log_change(c, "purchase", purchase_id, "CREATE",
                       f"Opening Stock added: {row['polymer_type']}, {fmt(opening_bags)} bags at PKR "
                       f"{fmt(opening_rate)}/kg, supplier {row['supplier']}", {}, row)
            return
        purchase_id = insert_purchase(
            c, opening_at or now_ts(), pid, party_id, opening_bags, bag_weight, "PKR", opening_rate, 1.0,
            account_id if party_id else None, supplier_label="Opening Stock",
            method=method if party_id else None, refs=refs if party_id else None)
        if party_id:
            adopt_local(c, purchase_id)
            sync_deal_money(c, "purchase", purchase_id)


def save_party(party_id, name, phone, notes, opening=None, direction=None, opening_date=None):
    """opening / direction / opening_date left as None keep what is already saved."""
    with transaction(refunds=bool(party_id)) as c:
        name = (name or "").strip()
        require(name, "Enter the party name.")
        clash = c.execute("SELECT id FROM parties WHERE name=? COLLATE NOCASE", (name,)).fetchone()
        require(not clash or clash["id"] == party_id, f"A party called {name} already exists.")
        balance = {}
        if opening is not None:
            require(math.isfinite(opening) and opening >= 0,
                    "Enter the opening balance as a positive amount and choose To Receive or To Pay.")
            require(direction in (None, *DIRECTIONS), "Choose To Receive or To Pay.")
            day = str(opening_date or date.today())[:10]
            balance = {"opening_balance": float(opening), "opening_balance_date": day,
                       "opening_balance_direction": direction or "To Receive"}
        if not party_id:
            insert(c, "parties", {"created_at": now_ts(), "name": name, "phone": phone, "notes": notes, **balance})
            return
        values = {"name": name, "phone": phone, "notes": notes, **balance}
        c.execute(f"UPDATE parties SET {', '.join(f'{k}=?' for k in values)} WHERE id=?", (*values.values(), party_id))
        for table, col in (("purchases", "supplier"), ("sales", "customer"),
                           ("payments", "party_name"), ("bank_transactions", "party_name")):
            c.execute(f"UPDATE {table} SET {col}=? WHERE party_id=?", (name, party_id))
        c.execute("UPDATE purchases SET supplier=? WHERE source_party_id=?", (name, party_id))


# ---------- payments ----------
def save_payment(payment_id, when, party_id, direction, amount, method, account_id, notes, refs=None,
                 partner_type=None, capital=None, profit=None):
    with transaction(refunds=bool(payment_id)) as c:
        require(party_id, "Choose a party.")
        require(partner_type is None or partner_type in PARTNER_TYPES, "Choose the payment type.")
        if partner_type:
            direction = "Received" if partner_type == "investment" else "Paid"
        require(direction in ("Received", "Paid"), "Choose Received or Paid.")
        amount = positive(amount, "Total payout amount" if partner_type == "payout" else "Amount")
        if partner_type == "payout":
            require(capital is not None, "Enter the capital return portion (0 is fine).")
            profit = round(amount - capital, 2) if profit is None else profit
            require(capital >= 0 and profit >= 0, "Capital return and profit share cannot be negative, "
                    "or more than the total payout.")
            require(round(capital + profit - amount, 2) == 0,
                    f"Capital return ({capital:,.2f}) + profit share ({profit:,.2f}) must equal the total payout "
                    f"({amount:,.2f}).")
        else:
            profit = None
        if partner_type == "shared_expense":
            method, account_id, refs = ADJUSTMENT, None, None
        else:
            require(method in METHODS, "Choose a payment method.")
            account_id = check_account(c, method, account_id)
        values = {"created_at": when, "party_id": party_id, "party_name": party_name(c, party_id),
                  "direction": direction, "amount": amount, "method": method,
                  "account_id": account_id, "notes": notes, "payment_method": method,
                  "cheque_no": None, "reference_no": None, **(refs or {}),
                  "partner_type": partner_type, "partner_profit": profit}
        created = not payment_id
        if payment_id:
            old = get_active(c, "payments", payment_id)
            require(not old["reference_type"], "This payment belongs to a purchase or sale. Edit that entry instead.")
            update(c, "payments", payment_id, values)
        else:
            payment_id = insert(c, "payments", values)
        sync_bank_txn(c, "payment", payment_id, payment_txn_values(values) if account_id else None,
                      "Changed to a ledger adjustment")
        if created and partner_type:  # partnership money is also logged when first entered
            split = f" ({split_text(values)})" if partner_type == "payout" else ""
            log_change(c, "payment", payment_id, "CREATE",
                       f"Payment #{payment_id} added: {PARTNER_TYPES[partner_type]}, {values['party_name']}, "
                       f"PKR {amount:,.2f}{split}", {}, values)


def void_payment(payment_id, reason):
    with transaction(refunds=True) as c:
        row = get_active(c, "payments", payment_id)
        require(not row["reference_type"], "This payment belongs to a purchase or sale. Edit or void that entry instead.")
        void_row(c, "payments", payment_id, reason)
        sync_bank_txn(c, "payment", payment_id, None, reason)


# ---------- bank ----------
def add_account(name, account_type, opening, as_of, notes):
    with transaction() as c:
        name = (name or "").strip()
        require(name, "Enter the account name.")
        require(account_type in ACCOUNT_TYPES, "Choose the account type.")
        require(opening is not None, "Enter the opening balance (0 is fine).")
        require(not c.execute("SELECT 1 FROM bank_accounts WHERE account_name=? COLLATE NOCASE",
                              (name,)).fetchone(), f"An account called {name} already exists.")
        insert(c, "bank_accounts", {
            "created_at": now_ts(), "account_name": name, "account_type": account_type,
            "currency": "PKR", "opening_balance": opening, "opening_balance_set_at": as_of or now_ts(),
            "opening_balance_date": (as_of or today().isoformat())[:10], "notes": notes,
        })


def set_balance(account_id, balance, as_of):
    with transaction() as c:
        old = dict(account_row(c, account_id, pkr_only=False))
        require(balance is not None, "Enter the balance.")
        was = balances(c)[account_id]["balance"]
        log_change(c, "bank_reset", account_id, "RESET",
                   f"{old['account_name']}: balance was {fmt(was)}; set to {fmt(balance)} as of {as_of[:16]} "
                   f"(previous checkpoint {fmt(old['opening_balance'])} as of {old['opening_balance_set_at'][:16]})",
                   {"opening_balance": old["opening_balance"], "opening_balance_set_at": old["opening_balance_set_at"],
                    "balance_before_reset": was},
                   {"opening_balance": balance, "opening_balance_set_at": as_of})
        c.execute("UPDATE bank_accounts SET opening_balance=?, opening_balance_set_at=?, opening_balance_date=? "
                  "WHERE id=?", (balance, as_of, min(old["opening_balance_date"] or as_of[:10], as_of[:10]), account_id))


def set_account_active(account_id, active: bool):
    with transaction() as c:
        c.execute("UPDATE bank_accounts SET is_active=? WHERE id=?", (int(active), account_id))


def save_transfer(group_id, when, from_id, to_id, amount_out, amount_in, notes):
    """Both legs are written (or changed) together."""
    with transaction() as c:
        require(from_id and to_id and from_id != to_id, "Choose two different accounts.")
        src = account_row(c, from_id, pkr_only=False)
        dst = account_row(c, to_id, pkr_only=False)
        amount_out = positive(amount_out, "Amount sent")
        if src["currency"] == dst["currency"]:
            amount_in = amount_out
        amount_in = positive(amount_in, f"Amount received ({dst['currency']})")
        kept = group_id and c.execute("SELECT 1 FROM bank_transactions WHERE transfer_group_id=? AND is_void=0 "
                                      "AND direction='IN' AND account_id=?", (group_id, to_id)).fetchone()
        require(dst["currency"] == "PKR" or kept, "Money can only be moved into a PKR account.")
        legs = {
            "OUT": {"created_at": when, "account_id": from_id, "amount": amount_out, "notes": notes,
                    "party_name": f"To {dst['account_name']}"},
            "IN": {"created_at": when, "account_id": to_id, "amount": amount_in, "notes": notes,
                   "party_name": f"From {src['account_name']}"},
        }
        if group_id:
            rows = c.execute("SELECT id, direction FROM bank_transactions WHERE transfer_group_id=? AND is_void=0",
                             (group_id,)).fetchall()
            require(len(rows) == 2, "Transfer not found.")
            for r in rows:
                update(c, "bank_transactions", r["id"], legs[r["direction"]])
        else:
            group_id = f"TR-{datetime.now():%Y%m%d%H%M%S%f}"
            for direction, values in legs.items():
                insert(c, "bank_transactions", {
                    **values, "direction": direction, "category": "Transfer",
                    "reference_type": "transfer", "transfer_group_id": group_id,
                })


def save_deposit(txn_id, when, account_id, amount, source, notes):
    with transaction() as c:
        require(account_id, "Choose an account.")
        kept = txn_id and c.execute("SELECT 1 FROM bank_transactions WHERE id=? AND account_id=?",
                                    (txn_id, account_id)).fetchone()
        account_row(c, account_id, pkr_only=not kept)
        values = {"created_at": when, "account_id": account_id, "amount": positive(amount, "Amount"),
                  "party_name": source, "notes": notes}
        if txn_id:
            row = get_active(c, "bank_transactions", txn_id)
            require(row["reference_type"] == "deposit", "Only direct deposits can be edited here.")
            update(c, "bank_transactions", txn_id, values)
        else:
            insert(c, "bank_transactions",
                   {**values, "direction": "IN", "category": "Direct Deposit", "reference_type": "deposit"})


def void_manual_txn(txn_id, reason):
    with transaction() as c:
        row = get_active(c, "bank_transactions", txn_id)
        require(row["reference_type"] in ("deposit", "transfer"),
                "This entry is linked to another record. Void that record instead.")
        if row["transfer_group_id"]:
            legs = c.execute("SELECT id FROM bank_transactions WHERE transfer_group_id=? AND is_void=0",
                             (row["transfer_group_id"],)).fetchall()
        else:
            legs = [row]
        for leg in legs:
            void_row(c, "bank_transactions", leg["id"], reason)


# ---------- expenses ----------
def add_category(name):
    with transaction() as c:
        name = (name or "").strip()
        require(name, "Enter the category name.")
        require(not c.execute("SELECT 1 FROM expense_categories WHERE name=? COLLATE NOCASE", (name,)).fetchone(),
                "That category already exists.")
        insert(c, "expense_categories", {"created_at": now_ts(), "name": name})


def is_bank_charge(category) -> bool:
    return str(category or "").strip().lower() == BANK_CHARGES.lower()


def parse_details(text: str) -> str:
    """'Vehicle no: LES-123' lines -> JSON string."""
    out = {}
    for line in (text or "").splitlines():
        if not line.strip():
            continue
        key, sep, value = line.partition(":")
        require(sep and key.strip(), f"Write extra details as 'Name: value' (problem line: {line.strip()})")
        out[key.strip()] = value.strip()
    return json.dumps(out, ensure_ascii=False)


def read_details(raw) -> dict:
    try:
        data = json.loads(raw or "{}")
        return data if isinstance(data, dict) else {"details": data}
    except (TypeError, ValueError):
        return {"details": raw}


def save_expense(expense_id, when, title, category, amount, account_id, paid_to, method, ref, notes, details):
    with transaction() as c:
        require(method in METHODS, "Choose a payment method.")
        title = (title or "").strip() or (BANK_CHARGES if is_bank_charge(category) else "")
        require(title, "Enter what the expense was for.")
        amount = positive(amount, "Amount")
        account_id = check_account(c, method, account_id)
        account_name = account_row(c, account_id)["account_name"]
        values = {"created_at": when, "title": title, "category": category, "amount": amount,
                  "account_id": account_id, "account_name": account_name, "paid_to": paid_to,
                  "payment_method": method, "reference_no": ref, "notes": notes,
                  "extra_details": parse_details(details)}
        if expense_id:
            get_active(c, "expenses", expense_id)
            update(c, "expenses", expense_id, values)
        else:
            expense_id = insert(c, "expenses", values)
        wanted = {"created_at": when, "account_id": account_id, "direction": "OUT",
                  "category": f"Expense: {category}", "amount": amount, "party_name": paid_to,
                  "notes": title, "payment_method": method}
        txn_id = sync_bank_txn(c, "expense", expense_id, wanted)
        c.execute("UPDATE expenses SET bank_transaction_id=? WHERE id=?", (txn_id, expense_id))


def void_expense(expense_id, reason):
    with transaction() as c:
        get_active(c, "expenses", expense_id)
        void_row(c, "expenses", expense_id, reason)
        sync_bank_txn(c, "expense", expense_id, None, reason)


def set_opening_date(account_id, day):
    """Move the date the account's opening balance is held from."""
    with transaction() as c:
        old = account_row(c, account_id, pkr_only=False)
        require(day, "Choose the opening balance date.")
        day = str(day)[:10]
        require(day <= today().isoformat(), "The opening balance date cannot be in the future.")
        if day == old["opening_balance_date"]:
            return
        resets = c.execute("SELECT old_values_json, new_values_json FROM audit_log WHERE entity_type='bank_reset' "
                           "AND entity_id=? ORDER BY id", (account_id,)).fetchall()
        points = checkpoints_from(old, resets)
        if resets:  # the balance history is fixed; only the date it starts from can move earlier
            require(day <= points[0][0][:10],
                    f"This balance has been reset since. The opening date can be {points[0][0][:10]} or earlier.")
            c.execute("UPDATE bank_accounts SET opening_balance_date=? WHERE id=?", (day, account_id))
            return
        stamp = f"{day} 00:00:00"
        dropped = c.execute("SELECT COUNT(*) FROM bank_transactions WHERE account_id=? AND is_void=0 AND "
                            "created_at>=? AND created_at<?", (account_id, points[0][0], stamp)).fetchone()[0]
        require(not dropped, f"{dropped} entries dated before {day} are part of this balance. "
                             "Choose an earlier date, or use Set / Reset Balance.")
        c.execute("UPDATE bank_accounts SET opening_balance_date=?, opening_balance_set_at=? WHERE id=?",
                  (day, stamp, account_id))


# =====================================================================
# Read models
# =====================================================================
def billed_charges() -> dict[int, float]:
    """Per purchase line: charges with no account, saved by earlier versions on the supplier's bill.
    New and edited charges always have an account; these stay until each one is given one."""
    lines = query("SELECT id, container_id, total_weight_kg FROM purchases WHERE is_void=0")
    weight: dict[int, float] = {}
    for p in lines:
        if p["container_id"]:
            weight[p["container_id"]] = weight.get(p["container_id"], 0) + p["total_weight_kg"]
    out = {p["id"]: 0.0 for p in lines}
    for ch in query("SELECT * FROM import_charges WHERE is_void=0 AND account_id IS NULL"):
        for p in lines:
            if ch["purchase_id"] == p["id"]:
                out[p["id"]] += ch["amount_pkr"]
            elif ch["container_id"] and ch["container_id"] == p["container_id"]:
                out[p["id"]] += ch["amount_pkr"] * p["total_weight_kg"] / weight[p["container_id"]]
    return out


def party_ledgers() -> dict[int, list[dict]]:
    """party_id -> chronological ledger rows with a running balance. One row per invoice / purchase."""
    deals: dict[tuple, dict] = {}

    def add(key, order, party_id, kind, label, amount, text):
        d = deals.setdefault((party_id, kind, *key), {"order": order, "party": party_id, "kind": kind,
                                                      "label": label, "lines": []})
        d["lines"].append((amount, text))

    for r in query("SELECT * FROM sales WHERE is_void=0 AND party_id IS NOT NULL ORDER BY id"):
        add((r["invoice_no"], r["created_at"]), (r["created_at"], 0, r["id"]), r["party_id"], "Sale", r["invoice_no"],
            r["total_sale"], f"{r['polymer_type']}: {fmt(r['total_weight_kg'])} kg @ {fmt(r['sell_price_per_kg'])}")
    charges = billed_charges()
    for r in query(LOT_SQL + " WHERE p.is_void=0 AND p.party_id IS NOT NULL ORDER BY p.id"):
        extra = charges.get(r["id"], 0.0)
        text = f"{r['polymer_type']}: {fmt(r['total_weight_kg'])} kg @ {fmt(r['buy_price_per_kg'])}"
        if extra:
            text += f" + charges on supplier's bill {fmt(extra)}"
        add((r["container_id"] or f"lot{r['id']}", r["created_at"]), (r["created_at"], 0, r["id"]), r["party_id"],
            "Purchase", source_name(r["code"], r["kind"]), r["base_total_cost"] + extra, text)
    returns = query("SELECT * FROM returns WHERE is_void=0 ORDER BY id")
    accounts = {a["id"]: a["account_name"] for a in query("SELECT id, account_name FROM bank_accounts")}
    invoices = {r["id"]: r["invoice_no"] for r in query("SELECT id, invoice_no FROM sales")}
    boxes = {r["id"]: source_name(r["code"], r["kind"]) for r in query(LOT_SQL)}
    return_nos = {r["id"]: r["return_no"] for r in returns}
    events = []
    for r in query("SELECT * FROM parties WHERE opening_balance>0"):
        when = f"{(r['opening_balance_date'] or r['created_at'])[:10]} 00:00:00"
        events.append((when, -1, r["id"], r["id"], f"Opening ({r['opening_balance_direction']})",
                       r["opening_balance"], "Balance from before the app", [],
                       {"ref": "Opening", "text": "Balance from before the app", "account": None}))
    for r in returns:
        events.append((r["created_at"], 0.5, r["id"], r["party_id"],
                       "Sales Return" if r["kind"] == "sale" else "Purchase Return", r["amount"],
                       f"{r['return_no']} · {r['polymer_type']}: {fmt(r['weight_kg'])} kg @ {fmt(r['price_per_kg'])}",
                       [], {"ref": r["return_no"], "account": None,
                            "text": f"{r['polymer_type']}: {fmt(r['weight_kg'])} kg @ {fmt(r['price_per_kg'])}"}))
    for d in deals.values():
        many = len(d["lines"]) > 1
        detail = f"{d['label']} · {len(d['lines'])} lines" if many else f"{d['label']} · {d['lines'][0][1]}"
        events.append((*d["order"], d["party"], d["kind"], sum(a for a, _ in d["lines"]), detail,
                       d["lines"] if many else [],
                       {"ref": d["label"], "text": "; ".join(text for _, text in d["lines"]), "account": None}))
    for r in query("SELECT * FROM payments WHERE is_void=0 AND party_id IS NOT NULL"):
        detail = " · ".join(x for x in (r["method"], r["notes"]) if x)
        linked = {"sale": invoices, "purchase": boxes}.get(r["reference_type"], return_nos
                  if str(r["reference_type"]).endswith("_return") else {}).get(r["reference_id"])
        ref = " · ".join(x for x in (f"PAY-{r['id']}", linked, r["reference_no"] and f"Ref {r['reference_no']}",
                                     r["cheque_no"] and f"Chq {r['cheque_no']}") if x)
        entry, lines, profit = f"Payment {r['direction']}", [], 0.0
        adjusted = is_adjustment(r)
        if r["partner_type"]:
            entry = PARTNER_TYPES[r["partner_type"]]
        if r["partner_type"] == "payout":
            profit = r["partner_profit"] or 0.0
            capital = r["amount"] - profit
            shown = [(f"Capital Return: {capital:,.2f} (reduces payable)", capital, capital),
                     (f"Profit Share: {profit:,.2f} {PROFIT_TAG}", profit, 0.0)]
            lines = [{"Details": text, "Amount": a, "Change": change} for text, a, change in shown]
            detail = " · ".join(x for x in (*(text for text, *_ in shown), detail) if x)
        events.append((r["created_at"], 1, r["id"], r["party_id"], entry, r["amount"], detail, lines,
                       {"ref": ref, "text": detail, "account": ADJUSTMENT if adjusted else accounts.get(r["account_id"]),
                        "profit": profit, "adjusted": adjusted}))
    ledgers: dict[int, list[dict]] = {}
    for when, _, row_id, pid, kind, amount, detail, lines, meta in sorted(events, key=lambda e: e[:3]):
        rows = ledgers.setdefault(pid, [])
        change = PARTY_SIGN[kind] * (amount - meta.get("profit", 0.0))
        balance = (rows[-1]["Balance"] if rows else 0.0) + change
        if abs(balance) < 0.005:
            balance = 0.0
        rows.append({"Date": when, "Entry": kind, "No.": row_id, "Details": detail,
                     "Amount": amount, "Change": change, "Balance": balance,
                     "Position": position(balance), "_ref": meta["ref"], "_text": meta["text"],
                     "_account": meta["account"],
                     "_profit": meta.get("profit", 0.0), "_adjusted": meta.get("adjusted", False),
                     # a payout's two parts arrive ready-made; deal lines are (amount, text)
                     "_lines": [line if isinstance(line, dict) else
                                {"Details": line[1], "Amount": line[0], "Change": PARTY_SIGN[kind] * line[0]}
                                for line in lines]})
    return ledgers


def newest_first(rows: list[dict]) -> list[dict]:
    """Reverse an oldest-first table, keeping each entry's detail rows under it."""
    blocks: list[list[dict]] = []
    for row in rows:
        if row.get("_child") and blocks:
            blocks[-1].append(row)
        else:
            blocks.append([row])
    return [row for block in reversed(blocks) for row in block]


def with_details(rows: list[dict]) -> list[dict]:
    """Put each row's detail lines, indented, straight under it."""
    out = []
    for row in rows:
        out.append(row)
        first = next(iter(row))
        out += [{**line, first: INDENT, "_child": True} for line in row.get("_lines", [])]
    return out


def position(balance: float) -> str:
    if balance > 0.004:
        return "To Receive"
    if balance < -0.004:
        return "To Pay"
    return "Settled"


def money_totals(rows: list[dict]) -> dict:
    """Received / Paid are money that moved the balance; ledger adjustments move it without money, and profit
    shares are paid on top without moving it."""
    return {"Received": sum(abs(r["Change"]) for r in rows if r["Entry"] in MONEY_RECEIVED),
            "Paid": sum(abs(r["Change"]) for r in rows if r["Entry"] in MONEY_PAID and not r.get("_adjusted")),
            "Shared Expense Adjustments (no cash)": sum(r["Change"] for r in rows if r.get("_adjusted")),
            "Profit Share Paid (no payable change)": sum(r.get("_profit", 0.0) for r in rows)}


def party_summary() -> list[dict]:
    ledgers = party_ledgers()
    out = []
    for p in query("SELECT * FROM parties ORDER BY name COLLATE NOCASE"):
        rows = ledgers.get(p["id"], [])
        bal = rows[-1]["Balance"] if rows else 0.0
        total = lambda kind: sum(r["Amount"] for r in rows if r["Entry"] == kind)
        out.append({"id": p["id"], "Party": p["name"], "Phone": p["phone"],
                    "Opening": sum(r["Change"] for r in rows if r["Entry"].startswith("Opening")),
                    "Opening Date": p["opening_balance_date"], "Sales": total("Sale"),
                    "Purchases": total("Purchase"), "Sales Returns": total("Sales Return"),
                    "Purchase Returns": total("Purchase Return"), **money_totals(rows), "Balance": bal, "Position": position(bal),
                    "Notes": p["notes"]})
    return out


def deal_context() -> dict:
    """Everything entry_lines needs, read once instead of once per bank entry."""
    ctx = {"payments": {r["id"]: r for r in query("SELECT id, reference_type, reference_id FROM payments")},
           "lots": lot_map()}
    for table, column in (("purchases", "container_id"), ("sales", "invoice_no")):
        rows = query(f"SELECT * FROM {table} ORDER BY id")
        groups: dict = {}
        for r in rows:
            if not r["is_void"]:
                groups.setdefault(r[column], []).append(r)
        ctx[table] = ({r["id"]: r for r in rows}, groups)
    return ctx


def entry_lines(txn: dict, ctx: dict | None = None) -> list[dict]:
    """The invoice / purchase lines covered by one bank entry (only when there are several)."""
    kind, ref = txn["reference_type"], txn["reference_id"]
    if kind not in ("sale", "purchase", "payment"):
        return []
    ctx = ctx or deal_context()
    if kind == "payment":
        payment = ctx["payments"].get(ref)
        kind, ref = (payment["reference_type"], payment["reference_id"]) if payment else (None, None)
    if kind not in ("sale", "purchase"):
        return []
    buying = kind == "purchase"
    table, column = ("purchases", "container_id") if buying else ("sales", "invoice_no")
    heads, groups = ctx[table]
    head = heads.get(ref)
    if not head or not head[column]:
        return []
    lines = [d for d in groups.get(head[column], []) if money_key(d) == money_key(head)]
    if len(lines) < 2:
        return []
    out = []
    for d in lines:
        lot = ctx["lots"].get(d["id"] if buying else d["purchase_id"])
        source = (lot["code"] or "Opening Stock") if lot else "—"
        out.append({"Entry": d["polymer_type"],
                    "Details": f"{source} · {fmt(d['bags_bought' if buying else 'bags_sold'])} bags · "
                               f"{fmt(d['total_weight_kg'])} kg @ "
                               f"{fmt(d['buy_price_per_kg' if buying else 'sell_price_per_kg'])}",
                    "amount": d["base_total_cost" if buying else "total_sale"]})
    return out


def account_ledger(account: dict) -> tuple[list[dict], float]:
    """Rows (oldest first) with running balance, and the current balance."""
    balance = account["opening_balance"]
    cutoff = account["opening_balance_set_at"] or ""
    ctx = deal_context()
    rows = [{"Date": cutoff, "Account": account["account_name"], "Entry": "Opening balance",
             "Details": "Balance set", "In": None, "Out": None, "Balance": balance,
             "Currency": account["currency"], "Method": None, "No.": None, "_order": (cutoff, 0, 0)}]
    for t in query("SELECT * FROM bank_transactions WHERE account_id=? AND is_void=0 "
                   "ORDER BY created_at, id", (account["id"],)):
        counted = t["created_at"] >= cutoff
        sign = 1 if t["direction"] == "IN" else -1
        if counted:
            balance += sign * t["amount"]
        details = " · ".join(x for x in (t["party_name"], t["notes"]) if x)
        if not counted:
            details = "(before balance date, not counted) " + details
        rows.append({"Date": t["created_at"], "Account": account["account_name"], "Entry": t["category"],
                     "Details": details, "In": t["amount"] if sign > 0 else None,
                     "Out": t["amount"] if sign < 0 else None,
                     "Balance": balance if counted else None, "Currency": account["currency"],
                     "Method": t["payment_method"], "No.": t["id"], "_order": (t["created_at"], 1, t["id"], 0)})
        for n, line in enumerate(entry_lines(t, ctx), start=1):
            rows.append({"Date": INDENT, "Entry": line["Entry"], "Details": line["Details"],
                         "In": line["amount"] if sign > 0 else None, "Out": line["amount"] if sign < 0 else None,
                         "_child": True, "_order": (t["created_at"], 1, t["id"], n)})
    rows.sort(key=lambda r: r["_order"])
    return rows, balance


def accounts_with_balances(active_only: bool = False) -> list[dict]:
    totals = {r["id"]: r["balance"] for r in query(BALANCE_SQL)}
    out = []
    for a in query("SELECT * FROM bank_accounts ORDER BY account_name COLLATE NOCASE"):
        if active_only and not a["is_active"]:
            continue
        a["balance"] = totals[a["id"]]
        out.append(a)
    return out


# ---------- balances at any date ----------
def day_before(day: str) -> str:
    return (date.fromisoformat(day) - timedelta(days=1)).isoformat()


def between(rows: list[dict], start: str, end: str, key: str = "created_at") -> list[dict]:
    return [r for r in rows if start <= r[key][:10] <= end]


def lot_kg_at(day: str) -> dict[int, float]:
    """kg left in each lot at the end of `day`, from a chronological replay up to then."""
    conn = connect()
    try:
        out: dict[int, float] = {}
        for p in conn.execute("SELECT id FROM polymers").fetchall():
            out.update(recompute_polymer_stock(conn, p["id"], until=day))
        return out
    finally:
        conn.close()


def account_checkpoints(account: dict) -> list[tuple[str, float]]:
    return checkpoints_from(account, query("SELECT old_values_json, new_values_json FROM audit_log "
                                           "WHERE entity_type='bank_reset' AND entity_id=? ORDER BY id",
                                           (account["id"],)))


def account_statement(account: dict, start: str, end: str, ctx: dict | None = None,
                      details: bool = True, from_opening: bool = False) -> dict:
    """Opening balance (end of the day before `start`), the entries in the period, closing balance."""
    checkpoints = account_checkpoints(account)
    txns = query("SELECT * FROM bank_transactions WHERE account_id=? AND is_void=0 ORDER BY created_at, id",
                 (account["id"],))
    signed = signed_amount
    dropped = 0
    opened = account["opening_balance_date"]
    if from_opening and opened:
        # Dated before the opening date AND before the first set balance: no part of any balance from that date on.
        keep = [t for t in txns if t["created_at"][:10] >= opened or t["created_at"] >= checkpoints[0][0]]
        dropped, txns = len(txns) - len(keep), keep
    first_day = start_day(account, txns)
    ctx = ctx or (deal_context() if details else None)

    def at(day):
        if day < first_day:
            return 0.0
        limit = day + " 23:59:59"
        earlier = [k for k in checkpoints if k[0] <= limit]
        if earlier:
            stamp, balance = earlier[-1]
            return balance + sum(signed(t) for t in txns if stamp <= t["created_at"] <= limit)
        stamp, balance = checkpoints[0]  # before the first set balance: worked back from it
        return balance - sum(signed(t) for t in txns if limit < t["created_at"] < stamp)

    opening, closing = at(day_before(start)), at(end)
    events = [(t["created_at"], 1, t["id"], t) for t in between(txns, start, end)]
    events += [(stamp, 0, 0, balance) for stamp, balance in checkpoints if start <= stamp[:10] <= end]
    name = account["account_name"]
    rows = [{"Date": start, "Account": name, "Entry": "Brought forward", "Details": "Opening balance",
             "In": None, "Out": None, "Balance": opening, "Method": None, "No.": None,
             "_order": (start, -1, 0, 0)}]
    balance = opening
    for stamp, rank, row_id, item in sorted(events, key=lambda e: e[:3]):
        if rank == 0:
            balance = item
            opened = stamp == checkpoints[0][0]
            rows.append({"Date": stamp, "Account": name, "Entry": "Opening balance" if opened else "Balance set",
                         "Details": "Balance when the account was added" if opened else "Actual balance entered",
                         "In": None, "Out": None, "Balance": balance, "Method": None, "No.": None,
                         "_order": (stamp, 0, 0, 0)})
            continue
        t, sign = item, 1 if item["direction"] == "IN" else -1
        balance += signed(t)
        rows.append({"Date": stamp, "Account": name, "Entry": t["category"],
                     "Details": " · ".join(x for x in (t["party_name"], t["notes"]) if x),
                     "In": t["amount"] if sign > 0 else None, "Out": t["amount"] if sign < 0 else None,
                     "Balance": balance, "Method": t["payment_method"], "No.": t["id"],
                     "_order": (stamp, 1, row_id, 0)})
        for n, line in enumerate(entry_lines(t, ctx) if details else [], start=1):
            rows.append({"Date": INDENT, "Entry": line["Entry"], "Details": line["Details"],
                         "In": line["amount"] if sign > 0 else None, "Out": line["amount"] if sign < 0 else None,
                         "_child": True, "_order": (stamp, 1, row_id, n)})
    return {"rows": rows, "opening": opening, "closing": closing, "dropped": dropped,
            "in": sum(t["amount"] for *_, t in events if isinstance(t, dict) and t["direction"] == "IN"),
            "out": sum(t["amount"] for *_, t in events if isinstance(t, dict) and t["direction"] == "OUT")}


def party_statement(start: str, end: str) -> list[dict]:
    """Every party with balance brought forward, the period's movement and closing balance."""
    ledgers = party_ledgers()
    out = []
    for p in query("SELECT * FROM parties ORDER BY name COLLATE NOCASE"):
        rows = ledgers.get(p["id"], [])
        earlier = [r for r in rows if r["Date"][:10] < start]
        forward = earlier[-1]["Balance"] if earlier else 0.0
        inside = between(rows, start, end, "Date")
        closing = inside[-1]["Balance"] if inside else forward
        total = lambda kind: sum(r["Amount"] for r in inside if r["Entry"] == kind)
        first = {"Date": f"{start} 00:00:00", "Entry": "Brought forward", "No.": None, "Details": "Opening balance",
                 "Amount": None, "Change": None, "Balance": forward, "Position": position(forward), "_lines": []}
        out.append({"id": p["id"], "Party": p["name"], "Phone": p["phone"], "Opening": forward,
                    "Opening Entered": sum(r["Change"] for r in inside if r["Entry"].startswith("Opening")),
                    "Sales": total("Sale"), "Purchases": total("Purchase"), "Sales Returns": total("Sales Return"),
                    "Purchase Returns": total("Purchase Return"), **money_totals(inside), "Balance": closing, "Position": position(closing),
                    "Notes": p["notes"], "_rows": [first, *inside], "_active": bool(inside)})
    return out


def charges_booked_later(day: str) -> float:
    """Duty / freight / transport paid after `day` on goods already bought by then. The stock value includes
    them (it uses each lot's landed cost), so they count against net worth at that date."""
    lines = query("SELECT id, container_id FROM purchases WHERE is_void=0 AND substr(created_at,1,10)<=?", (day,))
    lot_ids = {r["id"] for r in lines}
    boxes = {r["container_id"] for r in lines}
    return sum(c["amount_pkr"] for c in query(
        "SELECT * FROM import_charges WHERE is_void=0 AND account_id IS NOT NULL AND substr(created_at,1,10)>?", (day,))
        if c["purchase_id"] in lot_ids or (c["container_id"] and c["container_id"] in boxes))


def current_timelines() -> dict[int, dict]:
    conn = connect()
    try:
        return timelines(conn)
    finally:
        conn.close()


def positions(day: str) -> dict:
    """What carries forward: stock, party balances and money at the end of `day`."""
    stock = inventory_rows(day)
    live = [r for r in stock if r["Bags"] > 1e-6]
    balances_ = []
    for p in party_ledgers().values():
        rows = [r for r in p if r["Date"][:10] <= day]
        if rows:
            balances_.append(rows[-1]["Balance"])
    cash = sum(on_day(line, day) for line in current_timelines().values() if line["currency"] == "PKR")
    out = {"lots": len(live), "bags": sum(r["Bags"] for r in live), "stock": sum(r["Value (PKR)"] for r in live),
           "receivable": sum(b for b in balances_ if b > 0), "payable": -sum(b for b in balances_ if b < 0),
           "cash": cash, "later_charges": charges_booked_later(day),
           "in_transit": sum(p["total_cost"] for p in in_transit_lines(day))}
    out["net_worth"] = out["stock"] + out["in_transit"] + out["receivable"] - out["payable"] + out["cash"] - out["later_charges"]
    return out


def activity(start: str, end: str) -> dict:
    """Income-statement activity dated within the period."""
    def total(sql):
        return one(sql + " AND substr(created_at,1,10) BETWEEN ? AND ?", (start, end))["v"] or 0.0

    profit = pl_totals(profit_and_loss(start, end))
    return {
        "Sales (PKR)": profit["Sales"],
        "Sales Returns (PKR)": profit["Sales Returns"],
        "Purchases, goods (PKR)": total("SELECT SUM(base_total_cost) v FROM purchases WHERE is_void=0"),
        "Purchase Returns (PKR)": total("SELECT SUM(amount) v FROM returns WHERE is_void=0 AND kind='purchase'"),
        **{f"{t} (PKR)": total(f"SELECT SUM(amount_pkr) v FROM import_charges WHERE is_void=0 AND charge_type='{t}'")
           for t in CHARGE_TYPES},
        "Payments Received (PKR)": total("SELECT SUM(amount) v FROM payments WHERE is_void=0 AND direction='Received'"),
        "Payments Paid (PKR)": total("SELECT SUM(amount) v FROM payments WHERE is_void=0 AND direction='Paid' "
                                     "AND NOT (COALESCE(partner_type,'')='shared_expense' AND account_id IS NULL)"),
        "Cost of Goods Sold (PKR)": profit["Cost of Goods Sold"],
        "Gross Profit (PKR)": profit["Gross Profit"],
        "Wastage Loss (PKR)": profit["Wastage Loss"],
        "Unrecovered Charges on Returns (PKR)": profit["Unrecovered Charges on Returns"],
        "Operating Expenses (PKR)": profit["Operating Expenses"],
        "Net Operating Profit (PKR)": profit["Net Operating Profit"],
        "Partner Shared Expense Recoveries (PKR)": profit["Partner Shared Expense Recoveries"],
        "Partner Profit Shares Paid (PKR)": profit["Partner Profit Shares Paid"],
        "Net Profit, Our Share (PKR)": profit["Net Profit (Our Share)"],
    }


# ---------- year rollover ----------
def first_year() -> int:
    tables = ("purchases", "sales", "payments", "expenses", "wastages", "returns", "import_charges",
              "bank_transactions")
    union = " UNION ALL ".join(f"SELECT created_at AS d FROM {t}" for t in tables)
    union += (" UNION ALL SELECT opening_balance_date FROM parties WHERE opening_balance>0 "
              "AND opening_balance_date IS NOT NULL")
    found = one(f"SELECT MIN(substr(d,1,4)) AS y FROM ({union})")["y"]
    return min(int(found), today().year) if found else today().year


def rollover_due() -> bool:
    """True on the first opening after a new year, until the notice is dismissed."""
    year = today().year
    seen = get_setting("last_notified_year")
    if seen:
        return year > int(seen)
    if first_year() < year:
        return True
    mark_year_notified()  # nothing from an earlier year, so nothing to announce
    return False


def mark_year_notified() -> None:
    with transaction(guard=False) as c:
        put_setting(c, "last_notified_year", str(today().year))


def inventory_rows(as_of: str | None = None) -> list[dict]:
    """One row per purchase line, oldest first (the order used in Excel). `as_of` gives the stock on that day."""
    out = []
    left = lot_kg_at(as_of) if as_of else None
    for p in query(LOT_SQL + " WHERE p.is_void=0 ORDER BY p.created_at, p.id"):
        arrived = arrival(p)
        if arrived is None or (as_of and arrived[:10] > as_of):
            continue
        if as_of:
            kg_left = left.get(p["id"], 0.0)
            bags = kg_left / p["bag_weight_kg"] if kg_left > EPS else 0
        else:
            bags = p["remaining_bags"] or 0
        kg = bags * p["bag_weight_kg"]
        out.append({"Source ID": p["code"] or "Opening Stock", "Polymer": p["polymer_type"],
                    "Supplier": p["supplier"], "Bags": bags, "Kg/Bag": p["bag_weight_kg"],
                    "Cost / kg": p["buy_price_per_kg"], "Effective Cost / kg": p["effective_cost_per_kg"],
                    "Value (PKR)": kg * (p["effective_cost_per_kg"] or 0),
                    "Type": {"container": "Container", "local": "Local Purchase"}.get(
                        p["kind"], OPENING),
                    "Purchase Date": p["created_at"][:10],
                    "Clearance Date": p["cleared_date"] if p["kind"] == "container" else None,
                    "Bags Bought": p["bags_bought"], "Stock (kg)": kg, "Duty (PKR)": p["duty_pkr"],
                    "Freight (PKR)": p["freight_pkr"], "Transport (PKR)": p["transport_pkr"],
                    "_ids": source_ids(p), "_group": p["container_id"] or "opening",
                    "_source": source_name(p["code"], p["kind"])})
    return out


def inventory_tree(rows: list[dict]) -> list[dict]:
    """A parent row per container / local purchase (newest first) with its polymer lots indented below."""
    groups: dict = {}
    for row in rows:
        groups.setdefault(row["_group"], []).append(row)
    newest = dict.fromkeys(row["_group"] for row in reversed(rows))
    out = []
    for key in newest:
        lines = groups[key]
        head = {c: v if all(r[c] == v for r in lines) else None
                for c, v in lines[0].items() if not c.startswith("_")}
        for c in ("Bags", "Value (PKR)", "Bags Bought", "Stock (kg)", "Duty (PKR)", "Freight (PKR)",
                  "Transport (PKR)"):
            head[c] = sum(r[c] or 0 for r in lines)
        head["Source ID"] = lines[0]["_source"]
        head["Polymer"] = ", ".join(dict.fromkeys(r["Polymer"] for r in lines))
        if head["Supplier"] is None and any(r["Supplier"] for r in lines):
            head["Supplier"] = "Several"
        out.append(head)
        for r in lines:
            child = {c: (None if c in ("Supplier", "Type") and r[c] == head[c] else r[c]) for c in head}
            out.append(child | {"Source ID": INDENT, "_child": True})
    return out


def in_transit_lines(day: str | None = None) -> list[dict]:
    """Container lines bought but not yet in stock (as of the end of `day`), oldest first."""
    out = []
    for p in query(LOT_SQL + " WHERE p.is_void=0 AND b.kind='container' ORDER BY p.created_at, p.id"):
        arrived = arrival(p)
        if day is None and arrived is None:
            out.append(p)
        elif day and p["created_at"][:10] <= day and (arrived is None or arrived[:10] > day):
            out.append(p)
    return out


def pending_rows(lines: list[dict], day: str | None = None) -> list[dict]:
    """A parent row per in-transit container with its polymer lines indented below, oldest first."""
    groups: dict = {}
    for p in lines:
        groups.setdefault(p["container_id"], []).append(p)
    billed = {r["container_id"]: r["types"] for r in query(
        "SELECT container_id, GROUP_CONCAT(DISTINCT charge_type) AS types FROM import_charges "
        "WHERE is_void=0 AND container_id IS NOT NULL GROUP BY container_id")}
    out = []
    for box_id, items in groups.items():
        def row(members, head):
            p = members[0]
            total = lambda col: sum(m[col] for m in members)
            have = (billed.get(box_id) or "").split(",")
            status = "In Transit"
            if day and p["cleared_date"]:
                status = f"In Transit on {day} (cleared {p['cleared_date']})"
            return {"Purchase Date": p["created_at"][:10] if head else None,
                    "Container ID": p["code"] if head else INDENT.strip(),
                    "Supplier": p["supplier"] if head else None,
                    "Polymer": ", ".join(dict.fromkeys(m["polymer_type"] for m in members)),
                    "Bags": total("bags_bought"), "Weight (kg)": total("total_weight_kg"),
                    "Goods (PKR)": total("base_total_cost"), "Duty (PKR)": total("duty_pkr"),
                    "Freight (PKR)": total("freight_pkr"), "Transport (PKR)": total("transport_pkr"),
                    "Landed Value (PKR)": total("total_cost"),
                    "Charges": ", ".join(f"{t}: {'recorded' if t in have else 'none'}" for t in CHARGE_TYPES)
                    if head else None,
                    "Status": status if head else None, "_child": not head, "_bold": head}

        out.append(row(items, True))
        out += [row([p], False) for p in items]
    return out


def polymer_totals(rows: list[dict]) -> list[dict]:
    """Remaining stock of each polymer across every lot."""
    totals = {p["polymer_type"]: {"Polymer": p["polymer_type"], "Total Bags": 0.0, "Active Lots": 0,
                                  "Total Value (PKR)": 0.0}
              for p in query("SELECT polymer_type FROM polymers ORDER BY polymer_type COLLATE NOCASE")}
    for r in rows:
        t = totals.get(r["Polymer"])
        if t and r["Bags"] > 1e-6:
            t["Total Bags"] += r["Bags"]
            t["Active Lots"] += 1
            t["Total Value (PKR)"] += r["Value (PKR)"]
    return list(totals.values())


def summary_figures() -> list[tuple[str, float]]:
    inv = inventory_rows()
    parties = party_summary()
    stock = sum(r["Value (PKR)"] for r in inv)
    transit = sum(p["total_cost"] for p in in_transit_lines())
    receivable = sum(p["Balance"] for p in parties if p["Balance"] > 0)
    payable = -sum(p["Balance"] for p in parties if p["Balance"] < 0)
    cash = sum(a["balance"] for a in accounts_with_balances() if a["currency"] == "PKR")
    sales = one("SELECT COALESCE(SUM(total_sale),0) s, COALESCE(SUM(gross_profit),0) p FROM sales WHERE is_void=0")
    spent = one("SELECT COALESCE(SUM(amount),0) s FROM expenses WHERE is_void=0")["s"]
    back = one("SELECT COALESCE(SUM(amount),0) s, COALESCE(SUM(amount - weight_kg*cost_per_kg),0) p "
               "FROM returns WHERE is_void=0 AND kind='sale'")
    return [("Stock value (PKR)", stock), ("Stock (bags)", sum(r["Bags"] for r in inv)),
            *[(f"Total {t} (PKR)", one("SELECT COALESCE(SUM(amount_pkr),0) s FROM import_charges WHERE is_void=0 "
                                       "AND charge_type=?", (t,))["s"]) for t in CHARGE_TYPES],
            ("Combined Charges (PKR)", one("SELECT COALESCE(SUM(amount_pkr),0) s FROM import_charges WHERE is_void=0")["s"]),
            ("To receive (PKR)", receivable), ("To pay (PKR)", payable),
            ("Cash & bank (PKR)", cash), ("Goods in transit (PKR)", transit),
            ("Net worth estimate (PKR)", stock + transit + receivable - payable + cash),
            ("Total sales (PKR)", sales["s"] - back["s"]), ("Gross profit (PKR)", sales["p"] - back["p"]),
            ("Total expenses (PKR)", spent),
            *[(f"NOT in net worth: {a['name']} ({a['currency']})", a["balance"]) for a in foreign_accounts()],
            *zip(("Total Wastage Bags", "Total Wastage (kg)", "Total Wastage Loss (PKR)"),
                 one("SELECT COALESCE(SUM(bags_wasted),0) a, COALESCE(SUM(weight_kg_wasted),0) b, "
                     "COALESCE(SUM(loss_pkr),0) c FROM wastages WHERE is_void=0").values())]


# ---------- profit and loss ----------
PL_COLUMNS = ["Sales", "Sales Returns", "Cost of Goods Sold", "Gross Profit", "Wastage Loss",
              "Unrecovered Charges on Returns", "Operating Expenses", "of which Bank Charges",
              "Net Operating Profit", "Partner Shared Expense Recoveries", "Partner Profit Shares Paid",
              "Net Profit (Our Share)"]


def profit_and_loss(start: str | None = None, end: str | None = None) -> list[dict]:
    """One row per month (oldest first), counting entries dated start..end (YYYY-MM-DD, inclusive)."""
    months: dict[str, dict] = {}

    def month(r):
        day = r["created_at"][:10]
        if (start and day < start) or (end and day > end):
            return None
        return months.setdefault(day[:7], dict.fromkeys(PL_COLUMNS, 0.0))

    for r in query("SELECT * FROM sales WHERE is_void=0"):
        if m := month(r):
            m["Sales"] += r["total_sale"]
            m["Cost of Goods Sold"] += r["total_sale"] - r["gross_profit"]
    for r in query("SELECT * FROM returns WHERE is_void=0"):
        if m := month(r):
            if r["kind"] == "sale":
                m["Sales Returns"] += r["amount"]
                m["Cost of Goods Sold"] -= r["weight_kg"] * r["cost_per_kg"]
            else:  # duty / freight / transport on goods sent back, which the supplier does not refund
                m["Unrecovered Charges on Returns"] += r["weight_kg"] * r["cost_per_kg"] - r["amount"]
    for r in query("SELECT * FROM wastages WHERE is_void=0"):
        if m := month(r):
            m["Wastage Loss"] += r["loss_pkr"]
    for r in query("SELECT * FROM expenses WHERE is_void=0"):
        if m := month(r):
            m["Operating Expenses"] += r["amount"]
            if is_bank_charge(r["category"]):  # shown separately; already part of Operating Expenses
                m["of which Bank Charges"] += r["amount"]
    for r in query("SELECT * FROM payments WHERE is_void=0 AND partner_type='payout' AND partner_profit>0"):
        if m := month(r):
            m["Partner Profit Shares Paid"] += r["partner_profit"]
    # The partner's part of an expense booked in full under Expenses, credited back.
    for r in query("SELECT * FROM payments WHERE is_void=0 AND partner_type='shared_expense' AND account_id IS NULL"):
        if m := month(r):
            m["Partner Shared Expense Recoveries"] += r["amount"]
    out = []
    for key in sorted(months):
        m = months[key]
        m["Gross Profit"] = m["Sales"] - m["Sales Returns"] - m["Cost of Goods Sold"]
        m["Net Operating Profit"] = (m["Gross Profit"] - m["Wastage Loss"] - m["Unrecovered Charges on Returns"]
                                     - m["Operating Expenses"])
        m["Net Profit (Our Share)"] = (m["Net Operating Profit"] + m["Partner Shared Expense Recoveries"]
                                       - m["Partner Profit Shares Paid"])
        out.append({"Month": key} | {k: round(v, 6) + 0.0 for k, v in m.items()})
    return out


def pl_totals(rows: list[dict]) -> dict:
    return {"Month": "TOTAL"} | {k: sum(r[k] for r in rows) for k in PL_COLUMNS}


# ---------- printable documents ----------
def money(value) -> str:
    return f"{value:,.2f}"


def document_html(title: str, number: str, when: str, party: str, phone: str, columns: list[str],
                  rows: list[list[str]], totals: list[tuple[str, str]], notes: list[str], *,
                  party_label: str = "Party", date_label: str = "Date", details: str = "",
                  foot: list[str] | None = None, signatures: tuple = ("Received by", "Authorised signature"),
                  css: str = "") -> str:
    """A self-contained page that prints cleanly (or saves as PDF from the print box)."""
    e = html.escape
    business = get_setting("business_name") or "Polymer Trading"
    contact = get_setting("business_contact")
    head = "".join(f"<th>{e(c)}</th>" for c in columns)
    body = "".join("<tr>" + "".join(f"<td>{e(str(v))}</td>" for v in row) + "</tr>" for row in rows)
    sums = "".join(f"<tr><th>{e(k)}</th><td>{e(v)}</td></tr>" for k, v in totals)
    extra = "".join(f"<p>{e(n)}</p>" for n in notes if n)
    totals_table = f'<table class="totals">{sums}</table>' if totals else ""
    if foot:  # a last table row, so the totals sit under their own columns
        body += '<tr class="foot">' + "".join(f"<td>{e(v)}</td>" for v in foot) + "</tr>"
    signs = "".join(f"<span>{e(name)}</span>" for name in signatures)
    return f"""<!DOCTYPE html>
<html lang="en"><head><meta charset="utf-8"><title>{e(title)} {e(number)}</title><style>
:root{{color-scheme:light}}
body{{font-family:Arial,Helvetica,sans-serif;color:#111;background:#fff;margin:24px;font-size:13px}}
h1{{font-size:20px;margin:0}} h2{{font-size:16px;margin:0 0 4px}} p{{margin:4px 0;white-space:pre-line}}
.top{{display:flex;justify-content:space-between;gap:24px;border-bottom:2px solid #111;padding-bottom:10px}}
.top div:last-child{{text-align:right}}
table{{width:100%;border-collapse:collapse;margin-top:14px}}
th,td{{border:1px solid #999;padding:5px 7px;text-align:left;vertical-align:top}}
thead th{{background:#eee}}
.totals{{width:auto;min-width:45%;margin-left:auto}} .totals td{{text-align:right;font-weight:bold}}
.sign{{display:flex;justify-content:space-between;margin-top:60px}}
.sign span{{border-top:1px solid #111;padding-top:4px;width:200px;text-align:center}}
button{{padding:8px 14px;margin-bottom:14px}}
@media print{{button{{display:none}} body{{margin:0}} tr{{break-inside:avoid}}}}
{css}</style></head><body>
<button onclick="window.print()">Print / Save as PDF</button>
<div class="top"><div><h1>{e(business)}</h1><p>{e(contact)}</p></div>
<div><h2>{e(title)}</h2><p>No. {e(number)}<br>{e(date_label)}: {e(when[:16])}</p></div></div>
<p><b>{e(party_label)}:</b> {e(party or "—")} {e(phone or "")}</p>{details}
<table><thead><tr>{head}</tr></thead><tbody>{body}</tbody></table>
{totals_table}{extra}
<div class="sign">{signs}</div>
</body></html>"""


def lot_reference(lot: dict | None) -> str:
    return source_name(lot["code"], lot["kind"]) if lot else "—"


def party_row(party_id) -> dict:
    return one("SELECT * FROM parties WHERE id=?", (party_id,)) or {}


def invoice_html(invoice_no: str) -> str:
    lines = query("SELECT * FROM sales WHERE invoice_no=? AND is_void=0 ORDER BY line_no, id", (invoice_no,))
    require(lines, "Invoice not found.")
    lots, head = lot_map(), lines[0]
    party = party_row(head["party_id"])
    rows = [[n, d["polymer_type"], lot_reference(lots.get(d["purchase_id"])), fmt(d["bags_sold"]),
             fmt(d["total_weight_kg"]), money(d["sell_price_per_kg"]), money(d["total_sale"])]
            for n, d in enumerate(lines, start=1)]
    total = sum(d["total_sale"] for d in lines)
    totals = [("Total bags", fmt(sum(d["bags_sold"] for d in lines))),
              ("Total weight (kg)", fmt(sum(d["total_weight_kg"] for d in lines))),
              ("Invoice total (PKR)", money(total))]
    marks = ",".join("?" * len(lines))
    returns = query(f"SELECT * FROM returns WHERE kind='sale' AND is_void=0 AND sale_id IN ({marks}) ORDER BY id",
                    tuple(d["id"] for d in lines))
    if returns:
        totals += [(f"Less return {r['return_no']} (PKR)", money(r["amount"])) for r in returns]
        totals.append(("Net after returns (PKR)", money(total - sum(r["amount"] for r in returns))))
    method = head["payment_method"] or CREDIT
    if method == "Cheque" and not head["account_id"]:
        method = "Cheque (not yet cleared)"
    notes = [f"Payment: {method}", f"Cheque No.: {head['cheque_no']}" if head["cheque_no"] else "",
             f"Reference No.: {head['reference_no']}" if head["reference_no"] else ""]
    return document_html("SALES INVOICE", invoice_no, head["created_at"], head["customer"], party.get("phone"),
                         ["#", "Polymer", "Container / LP", "Bags", "Kg", "Rate / kg", "Amount (PKR)"],
                         rows, totals, notes)


DO_CSS = """@page{margin:10mm}
.dispatch th{width:32%;background:none;white-space:nowrap} .dispatch td{white-space:pre-wrap;height:1.3em}
.hint{color:#777}
th:nth-child(n+2),.foot td:nth-child(n+2){text-align:right} .dispatch th,.dispatch td{text-align:left}
table:not(.dispatch) td:nth-child(n+2){text-align:right} .foot td{font-weight:bold;border-top:2px solid #111}
.sign{gap:24px;break-inside:avoid} .sign span{flex:1;width:auto}
"""
# Typed on screen for one printout only; nothing here is saved.
DO_FIELDS = (("vehicle", "Vehicle / Truck No."), ("driver", "Driver Name / Phone"), ("cnic", "Driver CNIC"),
             ("address", "Delivery Address / Site"), ("remarks", "Dispatch Notes / Remarks"))
CNIC_PLACEHOLDER = "XXXXX-XXXXXXX-X"


def delivery_order_html(invoice_no: str, dispatch: dict | None = None) -> str:
    """The gate pass for one sale: goods and quantities only, with no prices, balances or source lots."""
    lines = query("SELECT * FROM sales WHERE invoice_no=? AND is_void=0 ORDER BY line_no, id", (invoice_no,))
    require(lines, "This sale is voided or missing, so it has no delivery order.")
    head, goods = lines[0], {}
    for d in lines:  # one row per grade and bag size, however many lots the bags came from
        row = goods.setdefault((d["polymer_type"], d["bag_weight_kg"]), [0.0, 0.0])
        row[0] += d["bags_sold"]
        row[1] += d["total_weight_kg"]
    rows = [[name, fmt(bags), fmt(size), fmt(kg)] for (name, size), (bags, kg) in goods.items()]
    foot = ["Total Bags / Total Net Weight (kg)", fmt(sum(b for b, _ in goods.values())), "",
            fmt(sum(kg for _, kg in goods.values()))]
    dispatch = dispatch or {}
    cells = []
    for key, label in DO_FIELDS:
        value = html.escape((dispatch.get(key) or "").strip())
        if not value and key == "cnic":
            value = f'<span class="hint">{CNIC_PLACEHOLDER}</span>'
        cells.append(f"<tr><th>{html.escape(label)}</th><td>{value}</td></tr>")
    # The number comes from the sale's first saved line, so voiding one line does not renumber the order.
    first = one("SELECT MIN(id) AS id FROM sales WHERE invoice_no=?", (invoice_no,))["id"]
    return document_html("DELIVERY ORDER (DO)", f"DO-{first}", head["created_at"][:10], head["customer"], "",
                         ["Polymer / Grade", "Bags", "Bag Weight (kg)", "Total Weight (kg)"], rows, [],
                         [f"Sale / Invoice Ref: {invoice_no}"], party_label="Customer", date_label="Issue Date",
                         details=f'<table class="dispatch">{"".join(cells)}</table>', foot=foot,
                         signatures=("Prepared / Issued By", "Driver / Transporter",
                                     "Received By (Stamp & Signature)"), css=DO_CSS)


def receipt_html(payment_id: int) -> str:
    p = one("SELECT * FROM payments WHERE id=? AND is_void=0", (payment_id,))
    require(p, "Payment not found.")
    received = p["direction"] == "Received"
    lots, against = lot_map(), []
    kind, ref = p["reference_type"], p["reference_id"]
    if kind == "sale":
        deal = one("SELECT invoice_no FROM sales WHERE id=?", (ref,))
        sold = query("SELECT purchase_id FROM sales WHERE invoice_no=? AND is_void=0", (deal["invoice_no"],))
        names = dict.fromkeys(lot_reference(lots.get(d["purchase_id"])) for d in sold)
        against = [f"Invoice {deal['invoice_no']}", *names]
    elif kind == "purchase":
        against = [lot_reference(lots.get(ref))]
    elif kind in ("sale_return", "purchase_return"):
        r = one("SELECT * FROM returns WHERE id=?", (ref,))
        against = [f"Return {r['return_no']}", lot_reference(lots.get(r["purchase_id"]))]
    description = "; ".join(against) or PARTNER_TYPES.get(p["partner_type"], "Payment on account")
    if p["partner_type"] == "payout":
        description += f" — {split_text(p)}"
    adjusted = is_adjustment(p)
    number = f"{'ADJ' if adjusted else 'RC' if received else 'PV'}-{p['id']}"
    title = "LEDGER ADJUSTMENT" if adjusted else "PAYMENT RECEIPT" if received else "PAYMENT VOUCHER"
    total = "Amount adjusted (PKR)" if adjusted else "Amount received (PKR)" if received else "Amount paid (PKR)"
    notes = [f"Method: {p['method']}", f"Cheque No.: {p['cheque_no']}" if p["cheque_no"] else "",
             f"Reference No.: {p['reference_no']}" if p["reference_no"] else "",
             f"Notes: {p['notes']}" if p["notes"] else ""]
    return document_html(title, number, p["created_at"],
                         p["party_name"], party_row(p["party_id"]).get("phone"), ["Against", "Amount (PKR)"],
                         [[description, money(p["amount"])]],
                         [(total, money(p["amount"]))], notes)


# =====================================================================
# Excel export
# =====================================================================
def write_inventory(book, totals: list[dict], rows: list[dict]) -> None:
    """Per-polymer totals on top, then each container / local purchase (oldest first) with its lots indented."""
    ws = book.create_sheet("Inventory")
    groups: dict = {}
    for r in rows:
        groups.setdefault(r["_group"], []).append(r)
    heads = {h["Source ID"]: h for h in inventory_tree(rows) if not h.get("_child")}
    columns = ["Source ID", "Container_ID", "Local_Purchase_ID"]
    columns += [k for k in (rows[0] if rows else {}) if not k.startswith("_") and k != "Source ID"]

    def add(values, bold=False, indent=False):
        ws.append([ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v for v in values])
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            elif isinstance(cell.value, (int, float)):
                cell.number_format = "#,##0.00"
            cell.font = Font(bold=bold)
        if indent:
            ws.cell(ws.max_row, 1).alignment = Alignment(indent=2)

    add(["Totals by polymer"], bold=True)
    total_columns = list(totals[0]) if totals else ["Polymer", "Total Bags", "Active Lots", "Total Value (PKR)"]
    add(total_columns, bold=True)
    for t in totals:
        add([t[k] for k in total_columns])
    add([])
    add(["Lot by lot at the end of the period (bold rows are the totals of the lots under them)"], bold=True)
    add(columns, bold=True)
    for lines in groups.values():
        head = heads[lines[0]["_source"]] | lines[0]["_ids"]
        add([head.get(k) for k in columns], bold=True)
        for r in lines:
            child = r | r["_ids"] | {"Source ID": INDENT.strip()}
            add([child.get(k) for k in columns], indent=True)
    for i in range(1, max(len(columns), 4) + 1):
        ws.column_dimensions[get_column_letter(i)].width = 30 if i == 1 else 18


def write_header(ws, lines: list[tuple], first_row: int = 1) -> None:
    for i, (label, value) in enumerate(lines, start=first_row):
        for column, item in enumerate((label, value), start=1):
            cell = ws.cell(i, column, ILLEGAL_CHARACTERS_RE.sub("", item) if isinstance(item, str) else item)
            if isinstance(item, str):
                cell.data_type = "s"
            elif isinstance(item, float):
                cell.number_format = "#,##0.00"
            cell.font = Font(bold=column == 1)


def excel_bytes(sheets: dict, headers: dict | None = None, more=None) -> bytes:
    buf = io.BytesIO()
    with pd.ExcelWriter(buf, engine="openpyxl") as writer:
        for name, rows in sheets.items():
            if name == "Summary" and isinstance(rows, tuple):
                write_summary(writer.book, *rows)
                continue
            block_ = (headers or {}).get(name)
            skip = len(block_) + 1 if block_ else 0  # header lines plus a blank row
            if name == "Inventory" and isinstance(rows, tuple):
                write_inventory(writer.book, *rows)
                if block_:
                    ws = writer.book["Inventory"]
                    ws.insert_rows(1, skip)
                    write_header(ws, block_)
                continue
            clean = [{k: ILLEGAL_CHARACTERS_RE.sub("", v) if isinstance(v, str) else v
                      for k, v in r.items() if not k.startswith("_")} for r in rows]
            df = pd.DataFrame(clean) if clean else pd.DataFrame({"No records": []})
            title = name[:31]
            df.to_excel(writer, sheet_name=title, index=False, startrow=skip)
            ws = writer.sheets[title]
            ws.freeze_panes = f"A{skip + 2}"
            if block_:
                write_header(ws, block_)
            for i, r in enumerate(rows):
                if r.get("_bold"):
                    for cell in ws[skip + 2 + i]:
                        cell.font = Font(bold=True)
            for cell in ws[skip + 1]:
                cell.font = Font(bold=True)
                cell.alignment = Alignment(wrap_text=True, vertical="top")
            for i, column in enumerate(df.columns, start=1):
                width = max([len(str(column))] + [len(str(v)) for v in df[column].head(200)])
                if block_ and i <= 2:
                    width = max([width] + [min(len(str(line[i - 1])), 42) for line in block_])
                ws.column_dimensions[get_column_letter(i)].width = min(max(width + 3, 12), 45)
            for row in ws.iter_rows(min_row=skip + 2):
                for cell in row:
                    if isinstance(cell.value, str):
                        cell.data_type = "s"  # typed text is never treated as a formula
                    elif isinstance(cell.value, (int, float)):
                        cell.number_format = "#,##0.00"
                        if df.columns[cell.column - 1] in ("id", "No.") or str(df.columns[cell.column - 1]).endswith("_id"):
                            cell.number_format = "0"
        if more:  # further sheets, written straight into the workbook
            more(writer.book)
    return buf.getvalue()


def export_tables() -> dict[str, list[dict]]:
    """Raw records with Container_ID / Local_Purchase_ID in place of the internal group number."""
    lots = lot_map()
    boxes = {b["id"]: {"code": b["container_code"], "kind": b["kind"]} for b in query("SELECT * FROM containers")}
    table = lambda t: query(f"SELECT * FROM {t} ORDER BY created_at, id")

    def tagged(rows, source):
        return [source_ids(source(r)) | {k: v for k, v in r.items() if k != "container_id"} for r in rows]

    sales = table("sales")
    parts: dict[tuple, list[int]] = {}
    for r in sales:
        if not r["is_void"]:
            parts.setdefault((r["invoice_no"], r["line_no"]), []).append(r["id"])

    def split_text(r):
        ids = parts.get((r["invoice_no"], r["line_no"]), [])
        return f"Split {ids.index(r['id']) + 1} of {len(ids)}" if len(ids) > 1 and r["id"] in ids else None

    sales = [{"Invoice_No": r["invoice_no"], "Invoice_Line": r["line_no"], "Split": split_text(r)} |
             {k: v for k, v in r.items() if k not in ("invoice_no", "line_no")} for r in sales]
    return {
        "Containers": [r for r in table("containers") if r["kind"] == "container"],
        "Local_Purchases": [r for r in table("containers") if r["kind"] == "local"],
        "Purchases": tagged(table("purchases"), lambda r: boxes.get(r["container_id"])),
        "Duty_And_Freight": tagged(table("import_charges"),
                                   lambda r: boxes.get(r["container_id"]) or lots.get(r["purchase_id"])),
        "Sales": tagged(sales, lambda r: lots.get(r["purchase_id"])),
        "Wastages": tagged(table("wastages"), lambda r: lots.get(r["purchase_id"])),
        "Returns": tagged(table("returns"), lambda r: lots.get(r["purchase_id"])),
    }


# ---------- period reports ----------
def period(kind: str, year: int, month: int | None = None, start: date | None = None,
           end: date | None = None) -> tuple[str, str, str, str]:
    """(first day, last day, label shown in the workbook, file name stamp)."""
    if kind == "Monthly":
        first = date(year, month, 1)
        last = date(year + month // 12, month % 12 + 1, 1) - timedelta(days=1)
        return first.isoformat(), last.isoformat(), f"Monthly: {first:%b %Y}", f"Monthly_{first:%b-%Y}"
    if kind == "Year-to-Date":
        return f"{year}-01-01", f"{year}-12-31", f"YTD: {year}", f"YTD_{year}"
    require(start and end, "Pick both a Start Date and an End Date.")
    require(start <= end, "The Start Date is after the End Date.")
    a, b = start.isoformat(), end.isoformat()
    return a, b, f"Custom: {a} to {b}", f"Custom_{a}_to_{b}"


def write_summary(book, label: str, start: str, end: str, full: bool) -> None:
    ws = book.create_sheet("Summary")

    def add(values, bold=False):
        ws.append(values)
        for cell in ws[ws.max_row]:
            if isinstance(cell.value, str):
                cell.data_type = "s"
            elif isinstance(cell.value, float):
                cell.number_format = "#,##0.00"
            cell.font = Font(bold=bold)

    add(["Report Period", label], bold=True)
    add(["From", start])
    add(["To", end])
    add(["Generated", now_ts()[:16]])
    if full:
        add([])
        add(["Balances", f"Opening (end of {day_before(start)})", f"Closing (end of {end})"], bold=True)
        opening, closing = positions(day_before(start)), positions(end)
        for key, text in (("lots", "Active inventory lots"), ("bags", "Stock (bags)"), ("stock", "Stock value (PKR)"),
                          ("in_transit", "Goods in transit, not in stock (PKR)"),
                          ("receivable", "To Receive (PKR)"), ("payable", "To Pay (PKR)"),
                          ("cash", "Cash & bank (PKR)"), ("later_charges", "Charges paid later on this stock (PKR)"),
                          ("net_worth", "Net worth estimate (PKR)")):
            add([text, float(opening[key]), float(closing[key])])
        add([])
        add(["Activity in the period", "Amount"], bold=True)
        for key, value in activity(start, end).items():
            add([key, float(value)])
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 30
    ws.column_dimensions["C"].width = 30


def _inventory_sheet(start: str, end: str) -> tuple:
    opening = {t["Polymer"]: t for t in polymer_totals(inventory_rows(day_before(start)))}
    rows = inventory_rows(end)
    totals = [{"Polymer": t["Polymer"], "Opening Bags": opening[t["Polymer"]]["Total Bags"],
               "Opening Value (PKR)": opening[t["Polymer"]]["Total Value (PKR)"], "Total Bags": t["Total Bags"],
               "Active Lots": t["Active Lots"], "Total Value (PKR)": t["Total Value (PKR)"]}
              for t in polymer_totals(rows)]
    return totals, rows


def _records(name: str, start: str, end: str) -> list[dict]:
    """The sheets that are plain lists of records, oldest first."""
    if name in ("Payments", "Bank_Transactions", "Expenses"):
        rows = between(query(f"SELECT * FROM {name.lower()} ORDER BY created_at, id"), start, end)
        if name == "Payments":
            rows = [r | {"partner_type": PARTNER_TYPES.get(r["partner_type"], ""),
                         "capital_return": r["amount"] - (r["partner_profit"] or 0.0)
                         if r["partner_type"] == "payout" else None} for r in rows]
        return rows
    if name == "History":
        return between(query("SELECT * FROM audit_log ORDER BY created_at, id"), start, end)
    rows = between(export_tables()[name], start, end)
    if name == "Purchases":  # stock left at the end of the period, not today
        left = lot_kg_at(end)
        rows = [r | {"remaining_bags": left.get(r["id"], 0.0) / r["bag_weight_kg"] if not r["is_void"] else 0}
                for r in rows]
    return rows


def _sheet(name: str, start: str, end: str):
    if name == "Inventory":
        return _inventory_sheet(start, end)
    if name == "Profit_And_Loss":
        months = profit_and_loss(start, end)
        return months + ([pl_totals(months)] if months else [])
    if name in ("Parties", "All_Ledgers"):
        statement = [p for p in party_statement(start, end) if p["_active"] or abs(p["Balance"]) > 0.004
                     or abs(p["Opening"]) > 0.004]
        if name == "Parties":
            return [{k: v for k, v in p.items() if k != "id"} for p in statement]
        return [{"Party": p["Party"], **row} for p in statement for row in p["_rows"]]
    if name in ("Bank_Accounts", "Bank_Ledgers"):
        out = []
        ctx = deal_context()
        for a in query("SELECT * FROM bank_accounts ORDER BY account_name COLLATE NOCASE"):
            st_ = account_statement(a, start, end, ctx, details=name == "Bank_Ledgers")
            if name == "Bank_Accounts":
                out.append({"Account": a["account_name"], "Type": a["account_type"], "Currency": a["currency"],
                            "Opening": st_["opening"], "In": st_["in"], "Out": st_["out"],
                            "Opening / Reset Adjustment": round(st_["closing"] - st_["opening"] - st_["in"] + st_["out"], 2),
                            "Closing": st_["closing"]})
            else:
                out += [{**r, "Currency": a["currency"]} for r in st_["rows"] if not r.get("_child")]
        return out
    return _records(name, start, end)


# ---------- ledger sheets of the Full Summary workbook ----------
def make_safe_sheet_name(prefix: str, raw_name, used_names: set[str]) -> str:
    """A legal, unused Excel sheet name "<prefix>_<name>". `used_names` holds lower-case names already taken
    (Excel ignores case) and gains the one returned."""
    clean = ILLEGAL_CHARACTERS_RE.sub("", str(raw_name or ""))
    clean = " ".join(re.sub(r"[\\/?*\[\]:]", " ", clean).split())
    base = f"{prefix}_{clean or 'Unnamed'}"
    number = 1
    while True:
        suffix = f"_{number}" if number > 1 else ""
        name = base[:31 - len(suffix)].rstrip(" '") + suffix
        if name.lower() not in used_names:
            used_names.add(name.lower())
            return name
        number += 1


def table_sheet(book, name: str, header: list[tuple], columns: list[str], rows: list[list],
                totals: list | None = None):
    """A header block, a blank row, then a table with a frozen bold heading. Text is never read as a formula."""
    ws = book.create_sheet(name)

    def put(row, column, value, bold=False):
        if isinstance(value, str):
            value = ILLEGAL_CHARACTERS_RE.sub("", value)
        cell = ws.cell(row, column, value)
        if isinstance(value, str):
            cell.data_type = "s"
        elif isinstance(value, (int, float)):
            cell.number_format = "#,##0.00"
        cell.font = Font(bold=bold)
        return cell

    for i, (label, value) in enumerate(header, start=1):
        put(i, 1, label, True)
        put(i, 2, value)
    top = len(header) + 2 if header else 1
    for i, title in enumerate(columns, start=1):
        put(top, i, title, True).alignment = Alignment(wrap_text=True, vertical="top")
    for n, values in enumerate(rows, start=top + 1):
        for i, value in enumerate(values, start=1):
            put(n, i, value)
    if totals:
        for i, value in enumerate(totals, start=1):
            put(top + len(rows) + 1, i, value, True)
    ws.freeze_panes = f"A{top + 1}"
    shown = [columns, *rows[:300], totals or [], *[[a, b] for a, b in header]]
    for i in range(1, max(len(columns), 2) + 1):
        width = max(len(f"{v:,.2f}" if isinstance(v, float) else str(v))
                    for line in shown if len(line) >= i for v in [line[i - 1]] if v is not None) if shown else 0
        ws.column_dimensions[get_column_letter(i)].width = min(max(width + 3, 12), 45)
    return ws


def party_sheets(start: str, end: str) -> list[dict]:
    """Every party with a balance brought forward or an entry in the period, with its sheet contents."""
    traded = {table: {r["party_id"] for r in query(f"SELECT DISTINCT party_id FROM {table} WHERE is_void=0 "
                                                   "AND substr(created_at,1,10)<=?", (end,))}
              for table in ("sales", "purchases")}
    out = []
    for p in party_statement(start, end):
        entries = p["_rows"][1:]
        if not entries and abs(p["Opening"]) < 0.005:
            continue
        sells, buys = p["id"] in traded["sales"], p["id"] in traded["purchases"]
        partner = query("SELECT 1 FROM payments WHERE is_void=0 AND partner_type IS NOT NULL AND party_id=? "
                        "AND substr(created_at,1,10)<=? LIMIT 1", (p["id"], end))
        if not (sells or buys or partner):  # only opening balances or payments so far
            sells = any(r["Entry"] in ("Payment Received", "Opening (To Receive)") for r in entries) or p["Opening"] > 0
            buys = any(r["Entry"] in ("Payment Paid", "Opening (To Pay)") for r in entries) or p["Opening"] < 0
        role = "Both" if sells and buys else "Customer" if sells else "Supplier" if buys else "Partner"
        rows = [[start, None, "Brought forward", "Opening balance", None, None, p["Opening"], None]]
        debit = credit = 0.0
        for r in entries:
            up, down = max(r["Change"], 0.0), max(-r["Change"], 0.0)
            debit, credit = debit + up, credit + down
            rows.append([r["Date"], r["_ref"], r["Entry"], r["_text"], up or None, down or None, r["Balance"],
                         r["_account"]])
        out.append({"name": p["Party"], "profit_paid": p["Profit Share Paid (no payable change)"], "role": role, "opening": p["Opening"], "debit": debit, "credit": credit,
                    "closing": p["Balance"], "rows": rows})
    return out


MONEY_COLUMNS = ["Date", "Reference / ID", "Transaction Type", "Linked Party / Category", "Description",
                 "Inflow (PKR)", "Outflow (PKR)", "Running Balance (PKR)"]


def money_sheets(start: str, end: str) -> list[dict]:
    """Cash first, then every PKR bank / wallet account, with its rows for the period oldest first."""
    accounts = query("SELECT * FROM bank_accounts WHERE currency='PKR' "
                     "ORDER BY account_type<>'Cash', account_name COLLATE NOCASE")
    names = {a["id"]: a["account_name"] for a in query("SELECT id, account_name FROM bank_accounts")}
    txns = {t["id"]: t for t in query("SELECT * FROM bank_transactions WHERE is_void=0")}
    payments = {r["id"]: r for r in query("SELECT * FROM payments")}
    expenses = {r["id"]: r for r in query("SELECT * FROM expenses")}
    invoices = {r["id"]: r["invoice_no"] for r in query("SELECT id, invoice_no FROM sales")}
    boxes = {r["id"]: source_name(r["code"], r["kind"]) for r in query(LOT_SQL)}
    returns = {r["id"]: r["return_no"] for r in query("SELECT id, return_no FROM returns")}
    legs: dict[str, list] = {}
    for t in txns.values():
        if t["transfer_group_id"]:
            legs.setdefault(t["transfer_group_id"], []).append(t)

    def describe(t) -> list:
        """[reference, type, party or category, description] of one bank entry."""
        kind, ref, party, text = t["reference_type"], t["reference_id"], t["party_name"], t["notes"]
        number, label = f"TXN-{t['id']}", t["category"]
        if kind == "payment" and ref in payments:
            pay = payments[ref]
            deal, deal_id = pay["reference_type"], pay["reference_id"]
            number, label = f"PAY-{ref}", t["category"]
            if deal == "sale":
                number, label = f"{number} · {invoices.get(deal_id, '')}", "Sale Receipt"
            elif deal == "purchase":
                number, label = f"{number} · {boxes.get(deal_id, '')}", "Purchase Payment"
            elif deal:
                number = f"{number} · {returns.get(deal_id, '')}"
                label = "Refund (sales return)" if deal == "sale_return" else "Refund (purchase return)"
        elif kind == "sale":
            number, label = invoices.get(ref, number), "Sale Receipt"
        elif kind == "purchase":
            number, label = boxes.get(ref, number), "Purchase Payment"
        elif kind == "expense" and ref in expenses:
            e = expenses[ref]
            number, label = f"EXP-{ref}", "Expense"
            party = " · ".join(x for x in (e["category"], e["paid_to"]) if x)
            text = " · ".join(x for x in (e["title"], e["notes"]) if x)
        elif kind == "import_charge":
            number = f"CHG-{ref}"
        elif kind == "transfer":
            label = "Transfer In" if t["direction"] == "IN" else "Transfer Out"
            other = [names.get(x["account_id"]) for x in legs.get(t["transfer_group_id"], []) if x["id"] != t["id"]]
            party = (("From " if t["direction"] == "IN" else "To ") + str(other[0])) if other else None
        extra = [t["reference_no"] and f"Ref {t['reference_no']}", t["cheque_no"] and f"Chq {t['cheque_no']}"]
        return [" · ".join(x for x in (number, *extra) if x), label, party, text]

    out = []
    for a in accounts:
        st_ = account_statement(a, start, end, details=False, from_opening=True)
        if not a["is_active"] and len(st_["rows"]) < 2 and abs(st_["opening"]) < 0.005 and abs(st_["closing"]) < 0.005:
            continue
        rows = []
        for r in st_["rows"]:
            if r["No."] is None:  # brought forward, or a balance that was set
                label = r["Entry"] if r["Entry"] == "Brought forward" else "Balance Reset Checkpoint"
                text = r["Details"] if r["Entry"] != "Opening balance" else "Balance when the account was added"
                rows.append([r["Date"], None, label, None, text, None, None, r["Balance"]])
                continue
            rows.append([r["Date"], *describe(txns[r["No."]]), r["In"], r["Out"], r["Balance"]])
        adjustment = round(st_["closing"] - st_["opening"] - st_["in"] + st_["out"], 2) + 0.0
        opened = a["opening_balance_date"]
        out.append({"name": a["account_name"], "type": a["account_type"],
                    "since": "Since the first entry" if not opened or opened <= "1970-01-01" else opened,
                    "opening": st_["opening"], "in": st_["in"], "out": st_["out"], "adjustment": adjustment,
                    "closing": st_["closing"], "dropped": st_["dropped"], "rows": rows})
    return out


def write_ledger_sheets(book, start: str, end: str, label: str) -> None:
    """Sheet_Index, one sheet per party, one per PKR account, and every money entry in one sheet."""
    used = {name.lower() for name in book.sheetnames} | {"history", "sheet_index", "all_cash_bank_txns"}
    parties, accounts = party_sheets(start, end), money_sheets(start, end)
    for p in parties:
        p["sheet"] = make_safe_sheet_name("Ledger", p["name"], used)
    for a in accounts:
        a["sheet"] = make_safe_sheet_name("Acct", a["name"], used)
    period_text = f"{start} to {end}"

    index = [[p["name"], p["role"], p["opening"], p["debit"], p["credit"], p["closing"], p["sheet"]]
             for p in parties]
    index += [[a["name"], a["type"], a["opening"], a["in"], a["out"], a["closing"], a["sheet"]] for a in accounts]
    ws = table_sheet(book, "Sheet_Index", [("Report Period", label), ("Export Date Range", period_text),
                                           ("Parties listed", str(len(parties))), ("Accounts listed", str(len(accounts)))],
                     ["Party / Account", "Role / Type", "Opening (PKR)", "Debit / In (PKR)", "Credit / Out (PKR)",
                      "Closing (PKR)", "Open Sheet"], index)
    for row in ws.iter_rows(min_row=7, min_col=7, max_col=7):
        for cell in row:
            target = str(cell.value).replace("'", "''")
            cell.hyperlink = Hyperlink(ref=cell.coordinate, location=f"'{target}'!A1")
            cell.style = "Hyperlink"

    for p in parties:
        table_sheet(book, p["sheet"],
                    [("Party Name", p["name"]), ("Role", p["role"]), ("Export Date Range", period_text),
                     ("Opening Balance (PKR)", p["opening"]), ("Total Debits (PKR)", p["debit"]),
                     ("Total Credits (PKR)", p["credit"]), ("Closing Balance (PKR)", p["closing"]),
                     *([("Profit Share Paid, no payable change (PKR)", p["profit_paid"])] if p["profit_paid"] else []),
                     ("Sign", "+ they owe you, - you owe them")],
                    ["Date", "Reference / ID", "Type", "Description / Polymer Summary", "Debit (PKR)",
                     "Credit (PKR)", "Running Balance (PKR)", "Account Used"], p["rows"],
                    ["Total", None, None, None, p["debit"], p["credit"], p["closing"], None])

    combined = []
    for a in accounts:
        header = [("Account Name", a["name"]), ("Account Type", a["type"]), ("opening_balance_date", a["since"]),
                  ("Export Date Range", period_text), ("Opening Balance (PKR)", a["opening"]),
                  ("Total Inflows (PKR)", a["in"]), ("Total Outflows (PKR)", a["out"]),
                  ("Balance set / reset adjustments (PKR)", a["adjustment"]),
                  ("Closing Balance (PKR)", a["closing"])]
        if a["dropped"]:
            header.append(("Note", f"{a['dropped']} older entries dated before the opening date are not listed"))
        table_sheet(book, a["sheet"], header, MONEY_COLUMNS, a["rows"],
                    ["Total", None, None, None, None, a["in"], a["out"], a["closing"]])
        combined += [[r[0], a["name"], *r[1:]] for r in a["rows"] if r[2] != "Brought forward"]
    combined.sort(key=lambda r: r[0])  # stable: each account keeps its own order
    ws = table_sheet(book, "All_Cash_Bank_Txns", [],
                     ["Date", "Account", *MONEY_COLUMNS[1:-1], "Account Running Balance (PKR)"], combined)
    ws.auto_filter.ref = ws.dimensions


REPORT_SHEETS = ["Profit_And_Loss", "Inventory", "Containers", "Local_Purchases", "Purchases", "Duty_And_Freight",
                 "Sales", "Parties", "Payments", "All_Ledgers", "Bank_Accounts", "Bank_Transactions", "Bank_Ledgers",
                 "Expenses", "Wastages", "Returns", "History"]


def report_workbook(start: str, end: str, label: str, only: str | None = None, keep: dict | None = None) -> bytes:
    """Summary stamp plus every sheet, or just `only`. `keep` maps a column to the values to include,
    "_source" to Container / LP numbers and "_search" to the Expenses search text."""
    sheets = {"Summary": (label, start, end, only is None)}
    headers = {}
    for name in [only] if only else REPORT_SHEETS:
        rows = _sheet(name, start, end)
        for column, wanted in (keep or {}).items():
            if not wanted:
                continue
            if column == "_source":
                rows = [r for r in rows if row_source(name, r) in wanted]
            elif column == "_search":
                rows = [r for r in rows if matches_search(r, wanted)]
            else:
                rows = [r for r in rows if r.get(column) in wanted]
        sheets[name] = rows
        if name == "Inventory" and not only:
            sheets["Pending_Containers"] = pending_rows(in_transit_lines(end), end)
        if only:
            headers[name] = header_block(name, rows, start, end, label, keep or {})
    return excel_bytes(sheets, headers,
                       None if only else lambda book: write_ledger_sheets(book, start, end, label))


EXPENSE_SEARCH_FIELDS = ("title", "category", "paid_to", "reference_no", "notes", "extra_details", "account_name")


def matches_search(row: dict, text: str) -> bool:
    needle = text.strip().lower()
    return any(needle in str(row.get(f) or "").lower() for f in EXPENSE_SEARCH_FIELDS)


def row_source(sheet: str, row: dict) -> str:
    """The Source ID shown on screen for an exported purchase or sale row."""
    code = row.get("Container_ID") or row.get("Local_Purchase_ID")
    return code or ("Opening Stock" if sheet == "Purchases" or row.get("purchase_id") else "—")


FILTER_NAMES = {"_source": "Source ID", "_search": "Search", "polymer_type": "Polymer", "supplier": "Supplier",
                "customer": "Customer", "currency": "Currency", "Invoice_No": "Invoice", "category": "Category",
                "account_name": "Account", "Party": "Party"}


def header_block(sheet: str, rows: list[dict], start: str, end: str, label: str, keep: dict) -> list[tuple]:
    """Report Period, Opening Balance, Period Total and Closing Balance for a single-sheet export.
    Balances are the same figures as the full workbook's Summary, narrowed to the chosen party or account."""
    if isinstance(rows, tuple):  # Inventory: (polymer totals, lots)
        rows = rows[1]
    lines: list[tuple] = [("Report Period", label)]
    used = [f"{FILTER_NAMES.get(k, k)}: {v if isinstance(v, str) else ', '.join(map(str, v))}"
            for k, v in keep.items() if v and k != "Party"]
    if used:
        lines.append(("Screen filters", "; ".join(used)))
    if sheet == "History":
        return lines + [("Period Total (changes recorded)", len(rows))]
    live = [r for r in rows if not r.get("is_void")]
    add = lambda column: float(sum(r.get(column) or 0 for r in live))
    parties = keep.get("Party") or keep.get({"Sales": "customer", "Purchases": "supplier"}.get(sheet, ""))
    accounts = keep.get("account_name") if sheet == "Expenses" else None
    scope = ""

    if sheet in ("Parties", "All_Ledgers"):
        chosen = [p for p in party_statement(start, end) if not parties or p["Party"] in parties]
        name = f"{', '.join(parties)} balance" if parties else "Net party balance"
        opening, closing = sum(p["Opening"] for p in chosen), sum(p["Balance"] for p in chosen)
        total = ("net change", closing - opening)
        scope = "+ they owe you, − you owe them"
    else:
        key, name = {"Sales": ("receivable", "To Receive"), "Purchases": ("payable", "To Pay"),
                     "Containers": ("payable", "To Pay"), "Local_Purchases": ("payable", "To Pay"),
                     "Inventory": ("stock", "Stock value"), "Wastages": ("stock", "Stock value"),
                     "Returns": ("stock", "Stock value"), "Profit_And_Loss": ("net_worth", "Net worth estimate")
                     }.get(sheet, ("cash", "Cash & bank"))
        if parties and sheet in ("Sales", "Purchases"):
            chosen = [p for p in party_statement(start, end) if p["Party"] in parties]
            sign = 1 if sheet == "Sales" else -1
            opening = sign * sum(p["Opening"] for p in chosen)
            closing = sign * sum(p["Balance"] for p in chosen)
            name, scope = f"{name}, selected parties", ", ".join(parties)
        elif accounts:
            ids = {a["id"] for a in query("SELECT id, account_name FROM bank_accounts") if a["account_name"] in accounts}
            money = current_timelines()
            opening = sum(on_day(money[i], day_before(start)) for i in ids)
            closing = sum(on_day(money[i], end) for i in ids)
            name, scope = "Selected accounts", ", ".join(accounts)
        else:
            opening, closing = positions(day_before(start))[key], positions(end)[key]
            if used:
                scope = "whole business; the row filters narrow the rows and Period Total only"

        if sheet == "Sales":
            total = ("sales value", add("total_sale"))
        elif sheet == "Purchases":
            total = ("goods cost", add("base_total_cost"))
        elif sheet in ("Containers", "Local_Purchases"):
            ids = {r["id"] for r in live}
            total = ("goods cost", float(sum(p["base_total_cost"] or 0 for p in between(
                query("SELECT * FROM purchases WHERE is_void=0"), start, end) if p["container_id"] in ids)))
        elif sheet == "Payments":
            adjusted = [r for r in live if r["method"] == ADJUSTMENT]
            paid = lambda way: float(sum(r["amount"] for r in live if r["direction"] == way and r not in adjusted))
            if adjusted:
                lines.append(("Ledger adjustments, no cash", float(sum(r["amount"] for r in adjusted))))
            lines += [("Received in period", paid("Received")), ("Paid in period", paid("Paid"))]
            total = ("received − paid", paid("Received") - paid("Paid"))
        elif sheet == "Expenses":
            total = ("expenses", add("amount"))
        elif sheet == "Bank_Transactions":
            pkr = {a["id"] for a in query("SELECT id FROM bank_accounts WHERE currency='PKR'")}
            total = ("money in − out", float(sum(signed_amount(r) for r in live if r["account_id"] in pkr)))
        elif sheet in ("Bank_Accounts", "Bank_Ledgers"):
            total = ("money in − out", float(sum((r.get("In") or 0) - (r.get("Out") or 0)
                                                 for r in rows if r.get("Currency") == "PKR")))
        elif sheet == "Duty_And_Freight":
            total = ("charges", add("amount_pkr"))
        elif sheet == "Wastages":
            total = ("wastage loss", add("loss_pkr"))
        elif sheet == "Returns":
            total = ("return value", add("amount"))
        elif sheet == "Profit_And_Loss":
            total = ("net operating profit",
                     float(sum(r["Net Profit (Our Share)"] for r in rows if r["Month"] != "TOTAL")))
        else:  # Inventory
            total = ("net change in stock value", closing - opening)
    lines += [(f"Opening Balance: {name} (PKR)", float(opening)),
              (f"Period Total: {total[0]} (PKR)", float(total[1])),
              (f"Closing Balance: {name} (PKR)", float(closing))]
    if scope:
        lines.append(("Balance covers", scope))
    return lines


# =====================================================================
# Formatting and UI building blocks
# =====================================================================
def fmt(value, decimals: int = 2) -> str:
    """1,000  ·  14,444,444.50  ·  — for nothing."""
    if value is None or (isinstance(value, float) and math.isnan(value)):
        return "—"
    value = round(float(value), decimals) + 0.0  # +0.0 removes "-0"
    if value == int(value):
        return f"{int(value):,}"
    return f"{value:,.{decimals}f}"


PLAIN_NUMBER_COLUMNS = {"No.", "id"}
RATE_COLUMNS = {"FX Rate", "Foreign Rate/kg"}
TABLE_PX = 960  # usable width beside the sidebar on a 1366px laptop
ROW_PX = 35
pd.set_option("styler.render.max_elements", 5_000_000)


def cell_text(column: str, value) -> str:
    if value is None or value == "" or (isinstance(value, float) and math.isnan(value)):
        return "—"
    if isinstance(value, bool):
        return "Yes" if value else "No"
    if isinstance(value, (int, float)):
        if column in PLAIN_NUMBER_COLUMNS:
            return str(int(value))
        if column in RATE_COLUMNS:  # up to 4 decimals, at least 2 when not whole
            return re.sub(r"(\.\d\d\d*?)0+$", r"\1", fmt(value, 4))
        return fmt(value)
    text = str(value)
    if re.fullmatch(r"\d{4}-\d{2}-\d{2} \d{2}:\d{2}(:\d{2})?", text):
        return text[:16]
    return text


def is_number_column(rows: list[dict], column: str) -> bool:
    values = [r.get(column) for r in rows if r.get(column) not in (None, "")]
    return bool(values) and all(isinstance(v, (int, float)) and not isinstance(v, bool) for v in values)


def column_groups(rows: list[dict], columns: list[str]) -> list[list[str]]:
    """Split a wide table into blocks that each fit the screen, so nothing scrolls sideways."""
    def width(c):
        longest = max([len(c)] + [len(cell_text(c, r.get(c))) for r in rows])
        return min(max(longest * 8.2 + 20, 50), 230)  # room for bold text

    widths = {c: width(c) for c in columns}
    if sum(widths.values()) <= TABLE_PX:
        return [columns]
    keys = columns[:2]  # repeated in every block to identify the row
    base = sum(widths[c] for c in keys)
    groups, current, used = [], list(keys), base
    for c in columns[2:]:
        if used + widths[c] > TABLE_PX and len(current) > len(keys):
            groups.append(current)
            current, used = list(keys), base
        current.append(c)
        used += widths[c]
    groups.append(current)
    return groups


def draw_dataframe(rows: list[dict], columns: list[str], loss_column: str | None) -> None:
    numeric = {c for c in columns if is_number_column(rows, c)}
    data = {}
    for c in columns:
        if c in numeric:
            data[c] = pd.Series([r.get(c) for r in rows], dtype="float64")
        else:
            data[c] = pd.Series([None if r.get(c) in (None, "") else cell_text(c, r.get(c)) for r in rows],
                                dtype="object")
    frame = pd.DataFrame(data)
    extra = is_extra_theme(st.session_state.get("theme", SYSTEM_THEME))
    toned = [c for c in numeric if extra and c in PROFIT_FIGURES | LOSS_FIGURES | MONEY_IN | MONEY_OUT]

    def shown(column, value):
        arrow = {"up": "▲ ", "down": "▼ "}.get(tone(column, value), "") if column in toned else ""
        return arrow + cell_text(column, value)

    styled = frame.style.format({c: (lambda v, c=c: shown(c, v)) for c in numeric}, na_rep="—")
    if loss_column in numeric:
        colour = current_palette()["loss"]
        styled = styled.map(lambda v: f"color: {colour}; font-weight: 700" if v < 0 else "",
                            subset=[loss_column])
    children = [bool(r.get("_child")) for r in rows]
    muted = current_palette()["muted"]
    styled = styled.apply(
        lambda row: [f"color: {muted}; font-weight: 400" if children[row.name] else "font-weight: 700"] * len(row),
        axis=1)
    if toned:  # applied last, so it wins over the row colour; child rows keep their lighter weight
        palette = current_palette()
        colours = {"up": palette["gain"], "down": palette["loss"], "flat": palette["muted"]}

        def paint(column):
            found = [tone(column.name, v) for v in column]
            return [f"color: {colours[t]}; font-weight: {400 if child else 700}" if t else ""
                    for t, child in zip(found, children)]

        styled = styled.apply(paint, subset=toned, axis=0)
    settings = {
        c: (st.column_config.NumberColumn(c, alignment="right") if c in numeric
            else st.column_config.TextColumn(c, alignment="left"))
        for c in columns
    }
    st.dataframe(styled, hide_index=True, width="stretch", column_config=settings, placeholder="—",
                 row_height=ROW_PX, height=(min(len(frame), 10) + 1) * ROW_PX + 3)  # 10-row cap


# ---------- one-piece table for balances (never split into parts) ----------
BALANCE_MARKS = ("Brought forward", "Opening balance", "Balance set")
UNLABELLED = {"Account", "Entry", "Details", "Type", "Currency"}  # sub-lines that need no "Name:" in front


def sub_line(column: str, value) -> str:
    if value is None or value == "" or value == "—":
        return ""
    if column == "Set On" and str(value).startswith(CASH_START[:4]):
        value = "from the start"
    text = cell_text(column, value)
    return text if column in UNLABELLED else f"{column}: {text}"


def stacked_table_html(rows: list[dict], columns: list[str], stack: dict[str, str]) -> str:
    """An HTML table in which each column named in `stack` is written under its host column, so every figure
    fits one table. The last column (the balance) stays in view if a narrow phone has to scroll sideways."""
    esc = html.escape
    extra = is_extra_theme(st.session_state.get("theme", SYSTEM_THEME))
    shown = [c for c in columns if stack.get(c) not in columns]
    numeric = {c for c in shown if is_number_column(rows, c)}
    head = "".join(f'<th class="{"num" if c in numeric else ""}">{esc(c)}</th>' for c in shown)
    body = []
    for r in rows:
        kinds = ["child"] if r.get("_child") else ["mark"] if r.get("Entry") in BALANCE_MARKS else []
        cells = []
        for c in shown:
            value, names, under = r.get(c), [], []
            if c in numeric:
                names.append("num")
                if c == "Balance" and isinstance(value, (int, float)) and value < -0.004:
                    names.append("loss")  # overdrawn
                if extra and (found := tone(c, value)):
                    names.append(f"pl-{found}")
            text = cell_text(c, value)
            if c in stack.values():
                names.append("host")  # carries the sub-lines, so it keeps a readable width
            if c == "Date":
                names.append("date")
                if value == INDENT:
                    text = INDENT.strip()
                elif len(text) == 16:  # date on top, time underneath
                    text, under = text[:10], [text[11:]]
            under += [line for other in columns if stack.get(other) == c if (line := sub_line(other, r.get(other)))]
            subs = "".join(f"<small>{esc(line)}</small>" for line in under)
            cells.append(f'<td class="{" ".join(names)}"><span>{esc(text)}</span>{subs}</td>')
        body.append(f'<tr class="{" ".join(kinds)}">{"".join(cells)}</tr>')
    return (f'<div class="fit-wrap"><table class="fit"><thead><tr>{head}</tr></thead>'
            f'<tbody>{"".join(body)}</tbody></table></div>')


def render_fit_table(rows: list[dict], key: str, compact: list[str] | None = None,
                     loss_column: str | None = None, empty: str = "Nothing to show yet.",
                     stack: dict[str, str] | None = None) -> None:
    """The one table used everywhere: full width, no index, 10-row cap, Compact/Full, Table/Cards."""
    if not rows:
        st.caption(empty)
        return
    columns = [c for c in rows[0] if not c.startswith("_")]
    left, right, _ = st.columns([1.3, 1.3, 3])
    view = left.radio("View", ["Table", "Cards"], horizontal=True, key=f"{key}_view",
                      label_visibility="collapsed")
    if compact and len(compact) < len(columns):
        mode = right.radio("Columns", ["Compact", "Full"], horizontal=True, key=f"{key}_cols",
                           label_visibility="collapsed")
        if mode == "Compact":
            columns = [c for c in compact if c in columns]

    if view == "Table" and stack:
        st.html(stacked_table_html(rows, columns, stack))
    elif view == "Table":
        groups = column_groups(rows, columns)
        for number, group in enumerate(groups, start=1):
            if len(groups) > 1:
                st.caption(f"Columns, part {number} of {len(groups)}")
            draw_dataframe(rows, group, loss_column)
    else:
        esc = html.escape

        extra = is_extra_theme(st.session_state.get("theme", SYSTEM_THEME))

        def classes(r, c):
            names = "loss" if c == loss_column and isinstance(r.get(c), (int, float)) and r[c] < 0 else ""
            if extra and (found := tone(c, r.get(c))):
                names = f"{names} pl-{found}".strip()
            return names

        cards = "".join(
            f'<div class="card{" child" if r.get("_child") else ""}">' + "".join(
                f'<div class="row"><span>{esc(c)}</span>'
                f'<b class="{classes(r, c)}">{esc(cell_text(c, r.get(c)))}</b></div>' for c in columns
            ) + "</div>" for r in rows)
        st.markdown(f'<div class="cards">{cards}</div>', unsafe_allow_html=True)
    records = sum(not r.get("_child") for r in rows)
    if len(rows) > 10:
        st.caption(f"{fmt(records)} records. Scroll inside the list to see more.")


def kpis(items: list[tuple[str, object]]) -> None:
    extra = is_extra_theme(st.session_state.get("theme", SYSTEM_THEME))

    def classes(label, v):
        names = "loss" if isinstance(v, (int, float)) and v < 0 else ""
        if extra and (found := tone(label, v)):
            names = f"{names} pl-{found}".strip()
        return names

    boxes = "".join(
        f'<div class="kpi"><span>{html.escape(label)}</span>'
        f'<b class="{classes(label, v)}">'
        f'{html.escape(v if isinstance(v, str) else fmt(v))}</b></div>' for label, v in items)
    st.markdown(f'<div class="kpis">{boxes}</div>', unsafe_allow_html=True)


# ---------- form state ----------
def K(form: str, field: str) -> str:
    """Widget key that changes after a successful save, which clears the form."""
    return f"{form}__{st.session_state.get('ver_' + form, 0)}__{field}"


def clear_form(form: str) -> None:
    st.session_state["ver_" + form] = st.session_state.get("ver_" + form, 0) + 1


def finish(form: str, result, success: str) -> None:
    st.session_state["flash"] = success.replace("{result}", str(result))
    clear_form(form)
    st.rerun()


def watch(name: str, *refs) -> None:
    """Remember the version of the rows a form is showing, from the moment it is first shown.
    A form that was not on screen in the last run is being opened afresh."""
    slot, run = f"seen_{name}", st.session_state.get("run", 0)
    seen = st.session_state.get(slot)
    if not seen or seen["refs"] != refs or seen["run"] < run - 1:
        conn = connect()
        try:
            seen = {"refs": refs, "version": fingerprint(conn, refs)}
        finally:
            conn.close()
    st.session_state[slot] = seen | {"run": run}


def run_watched(name: str, fn):
    """Run a save, refusing it if the rows watched under `name` have changed."""
    seen = st.session_state.get(f"seen_{name}")
    token = EXPECTED.set((seen["refs"], seen["version"]) if seen else None)
    notes: list[str] = []
    noted = NOTICES.set(notes)
    try:
        result = fn()
    finally:
        EXPECTED.reset(token)
        NOTICES.reset(noted)
    st.session_state["notices"] = notes
    st.session_state.pop(f"seen_{name}", None)
    return result


def reload_stale(form: str, name: str) -> None:
    """Show the message and reopen the form with what is saved now."""
    st.session_state.pop(f"seen_{name}", None)
    st.session_state["stale"] = STALE_MESSAGE
    clear_form(form)
    st.rerun()


@st.dialog("Please confirm")
def confirm_box(form: str, fn, success: str, pending: dict, watched: str | None = None) -> None:
    """One warning at a time. What has been accepted so far is kept in `pending`."""
    ask = pending["ask"]
    if isinstance(ask, Overdraft):
        for a in ask.shortfalls:
            label = "Cash account" if a["kind"] == "Cash" else a["kind"]
            st.warning(f"{a['name']} ({label}) on {a['date']}: {a['currency']} {fmt(a['before'])} before, "
                       f"**{a['currency']} {fmt(a['after'])}** after this change.")
        agreed = st.checkbox("I confirm this balance may go below zero",
                             key=f"overdraft_{form}_{sorted(signature(ask.shortfalls))}")
        button = "Save anyway"
    else:
        for message in ask.messages:
            st.warning(message)
        agreed = st.checkbox(ask.checkbox, key=f"confirm_{form}_{ask.token}")
        button = ask.button
    if not st.button(button, type="primary", disabled=not agreed):
        st.caption("Close this box to go back. Nothing has been saved.")
        return
    if lock_hash() and st.session_state.get("unlocked") != lock_hash():
        st.error("The app is locked. Nothing was saved. Reload the page and enter the PIN.")
        return
    short, accepted = pending.get("short", frozenset()), pending.get("accepted", frozenset())
    if isinstance(ask, Overdraft):
        short = signature(ask.shortfalls)
    else:
        accepted = accepted | {ask.token}
    tokens = (OVERDRAFT_OK.set(short), CONFIRMED.set(accepted))
    try:
        result = run_watched(watched or form, fn)
    except StaleRecord:
        reload_stale(form, watched or form)
    except (Overdraft, NeedsConfirmation) as exc:  # another warning, or figures moved since this one
        pending.update(ask=exc, short=short, accepted=accepted)
        st.rerun(scope="fragment")
    except (ValueError, sqlite3.Error) as exc:
        st.error(f"Could not save. Nothing was changed. ({exc})")
        return
    finally:
        OVERDRAFT_OK.reset(tokens[0])
        CONFIRMED.reset(tokens[1])
    finish(form, result, success)


def act(form: str, fn, success: str, watched: str | None = None) -> None:
    try:
        result = run_watched(watched or form, fn)
    except StaleRecord:
        reload_stale(form, watched or form)
    except (Overdraft, NeedsConfirmation) as exc:
        st.session_state["failed"] = True  # no automatic refresh: it would close the box
        confirm_box(form, fn, success, {"ask": exc}, watched)
        return
    except ValueError as exc:
        st.session_state["failed"] = True
        st.error(str(exc))
        return
    except sqlite3.Error as exc:
        st.session_state["failed"] = True
        st.error(f"Could not save. Nothing was changed. ({exc})")
        return
    finish(form, result, success)


def parse_number(text: str) -> float | None:
    try:
        value = float(str(text).replace(",", "").strip())
    except ValueError:
        return None
    return value if math.isfinite(value) else None


def _reformat(key: str) -> None:
    value = parse_number(st.session_state.get(key, ""))
    if value is not None:
        st.session_state[key] = fmt(value, 4)


def comma_number_input(label: str, key: str, value: float | None = None,
                       allow_negative: bool = False, help: str | None = None, then=None) -> float | None:
    """Number box that shows thousands separators. Returns None while empty or invalid."""
    if key not in st.session_state:
        st.session_state[key] = "" if value is None else fmt(value, 4)
    def changed():
        _reformat(key)
        if then:
            then()

    text = st.text_input(label, key=key, on_change=changed, help=help, placeholder="0")
    if not text.strip():
        return None
    number = parse_number(text)
    if number is None:
        st.caption(f"⚠ '{text}' is not a number.")
        return None
    if number < 0 and not allow_negative:
        st.caption("⚠ Negative numbers are not allowed here.")
        return None
    return number


def when_input(form: str, current: str | None = None) -> str:
    """Date and time of an entry. Left untouched, a new entry is stamped at the moment of saving."""
    start = datetime.strptime(current, TS_FORMAT) if current else datetime.now()
    d_key, t_key = K(form, "date"), K(form, "time")
    a, b = st.columns(2)
    day = a.date_input("Date", value=start.date(), key=d_key, max_value=date(today().year, 12, 31),
                       min_value=min(date(today().year - 1, 1, 1), start.date()))
    clock = b.text_input("Time (HH:MM)", key=t_key,
                         value=start.strftime("%H:%M") if current else "", placeholder="now")
    if day > today():
        st.error("The date cannot be after today.")
    if current:
        if day == start.date() and clock == start.strftime("%H:%M"):
            return current
    elif not clock.strip() and day == date.today():
        return now_ts()
    try:
        parsed = datetime.strptime(clock.strip(), "%H:%M").time() if clock.strip() else (
            datetime.now().time() if day == date.today() else time(12, 0))
    except ValueError:
        st.warning("Time should look like 14:30. Using the current time.")
        parsed = datetime.now().time()
    return datetime.combine(day, parsed.replace(microsecond=0)).strftime(TS_FORMAT)


def pick(label: str, options: list[tuple[int, str]], key: str, current=None, optional=True):
    """Selectbox over (id, name) pairs; returns the id or None."""
    ids = [i for i, _ in options]
    names = dict(options)
    if optional:
        ids = [None, *ids]
    index = ids.index(current) if current in ids else (0 if optional else None)
    return st.selectbox(label, ids, index=index, key=key,
                        format_func=lambda i: NONE if i is None else names.get(i, str(i)),
                        placeholder="Choose…")


def parties_options():
    return [(p["id"], p["name"]) for p in query("SELECT id, name FROM parties ORDER BY name COLLATE NOCASE")]


def opening_supplier_pick(form: str, current=None):
    """Opening Stock's Supplier box: Local or Import (plain labels, never parties) or a named supplier."""
    options = [(n, n) for n in ORIGIN_SUPPLIERS]
    options += [(i, n) for i, n in parties_options() if n.title() not in ORIGIN_SUPPLIERS]
    chosen = pick("Supplier", options, K(form, "party"), current, optional=False)
    with st.popover("Quick add supplier"):
        quick_party_form(f"{form}_newparty")
    return chosen


def polymer_options():
    return [(p["id"], p["polymer_type"]) for p in
            query("SELECT id, polymer_type FROM polymers ORDER BY polymer_type COLLATE NOCASE")]


def account_options(current=None, pkr_only=True):
    return [(a["id"], f"{a['account_name']} ({a['currency']})")
            for a in query("SELECT * FROM bank_accounts ORDER BY account_name COLLATE NOCASE")
            if (a["is_active"] or a["id"] == current) and (not pkr_only or a["currency"] == "PKR")]


def index_of(options: list, value) -> int:
    return options.index(value) if value in options else 0


def default_cash_id() -> int | None:
    """Same account cash_id() would use, without creating one."""
    row = one("SELECT id FROM bank_accounts WHERE account_type='Cash' AND currency='PKR' "
              "ORDER BY is_active DESC, id")
    return row["id"] if row else None


def account_pick(label: str, form: str, method: str, saved=None) -> int | None:
    """Account box for one payment method. Cash starts on the Cash account; others start empty."""
    cash_ids = {a["id"] for a in query("SELECT id FROM bank_accounts WHERE account_type='Cash'")}
    options = account_options(saved)
    if method in BANK_METHODS:
        options = [o for o in options if o[0] not in cash_ids]
    if method == "Cash":
        options.sort(key=lambda o: o[0] not in cash_ids)
        saved = saved or default_cash_id()
    return pick(label, options, K(form, f"account_{method}"), saved, optional=False)


def party_pick(label: str, form: str, current=None) -> int | None:
    """Required party box with Quick Add underneath."""
    party_id = pick(label, parties_options(), K(form, "party"), current, optional=False)
    with st.popover(f"Quick add {label.lower()}"):
        quick_party_form(f"{form}_newparty")
    return party_id


# =====================================================================
# Entry forms (used for both new entries and edits)
# =====================================================================
def settlement_inputs(form: str, row: dict, buying: bool,
                      chosen: str | None = None) -> tuple[str, int | None, str | None]:
    """Payment method plus its account. Returns (method, account_id, problem)."""
    current = row.get("payment_method")
    method = chosen or st.selectbox("Payment Method", DEAL_METHODS, index=index_of(DEAL_METHODS, current),
                                    key=K(form, "method"))
    saved = row.get("account_id") if current == method else None
    verb = "paid from" if buying else "received into"
    account_id, problem = None, None
    if method == CREDIT:
        st.caption("Nothing moves through a bank now. The amount is added to the party's balance.")
        return method, None, None
    if method == "Cheque":
        cleared = st.checkbox("Cheque deposited / cleared now", value=bool(saved), key=K(form, "cleared"))
        if not cleared:
            st.caption("The amount stays on the party's balance. When it clears, edit this entry and tick "
                       "the box. Do not also record a separate payment.")
            return method, None, None
        account_id = account_pick(f"Bank Account {verb}", form, method, saved)
        if not account_id:
            problem = "Choose the bank account the cheque cleared through."
    else:
        account_id = account_pick(f"Account {verb}", form, method, saved)
        if not account_id:
            problem = f"Choose the account for this {method.lower()} entry."
    return method, account_id, problem


def ref_inputs(form: str, row: dict) -> dict:
    a, b = st.columns(2)
    cheque = a.text_input("Cheque No. (optional)", value=row.get("cheque_no") or "", key=K(form, "cheque_no"))
    ref = b.text_input("Reference / Receipt No. (optional)", value=row.get("reference_no") or "",
                       key=K(form, "reference_no"))
    return {"cheque_no": cheque.strip() or None, "reference_no": ref.strip() or None}


def save_button(label: str, form: str, problem: str | None) -> bool:
    if not st.button(label, key=K(form, "save"), type="primary"):
        return False
    if problem:
        st.error(problem)
        return False
    return True

def opening_stock_form(form: str, row: dict) -> None:
    """Edit a brought-forward lot: goods, cost and supplier only. No money is involved."""
    when = when_input(form, row.get("created_at"))
    a, b = st.columns(2)
    with a:
        polymer_id = pick("Polymer", polymer_options(), K(form, "polymer"), row.get("polymer_id"), optional=False)
    with b:
        party_id = opening_supplier_pick(form, row.get("source_party_id") or row.get("supplier"))
    a, b, c = st.columns(3)
    with a:
        bags = comma_number_input("Bags", K(form, "bags"), row.get("bags_bought"))
    with b:
        weight = comma_number_input("Kg per bag", K(form, f"weight_{polymer_id}"), row.get("bag_weight_kg"))
    with c:
        rate = comma_number_input("Rate per kg (PKR)", K(form, "rate"), row.get("foreign_rate_per_kg"))
    st.caption("Opening Stock: no money moves and nothing is added to the supplier's ledger.")
    problem = None if party_id else "Choose the supplier. It cannot be left blank."
    if save_button("Save changes", form, problem):
        act(form, lambda: edit_purchase(row["id"], when, polymer_id, party_id, bags, weight, "PKR", rate, 1.0, None,
                                        OPENING), "Opening stock updated.")


def purchase_form(form: str, row: dict | None = None) -> None:
    r = row or {}
    if r and r.get("payment_method") == OPENING:
        opening_stock_form(form, r)
        return
    polymers = polymer_options()
    if not polymers:
        st.info("Add a polymer first, under Inventory & Worth.")
        return
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    with a:
        polymer_id = pick("Polymer", polymers, K(form, "polymer"), r.get("polymer_id"), optional=False)
    with b:
        if r and is_opening_stock(r):
            st.caption("Opening stock. Choose a supplier only if it was really bought from one.")
            party_id = pick("Supplier", parties_options(), K(form, "party"))
        else:
            party_id = party_pick("Supplier", form, r.get("party_id"))
    default_weight = r.get("bag_weight_kg")
    if default_weight is None:
        found = one("SELECT bag_weight_kg FROM polymers WHERE id=?", (polymer_id,)) if polymer_id else None
        default_weight = found["bag_weight_kg"] if found else 25.0
    a, b = st.columns(2)
    with a:
        bags = comma_number_input("Bags", K(form, "bags"), r.get("bags_bought"))
    with b:
        weight = comma_number_input("Kg per bag", K(form, f"weight_{polymer_id}"), default_weight)
    grouped_line = bool(r.get("container_id"))
    if grouped_line:
        st.caption("A new date, supplier or payment setting applies to every line of this purchase.")
    a, b, c = st.columns(3)
    if grouped_line:
        currency, fx = r["currency"], r["fx_rate_to_pkr"]
        st.caption(f"Currency {currency}, PKR {fmt(fx, 4)} per unit, is shared by the whole container or local "
                   "purchase. Change it under Purchase History.")
    else:
        with a:
            currency = st.selectbox("Currency", CURRENCIES, index=index_of(CURRENCIES, r.get("currency")),
                                    key=K(form, "currency"))
    with b:
        rate = comma_number_input(f"Rate per kg ({currency})", K(form, "rate"), r.get("foreign_rate_per_kg"))
    if not grouped_line:
        fx = 1.0
        if currency != "PKR":
            with c:
                fx = comma_number_input(f"PKR per 1 {currency}", K(form, f"fx_{currency}"),
                                        r.get("fx_rate_to_pkr") if r.get("currency") == currency else None)
    opening = bool(r) and is_opening_stock(r) and not party_id
    if opening and not r.get("account_id"):
        method, account_id, problem = None, None, None
    else:
        method, account_id, problem = settlement_inputs(form, r, buying=True)
    if not party_id and not opening:
        problem = "Choose the supplier. It cannot be left blank."
    refs = ref_inputs(form, r)
    if bags and weight and rate is not None and fx:
        st.info(f"{fmt(bags * weight)} kg  ×  PKR {fmt(rate * fx)} per kg  =  **PKR {fmt(bags * weight * rate * fx)}**")
    if save_button("Save changes" if row else "Save purchase", form, problem):
        args = (when, polymer_id, party_id, bags, weight, currency, rate, fx, account_id, method)
        if row:
            act(form, lambda: edit_purchase(row["id"], *args, refs=refs), "Purchase updated.")
        else:
            act(form, lambda: add_purchase(*args, refs=refs), "Purchase saved.")


def lot_label(d) -> str:
    return (f"{d['polymer_type']} | {source_name(d['code'], d['kind'])} | Supplier: {d['supplier'] or '—'} | "
            f"Cost: {(d['effective_cost_per_kg'] or 0):,.2f}/kg | {fmt(d['remaining_bags'] or 0)} bags left")


def buy_form() -> None:
    f = "buy"
    polymers = polymer_options()
    if not polymers:
        st.info("Add a polymer first, under Inventory & Worth.")
        return
    local = st.radio("Purchase type", ["Container", "Local Purchase"], horizontal=True,
                     key=K(f, "kind")) == "Local Purchase"
    code = None
    if local:
        st.caption(f"Will be saved as {next_local_code()}.")
    else:
        code = st.text_input("Container ID / Number", key=K(f, "code"), placeholder="e.g. MSCU1234567")
    when = when_input(f)
    party = party_pick("Supplier", f)
    a, b = st.columns(2)
    currency = a.selectbox("Currency", CURRENCIES, key=K(f, "currency"))
    fx = 1.0
    if currency != "PKR":
        with b:
            fx = comma_number_input(f"PKR per 1 {currency}", K(f, f"fx_{currency}"))
    count = int(st.number_input("Polymer lines", 1, 30, 1 if local else 2, key=K(f, f"count_{local}")))
    lines, total = [], 0.0
    for i in range(count):
        a, b, c, d = st.columns(4)
        with a:
            pid = pick("Polymer", polymers, K(f, f"poly_{i}"), optional=False)
        with b:
            bags = comma_number_input("Bags", K(f, f"bags_{i}"))
        with c:
            weight = comma_number_input("Bag Weight (kg)", K(f, f"kg_{i}"), 25.0)
        with d:
            rate = comma_number_input(f"Rate / kg ({currency})", K(f, f"rate_{i}"))
        lines.append((pid, bags, weight, rate))
        total += (bags or 0) * (weight or 0) * (rate or 0) * (fx or 0)
    method, account, problem = settlement_inputs(f, {}, buying=True)
    refs = ref_inputs(f, {})
    st.info(f"Total cost: **PKR {fmt(total)}**")
    if not all(line[0] for line in lines):
        problem = "Choose a polymer on every line."
    elif not local and not code.strip():
        problem = "Enter the Container ID / Number."
    if not party:
        problem = "Choose the supplier. It cannot be left blank."
    if save_button("Save purchase", f, problem):
        act(f, lambda: add_container(when, party, currency, fx, lines, account, method, refs, local, code),
            "Saved {result}." if local else "Saved container {result}.")


def next_local_code() -> str:
    conn = connect()
    try:
        return next_number(conn, "containers", "container_code", "LP-")
    finally:
        conn.close()


def sellable_lots(keep=None) -> dict[int, dict]:
    return {d["id"]: d for d in query(LOT_SQL + " WHERE p.is_void=0 ORDER BY p.created_at, p.id")
            if (d["remaining_bags"] or 0) > 1e-6 or d["id"] == keep}


def _add_split(key: str, step: int) -> None:
    st.session_state[key] = st.session_state.get(key, 0) + step


def sale_line(form: str, i: int, lots: dict, used: dict) -> tuple[list[tuple], float, str | None]:
    """One invoice line. Its bags can be divided over several lots of the same polymer, whether or not the
    first lot has enough. A blank "bags from this lot" box is filled automatically.
    Returns (rows to save, amount, problem)."""
    lot_id = pick("Polymers", [(k, lot_label(d)) for k, d in lots.items()], K(form, f"lot_{i}"), optional=False)
    a, b = st.columns(2)
    with a:
        wanted = comma_number_input("Bags", K(form, f"bags_{i}"))
    with b:
        price = comma_number_input("Selling price per kg (PKR)", K(form, f"price_{i}"))
    if not lot_id:
        return [], 0.0, "Choose the polymers on every line."
    first = lots[lot_id]
    polymer, name = first["polymer_id"], first["polymer_type"]
    extra_key = K(form, f"extra_{i}_{polymer}")
    extra = st.session_state.get(extra_key, 0)

    def free(k):
        return max((lots[k]["remaining_bags"] or 0) - used.get(k, 0), 0)

    def others(taken):
        return [(k, lot_label(d)) for k, d in lots.items()
                if d["polymer_id"] == polymer and k not in taken and free(k) > 1e-6]

    picks, issues = [], []  # picks: [lot id, typed bags or None]

    def bags_box(k, key):
        typed = comma_number_input(f"Bags from {source_name(lots[k]['code'], lots[k]['kind'])} "
                                   "(blank = automatic)", key)
        if typed is None and str(st.session_state.get(key, "")).strip():
            issues.append("Correct the bags entered for each lot.")
        picks.append([k, typed])

    if extra:
        bags_box(lot_id, K(form, f"take_{i}_{lot_id}"))
        for j in range(extra):
            options = others([k for k, _ in picks])
            if not options:
                break
            other = pick(f"Another {name} lot", options, K(form, f"split_{i}_{polymer}_{j}"), optional=False)
            if not other:
                issues.append("Choose the added lot, or remove it.")
                break
            bags_box(other, K(form, f"take_{i}_{other}"))
            if lots[other]["bag_weight_kg"] != first["bag_weight_kg"]:
                st.caption(f"Note: this lot has {fmt(lots[other]['bag_weight_kg'])} kg bags, "
                           f"the first has {fmt(first['bag_weight_kg'])} kg.")
        st.button("Remove the last added lot", key=K(form, f"less_{i}"), on_click=_add_split, args=(extra_key, -1))
    else:
        picks.append([lot_id, None])

    taken = [k for k, _ in picks]
    all_chosen = len(picks) == extra + 1
    short = bool(wanted) and sum(free(k) for k in taken) < wanted - 1e-6
    if short:
        st.warning(f"The chosen lots can give {fmt(sum(free(k) for k in taken))} bags. "
                   f"{fmt(wanted - sum(free(k) for k in taken))} more are needed.")
    if others(taken) and all_chosen:
        label = f"+ Fill remaining bags from another {name} lot" if short else "+ Add another lot of this polymer"
        st.button(label, key=K(form, f"more_{i}"), on_click=_add_split, args=(extra_key, 1))
    elif short and not others(taken):
        st.error(f"No other {name} stock is available.")
    if not wanted:
        return [], 0.0, "Enter the bags on every line."

    left = wanted - sum(typed or 0 for _, typed in picks)
    rows, amount, parts = [], 0.0, []
    for k, typed in picks:
        bags = typed
        if typed is None:
            bags = round(min(free(k), max(left, 0)), 6)
            left -= bags
        elif typed > free(k) + 1e-6:
            issues.append(f"{source_name(lots[k]['code'], lots[k]['kind'])} can give only {fmt(free(k))} bags.")
        if bags <= 0:
            if extra:
                issues.append("An added lot has no bags. Enter the bags to take, or remove it.")
            continue
        used[k] = used.get(k, 0) + bags
        amount += bags * lots[k]["bag_weight_kg"] * (price or 0)
        rows.append((i + 1, k, bags, price))
        parts.append(f"{fmt(bags)} from {source_name(lots[k]['code'], lots[k]['kind'])}")
    total = sum(row[2] for row in rows)
    if extra:
        st.caption(f"Allocated {fmt(total)} of {fmt(wanted)} bags: {' + '.join(parts) or 'nothing yet'}.")
    if total > wanted + 1e-6:
        issues.append(f"The lots add up to {fmt(total)} bags, more than the {fmt(wanted)} ordered.")
    elif total < wanted - 1e-6:
        issues.append(f"{fmt(wanted - total)} bags are still not covered.")
    if not price:
        issues.append("Enter the selling price on every line.")
    for issue in issues:
        if extra and issue != "Enter the selling price on every line.":
            st.caption(f"⚠ {issue}")
    return rows, amount, f"Line {i + 1}: {issues[0]}" if issues else None


def sale_form(form: str, row: dict | None = None) -> None:
    if row:
        sale_edit_form(form, row)
        return
    lots = sellable_lots()
    if not lots:
        st.info("There is no stock to sell. Record a purchase first.")
        return
    when = when_input(form)
    party_id = party_pick("Customer", form)
    count = int(st.number_input("Polymer lines", 1, 30, 1, key=K(form, "count")))
    used, lines, total, problem = {}, [], 0.0, None
    for i in range(count):
        if count > 1:
            st.markdown(f"**Line {i + 1}**")
        rows, amount, issue = sale_line(form, i, lots, used)
        lines += rows
        total += amount
        problem = problem or issue
    method, account_id, payment_problem = settlement_inputs(form, {}, buying=False)
    refs = ref_inputs(form, {})
    st.info(f"Invoice total: **PKR {fmt(total)}**")
    missing = None if party_id else "Choose the customer. It cannot be left blank."
    if save_button("Save sale", form, missing or problem or payment_problem):
        act(form, lambda: add_sale_invoice(when, party_id, lines, account_id, method, refs), "Sale {result} saved.")


def sale_edit_form(form: str, row: dict) -> None:
    """Edit one saved line of an invoice."""
    lots = sellable_lots(row.get("purchase_id"))
    when = when_input(form, row.get("created_at"))
    a, b = st.columns(2)
    with a:
        lot_id = pick("Polymers", [(i, lot_label(d)) for i, d in lots.items()], K(form, "lot"),
                      row.get("purchase_id"), optional=False)
    with b:
        party_id = party_pick("Customer", form, row.get("party_id"))
    a, b = st.columns(2)
    with a:
        bags = comma_number_input("Bags", K(form, "bags"), row.get("bags_sold"))
    with b:
        price = comma_number_input("Selling price per kg (PKR)", K(form, "price"), row.get("sell_price_per_kg"))
    method, account_id, problem = settlement_inputs(form, row, buying=False)
    refs = ref_inputs(form, row) | {"purchase_id": lot_id}
    st.caption("A new date, customer or payment setting applies to every line of this invoice.")
    lot = lots.get(lot_id)
    if not lot:
        problem = "Choose the polymers."
    elif bags:
        free = (lot["remaining_bags"] or 0) + (row["bags_sold"] if lot_id == row.get("purchase_id") else 0)
        if bags > free + 1e-6:
            problem = (f"This lot can give {fmt(free)} bags. Reduce the bags here and record the rest "
                       "as a new sale.")
            st.warning(problem)
        if price:
            kg = bags * lot["bag_weight_kg"]
            st.info(f"{fmt(kg)} kg  ×  PKR {fmt(price)} per kg  =  **PKR {fmt(kg * price)}**")
    if not party_id:
        problem = "Choose the customer. It cannot be left blank."
    if save_button("Save changes", form, problem):
        act(form, lambda: edit_sale(row["id"], when, lot["polymer_id"], party_id, bags, lot["bag_weight_kg"], price,
                                    account_id, method, refs=refs), "Sale updated.")


def payment_form(form: str, row: dict | None = None, party_id=None) -> None:
    r = row or {}
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    with a:
        chosen = pick("Party", parties_options(), K(form, "party"), r.get("party_id") or party_id, optional=False)
    with b:
        options = ["Received", "Paid", *PARTNER_TYPES.values()]
        choice = st.radio("Money", options, index=index_of(options, PARTNER_TYPES.get(r.get("partner_type"),
                                                                                    r.get("direction"))),
                          key=K(form, "direction"))
    partner_type = next((k for k, v in PARTNER_TYPES.items() if v == choice), None)
    direction = choice if partner_type is None else "Received" if partner_type == "investment" else "Paid"
    payout = partner_type == "payout"
    ledger_only = partner_type == "shared_expense"
    total_key, capital_key, profit_key = K(form, "amount"), K(form, "capital"), K(form, "profit")

    def fill_profit():  # Total - Capital, whenever either of them is changed
        total = parse_number(st.session_state.get(total_key, ""))
        capital = parse_number(st.session_state.get(capital_key, ""))
        if total is not None and capital is not None and 0 <= capital <= total:
            st.session_state[profit_key] = fmt(round(total - capital, 2), 4)
    a, b = st.columns(2)
    with a:
        amount = comma_number_input("Total Payout Amount (PKR)" if payout else "Amount (PKR)", total_key,
                                    r.get("amount"), then=fill_profit)
    method = account_id = None
    if not ledger_only:
        with b:
            method = st.selectbox("Method", METHODS, index=index_of(METHODS, r.get("method")),
                                  key=K(form, "method"))
    capital = profit = None
    unreadable = False
    if payout:
        st.markdown("**Split Breakdown**")
        was_profit = r.get("partner_profit") if r.get("partner_type") == "payout" else None
        a, b = st.columns(2)
        with a:
            capital = comma_number_input("Capital Return Portion (PKR)", capital_key,
                                         None if was_profit is None else r["amount"] - was_profit, then=fill_profit)
        with b:
            profit = comma_number_input("Profit Share Portion (PKR)", profit_key, was_profit)
        unreadable = profit is None and bool(st.session_state.get(profit_key, "").strip())
        st.caption("The two portions must add up to the total. Profit share fills in as Total − Capital Return. "
                   "Only the capital reduces what you owe; only the profit share reduces Net Profit.")
    refs = None
    if not ledger_only:
        saved = r.get("account_id") if r.get("method") == method else None
        account_id = account_pick("Account", form, method, saved)
        st.caption("Cash starts on the Cash account. Choose a bank or wallet if the money went straight there.")
        refs = ref_inputs(form, r)
    notes = st.text_input("Container / Reference Note (optional)" if partner_type else "Notes",
                          value=r.get("notes") or "", key=K(form, "notes"))
    if partner_type == "investment":
        st.caption("Money in. Increases what you owe this partner. Not sales or income.")
    elif ledger_only:
        st.caption("No cash or bank movement. Record the whole expense under Expenses, then enter only the "
                   "partner's share here: it reduces what you owe them and is credited back in Profit & Loss.")
        if r.get("partner_type") == "shared_expense" and r.get("account_id"):
            st.warning("This older entry took cash from an account. Saving it turns it into a ledger adjustment: "
                       "the money returns to that balance and Profit & Loss credits the amount back. Save only if "
                       "the whole expense, including this share, is recorded under Expenses.")
    if st.button("Save changes" if row else "Save payment", key=K(form, "save"), type="primary"):
        if unreadable:
            st.error("Profit Share Portion is not a valid amount.")
            return
        act(form, lambda: save_payment(r.get("id"), when, chosen, direction, amount, method, account_id, notes, refs,
                                       partner_type, capital, profit), "Payment saved.")


def transfer_form(form: str, group_id: str | None = None, cash: bool = False) -> None:
    legs = {t["direction"]: t for t in query(
        "SELECT * FROM bank_transactions WHERE transfer_group_id=? AND is_void=0", (group_id,))} if group_id else {}
    out, inn = legs.get("OUT", {}), legs.get("IN", {})
    accounts = account_options(pkr_only=False)
    if len(accounts) < 2:
        st.info("Add at least two accounts under Bank Accounts to move money between them.")
        return
    when = when_input(form, out.get("created_at"))
    cash_ids = [r["id"] for r in query("SELECT id FROM bank_accounts WHERE account_type='Cash' AND currency='PKR' ORDER BY id")]
    sources = [o for o in accounts if not cash or o[0] in cash_ids]
    pkr = {a["id"] for a in query("SELECT id FROM bank_accounts WHERE currency='PKR'")}
    targets = [o for o in accounts if (not cash or o[0] not in cash_ids)
               and (o[0] in pkr or o[0] == inn.get("account_id"))]
    a, b = st.columns(2)
    with a:
        src = pick("From account", sources, K(form, "from"),
                   out.get("account_id") or (cash_ids[0] if cash else None), optional=False)
    with b:
        dst = pick("To account", targets, K(form, "to"), inn.get("account_id"), optional=False)
    amount = comma_number_input("Amount sent", K(form, "amount"), out.get("amount"))
    received = amount
    currency = {a["id"]: a["currency"] for a in query("SELECT id, currency FROM bank_accounts")}
    if src and dst and currency[src] != currency[dst]:
        received = comma_number_input(f"Amount received ({currency[dst]})", K(form, "received"), inn.get("amount"))
    notes = st.text_input("Notes", value=out.get("notes") or "", key=K(form, "notes"))
    if st.button("Save changes" if group_id else "Save transfer", key=K(form, "save"), type="primary"):
        act(form, lambda: save_transfer(group_id, when, src, dst, amount, received, notes), "Transfer saved.")


def deposit_form(form: str, row: dict | None = None) -> None:
    r = row or {}
    accounts = account_options(r.get("account_id"), pkr_only=False)
    pkr = {a["id"] for a in query("SELECT id FROM bank_accounts WHERE currency='PKR'")}
    accounts = [o for o in accounts if o[0] in pkr or o[0] == r.get("account_id")]
    if not accounts:
        st.info("Add an account under Bank Accounts first.")
        return
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    with a:
        account_id = pick("Into account", accounts, K(form, "account"), r.get("account_id"), optional=False)
    with b:
        amount = comma_number_input("Amount", K(form, "amount"), r.get("amount"))
    source = st.text_input("Received from", value=r.get("party_name") or "", key=K(form, "source"))
    notes = st.text_input("Notes", value=r.get("notes") or "", key=K(form, "notes"))
    st.caption("For money from a customer or supplier, use Party Payment so their balance updates.")
    if st.button("Save changes" if row else "Save deposit", key=K(form, "save"), type="primary"):
        act(form, lambda: save_deposit(r.get("id"), when, account_id, amount, source, notes), "Deposit saved.")


def expense_form(form: str, row: dict | None = None) -> None:
    r = row or {}
    categories = [c["name"] for c in query("SELECT name FROM expense_categories ORDER BY name COLLATE NOCASE")]
    if r.get("category") and r["category"] not in categories:
        categories.append(r["category"])
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    # A new expense starts on the first ordinary category, not on Bank Charges just because it sorts first.
    start = r.get("category") or next((c for c in categories if not is_bank_charge(c)), None)
    category = b.selectbox("Category", categories, index=index_of(categories, start), key=K(form, "category"))
    if is_bank_charge(category):
        bank_charge_inputs(form, r, when, category, a)
        return
    title = a.text_input("Expense for", value=r.get("title") or "", key=K(form, "title"))
    a, b = st.columns(2)
    with a:
        amount = comma_number_input("Amount (PKR)", K(form, "amount"), r.get("amount"))
    method = b.selectbox("Payment method", METHODS, index=index_of(METHODS, r.get("payment_method")),
                         key=K(form, "method"))
    saved = r.get("account_id") if r.get("payment_method") == method else None
    account_id = account_pick("Paid from account", form, method, saved)
    a, c = st.columns(2)
    paid_to = a.text_input("Paid to", value=r.get("paid_to") or "", key=K(form, "paid_to"))
    ref = c.text_input("Reference no.", value=r.get("reference_no") or "", key=K(form, "ref"))
    notes = st.text_input("Notes", value=r.get("notes") or "", key=K(form, "notes"))
    existing = "\n".join(f"{k}: {v}" for k, v in read_details(r.get("extra_details")).items())
    details = st.text_area("Extra details (optional, one per line as Name: value)", value=existing,
                           key=K(form, "details"), placeholder="Vehicle no: LES-1234\nMonth: December")
    if st.button("Save changes" if row else "Save expense", key=K(form, "save"), type="primary"):
        act(form, lambda: save_expense(r.get("id"), when, title, category, amount, account_id, paid_to,
                                       method, ref, notes, details), "Expense saved.")


def bank_charge_inputs(form: str, r: dict, when: str, category: str, amount_column) -> None:
    """A fee the bank or wallet took: amount, account and a note. No party and no payment method to choose."""
    with amount_column:
        amount = comma_number_input("Amount (PKR)", K(form, "amount"), r.get("amount"))
    cash_ids = {a["id"] for a in query("SELECT id FROM bank_accounts WHERE account_type='Cash'")}
    options = sorted(account_options(r.get("account_id")), key=lambda o: o[0] in cash_ids)  # banks first
    banks = [i for i, _ in options if i not in cash_ids]
    saved = r.get("account_id") or (banks[0] if len(banks) == 1 else None)
    account_id = pick("Deducted from account", options, K(form, "charge_account"), saved, optional=False)
    a, b = st.columns(2)
    title = a.text_input("Description (optional)", key=K(form, "charge_note"),
                         value="" if r.get("title") == BANK_CHARGES else r.get("title") or "",
                         placeholder="IBFT fee, Monthly SMS alert fee, FED on transfer")
    ref = b.text_input("Reference no. (optional)", value=r.get("reference_no") or "", key=K(form, "ref"))
    if account_id in cash_ids:
        method = "Cash"
    elif account_id == r.get("account_id") and r.get("payment_method") not in (None, "Cash"):
        method = r["payment_method"]
    else:
        method = "Bank Transfer"
    details = "\n".join(f"{k}: {v}" for k, v in read_details(r.get("extra_details")).items())
    if st.button("Save changes" if r else "Save expense", key=K(form, "save"), type="primary"):
        if not account_id:
            st.error("Choose the account the charge was deducted from.")
            return
        act(form, lambda: save_expense(r.get("id"), when, title, category, amount, account_id, "", method, ref,
                                       r.get("notes") or "", details), "Bank charge saved.")


def opening_inputs(form: str, party: dict) -> tuple[float, str, date]:
    st.caption("Balance from before you started using the app (0 if none). Do not also enter the old bills.")
    a, b, c = st.columns(3)
    with a:
        amount = comma_number_input("Opening balance (PKR)", K(form, "opening"), party.get("opening_balance") or 0.0)
    direction = b.selectbox("Direction", DIRECTIONS, key=K(form, "opening_dir"),
                            index=index_of(DIRECTIONS, party.get("opening_balance_direction")))
    saved = party.get("opening_balance_date")
    day = c.date_input("As of", value=date.fromisoformat(saved[:10]) if saved else date.today(),
                       key=K(form, "opening_date"), min_value=date(2000, 1, 1))
    return amount, direction, day


def quick_party_form(form: str) -> None:
    a, b = st.columns(2)
    name = a.text_input("Party name", key=K(form, "name"))
    phone = b.text_input("Phone", key=K(form, "phone"))
    notes = st.text_input("Notes", key=K(form, "notes"))
    amount, direction, day = opening_inputs(form, {})
    if st.button("Add party", key=K(form, "save"), type="primary"):
        act(form, lambda: save_party(None, name, phone, notes, -1 if amount is None else amount, direction, day),
            "Party added.")


# ---------- edit / void ----------
EDITABLE = ["Purchase", "Sale", "Party Payment", "Duty / Freight / Transport", "Expense", "Transfer", "Deposit"]


def editable_records(kind: str, party_id=None, account_id=None) -> dict[int, str]:
    clauses, params = ["is_void=0"], []
    if party_id is not None:
        clauses.append("party_id=?")
        params.append(party_id)
    if account_id is not None:
        clauses.append("account_id=?")
        params.append(account_id)
    clauses.append("substr(created_at,1,4)=?")
    params.append(str(active_year()))
    where = " AND ".join(clauses)
    code = "(SELECT container_code FROM containers b WHERE b.id={}.container_id)"
    sql = {
        "Purchase": f"SELECT id, created_at, polymer_type||' · '||COALESCE({code.format('purchases')},'Opening Stock')||' · '||COALESCE(supplier,'cash')||' · ' AS t, total_cost AS a FROM purchases WHERE {where}",
        "Sale": f"SELECT id, created_at, COALESCE(invoice_no,'')||' · '||polymer_type||' · '||COALESCE(customer,'cash')||' · ' AS t, total_sale AS a FROM sales WHERE {where}",
        "Party Payment": f"SELECT id, created_at, party_name||' · '||CASE partner_type WHEN 'investment' THEN '{PARTNER_INVEST}' WHEN 'payout' THEN '{PARTNER_PAYOUT}' WHEN 'shared_expense' THEN '{PARTNER_SHARED}' ELSE direction END||' · ' AS t, amount AS a FROM payments WHERE {where} AND reference_type IS NULL",
        "Duty / Freight / Transport": f"SELECT id, created_at, charge_type||' · '||COALESCE({code.format('import_charges')},'Opening Stock')||' · ' AS t, amount_pkr AS a FROM import_charges WHERE {where}",
        "Expense": f"SELECT id, created_at, title||' · ' AS t, amount AS a FROM expenses WHERE {where}",
        "Transfer": f"SELECT id, created_at, COALESCE(party_name,'')||' · ' AS t, amount AS a FROM bank_transactions WHERE {where} AND reference_type='transfer'"
                    + ("" if account_id is not None else " AND direction='OUT'"),
        "Deposit": f"SELECT id, created_at, COALESCE(party_name,'deposit')||' · ' AS t, amount AS a FROM bank_transactions WHERE {where} AND reference_type='deposit'",
    }[kind]
    return {r["id"]: f"#{r['id']} · {r['created_at'][:16]} · {r['t']}{fmt(r['a'])}"
            for r in query(sql + " ORDER BY created_at DESC, id DESC", tuple(params))}


def edit_void_panel(scope: str, kinds: list[str], party_id=None, account_id=None) -> None:
    if read_only():
        st.info(f"{active_year()} is read-only.")
        return
    kind = st.selectbox("Record type", kinds, key=f"{scope}_kind") if len(kinds) > 1 else kinds[0]
    records = editable_records(kind, party_id, account_id)
    if not records:
        st.caption("No records to edit.")
        return
    row_id = st.selectbox("Record", list(records), format_func=records.get, index=None,
                          placeholder="Choose a record…", key=f"{scope}_{kind}_record")
    if row_id is None:
        return
    form = f"edit_{scope}_{kind}_{row_id}"
    voiders = {"Purchase": void_purchase, "Sale": void_sale, "Party Payment": void_payment,
               "Duty / Freight / Transport": void_charge, "Expense": void_expense,
               "Transfer": void_manual_txn, "Deposit": void_manual_txn}
    tables = {"Purchase": "purchases", "Sale": "sales", "Party Payment": "payments",
              "Duty / Freight / Transport": "import_charges", "Expense": "expenses",
              "Transfer": "bank_transactions", "Deposit": "bank_transactions"}
    row = one(f"SELECT * FROM {tables[kind]} WHERE id=?", (row_id,))
    if kind == "Sale":
        watch(form, ("sales", "invoice_no=?", (row["invoice_no"],)))
    elif kind == "Purchase" and row["container_id"]:
        watch(form, ("purchases", "container_id=?", (row["container_id"],)),
              ("containers", "id=?", (row["container_id"],)))
    elif kind == "Transfer":
        watch(form, ("bank_transactions", "transfer_group_id=?", (row["transfer_group_id"],)))
    else:
        watch(form, (tables[kind], "id=?", (row_id,)))
    if kind == "Purchase":
        purchase_form(form, row)
    elif kind == "Sale":
        sale_form(form, row)
    elif kind == "Party Payment":
        payment_form(form, row)
    elif kind == "Duty / Freight / Transport":
        charge_form(form, row)
    elif kind == "Expense":
        expense_form(form, row)
    elif kind == "Transfer":
        transfer_form(form, row["transfer_group_id"])
    else:
        deposit_form(form, row)
    st.markdown("**Void this record**")
    if kind == "Purchase":
        box = one("SELECT b.*, (SELECT COUNT(*) FROM purchases p WHERE p.container_id=b.id AND p.is_void=0) AS n "
                  "FROM containers b WHERE b.id=?", (row["container_id"],))
        if box and box["n"] > 1:
            name = source_name(box["container_code"], box["kind"])
            st.info(SINGLE_LINE_VOID)
            why = st.text_input("Reason for voiding (required)", key=K(form, "reason_all"))
            if st.button(f"Void all {box['n']} lines of {name}", key=K(form, "void_box")):
                act(form, lambda: change_container(box["id"], void_reason=why), f"{name} voided.")
            return
    if kind == "Purchase":
        st.caption("Voiding a purchase also voids its duty, freight and linked payment.")
    reason = st.text_input("Reason for voiding (required)", key=K(form, "reason"))
    if st.button("Void record", key=K(form, "void")):
        act(form, lambda: voiders[kind](row_id, reason), f"{kind} voided.")
    if kind == "Sale" and len(query("SELECT id FROM sales WHERE invoice_no=? AND is_void=0", (row["invoice_no"],))) > 1:
        if st.button(f"Void all lines of invoice {row['invoice_no']}", key=K(form, "void_all")):
            act(form, lambda: void_invoice(row["invoice_no"], reason), "Invoice voided.")


def charge_form(form: str, row: dict | None = None) -> None:
    r = row or {}
    options = [(("container", x["id"]), f"{source_name(x['container_code'], x['kind'])} · {x['created_at'][:10]}")
               for x in query("SELECT * FROM containers WHERE is_void=0 AND created_at>=? ORDER BY id DESC",
                              (editable_from(),))]
    options += [(("lot", d["id"]), f"Opening Stock · {d['polymer_type']} · {fmt(d['total_weight_kg'])} kg · "
                                   f"{d['created_at'][:10]}")
                for d in query("SELECT * FROM purchases WHERE is_void=0 AND container_id IS NULL AND created_at>=? "
                               "AND COALESCE(payment_method,'')<>? ORDER BY id DESC", (editable_from(), OPENING))]
    if not options:
        st.info("Record a purchase first.")
        return
    current = (("container", r["container_id"]) if r.get("container_id") else
               ("lot", r["purchase_id"]) if r.get("purchase_id") else None)
    target = pick("Container / Local Purchase", options, K(form, "target"), current, optional=False)
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    charge_type = a.radio("Charge", CHARGE_TYPES, index=index_of(CHARGE_TYPES, r.get("charge_type")),
                          horizontal=True, key=K(form, "type"))
    with b:
        amount = comma_number_input("Amount (PKR)", K(form, "amount"), r.get("amount_pkr"))
    a, b = st.columns(2)
    vendor = a.text_input("Paid to / reference", value=r.get("vendor_or_ref") or "", key=K(form, "vendor"))
    with b:
        account_id = pick("Paid from account", account_options(r.get("account_id")),
                          K(form, "account"), r.get("account_id"), optional=False)
    st.caption("Required. Choose the Cash, bank or wallet account that paid it.")
    notes = st.text_input("Notes", value=r.get("notes") or "", key=K(form, "notes"))
    if st.button("Save changes" if row else "Add charge", key=K(form, "save"), type="primary"):
        act(form, lambda: save_charge(r.get("id"), target, when, charge_type, amount, vendor,
                                      account_id, notes), "Charge saved.")


# =====================================================================
# Pages
# =====================================================================
def date_filter(rows: list[dict], key: str) -> list[dict]:
    a, b = st.columns(2)
    low, high = date(active_year(), 1, 1), date(active_year(), 12, 31)
    start = a.date_input("From", value=None, min_value=low, max_value=high, key=f"{key}_from_{active_year()}")
    end = b.date_input("To", value=None, min_value=low, max_value=high, key=f"{key}_to_{active_year()}")
    return [r for r in rows
            if (not start or r["created_at"][:10] >= start.isoformat())
            and (not end or r["created_at"][:10] <= end.isoformat())]


def screen_dates(key: str) -> tuple:
    """The From / To currently chosen in a page's date filter."""
    return (st.session_state.get(f"{key}_from_{active_year()}"), st.session_state.get(f"{key}_to_{active_year()}"))


def value_filter(rows: list[dict], column: str, label: str, key: str) -> list[dict]:
    values = sorted({r[column] for r in rows if r[column]}, key=str.lower)
    chosen = st.multiselect(label, values, key=key, placeholder="All")
    return [r for r in rows if not chosen or r[column] in chosen]


def on_demand_excel(build, signature, filename: str, key: str) -> None:
    """Build the workbook only when asked. The download is offered while the data it was built from is unchanged."""
    slot = f"{key}_built"
    if st.button("Generate Excel Export", key=f"{key}_make"):
        st.session_state[slot] = {"signature": signature, "at": now_ts(), "data": build()}
    saved = st.session_state.get(slot)
    if not saved:
        return
    if saved["signature"] != signature:
        st.caption("The data or filters changed since the last export. Generate it again.")
        return
    st.download_button("Download .xlsx", saved["data"], file_name=filename, key=key, on_click="ignore",
                       mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")
    st.caption(f"Generated {saved['at'][:16]}")


def report_export(key: str, only: str | None = None, keep: dict | None = None,
                  dates: tuple | None = None) -> None:
    """Report Period picker plus the on-demand workbook (all sheets, or one)."""
    year = active_year()
    years = list(range(today().year, first_year() - 1, -1))
    kind = st.radio("Report Period", ["Year-to-Date", "Monthly", "Custom Date Range"], horizontal=True,
                    key=f"{key}_kind")
    month = start = end = None
    if kind == "Monthly":
        a, b = st.columns(2)
        month = a.selectbox("Month", range(1, 13), index=(today().month if year == today().year else 12) - 1,
                            format_func=lambda m: f"{date(2000, m, 1):%B}", key=f"{key}_month")
        year = b.selectbox("Year", years, index=index_of(years, year), key=f"{key}_year_{year}")
    elif kind == "Year-to-Date":
        year = st.selectbox("Year", years, index=index_of(years, year), key=f"{key}_ytd_{year}")
    else:
        a, b = st.columns(2)
        low, high = date(min(years), 1, 1), date(today().year, 12, 31)
        start = a.date_input("Start Date", value=date(year, 1, 1) if year >= min(years) else low, min_value=low,
                             max_value=high, key=f"{key}_start_{year}")
        end = b.date_input("End Date", value=min(date(year, 12, 31), today()), min_value=low, max_value=high,
                           key=f"{key}_end_{year}")
    try:
        first, last, label, stamp = period(kind, year, month, start, end)
    except ValueError as exc:
        st.warning(str(exc))
        return
    low, high = dates or (None, None)
    if low or high:  # the screen's date filter narrows the report period
        first, last = max(first, str(low or first)), min(last, str(high or last))
        if first > last:
            st.warning("The date filter on screen does not overlap this Report Period, so there is nothing to export.")
            return
        label = f"{label} | screen date filter: {first} to {last}"
        stamp = f"{stamp}_filtered_{first}_to_{last}"
    elif any((keep or {}).values()) and not key.startswith("ledger_"):
        stamp = f"{stamp}_filtered"
    stat = DB_PATH.stat()
    name = f"{only or 'Full_Summary'}_{stamp}.xlsx"
    on_demand_excel(lambda: report_workbook(first, last, label, only, keep),
                    (stat.st_mtime_ns, stat.st_size, label, repr(keep)), name, key)


# ---------- active year ----------
def active_year() -> int:
    return st.session_state.get("active_year", today().year)


def year_range() -> tuple[str, str]:
    year = active_year()
    return f"{year}-01-01", f"{year}-12-31"


def in_year(rows: list[dict], key: str = "created_at") -> list[dict]:
    return between(rows, *year_range(), key)


def read_only() -> bool:
    return active_year() <= today().year - 2


def year_boxes() -> dict[int, dict]:
    """Containers and local purchases of the active year."""
    return {x["id"]: x for x in in_year(query("SELECT * FROM containers WHERE is_void=0 ORDER BY id DESC"))}


def rollover_notice() -> None:
    if not rollover_due():
        return
    year = today().year
    carried = positions(f"{year - 1}-12-31")
    with st.container(border=True):
        st.subheader(f"Year Rollover Notice: {year} has started")
        st.write(f"These balances carried forward from 31 December {year - 1}:")
        kpis([("Active inventory lots", carried["lots"]), ("Total receivables (PKR)", carried["receivable"]),
              ("Total payables (PKR)", carried["payable"]), ("Total bank & cash (PKR)", carried["cash"])])
        st.caption(f"Sales, purchases, charges, wastage, expenses, returns and profit start from 0 for {year}. "
                   f"Choose an earlier Active Year to see them. {year - 1} can still be edited, and these figures "
                   "follow any change.")
        if st.button("Dismiss", key="rollover_ok", type="primary"):
            mark_year_notified()
            st.rerun()


# ---------- Inventory page tables: every row at once, no height cap ----------
STANDARD_BAG_KG = 25.0
STOCK_COLUMNS = ["Polymer / Grade", "Ref / Source", "Supplier", "Date", "Remaining Bags", "Remaining Weight (kg)",
                 "Effective Rate (PKR/kg)", "Stock Value (PKR)"]


def full_table(rows: list[dict], columns: list[str]) -> None:
    """One un-split, full-height table for the Inventory page; it scrolls sideways only on a narrow screen.
    A cell given as (text, note) shows the note underneath. Other pages use render_fit_table."""
    numeric = {c for c in columns if any(isinstance(r.get(c), (int, float)) for r in rows)}
    head = "".join(f'<th class="{"num" if c in numeric else ""}">{html.escape(c)}</th>' for c in columns)
    body = []
    for r in rows:
        cells = []
        for c in columns:
            value = r.get(c)
            text, note = value if isinstance(value, tuple) else (cell_text(c, value), "")
            if r.get("_child") and c == columns[0]:
                text = f"{INDENT.strip()} {text}"
            small = f"<small>{html.escape(note)}</small>" if note else ""
            cells.append(f'<td class="{"num" if c in numeric else "keep" if c in ("Date", "Ref / Source") else ""}"><span>{html.escape(text)}</span>{small}</td>')
        body.append(f'<tr class="{"child" if r.get("_child") else ""}">{"".join(cells)}</tr>')
    st.html(f'<div class="fit-wrap full"><table class="fit"><thead><tr>{head}</tr></thead>'
            f'<tbody>{"".join(body)}</tbody></table></div>')


def stock_ref(row: dict) -> str:
    if row["_group"] == "opening":
        return f"{OPENING} [{row['Supplier']}]" if row["Supplier"] in ORIGIN_SUPPLIERS else OPENING
    return f"Container {row['Source ID']}" if row["Type"] == "Container" else row["Source ID"]


def stock_date(row: dict):
    if row["Type"] == "Container":
        return f"Cleared {row['Clearance Date']}", f"Bought {row['Purchase Date']}"
    return f"{'Dated' if row['_group'] == 'opening' else 'Bought'} {row['Purchase Date']}", ""


def stock_table_rows(rows: list[dict]) -> list[dict]:
    """Newest first: a bold row per container / local purchase, with its polymers indented below when there
    is more than one. Each opening-stock lot stands on its own, having its own supplier and date."""
    groups: dict = {}
    for i, r in enumerate(rows):
        groups.setdefault(f"opening-{i}" if r["_group"] == "opening" else r["_group"], []).append(r)
    out = []
    for lines in sorted(groups.values(), key=lambda g: g[0]["Purchase Date"], reverse=True):
        def row(members, child=False):
            first = members[0]
            kg = sum(m["Stock (kg)"] for m in members)
            value = sum(m["Value (PKR)"] for m in members)
            weights = {m["Kg/Bag"] for m in members}
            bags = sum(m["Bags"] for m in members)
            odd = weights != {STANDARD_BAG_KG}
            note = " / ".join(f"{fmt(w)} kg" for w in sorted(weights)) + " bags" if odd else ""
            rate = value / kg if kg else first["Effective Cost / kg"]
            return {"Polymer / Grade": ", ".join(dict.fromkeys(m["Polymer"] for m in members)),
                    "Ref / Source": ("", "") if child else stock_ref(first),
                    "Supplier": ("", "") if child else first["Supplier"],
                    "Date": ("", "") if child else stock_date(first),
                    "Remaining Bags": (fmt(bags), note) if note else bags,
                    "Remaining Weight (kg)": kg, "Effective Rate (PKR/kg)": rate, "Stock Value (PKR)": value,
                    "_child": child}

        out.append(row(lines))
        if len(lines) > 1:
            out += [row([r], True) for r in lines]
    return out


def cost_rows(rows: list[dict]) -> list[dict]:
    return [{"Ref / Source": stock_ref(r), "Polymer / Grade": r["Polymer"], "Bags Bought": r["Bags Bought"],
             "Base Rate (PKR/kg)": r["Cost / kg"], "Duty (PKR)": r["Duty (PKR)"],
             "Freight (PKR)": r["Freight (PKR)"], "Transport (PKR)": r["Transport (PKR)"],
             "Effective Rate (PKR/kg)": r["Effective Cost / kg"]} for r in reversed(rows)]


def page_inventory() -> None:
    first, last = year_range()
    now = positions(last)
    closed = active_year() < today().year
    st.markdown(f"**Position {'at 31 December ' + str(active_year()) if closed else 'now'}**")
    kpis([("Stock value (PKR)", now["stock"]),
          *([("Goods in transit (PKR)", now["in_transit"])] if now["in_transit"] else []), ("To receive (PKR)", now["receivable"]),
          ("To pay (PKR)", now["payable"]), ("Cash & bank (PKR)", now["cash"]),
          ("Net worth estimate (PKR)", now["net_worth"])])
    st.caption("Net worth estimate = stock at landed cost + goods in transit + to receive − to pay + PKR cash and bank"
               + (f" − PKR {fmt(now['later_charges'])} of charges paid later on that stock." if now["later_charges"]
                  else "."))
    done = activity(first, last)
    st.markdown(f"**Year-to-date {active_year()}**")
    kpis([(k, done[k]) for k in ("Sales (PKR)", "Sales Returns (PKR)", "Purchases, goods (PKR)", "Duty (PKR)",
                                 "Freight (PKR)", "Transport (PKR)", "Gross Profit (PKR)", "Wastage Loss (PKR)",
                                 "Operating Expenses (PKR)", "Net Operating Profit (PKR)",
                                 "Partner Shared Expense Recoveries (PKR)", "Partner Profit Shares Paid (PKR)", "Net Profit, Our Share (PKR)")])
    stock = inventory_rows(last)
    st.subheader("Stock by polymer")
    totals = polymer_totals(stock)
    if totals:
        full_table(totals, list(totals[0]))
    else:
        st.caption("No polymers yet.")
    if len({(r["Polymer"], r["Kg/Bag"]) for r in stock if r["Bags"] > 1e-6}) > len(
            {r["Polymer"] for r in stock if r["Bags"] > 1e-6}):
        st.caption("Some polymers are stocked in more than one bag size, so their bag totals mix sizes.")
    st.subheader("Stock by container / local purchase")
    sold_out = st.toggle("Show sold-out lots", key="inv_sold_out")
    lots = [r for r in stock if sold_out or r["Bags"] > 1e-6]
    if lots:
        full_table(stock_table_rows(lots), STOCK_COLUMNS)
        with st.expander("View Cost Breakdown"):
            st.caption("Per polymer line. Duty, Freight and Transport are the line's share of the whole purchase.")
            full_table(cost_rows(lots), list(cost_rows(lots)[0]))
    else:
        st.caption("No stock to show." if stock else "No polymers yet. Add your first one below.")
    if now["in_transit"]:
        st.caption("Containers still in transit are not listed here. See Pending / In-Transit Containers.")
    if read_only():
        return
    if polymer_options():
        with st.expander("Rename a polymer"):
            pid = pick("Polymer", polymer_options(), "rename_polymer_pick", optional=False)
            if pid:
                watch(f"rename_polymer_{pid}", ("polymers", "id=?", (pid,)))
            new = st.text_input("New name", key=K("rename_polymer", "name"))
            if st.button("Rename polymer", key=K("rename_polymer", "save")):
                act("rename_polymer", lambda: rename_polymer(pid, new), "Polymer renamed.",
                    watched=f"rename_polymer_{pid}")
    with st.expander("Add Polymer / Opening Stock", expanded=not polymer_options()):
        add_polymer_form()


def add_polymer_form() -> None:
    form = "add_polymer"
    a, b = st.columns(2)
    with a:
        chosen = pick("Polymer", [(0, NEW_POLYMER), *polymer_options()], K(form, "polymer"), 0, optional=False)
    existing = one("SELECT bag_weight_kg FROM polymers WHERE id=?", (chosen,)) if chosen else None
    name = ""
    with b:
        weight = comma_number_input("Kg per bag", K(form, f"weight_{chosen or 0}"),
                                    existing["bag_weight_kg"] if existing else 25.0)
    if not existing:
        name = st.text_input("Polymer type", key=K(form, "name"), placeholder="e.g. HDPE Film Grade")
    st.markdown("**Opening stock**" + ("" if existing else " (optional for a new polymer)"))
    a, b, c = st.columns(3)
    with a:
        bags = comma_number_input("Opening bags", K(form, "bags"), 0.0)
    with b:
        rate = comma_number_input("Rate per kg (PKR)", K(form, "rate"))
    with c:
        method = st.selectbox("Payment Method", [OPENING, *DEAL_METHODS], key=K(form, "pay"))
    party_id = opening_supplier_pick(form) if method == OPENING else party_pick("Supplier", form)
    account_id, problem, refs = None, None, None
    if method == OPENING:
        st.caption("Brought-forward stock: the supplier is recorded for reference only. No money moves and nothing "
                   "is added to their ledger. Put any duty, freight or transport into the rate.")
    else:
        method, account_id, problem = settlement_inputs(form, {}, buying=True, chosen=method)
        refs = ref_inputs(form, {})
    st.caption("Date the stock before any sales of it.")
    opening_at = when_input(form)
    if existing and not bags:
        problem = "Enter the opening bags."
    elif bags and not rate:
        problem = "Enter the rate per kg."
    elif (bags or method != OPENING) and not party_id:
        problem = "Choose the supplier. It cannot be left blank."
    if save_button("Save opening stock" if existing else "Add polymer", form, problem):
        act(form, lambda: add_polymer(name, weight, bags if bags is not None else 0.0, rate, party_id, opening_at,
                                      account_id, method, refs, chosen or None),
            "Opening stock saved." if existing else "Polymer added.")


def return_form(kind: str) -> None:
    form = f"return_{kind}"
    selling = kind == "sale"
    lots = lot_map()
    options = {}
    conn = connect()
    try:
        rows = conn.execute("SELECT * FROM sales WHERE is_void=0 AND purchase_id IS NOT NULL ORDER BY created_at DESC, "
                            "id DESC" if selling else "SELECT * FROM purchases WHERE is_void=0 AND party_id IS NOT "
                            "NULL ORDER BY created_at DESC, id DESC").fetchall()
        for d in rows:
            free = d["bags_sold" if selling else "bags_bought"] - returned_bags(conn, kind, d["id"])
            if not selling:
                free = min(free, d["remaining_bags"] or 0)
            if free <= 1e-6:
                continue
            lot = lots.get(d["purchase_id"] if selling else d["id"])
            who = d["customer" if selling else "supplier"]
            label = (f"{d['invoice_no'] + ' · ' if selling else ''}{d['polymer_type']} · {lot_reference(lot)} · {who} "
                     f"· {d['created_at'][:10]} · {fmt(free)} bags returnable")
            options[d["id"]] = (label, dict(d), free)
    finally:
        conn.close()
    if not options:
        st.info("There is nothing to return yet.")
    else:
        line_id = pick("Sale being returned" if selling else "Lot being returned to the supplier",
                       [(k, v[0]) for k, v in options.items()], K(form, "line"), optional=False)
        when = when_input(form)
        bags = comma_number_input("Bags returned", K(form, "bags"))
        method = st.selectbox("Settlement", DEAL_METHODS, key=K(form, "method"))
        account_id, problem, refund, override = None, None, None, False
        if method == CREDIT:
            st.caption("No money moves. The party's balance is reduced.")
        else:
            account_id = account_pick("Refund paid from" if selling else "Refund received into", form, method)
            st.caption("The money is refunded now. For a cheque that has not cleared, choose Credit / On Account "
                       "and record a Party Payment when it clears.")
            if not account_id:
                problem = "Choose the account for the refund."
        if method != CREDIT and line_id and bags:
            d = options[line_id][1]
            value = bags * d["bag_weight_kg"] * d["sell_price_per_kg" if selling else "buy_price_per_kg"]
            conn = connect()
            try:
                state = refund_position(conn, line_id, kind)
            finally:
                conn.close()
            st.caption(f"{state['invoice'][0].upper() + state['invoice'][1:]}: PKR {fmt(state['total'])} · paid PKR {fmt(state['paid'])} · "
                       f"still owed PKR {fmt(state['outstanding'])} · can be refunded PKR {fmt(state['refundable'])}")
            refund = comma_number_input("Money to refund now (PKR)" if selling else "Money received back now (PKR)", K(form, f"refund_{line_id}_{bags}"),
                                        default_refund(state, value))
            if refund is None:
                problem = "Enter the money to refund (0 is fine)."
            else:
                st.caption(f"PKR {fmt(max(value - refund, 0))} of this return reduces what "
                           + ("the customer owes." if selling else "you owe the supplier."))
                if refund > state["refundable"] + 0.005:
                    st.warning(f"This is more than {'the customer has' if selling else 'you have'} paid on it "
                               f"(PKR {fmt(state['refundable'])}).")
                    override = st.checkbox("Refund it anyway", key=K(form, f"override_{line_id}_{bags}_{refund}"))
                    if not override:
                        problem = "Reduce the refund, or tick 'Refund it anyway'."
            if refund == 0 and problem == "Choose the account for the refund.":
                problem = None
        reason = st.text_input("Reason for the return (required)", key=K(form, "why"))
        refs = ref_inputs(form, {})
        if line_id and bags:
            d = options[line_id][1]
            price = d["sell_price_per_kg" if selling else "buy_price_per_kg"]
            kg = bags * d["bag_weight_kg"]
            st.info(f"{fmt(kg)} kg × PKR {fmt(price)} per kg = **PKR {fmt(kg * price)}**"
                    + ("" if selling else " (goods price only; duty and freight are not refunded)"))
        if save_button("Save return", form, problem):
            act(form, lambda: add_return(kind, when, line_id, bags, method, account_id, reason, refs, refund,
                                         override), "Return {result} saved.")
    done = {r["id"]: r for r in in_year(
        query("SELECT * FROM returns WHERE is_void=0 AND kind=? ORDER BY id DESC", (kind,)))}
    if done:
        st.markdown("**Void a return**")
        rid = st.selectbox("Return", list(done), index=None, key=f"{form}_void_pick", placeholder="Choose…",
                           format_func=lambda i: f"{done[i]['return_no']} · {done[i]['polymer_type']} · "
                                                 f"{fmt(done[i]['bags'])} bags · {done[i]['party_name']}")
        if rid:
            watch(f"void_{form}_{rid}", ("returns", "id=?", (rid,)))
        why = st.text_input("Reason for voiding", key=K(form, "void_why"))
        if st.button("Void return", key=K(form, "void")):
            act(form, lambda: (require(rid, "Choose the return."), void_return(rid, why)), "Return voided.",
                watched=f"void_{form}_{rid}")


def returns_table(kind: str) -> None:
    lots = lot_map()
    refunds = {r["reference_id"]: r["amount"] for r in query(
        "SELECT reference_id, amount FROM payments WHERE reference_type=? AND is_void=0", (f"{kind}_return",))}
    rows = [{"Return": r["return_no"], "Date": r["created_at"], "Polymer": r["polymer_type"],
             "Source ID": lot_reference(lots.get(r["purchase_id"])), "Party": r["party_name"], "Bags": r["bags"],
             "Kg": r["weight_kg"], "Price/kg": r["price_per_kg"], "Amount (PKR)": r["amount"],
             "Settlement": r["payment_method"], "Money Refunded (PKR)": refunds.get(r["id"], 0.0), "Reason": r["reason"],
             "Status": "VOID" if r["is_void"] else "Active"}
            for r in in_year(query("SELECT * FROM returns WHERE kind=? ORDER BY created_at DESC, id DESC", (kind,)))]
    if rows:
        st.subheader("Sales returns" if kind == "sale" else "Purchase returns")
        render_fit_table(rows, f"returns_{kind}", compact=["Return", "Date", "Polymer", "Party", "Bags",
                                                           "Amount (PKR)", "Status"])


def page_profit() -> None:
    year = active_year()
    low, high = date(year, 1, 1), date(year, 12, 31)
    a, b = st.columns(2)
    start = a.date_input("From", value=low, key=f"pl_from_{year}", min_value=low, max_value=high) or low
    end = b.date_input("To", value=high, key=f"pl_to_{year}", min_value=low, max_value=high) or high
    rows = profit_and_loss(start.isoformat(), end.isoformat())
    total = pl_totals(rows)
    kpis([(k, total[k]) for k in ("Gross Profit", "Wastage Loss", "Operating Expenses", "Net Operating Profit",
                                  "Partner Shared Expense Recoveries", "Partner Profit Shares Paid",
                                  "Net Profit (Our Share)")])
    st.caption("Net Operating Profit = Gross Profit − Wastage Loss − Operating Expenses − duty/freight not "
               "recovered on purchase returns. Gross Profit = Sales − Sales Returns − Cost of Goods Sold.")
    render_fit_table(rows[::-1], "pl", loss_column="Net Profit (Our Share)", empty="No entries in this period.",
                     compact=["Month", "Gross Profit", "Wastage Loss", "Operating Expenses", "Net Operating Profit",
                              "Partner Shared Expense Recoveries", "Partner Profit Shares Paid",
                              "Net Profit (Our Share)"])
    st.markdown("**Excel export**")
    report_export("pl_xlsx", "Profit_And_Loss",
                  dates=(start if start != low else None, end if end != high else None))


def page_reports() -> None:
    st.caption("Sheets list the oldest entry first. Every file carries its Report Period in the Summary sheet "
               "and its name.")
    choice = st.selectbox("Report", ["Full Summary Workbook", *REPORT_SHEETS],
                          format_func=lambda n: n.replace("_", " "), key="report_choice")
    only = None if choice == "Full Summary Workbook" else choice
    report_export(f"rep_{only}", only)


def page_documents() -> None:
    with st.expander("Business name on printed documents", expanded=not get_setting("business_name")):
        name = st.text_input("Business name", value=get_setting("business_name"), key=K("business", "name"))
        contact = st.text_area("Address / phone", value=get_setting("business_contact"),
                               key=K("business", "contact"))
        if st.button("Save details", key=K("business", "save")):
            act("business", lambda: save_business(name, contact), "Saved.")
    kind = st.radio("Document", ["Sales invoice", "Delivery Order (DO)", "Payment receipt / voucher"], horizontal=True, key="doc_kind")
    if kind == "Sales invoice":
        options = {r["invoice_no"]: f"{r['invoice_no']} · {r['created_at'][:10]} · {r['customer']} · PKR {fmt(r['t'])}"
                   for r in query("SELECT invoice_no, MIN(created_at) AS created_at, customer, SUM(total_sale) AS t "
                                  "FROM sales WHERE is_void=0 GROUP BY invoice_no ORDER BY created_at DESC")
                   if str(r["created_at"]).startswith(str(active_year()))}
        build = invoice_html
    elif kind == "Delivery Order (DO)":
        options = {r["invoice_no"]: f"{r['invoice_no']} · {r['created_at'][:10]} · {r['customer']} · {fmt(r['b'])} bags"
                   for r in query("SELECT invoice_no, MIN(created_at) AS created_at, customer, SUM(bags_sold) AS b "
                                  "FROM sales WHERE is_void=0 GROUP BY invoice_no ORDER BY created_at DESC")
                   if str(r["created_at"]).startswith(str(active_year()))}
        build = delivery_order_html
    else:
        options = {r["id"]: f"{'ADJ' if is_adjustment(r) else 'RC' if r['direction'] == 'Received' else 'PV'}-{r['id']} · {r['created_at'][:10]} · "
                            f"{r['party_name']} · PKR {fmt(r['amount'])}"
                            + (f" · {PARTNER_TYPES[r['partner_type']]}" if r["partner_type"] else "")
                   for r in in_year(query("SELECT * FROM payments WHERE is_void=0 ORDER BY created_at DESC, id DESC"))}
        build = receipt_html
    if not options:
        st.info(f"Nothing to print in {active_year()}.")
        return
    chosen = st.selectbox("Choose", list(options), format_func=options.get, key=f"doc_pick_{kind}")
    name = f"{kind.split()[0].lower()}_{chosen}.html"
    if build is delivery_order_html:
        st.caption("Dispatch details are printed only, not saved. Press Tab or click outside a box before printing.")
        left, right = st.columns(2)
        dispatch = {}
        for key, label in DO_FIELDS:
            where = right if key in ("address", "remarks") else left
            box = where.text_area if key in ("address", "remarks") else where.text_input
            dispatch[key] = box(label, key=f"do_{key}_{chosen}",
                                placeholder=CNIC_PLACEHOLDER if key == "cnic" else None)
        page, name = build(chosen, dispatch), f"delivery_order_{chosen}.html"
    else:
        page = build(chosen)
    st.download_button("Download (open it, then Print / Save as PDF)", page, mime="text/html", on_click="ignore",
                       file_name=name, key="doc_download")
    st.iframe(page, height=640)


# ---------- PIN lock ----------
@st.cache_resource
def pin_attempts() -> dict:
    """Shared by every browser session, so reloading the page does not reset the count."""
    return {"failed": 0, "wait_until": 0.0}


def pin_gate() -> None:
    """Stops the script here until this browser session has entered the PIN."""
    stored = lock_hash()
    if not stored or st.session_state.get("unlocked") == stored:
        return
    st.title("Polymer Inventory")
    with st.form("unlock", clear_on_submit=True):
        pin = st.text_input("PIN / Passcode", type="password")
        sent = st.form_submit_button("Unlock", type="primary")
    if sent:
        attempts = pin_attempts()
        wait = attempts["wait_until"] - monotonic()
        if wait > 0:
            st.error(f"Too many wrong tries. Wait {int(wait) + 1} seconds.")
        elif pin_matches(pin, stored):
            attempts["failed"] = 0
            st.session_state["unlocked"] = stored
            st.rerun()
        else:
            attempts["failed"] += 1
            if attempts["failed"] % 5 == 0:
                attempts["wait_until"] = monotonic() + min(30 * attempts["failed"] // 5, 300)
            st.error("Wrong PIN.")
    st.caption("Forgot it? See README, \"PIN lock\".")
    st.stop()


def security_panel() -> None:
    stored, on = get_setting("pin_hash"), bool(lock_hash())
    with st.expander(f"PIN lock: {'on' if on else 'off'}", expanded=not stored):
        if not on:
            st.warning("Set a PIN before sharing the Wi-Fi address. Without it, anyone on this Wi-Fi can view and "
                       "change your data.")
        current = st.text_input("Current PIN", type="password", key=K("pin", "current")) if stored else ""
        new = st.text_input("New PIN" if stored else "Choose a PIN", type="password", key=K("pin", "new"))
        again = st.text_input("Repeat it", type="password", key=K("pin", "again"))
        want = st.toggle("Require the PIN", value=on or not stored, key=K("pin", "on"))
        if st.button("Save PIN settings", key=K("pin", "save")):
            def apply():
                require(new == again, "The two new PINs do not match.")
                save_pin(want, new or None, current)
                st.session_state["unlocked"] = get_setting("pin_hash")  # stay signed in on this device
            act("pin", apply, "PIN settings saved.")
        if on and st.button("Lock now", key="lock_now"):
            st.session_state.pop("unlocked", None)
            for key in [k for k in st.session_state if str(k).endswith("_built")]:
                del st.session_state[key]
            st.rerun()


def page_entries() -> None:
    if read_only():
        recent_purchases()
        return
    if active_year() != today().year:
        st.warning(f"You are viewing {active_year()}. A new entry is dated today unless you change its date.")
    choice = st.radio("Entry type", ["Buy Polymer", "Sell Polymer", "Sales Return", "Purchase Return",
                                     "Party Payment", "Bank Transfer", "Cash Deposit to Bank", "Wastage",
                                     "Deposit / Expense", "Quick Add Party"],
                      horizontal=True, key="entry_type")
    with st.container(border=True):
        if choice == "Buy Polymer":
            buy_form()
        elif choice == "Sell Polymer":
            sale_form("sell")
        elif choice == "Sales Return":
            return_form("sale")
        elif choice == "Purchase Return":
            return_form("purchase")
        elif choice == "Party Payment":
            payment_form("pay")
        elif choice == "Bank Transfer":
            transfer_form("transfer")
        elif choice == "Cash Deposit to Bank":
            transfer_form("cash_deposit", cash=True)
        elif choice == "Wastage":
            wastage_form("waste")
        elif choice == "Deposit / Expense":
            which = st.radio("Kind", ["Expense", "Direct Deposit"], horizontal=True, key="dep_exp")
            if which == "Expense":
                expense_form("expense")
                with st.expander("Add a new expense category"):
                    name = st.text_input("Category name", key=K("category", "name"))
                    if st.button("Add category", key=K("category", "save")):
                        act("category", lambda: add_category(name), "Category added.")
            else:
                deposit_form("deposit")
        else:
            quick_party_form("quick_party")
    with st.expander("Edit / Void an entry"):
        edit_void_panel("entries", EDITABLE)
    recent_purchases()


def recent_purchases() -> None:
    st.subheader("Recent purchases")
    recent = in_year(query(LOT_SQL + " WHERE p.is_void=0 ORDER BY p.created_at DESC, p.id DESC"))
    keys = [p["container_id"] or f"lot{p['id']}" for p in recent]
    newest = list(dict.fromkeys(keys))[:10]
    recent = [p for p, k in zip(recent, keys) if k in newest]
    rows = [{"Source ID": p["code"] or "Opening Stock", "Date": p["created_at"], "Polymer": p["polymer_type"],
             "Supplier": p["supplier"], "Bags": p["bags_bought"], "Kg": p["total_weight_kg"],
             "Total (PKR)": p["total_cost"]} for p in recent]
    render_fit_table(grouped([p["container_id"] or f"lot{p['id']}" for p in recent], rows,
                             ["Bags", "Kg", "Total (PKR)"], "Polymer", recent), "recent")


def grouped(keys: list, rows: list[dict], sums: list[str], label: str, source: list[dict]) -> list[dict]:
    """One summary row per invoice / purchase with its lines indented below. `rows` stay as they are for export."""
    groups: dict = {}
    for key, row, record in zip(keys, rows, source):
        groups.setdefault(key, []).append((row, record.get("is_void")))
    out = []
    for members in groups.values():
        if len(members) == 1:
            out.append(members[0][0])
            continue
        lines = [r for r, _ in members]
        live = [r for r, void in members if not void] or lines
        head = {c: lines[0][c] if all(r[c] == lines[0][c] for r in lines) else None for c in lines[0]}
        for c in sums:
            head[c] = sum(r[c] or 0 for r in live)
        head[label] = f"{len(lines)} lines"
        if "Polymer" in head:
            head["Polymer"] = ", ".join(dict.fromkeys(r["Polymer"] for r in lines))
        if "Source ID" in head and head["Source ID"] is None:
            head["Source ID"] = "Several"
        out.append(head)
        first = next(iter(head))
        for r in reversed(lines):  # history is newest first; lines read in entry order
            child = {c: (None if head[c] == v and c not in ("Polymer", "Source ID", *sums) else v)
                     for c, v in r.items()}
            child[first] = INDENT
            out.append(child | {"_child": True})
    return out


def page_purchases() -> None:
    show_void = st.toggle("Show voided", key="ph_void")
    data = in_year(query(LOT_SQL + ('' if show_void else ' WHERE p.is_void=0')
                         + " ORDER BY p.created_at DESC, p.id DESC"))
    for d in data:
        d["source"] = d["code"] or "Opening Stock"
    with st.expander("Filters"):
        data = date_filter(data, "ph")
        data = value_filter(data, "source", "Source ID (Container / LP)", f"ph_source_{active_year()}")
        a, b, c = st.columns(3)
        with a:
            data = value_filter(data, "polymer_type", "Polymer", f"ph_poly_{active_year()}")
        with b:
            data = value_filter(data, "supplier", "Supplier", f"ph_sup_{active_year()}")
        with c:
            data = value_filter(data, "currency", "Currency", "ph_cur")
    live = [d for d in data if not d["is_void"]]
    kg = sum(d["total_weight_kg"] for d in live)
    total = sum(d["total_cost"] for d in live)
    kpis([("Purchases", len(live)), ("Weight (kg)", kg),
          ("Goods cost (PKR)", sum(d["base_total_cost"] for d in live)),
          ("Charges (PKR)", sum(d["duty_pkr"] + d["freight_pkr"] + d["transport_pkr"] for d in live)),
          ("Landed cost (PKR)", total), ("Avg landed/kg", total / kg if kg else 0)])
    rows = [{"Source ID": d["source"], "Date": d["created_at"], "No.": d["id"], "Polymer": d["polymer_type"],
             "Supplier": d["supplier"],
             "Bags": d["bags_bought"], "Kg/Bag": d["bag_weight_kg"], "Kg": d["total_weight_kg"],
             "Currency": d["currency"], "Foreign Rate/kg": d["foreign_rate_per_kg"],
             "FX Rate": d["fx_rate_to_pkr"], "PKR/kg": d["buy_price_per_kg"],
             "Goods (PKR)": d["base_total_cost"], "Duty (PKR)": d["duty_pkr"],
             "Freight (PKR)": d["freight_pkr"], "Transport (PKR)": d["transport_pkr"], "Total (PKR)": d["total_cost"],
             "Payment Method": d["payment_method"], "Cheque No.": d["cheque_no"],
             "Reference No.": d["reference_no"],
             "Status": "VOID" if d["is_void"] else "In Transit" if d["clearance_status"] == PENDING else "Active", "Void Reason": d["void_reason"]} for d in data]
    shown = grouped([d["container_id"] or f"lot{d['id']}" for d in data], rows,
                    ["Bags", "Kg", "Goods (PKR)", "Duty (PKR)", "Freight (PKR)", "Transport (PKR)", "Total (PKR)"],
                    "Polymer", data)
    render_fit_table(shown, "purchases", compact=["Source ID", "Date", "Polymer", "Supplier", "Bags", "Kg", "PKR/kg",
                                                "Total (PKR)", "Payment Method"] + (["Status"] if show_void else []))
    chosen = lambda k: st.session_state.get(f"{k}_{active_year()}")
    st.markdown("**Excel export**")
    report_export("ph_xlsx", "Purchases", {"_source": chosen("ph_source"), "polymer_type": chosen("ph_poly"),
                                           "supplier": chosen("ph_sup"), "currency": st.session_state.get("ph_cur")},
                  screen_dates("ph"))
    returns_table("purchase")
    boxes = year_boxes()
    if boxes and not read_only():
        with st.expander("Change / Void a container or local purchase"):
            bid = st.selectbox("Container / Local Purchase", list(boxes), key="box_pick",
                               format_func=lambda i: source_name(boxes[i]["container_code"], boxes[i]["kind"]))
            box_panel(bid, boxes[bid])


def box_panel(bid: int, box: dict) -> None:
    """Change or void a whole container / local purchase."""
    form = f"box_{bid}"
    watch(form, ("containers", "id=?", (bid,)), ("purchases", "container_id=?", (bid,)))
    code = None
    if box["kind"] == "container":
        code = st.text_input("Container ID / Number", value=box["container_code"], key=K(form, "code"))
    currency = st.selectbox("Currency", CURRENCIES, index=index_of(CURRENCIES, box["currency"]),
                            key=K(form, "currency"))
    fx = comma_number_input("PKR per 1 unit", K(form, "fx"), box["fx_rate_to_pkr"])
    if st.button("Save changes", key=K(form, "save")):
        act(form, lambda: change_container(bid, currency, fx, code=code), "Changes saved.")
    why = st.text_input("Reason for voiding", key=K(form, "why"))
    if st.button("Void all of it", key=K(form, "void")):
        act(form, lambda: change_container(bid, void_reason=why), "Voided.")


def page_pending() -> None:
    st.caption("Containers bought but not yet cleared at the warehouse. They are not sellable stock. Payments "
               "and supplier balances already stand on their original dates.")
    lines = in_transit_lines()
    if not lines:
        st.info("No containers are in transit.")
        return
    rows = pending_rows(lines)
    render_fit_table(rows, "pending")
    if read_only():
        st.info(f"{active_year()} is read-only.")
        return
    codes = {p["container_id"]: f"Container {p['code']}" for p in lines}
    bid = st.selectbox("Container", list(codes), format_func=codes.get, key="pending_pick")
    mine = [p for p in lines if p["container_id"] == bid]
    refs = (("containers", "id=?", (bid,)), ("purchases", "container_id=?", (bid,)))

    st.markdown("**Clear to Warehouse** (the whole container)")
    form = f"clear_{bid}"
    watch(form, *refs)
    bought = date.fromisoformat(max(p["created_at"][:10] for p in mine))
    first = max(bought, date.fromisoformat(editable_from()))
    day = st.date_input("Clearance Date", value=today(), min_value=first, max_value=today(), key=K(form, "day"))
    if st.button("Clear to Warehouse", key=K(form, "go"), type="primary"):
        act(form, lambda: clear_container(bid, day), "Container {result} cleared into stock.")

    with st.expander("Edit a polymer line (date, supplier, bags, rate)"):
        names = {p["id"]: f"#{p['id']} · {p['polymer_type']} · {fmt(p['bags_bought'])} bags" for p in mine}
        line_id = st.selectbox("Line", list(names), format_func=names.get, key=f"pending_line_{bid}")
        form = f"pending_edit_{line_id}"
        watch(form, *refs)
        purchase_form(form, one("SELECT * FROM purchases WHERE id=?", (line_id,)))
    with st.expander("Change Container ID / currency, or void the whole container"):
        box_panel(bid, one("SELECT * FROM containers WHERE id=?", (bid,)))


def page_sales() -> None:
    show_void = st.toggle("Show voided", key="sh_void")
    data = in_year(query(f"SELECT * FROM sales {'' if show_void else 'WHERE is_void=0'} "
                         "ORDER BY created_at DESC, id DESC"))
    lots = lot_map()
    for d in data:
        lot = lots.get(d["purchase_id"])
        d["source"] = (lot["code"] or "Opening Stock") if lot else "—"
        d["ids"] = source_ids(lot)
    parts: dict[tuple, list[int]] = {}
    for d in query("SELECT id, invoice_no, line_no FROM sales WHERE is_void=0 ORDER BY id"):
        parts.setdefault((d["invoice_no"], d["line_no"]), []).append(d["id"])
    with st.expander("Filters"):
        data = date_filter(data, "sh")
        a, b = st.columns(2)
        with a:
            data = value_filter(data, "invoice_no", "Invoice", f"sh_invoice_{active_year()}")
        with b:
            data = value_filter(data, "source", "Source ID (Container / LP)", f"sh_source_{active_year()}")
        a, b = st.columns(2)
        with a:
            data = value_filter(data, "polymer_type", "Polymer", f"sh_poly_{active_year()}")
        with b:
            data = value_filter(data, "customer", "Customer", f"sh_cust_{active_year()}")

    def line_text(d):
        ids = parts.get((d["invoice_no"], d["line_no"]), [])
        if len(ids) > 1 and d["id"] in ids:
            return f"{d['line_no']} (split {ids.index(d['id']) + 1} of {len(ids)})"
        return str(d["line_no"])

    live = [d for d in data if not d["is_void"]]
    total = sum(d["total_sale"] for d in live)
    profit = sum(d["gross_profit"] for d in live)
    kpis([("Invoices", len({d["invoice_no"] for d in live})), ("Weight (kg)", sum(d["total_weight_kg"] for d in live)),
          ("Sales value (PKR)", total), ("Total Gross Profit (PKR)", profit),
          ("Margin %", f"{fmt(profit / total * 100 if total else 0)}%")])
    rows = [{"Invoice": d["invoice_no"], "Line": line_text(d), "Date": d["created_at"], "No.": d["id"],
             "Polymer": d["polymer_type"], "Source ID": d["source"], "Customer": d["customer"],
             "Bags": d["bags_sold"], "Kg/Bag": d["bag_weight_kg"], "Kg": d["total_weight_kg"],
             "Price/kg": d["sell_price_per_kg"], "Sale (PKR)": d["total_sale"],
             "Payment Method": d["payment_method"], "Cheque No.": d["cheque_no"],
             "Reference No.": d["reference_no"],
             "Cost/kg": d["cost_per_kg_at_sale"], "Gross Profit": None if d["is_void"] else d["gross_profit"],
             "Status": "VOID" if d["is_void"] else ("Loss" if d["gross_profit"] < 0 else "Active"),
             "Void Reason": d["void_reason"]} for d in data]
    shown = grouped([d["invoice_no"] for d in data], rows, ["Bags", "Kg", "Sale (PKR)", "Gross Profit"], "Line", data)
    render_fit_table(shown, "sales", loss_column="Gross Profit",
                     compact=["Invoice", "Line", "Date", "Polymer", "Source ID", "Customer", "Bags", "Sale (PKR)",
                              "Payment Method", "Gross Profit", "Status"])
    chosen = lambda k: st.session_state.get(f"{k}_{active_year()}")
    st.markdown("**Excel export**")
    report_export("sh_xlsx", "Sales", {"Invoice_No": chosen("sh_invoice"), "_source": chosen("sh_source"),
                                       "polymer_type": chosen("sh_poly"), "customer": chosen("sh_cust")},
                  screen_dates("sh"))
    if any(d["kind"] == "sale" for d in in_year(query("SELECT * FROM returns WHERE is_void=0"))):
        st.caption("The sales figures above are before returns. Profit & Loss shows them net of returns.")
    returns_table("sale")


def page_charges() -> None:
    groups = {}
    for d in in_year(query(LOT_SQL + " WHERE p.is_void=0 ORDER BY p.created_at DESC, p.id DESC")):
        name = source_name(d["code"], d["kind"])
        if not d["code"]:
            name = f"Opening Stock: {d['polymer_type']} ({d['created_at'][:10]})"
        key = d["container_id"] or f"lot{d['id']}"
        g = groups.setdefault(key, {"Container / Local Purchase": name, "Landing Cost (PKR)": 0, "Duty (PKR)": 0,
                                    "Freight (PKR)": 0, "Transport (PKR)": 0, "Updated Total (PKR)": 0, "_kg": 0})
        for label, col in (("Landing Cost (PKR)", "base_total_cost"), ("Duty (PKR)", "duty_pkr"),
                           ("Freight (PKR)", "freight_pkr"), ("Transport (PKR)", "transport_pkr"),
                           ("Updated Total (PKR)", "total_cost"), ("_kg", "total_weight_kg")):
            g[label] += d[col]
    for g in groups.values():
        g["Updated Avg Cost/kg"] = g["Updated Total (PKR)"] / g["_kg"]
    done = activity(*year_range())
    totals = [done[f"{t} (PKR)"] for t in CHARGE_TYPES]
    kpis([(f"Total {t} (PKR)", v) for t, v in zip(CHARGE_TYPES, totals)] + [
        ("Combined Charges (PKR)", sum(totals)),
        ("Sources with Charges", sum(g["Updated Total (PKR)"] - g["Landing Cost (PKR)"] > EPS
                                              for g in groups.values()))])
    unpaid = query("SELECT id FROM import_charges WHERE is_void=0 AND account_id IS NULL ORDER BY id")
    if unpaid:
        numbers = ", ".join(f"#{x['id']}" for x in unpaid)
        st.warning(f"Older charges with no account: {numbers}. Any on a supplier's purchase still count in what "
                   "you owe them. Edit each one and choose the account that paid it.")
    if not read_only():
        with st.expander("Add Duty / Freight / Transport", expanded=True):
            charge_form("add_charge")
    st.subheader(f"Goods bought in {active_year()}, by container / local purchase")
    render_fit_table(list(groups.values()), "sources")
    st.subheader("Charges log")
    show_void = st.toggle("Show voided", key="ch_void")
    boxes = {b["id"]: source_name(b["container_code"], b["kind"]) for b in query("SELECT * FROM containers")}
    lots = lot_map()

    def charge_for(c):
        if c["container_id"]:
            return boxes.get(c["container_id"])
        lot = lots.get(c["purchase_id"])
        return source_name(lot["code"], lot["kind"]) if lot else None

    log = [{"No.": c["id"], "Date": c["created_at"], "For": charge_for(c),
             "Charge": c["charge_type"], "Amount (PKR)": c["amount_pkr"], "Paid to / Ref": c["vendor_or_ref"],
            "Account": c["account_name"], "Notes": c["notes"],
            "Status": "VOID" if c["is_void"] else "Active", "Void Reason": c["void_reason"]}
           for c in in_year(query("SELECT i.*, a.account_name FROM import_charges i LEFT JOIN bank_accounts a "
                                  f"ON a.id=i.account_id {'' if show_void else 'WHERE i.is_void=0'} "
                                  "ORDER BY i.created_at DESC, i.id DESC"))]
    render_fit_table(log, "charges", compact=["No.", "Date", "For", "Charge", "Amount (PKR)",
                                             "Paid to / Ref", "Account"] + (["Status"] if show_void else []))
    with st.expander("Edit / Void a charge"):
        edit_void_panel("charges", ["Duty / Freight / Transport"])


def page_parties() -> None:
    first, last = year_range()
    summary = party_statement(first, last)
    receivable = sum(p["Balance"] for p in summary if p["Balance"] > 0)
    payable = -sum(p["Balance"] for p in summary if p["Balance"] < 0)
    kpis([("To Receive (PKR)", receivable), ("To Pay (PKR)", payable), ("Net (PKR)", receivable - payable)])
    st.caption(f"Opening = balance brought forward to 1 January {active_year()}; the other columns are that year's "
               "movement. + means they owe you, − means you owe them.")
    render_fit_table([{k: v for k, v in p.items() if k != "id" and not k.startswith("_")} for p in summary],
                     "parties", compact=["Party", "Phone", "Opening", "Balance", "Position"], empty="No parties yet.")
    if not read_only():
        with st.expander("Add / Manage Parties", expanded=not summary):
            st.markdown("**Add a party**")
            quick_party_form("add_party")
            if summary:
                st.markdown("**Change an existing party**")
                pid = pick("Party", parties_options(), "manage_party", optional=False)
                if pid:
                    p = one("SELECT * FROM parties WHERE id=?", (pid,))
                    form = f"manage_{pid}"
                    watch(form, ("parties", "id=?", (pid,)))
                    a, b = st.columns(2)
                    name = a.text_input("Name", value=p["name"], key=K(form, "name"))
                    phone = b.text_input("Phone number", value=p["phone"] or "", key=K(form, "phone"))
                    notes = st.text_input("Notes about party", value=p["notes"] or "", key=K(form, "notes"))
                    amount, direction, day = opening_inputs(form, p)
                    if st.button("Save party", key=K(form, "save")):
                        act(form, lambda: save_party(pid, name, phone, notes, -1 if amount is None else amount,
                                                     direction, day), "Party updated.")
    if not summary:
        return
    st.subheader("Party ledger")
    party_id = pick("Open ledger for", parties_options(), "ledger_party", optional=False)
    if not party_id:
        return
    p = next(x for x in summary if x["id"] == party_id)
    kpis([("Opening", p["Opening"]), ("Sales", p["Sales"]), ("Purchases", p["Purchases"]),
          ("Sales Returns", p["Sales Returns"]), ("Purchase Returns", p["Purchase Returns"]),
          ("Received", p["Received"]), ("Paid", p["Paid"]), ("Balance", p["Balance"]), ("Position", p["Position"])]
         + [(k, p[k]) for k in ("Shared Expense Adjustments (no cash)", "Profit Share Paid (no payable change)")
            if p[k]])
    render_fit_table(with_details(p["_rows"][::-1]), "ledger",
                     compact=["Date", "Entry", "Details", "Change", "Balance", "Position"])
    st.markdown("**Excel export of this ledger**")
    report_export(f"ledger_xlsx_{party_id}", "All_Ledgers", {"Party": [p["Party"]]})
    if read_only():
        return
    with st.expander("Record Payment"):
        payment_form(f"party_pay_{party_id}", party_id=party_id)
    with st.expander("Edit / Void this party's entries"):
        edit_void_panel(f"party_{party_id}", ["Purchase", "Sale", "Party Payment"], party_id=party_id)


def page_bank() -> None:
    accounts = accounts_with_balances()
    first, last = year_range()
    ctx = deal_context()
    statements = {a["id"]: account_statement(a, first, last, ctx) for a in accounts}
    if active_year() < today().year:
        for a in accounts:
            a["balance"] = statements[a["id"]]["closing"]
        st.caption(f"Balances at 31 December {active_year()}.")
    by_currency: dict[str, float] = {}
    for a in accounts:
        by_currency[a["currency"]] = by_currency.get(a["currency"], 0) + a["balance"]
    kpis([("Accounts", len(accounts))] + [(f"Total balance ({k})", v) for k, v in sorted(by_currency.items())])
    render_fit_table([{"Account": a["account_name"], "Type": a["account_type"], "Currency": a["currency"],
                       f"1 Jan {active_year()}": statements[a["id"]]["opening"],
                       "Set Balance": a["opening_balance"],
                       "Set On": a["opening_balance_set_at"],
                       "Opening Date": None if a["opening_balance_date"] == CASH_START[:10] else a["opening_balance_date"],
                       "Active": bool(a["is_active"]),
                       "Notes": a["notes"], "Balance": a["balance"]} for a in accounts],
                     "accounts", compact=["Account", "Type", "Currency", f"1 Jan {active_year()}", "Balance"],
                     empty="No accounts yet. Add one below.",
                     stack=dict.fromkeys(["Type", "Currency", "Set Balance", "Set On", "Opening Date", "Active",
                                          "Notes"], "Account"))
    if not read_only():
        bank_forms(accounts)
    if not accounts:
        return
    options = [(a["id"], f"{a['account_name']} ({a['currency']})") for a in accounts]
    with st.expander("History / Changes: balance resets"):
        render_fit_table(history_rows("bank_reset"), "reset_history", empty="No balance has been reset yet.")
    st.subheader("Ledger")
    view = st.selectbox("Show", [None] + [i for i, _ in options],
                        format_func=lambda i: "All Accounts" if i is None else dict(options)[i], key="bank_view")
    rows = [r for a in accounts if view is None or a["id"] == view for r in statements[a["id"]]["rows"]]
    rows.sort(key=lambda r: r["_order"])
    compact = ["Date", "Entry", "Details", "In", "Out", "Balance"]
    if view is None:
        compact.insert(1, "Account")
        st.caption("Balance is that row's own account balance after the entry.")
    render_fit_table(newest_first(rows), "bank_ledger", compact=compact,
                     stack=dict.fromkeys(["Account", "Details", "Method", "No."], "Entry"))
    if not read_only():
        with st.expander("Edit / Void transfers and deposits"):
            st.caption("Payments, purchases, sales, charges and expenses are changed where they were recorded.")
            edit_void_panel(f"bank_{view or 'all'}", ["Transfer", "Deposit"], account_id=view)


def bank_forms(accounts: list[dict]) -> None:
    with st.expander("Add Account", expanded=not accounts):
        form = "add_account"
        a, b = st.columns(2)
        name = a.text_input("Account name", key=K(form, "name"))
        kind = b.selectbox("Type", ACCOUNT_TYPES, key=K(form, "type"))
        opening = comma_number_input("Opening balance (PKR)", K(form, "opening"), 0.0, allow_negative=True)
        st.caption("Opening balance date and time. The account counts as 0.00 before this date, and only entries "
                   "from this moment on are counted.")
        as_of = when_input(form)
        notes = st.text_input("Notes", key=K(form, "notes"))
        if st.button("Add account", key=K(form, "save"), type="primary"):
            act(form, lambda: add_account(name, kind, opening, as_of, notes), "Account added.")
    if not accounts:
        return
    options = [(a["id"], f"{a['account_name']} ({a['currency']})") for a in accounts]
    with st.expander("Rename an account"):
        aid = pick("Account", options, "rename_account_pick", optional=False)
        if aid:
            watch(f"rename_account_{aid}", ("bank_accounts", "id=?", (aid,)))
        new = st.text_input("New name", key=K("rename_account", "name"))
        if st.button("Rename account", key=K("rename_account", "save")):
            act("rename_account", lambda: rename_account(aid, new), "Account renamed.",
                watched=f"rename_account_{aid}")
    with st.expander("Change an opening balance date"):
        aid = pick("Account", options, "opening_date_pick", optional=False)
        if aid:
            account = next(x for x in accounts if x["id"] == aid)
            form = f"opening_date_{aid}"
            watch(form, ("bank_accounts", "id=?", (aid,)))
            saved = date.fromisoformat(account["opening_balance_date"] or today().isoformat())
            day = st.date_input("Opening balance date", value=saved, key=K(form, "day"),
                                min_value=min(saved, date(today().year - 1, 1, 1)), max_value=today())
            st.caption("The account counts as 0.00 before this date, unless it has earlier entries.")
            if st.button("Save opening date", key=K(form, "save")):
                act(form, lambda: set_opening_date(aid, day), "Opening balance date saved.")
    with st.expander("Set / Reset Balance"):
        form = "set_balance"
        account_id = pick("Account", options, K(form, "account"), optional=False)
        if account_id:
            watch(f"set_balance_{account_id}", ("bank_accounts", "id=?", (account_id,)))
        balance = comma_number_input("Actual balance", K(form, "balance"), allow_negative=True)
        as_of = when_input(form)
        st.caption("Entries dated before this moment stay in the list but no longer affect the balance.")
        a, b = st.columns(2)
        if a.button("Set balance", key=K(form, "save"), type="primary"):
            act(form, lambda: (require(account_id, "Choose an account."), set_balance(account_id, balance, as_of)),
                "Balance set.", watched=f"set_balance_{account_id}")
        if account_id:
            active = bool(next(x for x in accounts if x["id"] == account_id)["is_active"])
            if b.button("Hide from entry forms" if active else "Make active again", key=K(form, "active")):
                act(form, lambda: set_account_active(account_id, not active), "Account updated.",
                    watched=f"set_balance_{account_id}")


def page_expenses() -> None:
    show_void = st.toggle("Show voided", key="ex_void")
    data = in_year(query(f"SELECT * FROM expenses {'' if show_void else 'WHERE is_void=0'} "
                         "ORDER BY created_at DESC, id DESC"))
    search = st.text_input("Search", key="ex_search", placeholder="Title, person, reference, notes, details…")
    with st.expander("Filters"):
        data = date_filter(data, "ex")
        a, b = st.columns(2)
        with a:
            data = value_filter(data, "category", "Category", f"ex_cat_{active_year()}")
        with b:
            data = value_filter(data, "account_name", "Account", f"ex_acc_{active_year()}")
    if search.strip():
        needle = search.strip()
        data = [d for d in data if matches_search(d, needle)]
    live = [d for d in data if not d["is_void"]]
    month = today().strftime("%Y-%m") if active_year() == today().year else f"{active_year()}-12"
    kpis([("Expenses", len(live)), ("Total (PKR)", sum(d["amount"] for d in live)),
          ("This month (PKR)" if active_year() == today().year else "December (PKR)", sum(d["amount"] for d in live if d["created_at"].startswith(month))),
          ("Largest (PKR)", max((d["amount"] for d in live), default=0))])
    rows = [{"No.": d["id"], "Date": d["created_at"], "Title": d["title"], "Category": d["category"],
             "Amount (PKR)": d["amount"], "Account": d["account_name"], "Paid To": d["paid_to"],
             "Method": d["payment_method"], "Reference": d["reference_no"], "Notes": d["notes"],
             "Extra Details": "; ".join(f"{k}: {v}" for k, v in read_details(d["extra_details"]).items()),
             "Status": "VOID" if d["is_void"] else "Active", "Void Reason": d["void_reason"]} for d in data]
    render_fit_table(rows, "expenses", compact=["No.", "Date", "Title", "Category", "Amount (PKR)",
                                               "Paid To"] + (["Status"] if show_void else []))
    chosen = lambda k: st.session_state.get(f"{k}_{active_year()}")
    st.markdown("**Excel export**")
    report_export("ex_xlsx", "Expenses", {"category": chosen("ex_cat"), "account_name": chosen("ex_acc"),
                                          "_search": search.strip()}, screen_dates("ex"))
    with_details = {d["id"]: f"#{d['id']} · {d['title']}" for d in data if read_details(d["extra_details"])}
    if with_details:
        with st.expander("View extra details"):
            chosen = st.selectbox("Expense", list(with_details), format_func=with_details.get, key="ex_detail")
            raw = next(d for d in data if d["id"] == chosen)["extra_details"]
            render_fit_table([{"Name": k, "Value": str(v)} for k, v in read_details(raw).items()], "ex_details_table")
    if read_only():
        return
    with st.expander("Edit / Void an expense"):
        edit_void_panel("expenses", ["Expense"])


# =====================================================================
# Theme and layout
# =====================================================================
THEMES = {
    "Light": {"bg": "#f7f8fa", "surface": "#ffffff", "field": "#ffffff", "text": "#17202b",
              "muted": "#52606f", "border": "#c3ccd6", "accent": "#0b5cad", "on-accent": "#ffffff",
              "head": "#e8edf3", "stripe": "#f4f6f9", "loss": "#b00020", "scheme": "light"},
    "Dark": {"bg": "#11161d", "surface": "#19212b", "field": "#222c38", "text": "#eef2f7",
             "muted": "#aab6c5", "border": "#46566a", "accent": "#6cb2ff", "on-accent": "#08121f",
             "head": "#263241", "stripe": "#1e2732", "loss": "#ff8a8a", "scheme": "dark"},
    # Extra themes: the same layout and rules as above, plus their own fonts, profit/loss tones and button
    # polish (see extra_theme_css). "gain" and "loss" colour profit and loss figures; zero uses "muted".
    "Royal Purple (Dark)": {"bg":"#130f1c","surface":"#1c1729","field":"#261f38","text":"#f2eefb",
        "muted":"#b9b0d0","border":"#514575","accent":"#b794ff","on-accent":"#150a2b",
        "head":"#30274a","stripe":"#211b31","loss":"#ff8fa0","gain":"#5fd0a6","scheme":"dark"},
    "Graphite Amber (Dark)": {"bg": "#151617", "surface": "#1e2022", "field": "#282a2d", "text": "#f1eee7",
        "muted": "#aeaca5", "border": "#4b4b47", "accent": "#e2a43b", "on-accent": "#1d1403",
        "head": "#323335", "stripe": "#232527", "loss": "#ff9084", "gain": "#58cfa4", "scheme": "dark"},
    "Nordic Ledger (Dark)": {"bg": "#111923", "surface": "#19242f", "field": "#212f3d", "text": "#e9f2f7",
        "muted": "#9fb3c2", "border": "#3d5468", "accent": "#7fd8ea", "on-accent": "#06202a",
        "head": "#283a4b", "stripe": "#1d2a37", "loss": "#ff979b", "gain": "#62d6ac", "scheme": "dark"},
    "Forest / Emerald (Dark)": {"bg":"#0f1714","surface":"#16211d","field":"#1e2c26","text":"#ecf5f0",
        "muted":"#a7bdb2","border":"#3e5a4d","accent":"#4fc995","on-accent":"#05170f",
        "head":"#253a31","stripe":"#1a2823","loss":"#ff948c","gain":"#63d8b4","scheme":"dark"},
    "Warm Newsprint (Light)": {"bg": "#f3eee1", "surface": "#faf6ec", "field": "#fffcf4", "text": "#2a2620",
        "muted": "#605849", "border": "#c9bda3", "accent": "#98452b", "on-accent": "#ffffff",
        "head": "#e9e1cd", "stripe": "#f4efe2", "loss": "#9e1b2f", "gain": "#0c6149", "scheme": "light"},
    "Mint Lab (Light)": {"bg": "#eff6f3", "surface": "#fafdfc", "field": "#ffffff", "text": "#16241f",
        "muted": "#4b5f58", "border": "#b6cdc4", "accent": "#1d6b60", "on-accent": "#ffffff",
        "head": "#dcebe5", "stripe": "#eff6f4", "loss": "#ac1f36", "gain": "#056846", "scheme": "light"},
    "Cool Slate (Light)": {"bg":"#eef2f7","surface":"#f9fbfd","field":"#ffffff","text":"#151e2e",
        "muted":"#4a5770","border":"#b7c3d6","accent":"#3b3fb0","on-accent":"#ffffff",
        "head":"#dde5f0","stripe":"#eef2f8","loss":"#b0001f","gain":"#06684a","scheme":"light"},
}
# Font stacks use only fonts already on the computer (nothing is downloaded): (screen text, figures).
_SANS = 'system-ui, -apple-system, "Segoe UI", Roboto, sans-serif'
_MONO = 'ui-monospace, "Cascadia Mono", "SF Mono", Menlo, Consolas, "DejaVu Sans Mono", monospace'
THEME_FONTS = {
    "Royal Purple (Dark)": (f'"Avenir Next", "Segoe UI Variable Text", {_SANS}', _MONO),
    "Graphite Amber (Dark)": (f'"DIN Alternate", Bahnschrift, {_SANS}', _MONO),
    "Nordic Ledger (Dark)": (f'"Segoe UI Variable Text", "Helvetica Neue", {_SANS}', _MONO),
    "Forest / Emerald (Dark)": (_SANS, _MONO),
    "Warm Newsprint (Light)": ('"Iowan Old Style", "Palatino Linotype", Palatino, "Book Antiqua", serif',
                               'Cambria, "Times New Roman", "Liberation Serif", serif'),
    "Mint Lab (Light)": (f'Seravek, "Trebuchet MS", {_SANS}', _MONO),
    "Cool Slate (Light)": (_SANS, _MONO),
}
# Choices saved under an earlier name open as the theme that replaced it.
RENAMED_THEMES = {
    "Muted Amethyst / Plum Slate (Dark)": "Royal Purple (Dark)",
    "Warm Amber (Dark)": "Graphite Amber (Dark)",
    "Midnight Blue (Dark)": "Nordic Ledger (Dark)",
    "Paper / Sepia (Light)": "Warm Newsprint (Light)",
}
# "Same as System" is not a palette of its own: it is Light or Dark, whichever the device is set to.
SYSTEM_THEME = "Same as System"
THEME_CHOICES = [SYSTEM_THEME, *THEMES]
THEME_SETTING = "theme"

CSS = """
.stApp, [data-testid="stHeader"] { background: var(--bg); color: var(--text); }
[data-testid="stSidebar"] { background: var(--surface); border-right: 1px solid var(--border); }
.block-container { padding-top: 3.2rem; max-width: 1400px; }
.stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp p, .stApp label, .stApp li, .stApp summary,
[data-testid="stSidebar"] * , [data-testid="stWidgetLabel"] *, [data-testid="stHeader"] * { color: var(--text); }
[data-testid="stCaptionContainer"], [data-testid="stCaptionContainer"] p { color: var(--muted) !important; }
/* text, date and select inputs */
[data-baseweb="input"], [data-baseweb="base-input"], [data-baseweb="textarea"], [data-baseweb="select"] > div,
[data-testid="stTextInputRootElement"], [data-testid="stTextAreaRootElement"], [data-testid="stDateInputField"] {
  background: var(--field) !important; border-color: var(--border) !important; color: var(--text) !important; }
.stApp input, .stApp textarea { background: var(--field) !important; color: var(--text) !important;
  -webkit-text-fill-color: var(--text); caret-color: var(--text); }
.stApp input::placeholder, .stApp textarea::placeholder { color: var(--muted) !important;
  -webkit-text-fill-color: var(--muted); }
[data-baseweb="select"] *, [data-testid="stSelectbox"] div, [data-testid="stMultiSelect"] div { color: var(--text); }
[data-testid="stSelectbox"] [role="group"], [data-testid="stMultiSelect"] [role="group"],
[data-testid="stSelectbox"] > div > div, [data-testid="stMultiSelect"] > div > div {
  background-color: var(--field) !important; border-color: var(--border) !important; }
[data-baseweb="select"] svg, [data-testid="stSelectbox"] svg, [data-testid="stMultiSelect"] svg {
  fill: var(--text); color: var(--text); }
[data-baseweb="tag"], [data-testid="stMultiSelectTag"] { background: var(--head) !important; }
/* dropdown lists and calendar open outside the app container */
[data-baseweb="popover"] > div, [data-baseweb="menu"], [role="listbox"], [data-baseweb="calendar"],
[data-testid="stSelectboxVirtualDropdown"], [data-testid="stDateInputPopover"], [role="dialog"] {
  background: var(--field) !important; color: var(--text) !important; }
[role="option"], [role="option"] * , [data-baseweb="calendar"] *, [role="dialog"] * { color: var(--text) !important; }
[role="option"]:hover, [role="option"][aria-selected="true"], [role="option"][data-focused="true"] {
  background: var(--head) !important; }
[data-testid="stDateInputField"] span, [data-testid="stDateInputField"] svg,
[data-testid="stDateInput"] button { color: var(--text) !important; -webkit-text-fill-color: var(--text); }
[data-testid="stDateInputCalendar"] { background: var(--field) !important; border: 1px solid var(--border); }
[data-testid="stDateInputCalendar"] * { color: var(--text) !important; -webkit-text-fill-color: var(--text); }
[data-testid="stDateInputCalendar"] [aria-selected="true"],
[data-testid="stDateInputCalendar"] [data-selected] { background-color: var(--head); font-weight: 700; }
/* buttons */
.stApp button[kind="secondary"], .stApp [data-testid="stBaseButton-secondary"] {
  background: var(--field); border: 1px solid var(--border); color: var(--text); }
.stApp button[kind="primary"], .stApp [data-testid="stBaseButton-primary"] {
  background: var(--accent); border: 1px solid var(--accent); }
.stApp button[kind="primary"] *, .stApp [data-testid="stBaseButton-primary"] * { color: var(--on-accent) !important; }
/* expanders, containers, alerts */
[data-testid="stExpander"] details, [data-testid="stExpander"] summary {
  background: var(--surface) !important; border-color: var(--border) !important; }
[data-testid="stExpander"] svg { fill: var(--text); color: var(--text); }
[data-testid="stAlertContainer"] { background: var(--head) !important; border: 1px solid var(--border); }
[data-testid="stAlertContainer"] * { color: var(--text) !important; }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentError"]) { border: 2px solid var(--loss); }
[data-testid="stAlertContainer"]:has([data-testid="stAlertContentWarning"]) { border: 2px solid var(--accent); }
/* cards */
.cards { display: grid; grid-template-columns: repeat(auto-fill, minmax(240px, 1fr)); gap: .6rem;
  max-height: 34rem; overflow-y: auto; margin-bottom: .5rem; }
.card { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: .6rem .75rem; }
.card .row { display: flex; justify-content: space-between; gap: .75rem; font-size: .82rem; padding: .1rem 0; }
.card.child { margin-left: 1.25rem; }
.card .row span { font-weight: 700; }
.card.child .row span, .card.child .row b { font-weight: 400; }
.card .row span { color: var(--muted); } .card .row b { text-align: right; overflow-wrap: anywhere; }
.kpis { display: grid; grid-template-columns: repeat(auto-fit, minmax(165px, 1fr)); gap: .6rem;
  margin: .25rem 0 .9rem; }
.kpi { background: var(--surface); border: 1px solid var(--border); border-radius: 8px; padding: .55rem .75rem; }
.kpi span { display: block; color: var(--muted); font-size: .76rem; }
.kpi b { font-size: 1.22rem; overflow-wrap: anywhere; }
.stApp .loss { color: var(--loss) !important; font-weight: 700; }
/* one-piece balance tables */
.fit-wrap { max-height: 32rem; overflow: auto; border: 1px solid var(--border); border-radius: 8px;
  background: var(--surface); margin-bottom: .5rem; }
.fit-wrap.full { max-height: none; }
.fit-wrap.full th, .fit-wrap.full td { overflow-wrap: normal; }
.fit-wrap.full th { white-space: normal; }
.fit-wrap.full td.keep { white-space: nowrap; }
table.fit { width: 100%; border-collapse: separate; border-spacing: 0; font-size: .84rem; line-height: 1.3;
  font-variant-numeric: tabular-nums; margin: 0; }
.fit th, .fit td { padding: .3rem .5rem; border: 0; border-bottom: 1px solid var(--border); text-align: left;
  vertical-align: top; color: var(--text); overflow-wrap: anywhere; }
.fit th { position: sticky; top: 0; z-index: 2; background: var(--head); font-weight: 600; }
.fit td span { font-weight: 700; }
.fit td small { display: block; color: var(--muted); font-size: .9em; }
.fit td.host > span { display: inline-block; min-width: 4.75rem; }
.fit .num { text-align: right; white-space: nowrap; overflow-wrap: normal; font-family: var(--font-num, inherit); }
.fit .date { white-space: nowrap; width: 1%; }
.fit th:last-child, .fit td:last-child { position: sticky; right: 0; background: var(--surface);
  border-left: 1px solid var(--border); }
.fit th:last-child { z-index: 3; background: var(--head); }
.fit tr.mark td { background: var(--stripe); }
.fit tr.child td span { font-weight: 400; color: var(--muted); }
.fit tr.child .date { padding-left: 1rem; }
.stApp .fit td.loss span { color: var(--loss); }
.fit td.pl-up span { color: var(--gain); }
.fit td.pl-down span { color: var(--loss); }
.fit td.pl-flat span { color: var(--muted); }
.fit td.pl-up::before, .fit td.pl-down::before { content: none; }
.fit td.pl-up span::before { content: "▲ " / ""; font-size: .7em; }
.fit td.pl-down span::before { content: "▼ " / ""; font-size: .7em; }
@media (max-width: 640px) {
  table.fit { font-size: .74rem; }
  .fit th, .fit td { padding: .25rem .25rem; } }
"""


# Added on top of CSS for the extra themes only. Light, Dark and Same as System never receive it.
# Streamlit fades captions; the extra themes show them at full strength.
EXTRA_THEME_CSS = """
[data-testid="stCaptionContainer"] { opacity: 1; }
/* fonts (icon fonts are left alone) */
.stApp, .stApp h1, .stApp h2, .stApp h3, .stApp h4, .stApp p, .stApp label, .stApp li, .stApp summary,
.stApp input, .stApp textarea, .stApp button, .kpi span, .card { font-family: var(--font-ui); }
.kpi b, .card .row b { font-family: var(--font-num); font-variant-numeric: tabular-nums lining-nums; }
.stApp input[inputmode="decimal"], .stApp input[type="number"] { font-variant-numeric: tabular-nums; }
/* profit and loss */
.kpi b.pl-up, .card .row b.pl-up { color: var(--gain) !important; font-weight: 700; }
.kpi b.pl-down, .card .row b.pl-down { color: var(--loss) !important; font-weight: 700; }
.kpi b.pl-flat, .card .row b.pl-flat { color: var(--muted) !important; font-weight: 600; }
.pl-up::before { content: "▲ " / ""; font-size: .7em; }
.pl-down::before { content: "▼ " / ""; font-size: .7em; }
/* buttons: lift on hover, sink when pressed */
.stApp [data-testid^="stBaseButton-secondary"], .stApp [data-testid^="stBaseButton-primary"] {
  border-radius: 7px; box-shadow: 0 1px 2px rgba(0,0,0,.18);
  transition: transform .12s ease, box-shadow .12s ease, border-color .12s ease, filter .12s ease; }
.stApp [data-testid^="stBaseButton-secondary"]:hover:not(:disabled),
.stApp [data-testid^="stBaseButton-primary"]:hover:not(:disabled) {
  transform: translateY(-1px); box-shadow: 0 4px 10px rgba(0,0,0,.22); border-color: var(--accent); }
.stApp [data-testid^="stBaseButton-primary"]:hover:not(:disabled) { filter: brightness(1.07); }
.stApp [data-testid^="stBaseButton-secondary"]:active:not(:disabled),
.stApp [data-testid^="stBaseButton-primary"]:active:not(:disabled) {
  transform: translateY(1px); box-shadow: inset 0 2px 4px rgba(0,0,0,.25); }
.stApp [data-testid^="stBaseButton-primary"] { background: var(--accent); border: 1px solid var(--accent);
  font-weight: 600; }
.stApp [data-testid^="stBaseButton-primary"] * { color: var(--on-accent) !important; }
.stApp button:disabled { opacity: .5; box-shadow: none; cursor: not-allowed; }
/* Void buttons (their widget keys contain "__void") read as destructive */
.stApp [class*="__void"] button { background: transparent; border: 1px solid var(--loss); }
.stApp [class*="__void"] button * { color: var(--loss) !important; }
.stApp [class*="__void"] button:hover:not(:disabled) { border-color: var(--loss);
  background: color-mix(in srgb, var(--loss) 12%, transparent); }
/* keyboard focus and other controls */
.stApp button:focus-visible, .stApp summary:focus-visible { outline: 2px solid var(--accent);
  outline-offset: 2px; }
.stApp [data-testid="stRadio"] label[data-focus-visible],
.stApp [data-testid="stCheckbox"] label[data-focus-visible] { outline: 2px solid var(--accent);
  outline-offset: 2px; border-radius: 4px; }
[data-testid="stExpander"] summary:hover { background: var(--head) !important; }
@media (prefers-reduced-motion: reduce) {
  .stApp [data-testid^="stBaseButton-"] { transition: none; transform: none !important; } }
"""


def is_extra_theme(name: str) -> bool:
    return name in THEMES and name not in ("Light", "Dark")


def extra_theme_css(name: str) -> str:
    ui, figures = THEME_FONTS[name]
    return f":root {{ --font-ui: {ui}; --font-num: {figures}; }}" + EXTRA_THEME_CSS


# Which figures are coloured. Everything else (stock value, sales, expenses, balances) stays neutral.
PROFIT_FIGURES = {"Net Profit (Our Share)", "Net Profit, Our Share (PKR)", "Gross Profit", "Net Operating Profit", "Gross Profit (PKR)", "Net Operating Profit (PKR)",
                  "Total Gross Profit (PKR)", "Margin %"}
LOSS_FIGURES = {"Wastage Loss", "Wastage Loss (PKR)", "Total Loss (PKR)", "Loss (PKR)",
                "Unrecovered Charges on Returns",
                "Partner Profit Shares Paid", "Partner Profit Shares Paid (PKR)"}  # stored as positive amounts, but money lost
MONEY_IN = {"Change", "In"}  # ledger movements: up is money in, or a balance moving up
MONEY_OUT = {"Out"}


def tone(label: str, value) -> str:
    """"up", "down", "flat", or "" for a figure that is not a profit, loss or movement."""
    if label not in PROFIT_FIGURES | LOSS_FIGURES | MONEY_IN | MONEY_OUT:
        return ""
    if isinstance(value, str):  # Margin % arrives already formatted
        value = parse_number(value.rstrip("%"))
    if value is None or isinstance(value, bool) or math.isnan(value):
        return ""
    if round(value, 2) == 0:
        return "flat"
    if label in LOSS_FIGURES | MONEY_OUT:
        value = -abs(value)
    return "up" if value > 0 else "down"


def saved_theme() -> str:
    """The theme kept in the database, or "Same as System" if none (or an unknown one) is saved."""
    try:
        name = get_setting(THEME_SETTING)
    except sqlite3.Error:
        return SYSTEM_THEME
    name = RENAMED_THEMES.get(name, name)
    return name if name in THEME_CHOICES else SYSTEM_THEME


def save_theme() -> None:
    """Selector callback. Written directly: a look-and-feel choice must not use up one of the data backups."""
    name = st.session_state["theme"]
    try:
        conn = connect()
        try:
            conn.execute("BEGIN IMMEDIATE")
            put_setting(conn, THEME_SETTING, name)
            conn.execute("COMMIT")
        finally:
            conn.close()  # an unfinished write is rolled back
        st.session_state["theme_saved"] = name
    except sqlite3.Error as exc:
        st.session_state["theme"] = st.session_state.get("theme_saved", SYSTEM_THEME)
        st.session_state["theme_error"] = f"The theme could not be saved, so it was not changed. ({exc})"


def current_palette() -> dict:
    """Colours for things drawn from Python (table text), which CSS media queries cannot reach."""
    name = st.session_state.get("theme", SYSTEM_THEME)
    if name in THEMES:
        return THEMES[name]
    return THEMES["Dark" if st.context.theme.type == "dark" else "Light"]


def css_variables(palette: dict) -> str:
    variables = "".join(f"--{k}: {v};" for k, v in palette.items() if k != "scheme")
    return f":root {{ {variables} color-scheme: {palette['scheme']}; }}"


# Streamlit's own options (they colour the data grid and the built-in widgets) and the palette entry for each.
STREAMLIT_COLOURS = {"backgroundColor": "bg", "secondaryBackgroundColor": "field", "textColor": "text",
                     "primaryColor": "accent", "borderColor": "border", "dataframeHeaderBackgroundColor": "head"}


def apply_theme(mode: str) -> bool:
    """Returns True if the tables need one more refresh to pick up the theme."""
    system = mode == SYSTEM_THEME
    # With no base set, Streamlit itself picks theme.light.* or theme.dark.* from the device's setting.
    wanted = {"theme.base": None if system else THEMES[mode]["scheme"]}
    for option, key in STREAMLIT_COLOURS.items():
        wanted[f"theme.{option}"] = None if system else THEMES[mode][key]
        for side in ("Light", "Dark"):
            wanted[f"theme.{side.lower()}.{option}"] = THEMES[side][key] if system else None
    stale = any(st_config.get_option(k) != v for k, v in wanted.items())
    if stale:
        for key, value in wanted.items():
            st_config.set_option(key, value)
    # A new choice on this device: refresh straight away, nothing else is waiting.
    if st.session_state.get("applied_theme") != mode:
        st.session_state["applied_theme"] = mode
        if stale:
            st.rerun()
    if system:
        rules = (f"@media (prefers-color-scheme: light) {{ {css_variables(THEMES['Light'])} }}"
                 f"@media (prefers-color-scheme: dark) {{ {css_variables(THEMES['Dark'])} }}")
    else:
        rules = css_variables(THEMES[mode])
    extra = extra_theme_css(mode) if is_extra_theme(mode) else ""
    st.markdown(f"<style>{rules}{CSS}{extra}</style>", unsafe_allow_html=True)
    return stale


def wastage_form(form: str, row: dict | None = None) -> None:
    r = row or {}
    polymers = polymer_options()
    if not polymers:
        st.info("Add a polymer first.")
        return
    when = when_input(form, r.get("created_at"))
    a, b = st.columns(2)
    with a:
        pid = pick("Polymer", polymers, K(form, "polymer"), r.get("polymer_id"), optional=False)
    deals = {d["id"]: d for d in query(LOT_SQL + " WHERE p.polymer_id=? AND p.is_void=0 ORDER BY p.created_at DESC",
                                       (pid,))}
    with b:
        deal = pick("Source (Container / LP)", [(i, lot_label(d)) for i, d in deals.items()],
                    K(form, f"deal_{pid}"), r.get("purchase_id"), optional=False)
    bags = comma_number_input("Bags Wasted", K(form, "bags"), r.get("bags_wasted"))
    p = one("SELECT * FROM polymers WHERE id=?", (pid,))
    if p and bags:
        d = deals.get(deal)
        kg = bags * (d or p)["bag_weight_kg"]
        cost = d["total_cost"] / d["total_weight_kg"] if d else p["avg_cost_per_kg"]
        st.info(f"Weight Wasted: {fmt(kg)} kg · Estimated Loss: **PKR {fmt(kg * cost)}**")
    reason = st.selectbox("Reason", WASTE_REASONS, index=index_of(WASTE_REASONS, r.get("reason")),
                          key=K(form, "reason"))
    notes = st.text_input("Notes", value=r.get("notes") or "", key=K(form, "notes"))
    if st.button("Save changes" if row else "Save wastage", key=K(form, "save"), type="primary"):
        act(form, lambda: save_wastage(r.get("id"), when, pid, deal, bags, reason, notes), "Wastage saved.")


def page_wastage() -> None:
    if not read_only():
        with st.expander("Record Wastage"):
            wastage_form("waste")
    show_void = st.toggle("Show voided", key="wa_void")
    data = in_year(query(f"SELECT * FROM wastages {'' if show_void else 'WHERE is_void=0'} "
                         "ORDER BY created_at DESC, id DESC"))
    with st.expander("Filters"):
        data = date_filter(data, "wa")
        a, b = st.columns(2)
        with a:
            data = value_filter(data, "polymer_type", "Polymer", f"wa_poly_{active_year()}")
        with b:
            data = value_filter(data, "reason", "Reason", f"wa_reason_{active_year()}")
    live = [d for d in data if not d["is_void"]]
    kpis([("Total Bags Wasted", sum(d["bags_wasted"] for d in live)),
          ("Total Weight Short (kg)", sum(d["weight_kg_wasted"] for d in live)),
          ("Total Loss (PKR)", sum(d["loss_pkr"] for d in live)), ("Wastage Entries", len(live))])
    lots = lot_map()

    def source(d):
        lot = lots.get(d["purchase_id"])
        return (lot["code"] or "Opening Stock") if lot else "—"

    render_fit_table([{"Date": d["created_at"], "Polymer": d["polymer_type"], "Source ID": source(d),
                       "Bags Wasted": d["bags_wasted"], "Weight (kg)": d["weight_kg_wasted"],
                       "Cost/kg": d["cost_per_kg_at_wastage"], "Loss (PKR)": d["loss_pkr"], "Reason": d["reason"],
                       "Notes": d["notes"], "Status": "VOID" if d["is_void"] else "Active"} for d in data], "wastage")
    by_lot = {}
    for d in live:
        row = by_lot.setdefault(d["purchase_id"], {"Source ID": source(d), "Polymer": d["polymer_type"],
                                                   "Bags Wasted": 0, "Loss (PKR)": 0})
        row["Bags Wasted"] += d["bags_wasted"]
        row["Loss (PKR)"] += d["loss_pkr"]
    st.subheader("By source and polymer")
    render_fit_table(list(by_lot.values()), "waste_lots")
    if read_only():
        return
    with st.expander("Edit / Void Wastage"):
        rows = {w["id"]: w for w in in_year(query("SELECT * FROM wastages WHERE is_void=0 ORDER BY created_at DESC"))}
        wid = st.selectbox("Record", list(rows), index=None, key="wa_record", format_func=lambda i:
                           f"#{i} · {rows[i]['created_at'][:16]} · {rows[i]['polymer_type']}")
        if wid:
            form = f"edit_waste_{wid}"
            watch(form, ("wastages", "id=?", (wid,)))
            wastage_form(form, rows[wid])
            why = st.text_input("Reason for voiding", key=K(form, "why"))
            if st.button("Void wastage", key=K(form, "void")):
                act(form, lambda: void_wastage(wid, why), "Wastage voided.")


def history_rows(only: str | None = None) -> list[dict]:
    where = "WHERE entity_type=?" if only else ""
    return [{"Date": r["created_at"], "Type": r["entity_type"], "No.": r["entity_id"], "Action": r["action"],
             "Change": r["summary"], "_id": r["id"], "_old": r["old_values_json"], "_new": r["new_values_json"]}
            for r in query(f"SELECT * FROM audit_log {where} ORDER BY id DESC", (only,) if only else ())]


def page_history() -> None:
    st.caption("Read-only. Edits, voids and bank balance resets, newest first.")
    rows = history_rows()
    a, b = st.columns(2)
    with a:
        rows = value_filter(rows, "Type", "Type", "hi_type")
    with b:
        rows = value_filter(rows, "Action", "Action", "hi_action")
    render_fit_table(rows, "history", empty="No changes recorded yet.")
    if not rows:
        return
    by_id = {r["_id"]: r for r in rows}
    with st.expander("See one change in full"):
        chosen = st.selectbox("Change", list(by_id), key="hi_pick",
                              format_func=lambda i: f"{by_id[i]['Date'][:16]} · {by_id[i]['Change'][:80]}")
        row = by_id[chosen]
        st.text(row["Change"])
        old, new = json.loads(row["_old"]), json.loads(row["_new"])
        render_fit_table([{"Field": k, "Before": str(old.get(k)), "After": str(new.get(k))}
                          for k in old if old.get(k) != new.get(k)], "history_detail")


PAGES = {
    "Inventory & Worth": page_inventory,
    "Profit & Loss": page_profit,
    "Entries Hub": page_entries,
    "Pending / In-Transit Containers": page_pending,
    "Purchase History": page_purchases,
    "Sales History": page_sales,
    "Duty, Freight & Transport": page_charges,
    "Invoices & Receipts": page_documents,
    "Reports & Export": page_reports,
    "Parties & Credit Ledgers": page_parties,
    "Bank Accounts": page_bank,
    "Expenses": page_expenses,
    "Wastage & Shortages": page_wastage,
    "History / Changes": page_history,
}


@st.cache_resource(show_spinner=False)
def startup(db_path: str, schema: str) -> list[str]:
    """Runs once per data file and schema version."""
    if not os.environ.get("INVENTORY_URLS_SHOWN"):
        print_urls()
    return migrate()


@st.cache_data(show_spinner=False)
def integrity_report(db_path: str, day: str) -> list[str]:
    """Checked once per data file per day the app is running. Read-only."""
    found, problems = closed_year_mismatches()
    if not found:
        return problems
    names = {"sales": "Sale", "purchases": "Purchase", "wastages": "Wastage", "returns": "Return"}
    out = []
    for (table, row_id, field), (stored, replayed) in sorted(found.items()):
        r = one(f"SELECT * FROM {table} WHERE id=?", (row_id,))
        ref = r.get("invoice_no") or r.get("return_no") or f"#{row_id}"
        label = field.replace("_pkr", "").replace("_", " ")
        out.append(f"{names[table]} {ref} ({r['created_at'][:10]}, {r['polymer_type']}): {label} is stored as "
                   f"PKR {stored:,.2f}, the replay gives PKR {replayed:,.2f}.")
    return out + problems


def integrity_banner() -> None:
    try:
        issues = integrity_report(str(DB_PATH), today().isoformat())
    except (sqlite3.Error, ValueError) as exc:
        st.warning(f"The closed-year check could not run ({exc}). You can keep working.")
        return
    if not issues:
        return
    st.warning(f"**Closed-year check: {len(issues)} stored figure(s) differ from the recalculated value.** "
               "The stored figures are kept as they are and you can keep entering records. Compare them with a "
               "backup or your paper records.")
    with st.expander("Show the differences"):
        for line in issues[:200]:
            st.text(line)
        if len(issues) > 200:
            st.text(f"… and {len(issues) - 200} more.")


def main() -> None:
    st.set_page_config(page_title="Polymer Inventory", page_icon="📦", layout="wide")
    try:
        schema = json.dumps(SCHEMA)
        warnings = startup(str(DB_PATH), schema)
        if not DB_PATH.exists():  # database removed while the app was running
            startup.clear()
            warnings = startup(str(DB_PATH), schema)
    except (sqlite3.Error, ValueError) as exc:
        st.error(f"Could not open the data file. Nothing was changed. Details: {exc}")
        st.stop()

    saved = saved_theme()
    if st.session_state.get("theme_saved") != saved:  # first load, or changed on another device
        st.session_state["theme_saved"] = saved
        st.session_state["theme"] = saved
    else:
        st.session_state["theme"] = st.session_state.get("theme", saved)  # kept while the lock screen hides it
    stale_theme = apply_theme(st.session_state["theme"])

    pin_gate()  # nothing below runs (pages, saves, voids, exports) until unlocked

    with st.sidebar:
        st.title("Polymer Inventory")
        years = list(range(today().year, min(first_year(), today().year - 1) - 1, -1))
        st.selectbox("Active Year", years, key="active_year")
        st.selectbox("Appearance", THEME_CHOICES, key="theme", on_change=save_theme)
        if "theme_error" in st.session_state:
            st.error(st.session_state.pop("theme_error"))
    st.session_state["failed"] = False

    for message in warnings:
        st.warning(message)
    for a in foreign_accounts():
        st.warning(f"Old {a['currency']} account '{a['name']}' still holds {a['currency']} {fmt(a['balance'])}. It is "
                   "NOT included in Cash & bank or Net Worth. Under Bank Transfer, move it into a PKR account and "
                   "enter the rupees received.")
    if not get_setting("pin_hash"):
        st.warning("**No PIN is set yet.** Set one in the sidebar under **PIN lock** before you share the Wi-Fi "
                   "address with anyone.")
    integrity_banner()
    if "flash" in st.session_state:
        st.success(st.session_state.pop("flash"))
    for note in st.session_state.pop("notices", []):
        st.info(note)
    if "stale" in st.session_state:
        message = st.session_state.pop("stale")
        st.error(message)
        st.toast(message)

    rollover_notice()
    page = st.radio("Section", list(PAGES), horizontal=True, key="page", label_visibility="collapsed")
    st.header(f"{page} · {active_year()}")
    if read_only():
        st.info(f"**{active_year()} is read-only.** You can view, search, print and export. Entries can be created, "
                f"edited or voided only in {today().year - 1} and {today().year}.")
    PAGES[page]()

    with st.sidebar:
        with st.expander("Full Summary Workbook"):
            report_export("all_xlsx")
        stat = DB_PATH.stat()
        security_panel()
        with st.expander("Backup details"):
            count = len(list(BACKUP_DIR.glob("inventory_*.db"))) if BACKUP_DIR.exists() else 0
            st.caption(f"Data file: {DB_PATH.name}")
            st.caption(f"Backups on this computer: {count} (folder '{BACKUP_DIR.name}')")
            st.caption(f"Kept: the newest {KEEP_BACKUPS}, plus one for each of the last {KEEP_DAILY_DAYS} days "
                       "with changes.")

    # Counted only when the whole screen was drawn: a save elsewhere on the page stops a run part-way,
    # and that must not make a form that is still on screen look newly opened (see watch()).
    st.session_state["run"] = st.session_state.get("run", 0) + 1

    # Another device changed the shared theme: refresh once, after any click here has been handled.
    if stale_theme and not st.session_state.get("failed"):
        st.rerun()


if __name__ == "__main__":
    if "--urls" in sys.argv:  # used by the launchers before Streamlit starts
        print_urls()
    elif "--reset-pin" in sys.argv:
        reset_pin()
        print("PIN lock removed.")
    else:
        main()
