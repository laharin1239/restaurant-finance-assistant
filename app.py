from __future__ import annotations

import json
import logging
import re
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from pathlib import Path
from typing import Any
from urllib.parse import urlparse

from openpyxl import load_workbook
from openpyxl.utils.datetime import from_excel


ROOT = Path(__file__).resolve().parent
WORKBOOK = ROOT / "data" / "restaurant_data.xlsx"
MONTHS = {
    "sep": 9,
    "september": 9,
    "oct": 10,
    "october": 10,
    "nov": 11,
    "november": 11,
}
ZERO = Decimal("0")
CENT = Decimal("0.01")
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")


def decimal(value: Any) -> Decimal:
    if value in (None, ""):
        return ZERO
    try:
        return Decimal(str(value).replace(",", "").strip())
    except (InvalidOperation, ValueError):
        return ZERO


def money(value: Decimal) -> str:
    value = value.quantize(CENT, rounding=ROUND_HALF_UP)
    sign = "-" if value < 0 else ""
    whole, fraction = f"{abs(value):.2f}".split(".")
    if len(whole) > 3:
        tail, head = whole[-3:], whole[:-3]
        groups = []
        while head:
            groups.insert(0, head[-2:])
            head = head[:-2]
        whole = ",".join(groups + [tail])
    return f"{sign}₹{whole}.{fraction}"


def month_label(year: int, month: int) -> str:
    return date(year, month, 1).strftime("%b-%Y")


def parse_date(value: Any) -> date | None:
    if isinstance(value, datetime):
        return value.date()
    if isinstance(value, date):
        return value
    if isinstance(value, (float, int)) and value:
        try:
            return from_excel(value).date()
        except (OverflowError, ValueError):
            return None
    if isinstance(value, str):
        text = value.strip()
        for pattern in ("%d-%m-%Y", "%d/%m/%Y", "%Y-%m-%d", "%d-%b-%Y", "%d-%b-%y"):
            try:
                return datetime.strptime(text, pattern).date()
            except ValueError:
                continue
    return None


def nonempty_rows(sheet: Any) -> tuple[list[str], list[tuple[int, tuple[Any, ...]]]]:
    values = list(sheet.iter_rows(values_only=True))
    header_row = None
    for index, row in enumerate(values):
        if row and any(
            str(cell).strip()
            in {"Date", "Settlement ID", "Vendor ID", "Txn date", "Outlet code", "Vendor invoice no"}
            for cell in row
            if cell is not None
        ):
            header_row = index
            break
    if header_row is None:
        raise ValueError(f"Could not find a header row in worksheet {sheet.title!r}")
    headers = [str(cell).strip() if cell is not None else "" for cell in values[header_row]]
    result = []
    for row_index, row in enumerate(values[header_row + 1 :], header_row + 2):
        if not row or not any(cell is not None for cell in row):
            continue
        result.append((row_index, tuple(row[: len(headers)])))
    return headers, result


def read_sheet(sheet: Any) -> list[dict[str, Any]]:
    headers, values = nonempty_rows(sheet)
    return [
        {"_excel_row": row_number, **dict(zip(headers, row))}
        for row_number, row in values
    ]


def load_data(path: Path = WORKBOOK) -> dict[str, Any]:
    if not path.is_file():
        raise FileNotFoundError(f"Workbook not found: {path}")
    workbook = load_workbook(path, data_only=True, read_only=True)
    required = {
        "Daily sales",
        "Aggregator payouts",
        "Outlets",
        "Vendors",
        "Vendor payables",
        "Purchase invoices",
        "Bank statement",
        "Cash-UPI variance",
    }
    missing = required.difference(workbook.sheetnames)
    if missing:
        raise ValueError(f"Workbook is missing required sheets: {', '.join(sorted(missing))}")
    result = {name: read_sheet(workbook[name]) for name in required}
    result["as_of_date"] = parse_date(workbook["Vendor payables"]["B1"].value)
    workbook.close()
    if result["as_of_date"] is None:
        raise ValueError("Could not read the vendor-payables snapshot date from B1")
    return result


DATA = load_data()


def _month_in_question(text: str, data: dict[str, Any], context: dict[str, Any]) -> tuple[int, int]:
    normalized = text.casefold()
    match = re.search(r"\b(september|sep|october|oct|november|nov)\b", normalized)
    as_of = data["as_of_date"]
    year = as_of.year
    if match:
        month = MONTHS[match.group(1)]
        year_match = re.search(r"\b(20\d{2})\b", normalized)
        if year_match:
            year = int(year_match.group(1))
        return year, month
    if "last month" in normalized or "previous month" in normalized:
        if as_of.month == 1:
            return as_of.year - 1, 12
        return as_of.year, as_of.month
    prior = context.get("month")
    if isinstance(prior, str) and re.fullmatch(r"\d{4}-\d{2}", prior):
        return int(prior[:4]), int(prior[5:])
    return as_of.year, as_of.month


def _month_rows(rows: list[dict[str, Any]], field: str, year: int, month: int) -> list[dict[str, Any]]:
    label = month_label(year, month)
    selected = []
    for row in rows:
        value = row.get(field)
        parsed = parse_date(value)
        if parsed and parsed.year == year and parsed.month == month:
            selected.append(row)
        elif isinstance(value, str) and value.strip().casefold() == label.casefold():
            selected.append(row)
    return selected


def _row_range(rows: list[dict[str, Any]]) -> str:
    if not rows:
        return "no matching rows"
    numbers = sorted({int(row["_excel_row"]) for row in rows})
    if len(numbers) > 20:
        return f"{numbers[0]}–{numbers[-1]} ({len(numbers)} matching rows)"
    ranges: list[str] = []
    start = previous = numbers[0]
    for number in numbers[1:]:
        if number != previous + 1:
            ranges.append(f"{start}" if start == previous else f"{start}–{previous}")
            start = number
        previous = number
    ranges.append(f"{start}" if start == previous else f"{start}–{previous}")
    return ", ".join(ranges)


def _sources(texts: list[str]) -> list[str]:
    return list(dict.fromkeys(text for text in texts if text))


def _evidence(title: str, columns: list[str], rows: list[list[str]]) -> dict[str, Any]:
    return {"title": title, "columns": columns, "rows": rows}


def _display_date(value: Any) -> str:
    parsed = parse_date(value)
    return parsed.strftime("%d %b %Y") if parsed else str(value or "")


def _sales_rows(data: dict[str, Any], year: int, month: int, channel: str | None = None) -> list[dict[str, Any]]:
    rows = _month_rows(data["Daily sales"], "Month", year, month)
    if channel:
        rows = [r for r in rows if str(r.get("Channel", "")).strip().casefold() == channel.casefold()]
    return rows


def _outlet_name_map(data: dict[str, Any], aggregator: str) -> dict[str, str]:
    id_column = "Zomato restaurant ID" if aggregator.casefold() == "zomato" else "Swiggy restaurant ID"
    return {
        str(row.get(id_column)).strip(): str(row.get("Outlet", "")).strip()
        for row in data["Outlets"]
        if row.get(id_column) not in (None, "") and row.get("Outlet")
    }


def _closing_bank_row(data: dict[str, Any]) -> dict[str, Any]:
    return max(
        data["Bank statement"],
        key=lambda row: (parse_date(row.get("Txn date")) or date.min, int(row["_excel_row"])),
    )


def _get_aggregator(question: str, context: dict[str, Any]) -> str | None:
    text = question.casefold()
    if "zomato" in text:
        return "Zomato"
    if "swiggy" in text:
        return "Swiggy"
    prior = context.get("aggregator")
    return prior if prior in {"Zomato", "Swiggy"} else None


def _payout_rows(data: dict[str, Any], aggregator: str, year: int, month: int) -> list[dict[str, Any]]:
    rows = _month_rows(data["Aggregator payouts"], "Payout date", year, month)
    return [r for r in rows if str(r.get("Aggregator", "")).strip().casefold() == aggregator.casefold()]


def _payout_answer(data: dict[str, Any], aggregator: str, year: int, month: int) -> dict[str, Any]:
    rows = _payout_rows(data, aggregator, year, month)
    received = sum((decimal(row.get("Amount received")) for row in rows), ZERO)
    expected = sum((decimal(row.get("Payout expected")) for row in rows), ZERO)
    unpaid = [row for row in rows if row.get("Amount received") in (None, "")]
    short_rows = [
        row
        for row in rows
        if str(row.get("Status", "")).strip().casefold() == "short received"
    ]
    sales_rows = _sales_rows(data, year, month, aggregator)
    if not rows and not sales_rows:
        return {
            "answer": f"No {aggregator} payout or sales records were found for {date(year, month, 1).strftime('%B %Y')}. This workbook covers Sep–Nov 2026.",
            "sources": [],
            "evidence": [],
            "context": {"topic": "aggregator", "aggregator": aggregator, "month": f"{year:04d}-{month:02d}"},
        }
    sales = sum((decimal(row.get("Net sales")) for row in sales_rows), ZERO)
    month_name = date(year, month, 1).strftime("%B %Y")
    shortfall = expected - received
    summary_column = {9: "B", 10: "C", 11: "D"}.get(month) if year == 2026 else None
    sales_control = f" Summary!{summary_column}{20 if aggregator.casefold() == 'zomato' else 19}." if summary_column else ""
    outlet_names = _outlet_name_map(data, aggregator)
    outlet_sales: dict[str, dict[str, Any]] = {}
    for row in sales_rows:
        outlet = str(row.get("Outlet", "Unknown")).strip()
        record = outlet_sales.setdefault(outlet, {"amount": ZERO, "rows": []})
        record["amount"] += decimal(row.get("Net sales"))
        record["rows"].append(row)
    lines = [
        f"{aggregator} payout-date receipts in {month_name}: **{money(received)}**.",
        f"{aggregator} net sales recorded in {month_name}: **{money(sales)}**.",
        f"Those calendar-month figures differ by **{money(sales - received)}** (sales less receipts). They do not reconcile one-for-one: {month_name} receipts include settlements for earlier sales days, and some {month_name} sales settled later.",
        f"For payouts dated in {month_name}, expected was {money(expected)} and received was {money(received)}; the receipt shortfall is {money(shortfall)} across {len(unpaid)} not-received and {len(short_rows)} short-received settlement(s).",
    ]
    if unpaid:
        lines.append("Not received: " + ", ".join(str(row.get("Settlement ID")) for row in unpaid) + ".")
    if short_rows:
        lines.append(
            "Short received: "
            + ", ".join(
                f"{row.get('Settlement ID')} ({money(decimal(row.get('Payout expected')) - decimal(row.get('Amount received')))})"
                for row in short_rows
            )
            + "."
        )
    evidence = [
        _evidence(
            f"{aggregator} settlement rows by payout date ({month_name})",
            ["Excel row", "Settlement ID", "Outlet", "Sales period", "Payout date", "Expected", "Received", "Status"],
            [
                [
                    str(row["_excel_row"]),
                    str(row.get("Settlement ID", "")),
                    outlet_names.get(str(row.get("Restaurant ID", "")).strip(), str(row.get("Restaurant ID", ""))),
                    f"{_display_date(row.get('Period from'))}–{_display_date(row.get('Period to'))}",
                    _display_date(row.get("Payout date")),
                    money(decimal(row.get("Payout expected"))),
                    "Not received" if row.get("Amount received") in (None, "") else money(decimal(row.get("Amount received"))),
                    str(row.get("Status", "")),
                ]
                for row in rows
            ],
        ),
        _evidence(
            f"{aggregator} net sales by outlet ({month_name})",
            ["Outlet", "Net sales", "Daily sales Excel rows"],
            [
                [outlet, money(record["amount"]), _row_range(record["rows"])]
                for outlet, record in sorted(outlet_sales.items(), key=lambda item: item[1]["amount"], reverse=True)
            ],
        ),
    ]
    return {
        "answer": "\n".join(lines),
        "sources": _sources(
            [
                f"Aggregator payouts — {aggregator}, Payout date in {month_name}; Excel rows {_row_range(rows)}.",
                f"Daily sales — {aggregator} channel, {month_name}; Excel rows {_row_range(sales_rows)}.{sales_control}",
            ]
        ),
        "evidence": evidence,
        "context": {"topic": "aggregator", "aggregator": aggregator, "month": f"{year:04d}-{month:02d}"},
    }


def _sales_answer(data: dict[str, Any], year: int, month: int, by_channel: bool) -> dict[str, Any]:
    rows = _sales_rows(data, year, month)
    if not rows:
        return {
            "answer": f"No sales records were found for {date(year, month, 1).strftime('%B %Y')}. This workbook covers Sep–Nov 2026.",
            "sources": [],
            "evidence": [],
            "context": {"topic": "sales", "month": f"{year:04d}-{month:02d}"},
        }
    month_name = date(year, month, 1).strftime("%B %Y")
    channels: dict[str, dict[str, Any]] = {}
    for row in rows:
        channel = str(row.get("Channel", "Unknown")).strip()
        record = channels.setdefault(channel, {"amount": ZERO, "rows": []})
        record["amount"] += decimal(row.get("Net sales"))
        record["rows"].append(row)
    if by_channel:
        lines = [f"Net sales by channel in {month_name}:"]
        lines.extend(
            f"- {channel}: {money(record['amount'])}"
            for channel, record in sorted(channels.items(), key=lambda item: item[1]["amount"], reverse=True)
        )
        lines.append(f"\nTotal: **{money(sum((record['amount'] for record in channels.values()), ZERO))}**.")
    else:
        total = sum((decimal(row.get("Net sales")) for row in rows), ZERO)
        lines = [f"Net sales across all outlets and channels in {month_name}: **{money(total)}**."]
    return {
        "answer": "\n".join(lines),
        "sources": [f"Daily sales — all channels, {month_name}; Excel rows {_row_range(rows)}. Measure: Net sales."],
        "evidence": [
            _evidence(
                f"Net sales by channel ({month_name})",
                ["Channel", "Net sales", "Daily sales Excel rows"],
                [
                    [channel, money(record["amount"]), _row_range(record["rows"])]
                    for channel, record in sorted(channels.items(), key=lambda item: item[1]["amount"], reverse=True)
                ],
            )
        ],
        "context": {"topic": "sales", "month": f"{year:04d}-{month:02d}"},
    }


def _bank_answer(data: dict[str, Any]) -> dict[str, Any]:
    latest = _closing_bank_row(data)
    balance = decimal(latest.get("Balance"))
    txn_date = parse_date(latest.get("Txn date"))
    return {
        "answer": f"Recorded bank closing balance: **{money(balance)}** as of {txn_date.strftime('%d %b %Y') if txn_date else 'the latest statement date'}. This is the bank balance, not a full cash-flow forecast.",
        "sources": [f"Bank statement — closing balance on {txn_date.strftime('%d %b %Y') if txn_date else 'latest statement date'}, Excel row {latest['_excel_row']}."],
        "evidence": [
            _evidence(
                "Closing bank-statement row",
                ["Excel row", "Transaction date", "Narration", "Closing balance"],
                [[str(latest["_excel_row"]), _display_date(latest.get("Txn date")), str(latest.get("Narration", "")), money(balance)]],
            )
        ],
        "context": {"topic": "bank"},
    }


def _vendor_rows(data: dict[str, Any]) -> list[dict[str, Any]]:
    master = {
        str(row.get("Vendor ID", "")).strip(): str(row.get("Vendor name", "")).strip()
        for row in data["Vendors"]
        if row.get("Vendor ID")
    }
    payable_names = {
        str(row.get("Vendor ID", "")).strip(): str(row.get("Vendor name", "")).strip()
        for row in data["Vendor payables"]
        if row.get("Vendor ID") and str(row.get("Vendor ID")).strip().casefold() != "total"
    }
    grouped: dict[str, dict[str, Any]] = {}
    bucket_fields = (
        ("Overdue 1-30 days", 30),
        ("Overdue 31-60 days", 60),
        ("Overdue 61-90 days", 90),
        ("Overdue 90+ days", None),
    )
    for invoice in data["Purchase invoices"]:
        vendor_id = str(invoice.get("Vendor ID", "")).strip()
        if not vendor_id:
            continue
        if vendor_id not in grouped:
            grouped[vendor_id] = {
                "Vendor ID": vendor_id,
                "Vendor name": master.get(vendor_id) or payable_names.get(vendor_id) or str(invoice.get("Vendor name (as on bill)", "")).strip(),
                "Outstanding": ZERO,
                "Overdue 1-30 days": ZERO,
                "Overdue 31-60 days": ZERO,
                "Overdue 61-90 days": ZERO,
                "Overdue 90+ days": ZERO,
                "_invoice_rows": [],
                "_overdue_invoice_rows": [],
            }
        record = grouped[vendor_id]
        balance = decimal(invoice.get("Balance due"))
        record["Outstanding"] += balance
        if balance > 0:
            record["_invoice_rows"].append(invoice)
        due_date = parse_date(invoice.get("Due date"))
        if balance <= 0 or due_date is None or due_date >= data["as_of_date"]:
            continue
        days_overdue = (data["as_of_date"] - due_date).days
        for bucket, upper_bound in bucket_fields:
            if upper_bound is None or days_overdue <= upper_bound:
                record[bucket] += balance
                break
        record["_overdue_invoice_rows"].append(invoice)
    return list(grouped.values())


def _vendor_answer(data: dict[str, Any], overdue_only: bool, include_cash: bool) -> dict[str, Any]:
    rows = _vendor_rows(data)
    outstanding_rows = [row for row in rows if decimal(row.get("Outstanding")) > 0]
    vendor_rows = [
        row
        for row in outstanding_rows
        if not overdue_only or sum((decimal(row.get(key)) for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")), ZERO) > 0
    ]
    if overdue_only:
        vendor_rows.sort(
            key=lambda row: sum(
                (decimal(row.get(key)) for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")),
                ZERO,
            ),
            reverse=True,
        )
        total_due = sum(
            (
                decimal(row.get(key))
                for row in rows
                for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")
            ),
            ZERO,
        )
        invoice_rows = [invoice for row in vendor_rows for invoice in row["_overdue_invoice_rows"]]
        heading = f"**{len(vendor_rows)} vendors** have overdue balances totaling **{money(total_due)}** as of {data['as_of_date'].strftime('%d %b %Y')}."
        bucket_note = (
            "Aging: "
            + ", ".join(
                f"{label} {money(sum((decimal(row.get(key)) for row in rows), ZERO))}"
                for label, key in (
                    ("1–30 days", "Overdue 1-30 days"),
                    ("31–60 days", "Overdue 31-60 days"),
                    ("61–90 days", "Overdue 61-90 days"),
                    ("90+ days", "Overdue 90+ days"),
                )
            )
            + "."
        )
    else:
        total_due = sum((decimal(row.get("Outstanding")) for row in outstanding_rows), ZERO)
        invoice_rows = [invoice for row in outstanding_rows for invoice in row["_invoice_rows"]]
        vendor_rows.sort(key=lambda row: decimal(row.get("Outstanding")), reverse=True)
        heading = f"**{len(outstanding_rows)} vendors** have unpaid/part-paid invoices totaling **{money(total_due)}** as of {data['as_of_date'].strftime('%d %b %Y')}."
        bucket_note = ""
    lines = [heading]
    if bucket_note:
        lines.append(bucket_note)
    lines.append("")
    lines.extend(
        f"- {row.get('Vendor name')} ({row.get('Vendor ID')}): "
        f"{money(sum((decimal(row.get(key)) for key in ('Overdue 1-30 days', 'Overdue 31-60 days', 'Overdue 61-90 days', 'Overdue 90+ days')), ZERO) if overdue_only else decimal(row.get('Outstanding')))}"
        for row in vendor_rows
    )
    payable_controls = {
        str(row.get("Vendor ID", "")).strip(): row
        for row in data["Vendor payables"]
        if row.get("Vendor ID") and str(row.get("Vendor ID")).strip().casefold() != "total"
    }
    differences = []
    for row in vendor_rows:
        control = payable_controls.get(str(row["Vendor ID"]))
        if not control:
            differences.append(f"{row['Vendor ID']} is absent from Vendor payables")
            continue
        fields = (
            ("Outstanding", "Outstanding"),
            ("Overdue 1-30 days", "Overdue 1-30 days"),
            ("Overdue 31-60 days", "Overdue 31-60 days"),
            ("Overdue 61-90 days", "Overdue 61-90 days"),
            ("Overdue 90+ days", "Overdue 90+ days"),
        )
        for invoice_field, control_field in fields:
            if decimal(row.get(invoice_field)) != decimal(control.get(control_field)):
                differences.append(f"{row['Vendor ID']} differs for {invoice_field}")
    if differences:
        lines.extend(
            [
                "",
                "Reconciliation warning: invoice-level results do not tie to the Vendor payables control for "
                + "; ".join(differences)
                + ". Review those source rows before relying on the totals.",
            ]
        )
    if include_cash:
        latest = _closing_bank_row(data)
        cash = decimal(latest.get("Balance"))
        after = cash - total_due
        lines.extend(
            [
                "",
                f"If all overdue balances were paid from the recorded bank balance of {money(cash)}, the pro-forma balance would be **{money(after)}**. This assumes every overdue invoice is paid at face value and there are no other cash movements; it is not a cash-flow forecast.",
            ]
        )
    source_lines = [
        f"Purchase invoices — {('overdue' if overdue_only else 'unpaid')} balance/due-date detail, Excel rows {_row_range(invoice_rows)}; joined by Vendor ID.",
        f"Vendors — canonical names joined by Vendor ID, Excel rows {_row_range(data['Vendors'])}.",
        f"Vendor payables — 30 Nov 2026 balance/aging control, Excel rows {_row_range(list(payable_controls.values()))}.",
    ]
    if include_cash:
        txn_date = parse_date(latest.get("Txn date"))
        source_lines.append(
            f"Bank statement — closing balance on {txn_date.strftime('%d %b %Y') if txn_date else 'latest statement date'} (Excel row {latest['_excel_row']})."
        )
    lines.extend(
        [
            "",
            "Vendor matching uses Vendor ID, not the inconsistent vendor names printed on bills.",
        ]
    )
    return {
        "answer": "\n".join(lines),
        "sources": _sources(source_lines),
        "evidence": [
            _evidence(
                "Vendor balances derived from purchase invoices",
                ["Vendor ID", "Canonical vendor name", "Outstanding", "Overdue", "Invoice Excel rows"],
                [
                    [
                        str(row["Vendor ID"]),
                        str(row["Vendor name"]),
                        money(decimal(row["Outstanding"])),
                        money(sum((decimal(row.get(key)) for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")), ZERO)),
                        _row_range(row["_overdue_invoice_rows"] if overdue_only else row["_invoice_rows"]),
                    ]
                    for row in vendor_rows
                ],
            )
        ],
        "context": {"topic": "vendors", "overdue_only": overdue_only},
    }


def _attention_answer(data: dict[str, Any]) -> dict[str, Any]:
    payouts = data["Aggregator payouts"]
    not_received = [row for row in payouts if str(row.get("Status", "")).strip().casefold() == "not received"]
    pending = [row for row in payouts if str(row.get("Status", "")).strip().casefold() == "pending - not yet due"]
    short_rows = [row for row in payouts if str(row.get("Status", "")).strip().casefold() == "short received"]
    unreconciled = not_received + short_rows
    missing_amount = sum((decimal(row.get("Payout expected")) for row in not_received), ZERO)
    pending_amount = sum((decimal(row.get("Payout expected")) for row in pending), ZERO)
    short_amount = sum(
        (decimal(row.get("Payout expected")) - decimal(row.get("Amount received")) for row in short_rows),
        ZERO,
    )
    overdue_vendors = [
        row
        for row in _vendor_rows(data)
        if sum((decimal(row.get(key)) for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")), ZERO) > 0
    ]
    overdue_total = sum(
        (
            decimal(row.get(key))
            for row in overdue_vendors
            for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")
        ),
        ZERO,
    )
    canonical_names = {
        str(row.get("Vendor ID", "")).strip(): " ".join(str(row.get("Vendor name", "")).casefold().split())
        for row in data["Vendors"]
    }
    name_variants = [
        row
        for row in data["Purchase invoices"]
        if row.get("Vendor ID")
        and " ".join(str(row.get("Vendor name (as on bill)", "")).casefold().split())
        != canonical_names.get(str(row.get("Vendor ID", "")).strip(), "")
    ]
    cash_variances = [
        row for row in data["Cash-UPI variance"] if decimal(row.get("Net difference")) != 0
    ]
    signed_variance = sum((decimal(row.get("Net difference")) for row in data["Cash-UPI variance"]), ZERO)
    absolute_variance = sum((abs(decimal(row.get("Net difference"))) for row in data["Cash-UPI variance"]), ZERO)
    top_overdue = sorted(
        overdue_vendors,
        key=lambda row: sum((decimal(row.get(key)) for key in ("Overdue 1-30 days", "Overdue 31-60 days", "Overdue 61-90 days", "Overdue 90+ days")), ZERO),
        reverse=True,
    )[:5]
    top_variances = sorted(cash_variances, key=lambda row: abs(decimal(row.get("Net difference"))), reverse=True)[:10]
    lines = [
        f"**Review queue as of {data['as_of_date'].strftime('%d %b %Y')}** — these are separate checks, not one combined exposure:",
        f"- **Aggregator settlements:** {len(not_received)} not received ({money(missing_amount)}) and {len(short_rows)} short received ({money(short_amount)}). Another {len(pending)} payouts ({money(pending_amount)}) are marked not yet due. Total expected but not received is {money(missing_amount + pending_amount)}.",
        f"- **Vendor payables:** {len(overdue_vendors)} overdue vendors total {money(overdue_total)}. Largest balances: "
        + "; ".join(
            f"{row['Vendor name']} ({row['Vendor ID']}) {money(sum((decimal(row.get(key)) for key in ('Overdue 1-30 days', 'Overdue 31-60 days', 'Overdue 61-90 days', 'Overdue 90+ days')), ZERO))}"
            for row in top_overdue
        )
        + ".",
        f"- **Cash/UPI close checks:** {len(cash_variances)} of {len(data['Cash-UPI variance'])} records have a nonzero net difference. Absolute net differences total {money(absolute_variance)} (signed total {money(signed_variance)}); offsets can hide individual shortages.",
        f"- **Bill-name normalization:** {len(name_variants)} of {len(data['Purchase invoices'])} invoice bill names differ from the vendor master name. They are grouped by Vendor ID, so spelling variants do not split payable totals.",
        "Suggested next steps: follow up the missing and short aggregator settlements, review overdue invoices, and inspect cash/UPI exceptions; don't treat pending-but-not-due settlements as overdue.",
    ]
    return {
        "answer": "\n".join(lines),
        "sources": _sources(
            [
                f"Aggregator payouts — not received / short / pending statuses; Excel rows {_row_range(not_received + short_rows + pending)}. Open-balance controls: Summary!B42–B43.",
                f"Purchase invoices and Vendors — bill-name comparison by Vendor ID; Excel rows {_row_range(name_variants)}.",
                f"Vendor payables — aging snapshot 30 Nov 2026; Excel rows {_row_range(data['Vendor payables'])}.",
                f"Cash-UPI variance — nonzero Net difference rows; Excel rows {_row_range(cash_variances)}.",
            ]
        ),
        "evidence": [
            _evidence(
                "Aggregator settlement exceptions and timing",
                ["Excel row", "Settlement ID", "Aggregator", "Payout date", "Expected", "Received", "Status"],
                [
                    [
                        str(row["_excel_row"]),
                        str(row.get("Settlement ID", "")),
                        str(row.get("Aggregator", "")),
                        _display_date(row.get("Payout date")),
                        money(decimal(row.get("Payout expected"))),
                        "Not received" if row.get("Amount received") in (None, "") else money(decimal(row.get("Amount received"))),
                        str(row.get("Status", "")),
                    ]
                    for row in sorted(unreconciled, key=lambda record: (str(record.get("Aggregator")), int(record["_excel_row"])))
                ],
            ),
            _evidence(
                "Cash/UPI rows with the largest absolute net difference",
                ["Excel row", "Date", "Outlet", "Cash difference", "UPI difference", "Net difference", "Remark"],
                [
                    [
                        str(row["_excel_row"]),
                        _display_date(row.get("Date")),
                        str(row.get("Outlet", "")),
                        money(decimal(row.get("Cash difference"))),
                        money(decimal(row.get("UPI difference"))),
                        money(decimal(row.get("Net difference"))),
                        str(row.get("Cashier remarks", "")),
                    ]
                    for row in top_variances
                ],
            ),
            _evidence(
                "Invoice bill names that differ from canonical vendor names",
                ["Excel row", "Vendor ID", "Bill name", "Canonical vendor name", "Balance due"],
                [
                    [
                        str(row["_excel_row"]),
                        str(row.get("Vendor ID", "")),
                        str(row.get("Vendor name (as on bill)", "")),
                        next((str(vendor.get("Vendor name", "")) for vendor in data["Vendors"] if str(vendor.get("Vendor ID", "")).strip() == str(row.get("Vendor ID", "")).strip()), ""),
                        money(decimal(row.get("Balance due"))),
                    ]
                    for row in name_variants
                ],
            ),
        ],
        "context": {"topic": "attention"},
    }


def _outlet_best_answer(data: dict[str, Any], year: int, month: int) -> dict[str, Any]:
    rows = _sales_rows(data, year, month)
    totals: dict[str, Decimal] = defaultdict(lambda: ZERO)
    outlet_rows: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in rows:
        outlet = str(row.get("Outlet", "Unknown")).strip()
        totals[outlet] += decimal(row.get("Net sales"))
        outlet_rows[outlet].append(row)
    if not totals:
        return {"answer": "I couldn't find sales rows for that month.", "sources": [], "evidence": [], "context": {"topic": "outlet_best"}}
    best = max(totals, key=totals.get)
    month_name = date(year, month, 1).strftime("%B %Y")
    ranked = sorted(totals.items(), key=lambda item: item[1], reverse=True)
    lines = [
        f"**{best}** had the highest net sales in {month_name}: **{money(totals[best])}**.",
        "",
        "Top outlets:",
    ]
    lines.extend(f"{index}. {name} — {money(amount)}" for index, (name, amount) in enumerate(ranked[:5], 1))
    return {
        "answer": "\n".join(lines),
        "sources": [f"Daily sales — all channels, {month_name}; Excel rows {_row_range(rows)}. Measure: Net sales."],
        "evidence": [
            _evidence(
                f"Net sales by outlet ({month_name})",
                ["Outlet", "Net sales", "Daily sales Excel rows"],
                [
                    [name, money(amount), _row_range(outlet_rows[name])]
                    for name, amount in ranked
                ],
            )
        ],
        "context": {"topic": "outlet_best", "month": f"{year:04d}-{month:02d}"},
    }


def _outlet_gap_answer(data: dict[str, Any], year: int, month: int, aggregator: str) -> dict[str, Any]:
    payout_rows = _payout_rows(data, aggregator, year, month)
    sales_rows = _sales_rows(data, year, month, aggregator)
    names = _outlet_name_map(data, aggregator)
    receipts: dict[str, Decimal] = defaultdict(lambda: ZERO)
    sales: dict[str, Decimal] = defaultdict(lambda: ZERO)
    outlet_payout_rows: dict[str, list[dict[str, Any]]] = defaultdict(list)
    outlet_sales_rows: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for row in payout_rows:
        outlet = names.get(str(row.get("Restaurant ID", "")).strip(), f"Restaurant {row.get('Restaurant ID')}")
        receipts[outlet] += decimal(row.get("Amount received"))
        outlet_payout_rows[outlet].append(row)
    for row in sales_rows:
        outlet = str(row.get("Outlet", "")).strip()
        sales[outlet] += decimal(row.get("Net sales"))
        outlet_sales_rows[outlet].append(row)
    result = sorted(
        ((name, sales[name], receipts[name], sales[name] - receipts[name]) for name in sales),
        key=lambda item: item[3],
        reverse=True,
    )
    month_name = date(year, month, 1).strftime("%B %Y")
    lines = [
        f"{aggregator}: outlet net sales less cash receipts dated in {month_name} (largest gap first).",
        "This is a timing comparison, not a settlement reconciliation: weekly payout periods cross month boundaries and payouts are net of deductions.",
        "",
    ]
    lines.extend(
        f"- {name}: sales {money(sale)}; receipts {money(receipt)}; gap {money(gap)}"
        for name, sale, receipt, gap in result
    )
    if result:
        lines.append(f"\nLargest calendar-month gap: **{result[0][0]} — {money(result[0][3])}**.")
    return {
        "answer": "\n".join(lines),
        "sources": _sources(
            [
                f"Daily sales — {aggregator} channel, {month_name}; Excel rows {_row_range(sales_rows)}.",
                f"Aggregator payouts — {aggregator}, payout date in {month_name}; Excel rows {_row_range(payout_rows)}.",
                f"Outlets — restaurant-ID to outlet mapping; Excel rows {_row_range(data['Outlets'])}.",
            ]
        ),
        "evidence": [
            _evidence(
                f"{aggregator} outlet comparison ({month_name})",
                ["Outlet", "Net sales", "Payout receipts", "Sales less receipts", "Sales rows", "Settlement rows"],
                [
                    [
                        name,
                        money(sale),
                        money(receipt),
                        money(gap),
                        _row_range(outlet_sales_rows[name]),
                        _row_range(outlet_payout_rows[name]),
                    ]
                    for name, sale, receipt, gap in result
                ],
            )
        ],
        "context": {"topic": "outlet_gap", "aggregator": aggregator, "month": f"{year:04d}-{month:02d}"},
    }


def answer_question(question: str, context: dict[str, Any] | None = None, data: dict[str, Any] | None = None) -> dict[str, Any]:
    data = data or DATA
    context = context or {}
    text = question.strip()
    normalized = text.casefold()
    if not text:
        return {"answer": "Type a question about sales, aggregator payouts, vendors, or outlet performance.", "sources": [], "context": context}

    month_year = _month_in_question(normalized, data, context)
    aggregator = _get_aggregator(text, context)
    prior_topic = context.get("topic")

    if any(word in normalized for word in ("attention", "exception", "data quality", "red flag", "data issue", "messy data")):
        return _attention_answer(data)

    has_vendor_scope = any(word in normalized for word in ("vendor", "supplier", "owe", "payables", "unpaid", "overdue"))
    vendor_followup = prior_topic == "vendors" and any(word in normalized for word in ("cash", "pay them all", "pay all"))
    if has_vendor_scope or vendor_followup:
        explicit_overdue = any(word in normalized for word in ("overdue", "late", "past due"))
        explicit_all = any(word in normalized for word in ("unpaid", "all vendors", "all outstanding"))
        overdue = explicit_overdue or (
            not explicit_all and vendor_followup and context.get("overdue_only") is True
        )
        cash = any(word in normalized for word in ("cash", "bank balance", "pay them all", "pay all"))
        return _vendor_answer(data, overdue_only=overdue, include_cash=cash)

    if any(word in normalized for word in ("bank balance", "bank closing", "cash position")):
        return _bank_answer(data)

    if "gap" in normalized and ("outlet" in normalized or "each" in normalized) and aggregator:
        return _outlet_gap_answer(data, *month_year, aggregator)

    if any(word in normalized for word in ("best", "highest", "top outlet", "which outlet")):
        return _outlet_best_answer(data, *month_year)

    if aggregator and any(word in normalized for word in ("payout", "paid", "pay", "settlement", "received", "match", "sales")):
        return _payout_answer(data, aggregator, *month_year)

    if aggregator and prior_topic == "aggregator" and any(word in normalized for word in ("what about", "same", "and", "how much")):
        return _payout_answer(data, aggregator, *month_year)

    if "sales" in normalized or "sold" in normalized:
        return _sales_answer(
            data,
            *month_year,
            by_channel=any(word in normalized for word in ("by channel", "channel breakdown", "breakdown by channel")),
        )

    return {
        "answer": (
            "I can answer questions from the uploaded finance workbook, but I couldn't map that wording to a supported calculation. "
            "Try: “How much did Zomato pay us in October, and does it match sales?”, "
            "“Which vendors haven't we paid?”, or “Which outlet did best last month?”"
        ),
        "sources": [],
        "context": {"topic": prior_topic} if prior_topic else {},
    }


class Handler(BaseHTTPRequestHandler):
    server_version = "NammaOotaFinance/1.0"

    def _send(self, status: int, body: bytes, content_type: str) -> None:
        self.send_response(status)
        self.send_header("Content-Type", content_type)
        self.send_header("Content-Length", str(len(body)))
        self.send_header("X-Content-Type-Options", "nosniff")
        self.send_header("Cache-Control", "no-store")
        self.end_headers()
        self.wfile.write(body)

    def do_GET(self) -> None:
        path = urlparse(self.path).path
        if path == "/":
            target = ROOT / "static" / "index.html"
            content_type = "text/html; charset=utf-8"
        elif path == "/app.js":
            target = ROOT / "static" / "app.js"
            content_type = "text/javascript; charset=utf-8"
        elif path == "/styles.css":
            target = ROOT / "static" / "styles.css"
            content_type = "text/css; charset=utf-8"
        elif path == "/health":
            self._send(200, b'{"ok":true}', "application/json")
            return
        else:
            self._send(404, b"Not found", "text/plain; charset=utf-8")
            return
        if not target.is_file():
            self._send(500, b"Application asset is missing.", "text/plain; charset=utf-8")
            return
        self._send(200, target.read_bytes(), content_type)

    def do_POST(self) -> None:
        if urlparse(self.path).path != "/api/chat":
            self._send(404, b'{"error":"Not found"}', "application/json")
            return
        try:
            length = int(self.headers.get("Content-Length", "0"))
            if length < 1 or length > 16_384:
                raise ValueError("Request body must be between 1 and 16 KB.")
            payload = json.loads(self.rfile.read(length))
            if not isinstance(payload, dict):
                raise ValueError("Request body must be a JSON object.")
            question = payload.get("question")
            if not isinstance(question, str) or not question.strip() or len(question) > 2_000:
                raise ValueError("Question must be 1–2,000 characters.")
            context = payload.get("context", {})
            if not isinstance(context, dict):
                raise ValueError("Context must be an object.")
            result = answer_question(question, context)
            body = json.dumps(result, ensure_ascii=False).encode("utf-8")
            self._send(200, body, "application/json; charset=utf-8")
        except (ValueError, json.JSONDecodeError) as error:
            body = json.dumps({"error": str(error)}, ensure_ascii=False).encode("utf-8")
            self._send(400, body, "application/json; charset=utf-8")
        except Exception:
            logging.exception("Failed to answer a chat request")
            self._send(500, b'{"error":"Could not calculate the answer. Check the server log."}', "application/json")

    def log_message(self, fmt: str, *args: Any) -> None:
        logging.info("%s - %s", self.address_string(), fmt % args)


def serve(host: str = "127.0.0.1", port: int = 8000) -> None:
    server = ThreadingHTTPServer((host, port), Handler)
    logging.info("Finance assistant ready at http://%s:%s", host, port)
    try:
        server.serve_forever()
    except KeyboardInterrupt:
        logging.info("Stopping finance assistant")
    finally:
        server.server_close()


if __name__ == "__main__":
    serve()
