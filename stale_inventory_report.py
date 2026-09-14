from __future__ import annotations

import argparse
import csv
from collections.abc import Iterable
from io import BytesIO
import re
import xml.etree.ElementTree as ET
from dataclasses import dataclass
from decimal import Decimal, InvalidOperation
from pathlib import Path
import zipfile

import pandas as pd


SPREADSHEET_NS = {"ss": "urn:schemas-microsoft-com:office:spreadsheet"}
OLE2_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

CATEGORY_RULES = [
    {
        "health": "Dead Stock",
        "logic": "0 sales in 90 days, on-hand value >= $500.",
    },
    {
        "health": "Stale",
        "logic": "0 sales with value < $500, or days on hand > 365.",
    },
    {
        "health": "Slow Moving",
        "logic": "Days on hand > 180, or sell-through < 35%.",
    },
    {
        "health": "Healthy",
        "logic": "Days on hand <= 180, with sell-through >= 35%.",
    },
]


@dataclass
class InventoryItem:
    name: str
    available: int
    total_value: Decimal | None


@dataclass
class ReportRow:
    name: str
    available: int
    total_value: Decimal | None
    sales_90_days: int
    avg_daily_sales: Decimal
    days_on_hand: Decimal | None
    sell_through_rate: Decimal
    health: str


def normalize_name(value: str) -> str:
    return re.sub(r"\s+", " ", value.strip()).upper()


def parse_decimal(value: str) -> Decimal | None:
    cleaned = value.strip().replace("$", "").replace(",", "")
    if not cleaned:
        return None
    try:
        return Decimal(cleaned)
    except InvalidOperation:
        return None


def parse_int(value: str) -> int:
    parsed = parse_decimal(value)
    return int(parsed) if parsed is not None else 0


def read_xml_spreadsheet(path: Path) -> list[list[str]]:
    return read_xml_spreadsheet_bytes(path.read_bytes())


def read_xml_spreadsheet_bytes(content: bytes) -> list[list[str]]:
    return rows_from_xml_root(ET.fromstring(content))


def read_xml_spreadsheet_text(content: str) -> list[list[str]]:
    return rows_from_xml_root(ET.fromstring(content))


def rows_from_xml_root(root: ET.Element) -> list[list[str]]:
    rows: list[list[str]] = []

    for row in root.findall(".//ss:Worksheet/ss:Table/ss:Row", SPREADSHEET_NS):
        values: list[str] = []
        current_column = 1

        for cell in row.findall("ss:Cell", SPREADSHEET_NS):
            index = cell.attrib.get(f"{{{SPREADSHEET_NS['ss']}}}Index")
            if index:
                target_column = int(index)
                while current_column < target_column:
                    values.append("")
                    current_column += 1

            data = cell.find("ss:Data", SPREADSHEET_NS)
            values.append("" if data is None or data.text is None else data.text.strip())
            current_column += 1

        rows.append(values)

    return rows


def excel_value_to_text(value: object) -> str:
    if value is None or pd.isna(value):
        return ""
    if isinstance(value, float) and value.is_integer():
        return str(int(value))
    return str(value).strip()


def read_excel_spreadsheet_bytes(content: bytes, engine: str, filename: str) -> list[list[str]]:
    try:
        frame = pd.read_excel(
            BytesIO(content),
            sheet_name=0,
            header=None,
            dtype=object,
            keep_default_na=False,
            engine=engine,
        )
    except Exception as exc:
        format_name = "legacy .xls" if engine == "xlrd" else "modern .xlsx"
        raise ValueError(f"Could not open {filename} as a {format_name} workbook: {exc}") from exc

    return [
        [excel_value_to_text(value) for value in row]
        for row in frame.itertuples(index=False, name=None)
    ]


def read_spreadsheet_bytes(content: bytes, filename: str = "uploaded file") -> list[list[str]]:
    """Read real Excel workbooks and NetSuite XML Spreadsheet exports."""
    if not content:
        raise ValueError(f"{filename} is empty.")

    if content.startswith(OLE2_SIGNATURE):
        return read_excel_spreadsheet_bytes(content, "xlrd", filename)

    if zipfile.is_zipfile(BytesIO(content)):
        return read_excel_spreadsheet_bytes(content, "openpyxl", filename)

    try:
        rows = read_xml_spreadsheet_bytes(content)
    except (ET.ParseError, ValueError) as exc:
        raise ValueError(
            f"{filename} is not a supported Excel workbook. "
            "Upload an .xls, .xlsx, or NetSuite XML Spreadsheet export."
        ) from exc

    if not rows:
        raise ValueError(f"{filename} does not contain any spreadsheet rows.")
    return rows


def read_spreadsheet(path: Path) -> list[list[str]]:
    return read_spreadsheet_bytes(path.read_bytes(), path.name)


def column_index(headers: list[str], candidates: tuple[str, ...]) -> int:
    normalized = {normalize_name(header): index for index, header in enumerate(headers)}
    for candidate in candidates:
        index = normalized.get(normalize_name(candidate))
        if index is not None:
            return index
    raise ValueError(f"Could not find any of these columns: {', '.join(candidates)}")


def find_header_row(
    rows: list[list[str]],
    required_columns: tuple[tuple[str, ...], ...],
) -> int:
    if not rows:
        raise ValueError("The spreadsheet does not contain any rows.")

    normalized_candidates = [
        {normalize_name(candidate) for candidate in candidates}
        for candidates in required_columns
    ]
    for row_index, row in enumerate(rows[:50]):
        headers = {normalize_name(value) for value in row if value.strip()}
        if all(headers.intersection(candidates) for candidates in normalized_candidates):
            return row_index

    expected = [" / ".join(candidates) for candidates in required_columns]
    raise ValueError(f"Could not find the required columns: {'; '.join(expected)}")


def load_inventory(path: Path) -> dict[str, InventoryItem]:
    return load_inventory_rows(read_spreadsheet(path))


def load_inventory_rows(rows: list[list[str]]) -> dict[str, InventoryItem]:
    name_columns = ("Name", "Item Name", "Item", "SKU")
    available_columns = (
        "Available",
        "Qty Available",
        "Quantity Available",
        "Available Quantity",
    )
    value_columns = ("Total Value", "Inventory Value", "Total Inventory Value", "Value")
    header_row = find_header_row(rows, (name_columns, available_columns, value_columns))
    headers = rows[header_row]
    name_idx = column_index(headers, name_columns)
    available_idx = column_index(headers, available_columns)
    value_idx = column_index(headers, value_columns)

    inventory: dict[str, InventoryItem] = {}
    for row in rows[header_row + 1 :]:
        if len(row) <= max(name_idx, available_idx):
            continue

        name = row[name_idx].strip()
        if not name:
            continue

        value = row[value_idx] if len(row) > value_idx else ""
        inventory[normalize_name(name)] = InventoryItem(
            name=name,
            available=parse_int(row[available_idx]),
            total_value=parse_decimal(value),
        )

    return inventory


def load_sales(path: Path) -> dict[str, int]:
    return load_sales_rows(read_spreadsheet(path))


def load_sales_rows(rows: list[list[str]]) -> dict[str, int]:
    name_columns = ("Item Name", "Name", "Item", "SKU")
    quantity_columns = (
        "Sum of Total Item Quantity",
        "Sum of Quantity",
        "Total Item Quantity",
        "Quantity",
        "Qty Sold",
        "Units Sold",
    )
    header_row = find_header_row(rows, (name_columns, quantity_columns))
    headers = rows[header_row]
    name_idx = column_index(headers, name_columns)
    qty_idx = column_index(headers, quantity_columns)

    sales: dict[str, int] = {}
    for row in rows[header_row + 1 :]:
        if len(row) <= max(name_idx, qty_idx):
            continue

        name = row[name_idx].strip()
        if not name:
            continue

        key = normalize_name(name)
        sales[key] = sales.get(key, 0) + parse_int(row[qty_idx])

    return sales


def classify_item(available: int, sales_90_days: int, total_value: Decimal | None) -> str:
    if sales_90_days <= 0:
        if total_value is not None and total_value >= Decimal("500"):
            return "Dead Stock"
        return "Stale"

    avg_daily_sales = Decimal(sales_90_days) / Decimal(90)
    days_on_hand = Decimal(available) / avg_daily_sales if avg_daily_sales else None
    sell_through = Decimal(sales_90_days) / Decimal(sales_90_days + available)

    if days_on_hand is not None and days_on_hand > Decimal(365):
        return "Stale"
    if days_on_hand is not None and days_on_hand > Decimal(180):
        return "Slow Moving"
    if sell_through < Decimal("0.35"):
        return "Slow Moving"
    return "Healthy"


def build_report(inventory: dict[str, InventoryItem], sales: dict[str, int]) -> list[ReportRow]:
    report: list[ReportRow] = []

    for key, item in inventory.items():
        if item.available <= 0:
            continue

        sales_90_days = sales.get(key, 0)
        avg_daily_sales = Decimal(sales_90_days) / Decimal(90)
        days_on_hand = None if sales_90_days == 0 else Decimal(item.available) / avg_daily_sales
        sell_through_rate = (
            Decimal(0)
            if sales_90_days + item.available == 0
            else Decimal(sales_90_days) / Decimal(sales_90_days + item.available)
        )
        health = classify_item(item.available, sales_90_days, item.total_value)
        report.append(
            ReportRow(
                name=item.name,
                available=item.available,
                total_value=item.total_value,
                sales_90_days=sales_90_days,
                avg_daily_sales=avg_daily_sales,
                days_on_hand=days_on_hand,
                sell_through_rate=sell_through_rate,
                health=health,
            )
        )

    health_order = {
        "Dead Stock": 0,
        "Stale": 1,
        "Slow Moving": 2,
        "Healthy": 3,
    }
    return sorted(
        report,
        key=lambda row: (
            health_order.get(row.health, 99),
            -(row.total_value or Decimal(0)),
            row.name,
        ),
    )


def money(value: Decimal | None) -> str:
    return "" if value is None else f"{value.quantize(Decimal('0.01'))}"


def rounded(value: Decimal | None, places: str = "0.1") -> str:
    if value is None:
        return ""
    return str(value.quantize(Decimal(places)))


def report_to_rows(report: Iterable[ReportRow]) -> list[dict[str, str | int]]:
    rows: list[dict[str, str | int]] = []
    for row in report:
        rows.append(
            {
                "Name": row.name,
                "Available": row.available,
                "Total Value": money(row.total_value),
                "90 Day Sales": row.sales_90_days,
                "Avg Daily Sales": rounded(row.avg_daily_sales, "0.01"),
                "Days On Hand": "No sales" if row.days_on_hand is None and row.available > 0 else rounded(row.days_on_hand),
                "Sell Through Rate": f"{(row.sell_through_rate * 100).quantize(Decimal('0.1'))}%",
                "Health": row.health,
            }
        )
    return rows


def report_to_csv_text(report: list[ReportRow]) -> str:
    output_rows = report_to_rows(report)
    if not output_rows:
        return ""

    from io import StringIO

    handle = StringIO()
    writer = csv.DictWriter(handle, fieldnames=list(output_rows[0]))
    writer.writeheader()
    writer.writerows(output_rows)
    return handle.getvalue()


def write_csv(path: Path, report: list[ReportRow]) -> None:
    with path.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.writer(handle)
        writer.writerow(
            [
                "Name",
                "Available",
                "Total Value",
                "90 Day Sales",
                "Avg Daily Sales",
                "Days On Hand",
                "Sell Through Rate",
                "Health",
            ]
        )
        for row in report:
            writer.writerow(
                [
                    row.name,
                    row.available,
                    money(row.total_value),
                    row.sales_90_days,
                    rounded(row.avg_daily_sales, "0.01"),
                    "No sales" if row.days_on_hand is None and row.available > 0 else rounded(row.days_on_hand),
                    f"{(row.sell_through_rate * 100).quantize(Decimal('0.1'))}%",
                    row.health,
                ]
            )


def write_summary(path: Path, report: list[ReportRow], inventory: dict[str, InventoryItem], sales: dict[str, int]) -> None:
    total_value = sum((row.total_value or Decimal(0)) for row in report)
    total_available = sum(row.available for row in report)
    matched_sales_items = sum(1 for key in sales if key in inventory)
    unmatched_sales_items = len(set(sales) - set(inventory))
    health_counts: dict[str, int] = {}
    health_value: dict[str, Decimal] = {}

    for row in report:
        health_counts[row.health] = health_counts.get(row.health, 0) + 1
        health_value[row.health] = health_value.get(row.health, Decimal(0)) + (row.total_value or Decimal(0))

    priority = [row for row in report if row.health in {"Dead Stock", "Stale", "Slow Moving"}]
    lines = [
        "# Stale Inventory Report",
        "",
        f"- Inventory SKUs analyzed: {len(inventory)}",
        f"- Sales items matched to inventory: {matched_sales_items}",
        f"- Sales items outside this inventory report: {unmatched_sales_items}",
        f"- Total available units: {total_available:,}",
        f"- Total inventory value: ${total_value:,.2f}",
        "",
        "## Health Summary",
        "",
        "| Health | SKU Count | Inventory Value |",
        "|---|---:|---:|",
    ]

    for health in ("Dead Stock", "Stale", "Slow Moving", "Healthy"):
        if health in health_counts:
            lines.append(f"| {health} | {health_counts[health]} | ${health_value[health]:,.2f} |")

    lines.extend(["", "## Highest Priority Inventory", "", "| Name | Health | Available | 90 Day Sales | Value |", "|---|---|---:|---:|---:|"])
    for row in sorted(priority, key=lambda item: item.total_value or Decimal(0), reverse=True)[:15]:
        lines.append(
            f"| {row.name} | {row.health} | {row.available:,} | {row.sales_90_days:,} | ${money(row.total_value)} |"
        )

    path.write_text("\n".join(lines) + "\n", encoding="utf-8")


def main() -> None:
    parser = argparse.ArgumentParser(description="Analyze inventory health from inventory and 90-day sales exports.")
    parser.add_argument("--inventory", required=True, type=Path, help="Inventory .xls, .xlsx, or XML export")
    parser.add_argument("--sales", required=True, type=Path, help="90-day sales .xls, .xlsx, or XML export")
    parser.add_argument("--out-csv", default=Path("inventory_health_report.csv"), type=Path)
    parser.add_argument("--out-summary", default=Path("inventory_health_summary.md"), type=Path)
    args = parser.parse_args()

    inventory = load_inventory(args.inventory)
    sales = load_sales(args.sales)
    report = build_report(inventory, sales)

    write_csv(args.out_csv, report)
    write_summary(args.out_summary, report, inventory, sales)

    print(f"Wrote {args.out_csv}")
    print(f"Wrote {args.out_summary}")


if __name__ == "__main__":
    main()
