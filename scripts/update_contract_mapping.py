from __future__ import annotations

import argparse
import json
import re
import shutil
import sys
from collections import defaultdict
from copy import copy
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook
from pypdf import PdfReader


def app_dir() -> Path:
    if getattr(sys, "frozen", False):
        return Path(sys.executable).resolve().parent
    return Path(__file__).resolve().parents[1]


def bundled_dir() -> Path:
    if hasattr(sys, "_MEIPASS"):
        return Path(sys._MEIPASS)
    return app_dir()


ROOT = app_dir()
SOURCE_DIR = ROOT / "01-報價客戶"
WORKBOOK_PATH = ROOT / "合約品號對照表.xlsx"
if not WORKBOOK_PATH.exists():
    WORKBOOK_PATH = bundled_dir() / "合約品號對照表.xlsx"
SKU_RE = re.compile(r"[A-Z0-9]{3}-\d{5}")
VENDORS = ("精誠", "凌群", "新世紀")


@dataclass
class Item:
    vendor: str
    sku: str
    name: str
    cost: Decimal
    source: str
    raw_price: Decimal | None = None
    details: dict = field(default_factory=dict)


def money(value: str | int | float | Decimal | None) -> Decimal:
    if value is None:
        return Decimal("0")
    if isinstance(value, Decimal):
        return value
    text = str(value).strip().replace(",", "").replace("NT$", "")
    if not text or text == "-":
        return Decimal("0")
    return Decimal(text)


def q2(value: Decimal) -> Decimal:
    return value.quantize(Decimal("0.01"), rounding=ROUND_HALF_UP)


def normalize_spaces(text: str) -> str:
    text = text.replace("\u3000", " ")
    text = re.sub(r"\s+", " ", text)
    text = text.replace("Add- on", "Add-on")
    return text.strip()


def clean_lingqun_description(raw: str) -> tuple[str, str] | None:
    text = normalize_spaces(raw)
    match = SKU_RE.search(text)
    if not match:
        return None
    sku = match.group(0)
    name = text[match.end() :].strip()
    name = re.sub(r"\s*(?:第\s*)?[一二三]\s*年\s*$", "", name)
    name = re.sub(r"\s*第[一二三]?\s*$", "", name)
    name = normalize_spaces(name)
    return sku, name


def pdf_layout_text(path: Path) -> str:
    reader = PdfReader(str(path))
    return "\n".join(page.extract_text(extraction_mode="layout") or "" for page in reader.pages)


def parse_lingqun(path: Path) -> list[Item]:
    items: list[Item] = []
    current: dict | None = None
    row_re = re.compile(
        r"^\s*(?P<item>\d+)\s+(?P<qty>[\d,]+)\s+\S+\s+"
        r"(?P<unit>[\d,]+\.\d{2}|0\.00)\s+(?P<subtotal>[\d,]+\.\d{2}|0\.00)(?P<desc>.*)$"
    )
    skip_re = re.compile(
        r"^(編號|<Item>|聯絡人|E-MAIL|日期|品名|凌群|SYSCOM|臺北市|報價單|客戶|備註|TEL|E-mail|"
        r"客戶確認|若經|請回傳|總|報價公司|商業軟體|[1-7]\.|_+|\d+/\d+)"
    )

    def flush() -> None:
        nonlocal current
        if not current:
            return
        parsed = clean_lingqun_description(current["desc"])
        if parsed:
            sku, name = parsed
            unit_price = money(current["unit_price"])
            items.append(
                Item(
                    vendor="凌群",
                    sku=sku,
                    name=name,
                    cost=q2(unit_price / Decimal("1.05")),
                    raw_price=unit_price,
                    source=path.name,
                    details={"item": current["item"]},
                )
            )
        current = None

    def has_year_marker(desc: str) -> bool:
        return bool(re.search(r"(?:第\s*)?[一二三]\s*年\s*$", normalize_spaces(desc)))

    for line in pdf_layout_text(path).splitlines():
        row = row_re.match(line)
        if row:
            flush()
            current = {
                "item": row.group("item"),
                "unit_price": row.group("unit"),
                "desc": row.group("desc").strip(),
            }
            if has_year_marker(current["desc"]):
                flush()
            continue
        stripped = line.strip()
        if not current:
            continue
        if not stripped:
            flush()
            continue
        if skip_re.match(stripped):
            flush()
            continue
        current["desc"] += " " + stripped
        if has_year_marker(current["desc"]):
            flush()
    flush()
    return items


def parse_systex(path: Path) -> list[Item]:
    items: list[Item] = []
    current: dict | None = None
    row_re = re.compile(r"^\s*(?P<item>\d+)\s+(?P<sku>[A-Z0-9]{3}-\d{5})")

    def first_decimal(text: str) -> str:
        match = re.search(r"\d[\d,]*\.\d", text)
        if match:
            return match.group(0)
        return "0"

    def flush() -> None:
        nonlocal current
        if not current:
            return
        name = normalize_spaces(current["name"])
        if current["sku"] == "YGB-00001" and name.startswith("("):
            name = "Copilot Studio Edu Sub (Messages)"
        items.append(
            Item(
                vendor="精誠",
                sku=current["sku"],
                name=name,
                cost=q2(money(current["yearly"])),
                raw_price=money(current["yearly"]),
                source=path.name,
                details={"item": current["item"]},
            )
        )
        current = None

    for line in pdf_layout_text(path).splitlines():
        row = row_re.match(line)
        if row:
            flush()
            name = normalize_spaces(line[row.end() : 55])
            name = re.sub(r"\s*\d+$", "", name).strip()
            current = {
                "item": row.group("item"),
                "sku": row.group("sku"),
                "name": name,
                "yearly": first_decimal(line[100:135]),
            }
            continue
        stripped = line.strip()
        if not current:
            continue
        if not stripped:
            flush()
            continue
        continuation = normalize_spaces(line[18:62])
        if (
            continuation
            and len(continuation) <= 55
            and not SKU_RE.search(continuation)
            and not re.search(r"[：。※]|合\s*計|營\s*業\s*稅|總\s*金\s*額|for\b", continuation)
        ):
            current["name"] += " " + continuation
        else:
            flush()
    flush()
    return items


def parse_newcentury(path: Path) -> list[Item]:
    items: list[Item] = []
    current: dict | None = None

    def parse_price(line: str, sku_start: int) -> tuple[str, Decimal]:
        # Columns are stable in the layout text: measure around 100:120,
        # quantity around 120:150, and unit price around 150:180.
        measure = normalize_spaces(line[100:120]).lower()
        qty = money(line[120:150])
        unit_price = money(line[150:180])
        if "month" in measure or "monthly" in measure:
            return measure, q2(unit_price * Decimal("12"))
        if "year" in measure or "annual" in measure:
            return measure, q2(unit_price)
        if qty == Decimal("12") and unit_price:
            return measure or "monthly", q2(unit_price * Decimal("12"))
        return measure, q2(unit_price)

    def flush() -> None:
        nonlocal current
        if not current:
            return
        name = normalize_spaces(current["name"])
        items.append(
            Item(
                vendor="新世紀",
                sku=current["sku"],
                name=name,
                cost=current["cost"],
                raw_price=current["raw_price"],
                source=path.name,
                details={"measure": current["measure"]},
            )
        )
        current = None

    for line in pdf_layout_text(path).splitlines():
        match = SKU_RE.search(line)
        if match and match.start() >= 45:
            flush()
            desc = normalize_spaces(line[: match.start()])
            measure, cost = parse_price(line, match.start())
            raw_unit = money(line[150:180])
            current = {
                "sku": match.group(0),
                "name": desc,
                "cost": cost,
                "raw_price": raw_unit,
                "measure": measure,
            }
            continue
        if not current:
            continue
        continuation = normalize_spaces(line[:56])
        if not continuation:
            flush()
            continue
        if (
            len(continuation) <= 35
            and not re.search(r"[\u4e00-\u9fff：。]|Product Description|小計|三年|營業稅|總計|備註|服務報價", continuation)
        ):
            current["name"] += " " + continuation
        else:
            flush()
    flush()
    return items


def choose_cost(costs: list[Decimal]) -> Decimal:
    unique = sorted(set(costs))
    if not unique:
        return Decimal("0")
    non_zero = [value for value in unique if value != Decimal("0")]
    if len(non_zero) == 1:
        return non_zero[0]
    return unique[-1]


def extract_all() -> list[Item]:
    parsers = {"凌群": parse_lingqun, "精誠": parse_systex, "新世紀": parse_newcentury}
    all_items: list[Item] = []
    for vendor, parser in parsers.items():
        folder = SOURCE_DIR / vendor
        for pdf in sorted(folder.glob("*.pdf")):
            all_items.extend(parser(pdf))
    return all_items


def aggregate(items: list[Item]) -> tuple[list[tuple[str, str]], dict[tuple[str, str], Decimal], dict]:
    grouped: dict[tuple[str, str], list[Decimal]] = defaultdict(list)
    sources: dict[tuple[str, str], set[str]] = defaultdict(set)
    names_by_sku: dict[str, dict[str, set[str]]] = defaultdict(lambda: defaultdict(set))
    for item in items:
        key = (item.vendor, item.sku)
        grouped[key].append(item.cost)
        sources[key].add(item.source)
        names_by_sku[item.sku][item.vendor].add(item.name)

    costs = {key: choose_cost(values) for key, values in grouped.items()}

    sku_names: dict[str, str] = {}
    for sku, vendor_names in names_by_sku.items():
        for vendor in ("凌群", "精誠", "新世紀"):
            if vendor_names.get(vendor):
                sku_names[sku] = sorted(vendor_names[vendor], key=lambda value: (len(value), value.lower()))[0]
                break

    product_keys = sorted(
        ((sku, name) for sku, name in sku_names.items()),
        key=lambda pair: (pair[0], pair[1].lower()),
    )
    conflicts = {
        "|".join(key): sorted(str(value) for value in set(values))
        for key, values in grouped.items()
        if len(set(values)) > 1
    }
    sku_name_sources = {
        sku: {vendor: sorted(names) for vendor, names in vendor_names.items()}
        for sku, vendor_names in names_by_sku.items()
    }
    summary = {
        "pdf_item_count": len(items),
        "product_count": len(product_keys),
        "vendor_counts": {vendor: sum(1 for item in items if item.vendor == vendor) for vendor in VENDORS},
        "conflicts": conflicts,
        "sources": {"|".join(key): sorted(value) for key, value in sources.items()},
        "sku_name_sources": sku_name_sources,
    }
    return product_keys, costs, summary


def clone_row_format(ws, template_row: int, target_row: int) -> None:
    ws.row_dimensions[target_row].height = ws.row_dimensions[template_row].height
    for col in range(1, 12):
        source = ws.cell(template_row, col)
        target = ws.cell(target_row, col)
        if source.has_style:
            target._style = copy(source._style)
        if source.number_format:
            target.number_format = source.number_format
        if source.alignment:
            target.alignment = copy(source.alignment)
        if source.font:
            target.font = copy(source.font)
        if source.fill:
            target.fill = copy(source.fill)
        if source.border:
            target.border = copy(source.border)


def unmerge_product_rows(ws, start_row: int = 3) -> None:
    for merged_range in list(ws.merged_cells.ranges):
        if merged_range.min_row >= start_row and merged_range.min_col == 2 and merged_range.max_col == 5:
            ws.unmerge_cells(str(merged_range))


def write_workbook(product_keys: list[tuple[str, str]], costs: dict[tuple[str, str], Decimal], output: Path) -> None:
    wb = load_workbook(WORKBOOK_PATH)
    ws = wb.active

    needed_rows = max(2 + len(product_keys), ws.max_row)
    for row in range(3, needed_rows + 1):
        if row > ws.max_row:
            ws.append([None] * 11)
        clone_row_format(ws, 3, row)

    unmerge_product_rows(ws, 3)
    for row in range(3, needed_rows + 1):
        for col in range(1, 12):
            ws.cell(row, col).value = None
        ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=5)

    ws["F1"] = "精誠"
    ws["H1"] = "凌群"
    ws["J1"] = "新世紀"
    ws["F2"] = "品號"
    ws["G2"] = "成本"
    ws["H2"] = "品號"
    ws["I2"] = "成本"
    ws["J2"] = "品號"
    ws["K2"] = "成本"

    vendor_columns = {
        "精誠": (6, 7),
        "凌群": (8, 9),
        "新世紀": (10, 11),
    }
    for offset, (sku, name) in enumerate(product_keys, start=3):
        ws.cell(offset, 1).value = sku
        ws.cell(offset, 2).value = name
        for vendor, (sku_col, cost_col) in vendor_columns.items():
            value = costs.get((vendor, sku))
            if value is not None:
                ws.cell(offset, sku_col).value = None
                ws.cell(offset, cost_col).value = float(value)

    for col in (7, 9, 11):
        for row in range(3, 3 + len(product_keys)):
            ws.cell(row, col).number_format = '#,##0.00'

    widths = {
        "A": 14,
        "B": 52,
        "F": 14,
        "G": 13,
        "H": 14,
        "I": 13,
        "J": 14,
        "K": 13,
    }
    for col, width in widths.items():
        ws.column_dimensions[col].width = width
    for col in ("C", "D", "E"):
        ws.column_dimensions[col].width = 3

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)


def next_output_path(today: str | None = None) -> Path:
    stamp = today or datetime.now().strftime("%Y%m%d")
    pattern = f"合約品號對照表-{stamp}-*.xlsx"
    used: list[int] = []
    for path in ROOT.glob(pattern):
        match = re.fullmatch(rf"合約品號對照表-{stamp}-(\d+)\.xlsx", path.name)
        if match:
            used.append(int(match.group(1)))
    sequence = (max(used) + 1) if used else 1
    return ROOT / f"合約品號對照表-{stamp}-{sequence}.xlsx"


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("--dry-run", action="store_true")
    parser.add_argument("--output", type=Path)
    parser.add_argument("--date", help="Output date stamp in YYYYMMDD format.")
    args = parser.parse_args()

    items = extract_all()
    product_keys, costs, summary = aggregate(items)
    print(json.dumps(summary, ensure_ascii=False, indent=2))
    if args.dry_run:
        for sku, name in product_keys:
            row = {"sku": sku, "name": name}
            for vendor in VENDORS:
                value = costs.get((vendor, sku))
                if value is not None:
                    row[vendor] = str(value)
            print(json.dumps(row, ensure_ascii=False))
        return

    output = args.output or next_output_path(args.date)
    if output == WORKBOOK_PATH:
        backup = WORKBOOK_PATH.with_suffix(".bak.xlsx")
        shutil.copy2(WORKBOOK_PATH, backup)
    write_workbook(product_keys, costs, output)
    print(json.dumps({"output": str(output)}, ensure_ascii=False))


if __name__ == "__main__":
    main()
