"""Desktop inventory tracker for Excel workbooks."""

from dataclasses import dataclass
import math
from pathlib import Path
import re
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from typing import List, Optional, Tuple
from zipfile import BadZipFile

from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils.exceptions import InvalidFileException

COLORS = {
    "red": "F4CCCC",
    "yellow": "FFF2CC",
    "green": "D9EAD3",
}
PRODUCT_HEADERS = (
    "productname",
    "itemname",
    "product",
    "item",
    "name",
    "sku",
    "productsku",
    "description",
)
STOCK_HEADERS = (
    "currentstock",
    "stockquantity",
    "quantityonhand",
    "unitsinstock",
    "stocklevel",
    "availablequantity",
    "quantity",
    "stock",
    "qty",
    "onhand",
    "inventory",
    "available",
    "count",
)


@dataclass(frozen=True)
class InventoryItem:
    product: str
    quantity: Optional[float]
    status: str
    color: Optional[str]


def get_stock_status(quantity: float) -> Tuple[str, str]:
    """Return a display status and its fill color for a stock quantity."""
    if quantity <= 0:
        return "Out of stock", COLORS["red"]
    if quantity < 5:
        return "Low stock", COLORS["yellow"]
    return "In stock", COLORS["green"]


def normalize_header(value: object) -> str:
    return re.sub(r"[^a-z0-9]", "", str(value).strip().lower())


def find_columns(worksheet) -> Tuple[int, int, int]:
    """Find the header row and product/quantity columns in a worksheet."""
    for row_number in range(1, min(worksheet.max_row, 1000) + 1):
        headers = {
            normalize_header(cell.value): cell.column
            for cell in worksheet[row_number]
            if cell.value is not None
        }
        product_column = next(
            (headers[name] for name in PRODUCT_HEADERS if name in headers), None
        )
        stock_column = next(
            (headers[name] for name in STOCK_HEADERS if name in headers), None
        )
        if product_column is not None and stock_column is not None:
            return row_number, product_column, stock_column
             raise ValueError(
        "Could not find product and stock columns. Add headers such as "
        "'Product Name' and 'Stock' (or 'Quantity') to the first 1000 rows."
    )


def format_quantity(quantity: Optional[float]) -> str:
    if quantity is None:
        return ""
    return str(int(quantity)) if quantity.is_integer() else str(quantity)


def natural_sort_key(value: str) -> Tuple[Tuple[int, object], ...]:
    return tuple(
        (1, int(part)) if part.isdigit() else (0, part.casefold())
        for part in re.split(r"(\d+)", value)
    )


def product_listing_sort_key(
    value: str,
) -> Tuple[bool, int, Tuple[Tuple[int, object], ...]]:
    match = re.search(r"#\s*(\d+)", value)
    if match is None:
        return True, 0, natural_sort_key(value)
    return False, int(match.group(1)), natural_sort_key(value)
def update_inventory_workbook(
    source_path: Path, output_directory: Optional[Path] = None
) -> Tuple[Path, List[InventoryItem]]:
    """Create a color-coded copy of a workbook and return its inventory items."""
    source_path = Path(source_path)
    if source_path.suffix.lower() not in (".xlsx", ".xlsm"):
        raise ValueError("Choose an Excel workbook with an .xlsx or .xlsm extension.")

    keep_vba = source_path.suffix.lower() == ".xlsm"
    workbook = load_workbook(source_path, keep_vba=keep_vba)
    try:
        worksheet = workbook.worksheets[0]
        header_row, product_column, stock_column = find_columns(worksheet)
        status_column = next(
            (
                cell.column
                for cell in worksheet[header_row]
                if normalize_header(cell.value) == "inventorystatus"
            ),
            worksheet.max_column + 1,
        )
        worksheet.cell(header_row, status_column, "Inventory Status")
        status_cell = worksheet.cell(header_row, status_column)
        status_cell.font = Font(bold=True)
