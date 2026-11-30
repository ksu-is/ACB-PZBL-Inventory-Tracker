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
    quantity: float
    status: str
    color: str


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


def format_quantity(quantity: float) -> str:
    return str(int(quantity)) if quantity.is_integer() else str(quantity)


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

        items = []
        for row_number in range(header_row + 1, worksheet.max_row + 1):
            product_value = worksheet.cell(row_number, product_column).value
            quantity_value = worksheet.cell(row_number, stock_column).value
            if product_value is None and quantity_value is None:
                continue
            if product_value is None or str(product_value).strip() == "":
                raise ValueError(f"Row {row_number} has stock but no product name.")
            if quantity_value is None or isinstance(quantity_value, bool):
                raise ValueError(f"Row {row_number} has no numeric stock quantity.")
            try:
                quantity = float(str(quantity_value).replace(",", "").strip())
            except (TypeError, ValueError):
                raise ValueError(
                    f"Row {row_number} has an invalid stock quantity: "
                    f"{quantity_value!r}."
                ) from None
            if not math.isfinite(quantity):
                raise ValueError(f"Row {row_number} stock must be a finite number.")

            status, color = get_stock_status(quantity)
            fill = PatternFill(fill_type="solid", fgColor=color)
            worksheet.cell(row_number, stock_column).fill = fill
            worksheet.cell(row_number, status_column, status).fill = PatternFill(
                fill_type="solid", fgColor=color
            )
            items.append(
                InventoryItem(str(product_value).strip(), quantity, status, color)
            )

        if not items:
            raise ValueError("No inventory rows were found below the column headers.")

        output_directory = (
            output_directory or Path(__file__).resolve().parent / "inventory docs"
        )
        output_directory.mkdir(parents=True, exist_ok=True)
        output_path = output_directory / f"{source_path.stem}_updated{source_path.suffix}"
        workbook.save(output_path)
        return output_path, items
    finally:
        workbook.close()


class InventoryTrackerApp:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.root.title("Inventory Tracker")
        self.root.geometry("760x500")
        self.root.minsize(580, 360)

        heading = ttk.Label(
            root, text="Inventory Tracker", font=("TkDefaultFont", 18, "bold")
        )
        heading.pack(anchor="w", padx=18, pady=(18, 2))
        ttk.Label(
            root,
            text="Upload an Excel stock list to see low-stock warnings and save a color-coded copy.",
        ).pack(anchor="w", padx=18, pady=(0, 12))

        ttk.Button(root, text="Upload Excel workbook", command=self.upload_workbook).pack(
            anchor="w", padx=18, pady=(0, 12)
        )

        self.table = ttk.Treeview(
            root, columns=("product", "quantity", "status"), show="headings"
        )
        self.table.heading("product", text="Product")
        self.table.heading("quantity", text="Stock")
        self.table.heading("status", text="Status")
        self.table.column("product", width=420, anchor="w")
        self.table.column("quantity", width=100, anchor="center")
        self.table.column("status", width=150, anchor="center")
        for color_name, color in COLORS.items():
            self.table.tag_configure(color_name, background=f"#{color}")
        self.table.pack(fill="both", expand=True, padx=18, pady=(0, 10))

        self.message = tk.StringVar(value="Choose an Excel workbook to get started.")
        ttk.Label(root, textvariable=self.message, wraplength=720).pack(
            anchor="w", padx=18, pady=(0, 16)
        )

    def upload_workbook(self) -> None:
        selected_path = filedialog.askopenfilename(
            title="Select inventory workbook",
            filetypes=[("Excel workbooks", "*.xlsx *.xlsm")],
        )
        if not selected_path:
            return

        try:
            output_path, items = update_inventory_workbook(Path(selected_path))
        except (BadZipFile, InvalidFileException, OSError, ValueError) as error:
            messagebox.showerror(
                "Could not update inventory", str(error), parent=self.root
            )
            return

        for row in self.table.get_children():
            self.table.delete(row)
        for item in items:
            self.table.insert(
                "",
                "end",
                values=(item.product, format_quantity(item.quantity), item.status),
                tags=(
                    next(
                        name
                        for name, color in COLORS.items()
                        if color == item.color
                    ),
                ),
            )

        out_of_stock = sum(item.quantity <= 0 for item in items)
        low_stock = sum(0 < item.quantity < 5 for item in items)
        self.message.set(
            f"Loaded {len(items)} products. Out of stock: {out_of_stock}; "
            f"low stock: {low_stock}. Updated copy saved to: {output_path}"
        )
        if out_of_stock or low_stock:
            messagebox.showwarning(
                "Low inventory warning",
                f"{out_of_stock} product(s) are out of stock and "
                f"{low_stock} product(s) have fewer than 5 units.",
                parent=self.root,
            )


def main() -> None:
    root = tk.Tk()
    InventoryTrackerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()