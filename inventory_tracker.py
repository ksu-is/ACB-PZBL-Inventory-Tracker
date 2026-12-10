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
         rows_to_sort = []
        for row_number in range(header_row + 1, worksheet.max_row + 1):
            row_data = [
                (
                    cell.value,
                    copy(cell._style),
                    copy(cell.hyperlink),
                    copy(cell.comment),
                )
                for cell in worksheet[row_number]
            ]
            product_value = worksheet.cell(row_number, product_column).value
            quantity_value = worksheet.cell(row_number, stock_column).value
            product = str(product_value).strip() if product_value is not None else ""
            quantity_text = (
                str(quantity_value).strip() if quantity_value is not None else ""
            )
            if not product and not quantity_text:
                rows_to_sort.append((None, row_data, None))
                continue
            if not product:
                raise ValueError(f"Row {row_number} has stock but no product name.")
            if not quantity_text:
                item = InventoryItem(product, None, "No stock number", None)
                rows_to_sort.append((None, row_data, item))
                continue
            if isinstance(quantity_value, bool):
                raise ValueError(f"Row {row_number} has no numeric stock quantity.")
            try:
                quantity = float(quantity_text.replace(",", ""))
            except (TypeError, ValueError):
                raise ValueError(
                    f"Row {row_number} has an invalid stock quantity: "
                    f"{quantity_value!r}."
                ) from None
            if not math.isfinite(quantity):
                raise ValueError(f"Row {row_number} stock must be a finite number.")

            status, color = get_stock_status(quantity)
            item = InventoryItem(product, quantity, status, color)
            rows_to_sort.append((quantity, row_data, item))

        if not any(row[2] is not None for row in rows_to_sort):
            raise ValueError("No inventory rows were found below the column headers.")

        rows_to_sort.sort(
            key=lambda row: product_listing_sort_key(row[2].product)
            if row[2] is not None
            else (True, 0, ())
        )
        items = [row[2] for row in rows_to_sort if row[2] is not None]
        for row_number, (_, row_data, item) in enumerate(
            rows_to_sort, start=header_row + 1
        ):
            for column, (value, style, hyperlink, comment) in enumerate(
                row_data, start=1
            ):
                cell = worksheet.cell(row_number, column)
                cell.value = value
                cell._style = copy(style)
                cell.hyperlink = copy(hyperlink)
                cell.comment = copy(comment)

            stock_cell = worksheet.cell(row_number, stock_column)
            status_cell = worksheet.cell(row_number, status_column)
            if item is None:
                status_cell.value = None
                stock_cell.fill = PatternFill()
                status_cell.fill = PatternFill()
                continue

            stock_cell.fill = PatternFill()
            status_cell.value = item.status
            if item.color is not None:
                status_cell.fill = PatternFill(fill_type="solid", fgColor=item.color)
            else:
                status_cell.fill = PatternFill()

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

        table_frame = ttk.Frame(root)
        table_frame.pack(fill="both", expand=True, padx=18, pady=(0, 10))
        table_frame.columnconfigure(0, weight=1)

        headers = ttk.Frame(table_frame)
        headers.grid(row=0, column=0, sticky="ew")
        headers.columnconfigure(0, weight=1)
        headers.columnconfigure(1, minsize=100)
        headers.columnconfigure(2, minsize=150)
        for column, title in enumerate(("Product", "Stock", "Status")):
            ttk.Label(headers, text=title).grid(
                row=0, column=column, sticky="w" if column == 0 else "ew", padx=4
            )
self.table_canvas = tk.Canvas(table_frame, highlightthickness=0)
        scrollbar = ttk.Scrollbar(
            table_frame, orient="vertical", command=self.table_canvas.yview
        )
        self.table_canvas.configure(yscrollcommand=scrollbar.set)
        self.table_canvas.grid(row=1, column=0, sticky="nsew")
        scrollbar.grid(row=1, column=1, sticky="ns")
        table_frame.rowconfigure(1, weight=1)

        self.table_rows = ttk.Frame(self.table_canvas)
        self.table_rows.columnconfigure(0, weight=1)
        self.table_rows.columnconfigure(1, minsize=100)
        self.table_rows.columnconfigure(2, minsize=150)
        self.table_window = self.table_canvas.create_window(
            (0, 0), window=self.table_rows, anchor="nw"
        )
        self.table_rows.bind(
            "<Configure>",
            lambda _event: self.table_canvas.configure(
                scrollregion=self.table_canvas.bbox("all")
            ),
        )
        self.table_canvas.bind(
            "<Configure>",
            lambda event: self.table_canvas.itemconfigure(
                self.table_window, width=event.width
            ),
        )

        self.message = tk.StringVar(value="Choose an Excel workbook to get started.")
        ttk.Label(root, textvariable=self.message, wraplength=720).pack(
            anchor="w", padx=18, pady=(0, 16)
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

        for row in self.table_rows.winfo_children():
            row.destroy()
        for row_number, item in enumerate(items):
            ttk.Label(self.table_rows, text=item.product, anchor="w").grid(
                row=row_number, column=0, sticky="ew", padx=4, pady=2
            )
            ttk.Label(
                self.table_rows,
                text=format_quantity(item.quantity),
                anchor="center",
            ).grid(row=row_number, column=1, sticky="ew", padx=4, pady=2)
            status_label = (
                tk.Label(
                    self.table_rows,
                    text=item.status,
                    background=f"#{item.color}",
                    anchor="center",
                )
                if item.color is not None
                else ttk.Label(
                    self.table_rows,
                    text=item.status,
                    anchor="center",
                )
            )
            status_label.grid(
                row=row_number, column=2, sticky="ew", padx=4, pady=2
            )

        out_of_stock = sum(
            item.quantity is not None and item.quantity <= 0 for item in items
        )
        low_stock = sum(
            item.quantity is not None and 0 < item.quantity < 5 for item in items
        )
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
