import tempfile
import unittest
from pathlib import Path

from openpyxl import Workbook, load_workbook

from inventory_tracker import get_stock_status, update_inventory_workbook


class StockStatusTests(unittest.TestCase):
    def test_stock_thresholds(self):
        self.assertEqual(get_stock_status(0), ("Out of stock", "F4CCCC"))
        self.assertEqual(get_stock_status(-1), ("Out of stock", "F4CCCC"))
        self.assertEqual(get_stock_status(4), ("Low stock", "FFF2CC"))
        self.assertEqual(get_stock_status(5), ("In stock", "D9EAD3"))


class WorkbookUpdateTests(unittest.TestCase):
    def test_creates_color_coded_copy_without_changing_original(self):
        with tempfile.TemporaryDirectory() as temporary_directory:
            directory = Path(temporary_directory)
            source = directory / "stock.xlsx"
            workbook = Workbook()
            sheet = workbook.active
            sheet.append(["Product Name", "Quantity"])
            sheet.append(["Item #12-36", 5])
            sheet.append(["Item #3-12", None])
            sheet.append(["Item #2-36", 0])
            sheet.append(["Item #1-3", 3])
            sheet.append(["Accessory", 2])
            workbook.save(source)

            output, items = update_inventory_workbook(
                source, directory / "inventory docs"
            )

            self.assertTrue(output.exists())
            self.assertEqual(
                [item.product for item in items],
                [
                    "Item #1-3",
                    "Item #2-36",
                    "Item #3-12",
                    "Item #12-36",
                    "Accessory",
                ],
            )
            self.assertEqual(
                [item.status for item in items],
                [
                    "Low stock",
                    "Out of stock",
                    "No stock number",
                    "In stock",
                    "Low stock",
                ],
            )
            original = load_workbook(source)
            updated = load_workbook(output)
            self.assertEqual(original.active.max_column, 2)
            self.assertEqual(updated.active["C1"].value, "Inventory Status")
            self.assertEqual(
                [updated.active.cell(row, 1).value for row in range(2, 7)],
                [
                    "Item #1-3",
                    "Item #2-36",
                    "Item #3-12",
                    "Item #12-36",
                    "Accessory",
                ],
            )
            self.assertEqual(
                [updated.active.cell(row, 2).value for row in range(2, 7)],
                [3, 0, None, 5, 2],
            )
            self.assertEqual(updated.active["C2"].value, "Low stock")
            for row in range(2, 7):
                self.assertIsNone(updated.active.cell(row, 2).fill.fill_type)
            self.assertEqual(updated.active["C2"].fill.fgColor.rgb[-6:], "FFF2CC")
            self.assertEqual(updated.active["C3"].fill.fgColor.rgb[-6:], "F4CCCC")
            self.assertEqual(updated.active["C4"].value, "No stock number")
            self.assertIsNone(updated.active["C4"].fill.fill_type)
            self.assertEqual(updated.active["C5"].fill.fgColor.rgb[-6:], "D9EAD3")
            self.assertEqual(updated.active["C6"].fill.fgColor.rgb[-6:], "FFF2CC")
            second_output, _ = update_inventory_workbook(output, directory / "again")
            second_copy = load_workbook(second_output)
            self.assertEqual(second_copy.active.max_column, 3)
            original.close()
            updated.close()
            second_copy.close()


if __name__ == "__main__":
    unittest.main()
