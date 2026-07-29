"""
Inventory & Supply Chain Tracker
=================================
A SQLite-backed inventory management system with reorder-point alerts,
transaction history (audit trail), and Excel import/export.

Author: Collin Krum
"""

import sqlite3
import os
from datetime import datetime
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment
from openpyxl.utils import get_column_letter

DB_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "inventory.db")


# --------------------------------------------------------------------------- #
# Database layer
# --------------------------------------------------------------------------- #

class InventoryTracker:
    def __init__(self, db_path: str = DB_PATH):
        self.db_path = db_path
        self._init_db()

    def _connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.execute("PRAGMA foreign_keys = ON")
        return conn

    def _init_db(self):
        with self._connect() as conn:
            conn.execute("""
                CREATE TABLE IF NOT EXISTS items (
                    sku TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    category TEXT,
                    quantity INTEGER NOT NULL DEFAULT 0,
                    reorder_point INTEGER NOT NULL DEFAULT 0,
                    reorder_qty INTEGER NOT NULL DEFAULT 0,
                    unit_cost REAL NOT NULL DEFAULT 0,
                    supplier TEXT,
                    last_updated TEXT
                )
            """)
            conn.execute("""
                CREATE TABLE IF NOT EXISTS transactions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    sku TEXT NOT NULL,
                    change INTEGER NOT NULL,
                    tx_type TEXT NOT NULL,
                    timestamp TEXT NOT NULL,
                    note TEXT,
                    FOREIGN KEY (sku) REFERENCES items(sku)
                )
            """)

    # ---------------------- item management ---------------------- #

    def add_item(self, sku, name, category, quantity, reorder_point,
                 reorder_qty, unit_cost, supplier):
        with self._connect() as conn:
            conn.execute("""
                INSERT INTO items (sku, name, category, quantity, reorder_point,
                                    reorder_qty, unit_cost, supplier, last_updated)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (sku, name, category, quantity, reorder_point, reorder_qty,
                  unit_cost, supplier, datetime.now().isoformat(timespec="seconds")))
            if quantity:
                self._log_transaction(conn, sku, quantity, "INITIAL", "Initial stock on add")

    def remove_item(self, sku):
        with self._connect() as conn:
            cur = conn.execute("DELETE FROM items WHERE sku = ?", (sku,))
            return cur.rowcount > 0

    def item_exists(self, sku):
        with self._connect() as conn:
            row = conn.execute("SELECT 1 FROM items WHERE sku = ?", (sku,)).fetchone()
            return row is not None

    # ---------------------- stock movement ------------------------ #

    def receive_stock(self, sku, qty, note=""):
        """Increase quantity - e.g. a shipment arrives from a supplier."""
        return self._move_stock(sku, qty, "RECEIVE", note)

    def ship_stock(self, sku, qty, note=""):
        """Decrease quantity - e.g. an order goes out. Blocks if insufficient stock."""
        with self._connect() as conn:
            row = conn.execute("SELECT quantity FROM items WHERE sku = ?", (sku,)).fetchone()
            if row is None:
                raise ValueError(f"SKU '{sku}' not found.")
            if row[0] < qty:
                raise ValueError(f"Insufficient stock for '{sku}': have {row[0]}, need {qty}.")
        return self._move_stock(sku, -qty, "SHIP", note)

    def adjust_stock(self, sku, new_qty, note="Manual adjustment"):
        """Set quantity to an exact value (e.g. after a physical count)."""
        with self._connect() as conn:
            row = conn.execute("SELECT quantity FROM items WHERE sku = ?", (sku,)).fetchone()
            if row is None:
                raise ValueError(f"SKU '{sku}' not found.")
            delta = new_qty - row[0]
        return self._move_stock(sku, delta, "ADJUST", note)

    def _move_stock(self, sku, delta, tx_type, note):
        with self._connect() as conn:
            cur = conn.execute("UPDATE items SET quantity = quantity + ?, last_updated = ? "
                                "WHERE sku = ?",
                                (delta, datetime.now().isoformat(timespec="seconds"), sku))
            if cur.rowcount == 0:
                raise ValueError(f"SKU '{sku}' not found.")
            self._log_transaction(conn, sku, delta, tx_type, note)
        return True

    def _log_transaction(self, conn, sku, change, tx_type, note):
        conn.execute("""
            INSERT INTO transactions (sku, change, tx_type, timestamp, note)
            VALUES (?, ?, ?, ?, ?)
        """, (sku, change, tx_type, datetime.now().isoformat(timespec="seconds"), note))

    # ---------------------- reporting / queries --------------------- #

    def list_inventory(self, category=None):
        with self._connect() as conn:
            if category:
                rows = conn.execute("SELECT * FROM items WHERE category = ? ORDER BY name",
                                     (category,)).fetchall()
            else:
                rows = conn.execute("SELECT * FROM items ORDER BY name").fetchall()
            return rows

    def search_items(self, query):
        with self._connect() as conn:
            like = f"%{query}%"
            return conn.execute(
                "SELECT * FROM items WHERE sku LIKE ? OR name LIKE ? ORDER BY name",
                (like, like)).fetchall()

    def low_stock_report(self):
        with self._connect() as conn:
            return conn.execute(
                "SELECT * FROM items WHERE quantity <= reorder_point ORDER BY quantity ASC"
            ).fetchall()

    def inventory_value(self):
        with self._connect() as conn:
            row = conn.execute(
                "SELECT COALESCE(SUM(quantity * unit_cost), 0) FROM items").fetchone()
            return round(row[0], 2)

    def transaction_history(self, sku=None, limit=50):
        with self._connect() as conn:
            if sku:
                return conn.execute(
                    "SELECT * FROM transactions WHERE sku = ? ORDER BY id DESC LIMIT ?",
                    (sku, limit)).fetchall()
            return conn.execute(
                "SELECT * FROM transactions ORDER BY id DESC LIMIT ?", (limit,)).fetchall()

    # ---------------------- Excel export/import --------------------- #

    def export_excel(self, filename="inventory_export.xlsx"):
        wb = Workbook()

        header_font = Font(bold=True, color="FFFFFF")
        header_fill = PatternFill(start_color="2F5597", end_color="2F5597", fill_type="solid")
        low_stock_fill = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

        # --- Sheet 1: full inventory ---
        ws = wb.active
        ws.title = "Inventory"
        headers = ["SKU", "Name", "Category", "Quantity", "Reorder Point",
                   "Reorder Qty", "Unit Cost", "Stock Value", "Supplier", "Last Updated"]
        ws.append(headers)
        for col in range(1, len(headers) + 1):
            cell = ws.cell(row=1, column=col)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center")

        for item in self.list_inventory():
            sku, name, category, qty, rp, rq, cost, supplier, updated = item
            row = [sku, name, category, qty, rp, rq, cost, round(qty * cost, 2),
                   supplier, updated]
            ws.append(row)
            if qty <= rp:
                for col in range(1, len(headers) + 1):
                    ws.cell(row=ws.max_row, column=col).fill = low_stock_fill

        for i, header in enumerate(headers, start=1):
            ws.column_dimensions[get_column_letter(i)].width = max(14, len(header) + 4)

        # --- Sheet 2: low stock / reorder report ---
        ws2 = wb.create_sheet("Reorder Report")
        r_headers = ["SKU", "Name", "Quantity", "Reorder Point", "Suggested Order Qty", "Supplier"]
        ws2.append(r_headers)
        for col in range(1, len(r_headers) + 1):
            cell = ws2.cell(row=1, column=col)
            cell.font = header_font
            cell.fill = header_fill
        for item in self.low_stock_report():
            sku, name, category, qty, rp, rq, cost, supplier, updated = item
            ws2.append([sku, name, qty, rp, rq, supplier])
        for i, header in enumerate(r_headers, start=1):
            ws2.column_dimensions[get_column_letter(i)].width = max(14, len(header) + 4)

        # --- Sheet 3: transaction history ---
        ws3 = wb.create_sheet("Transactions")
        t_headers = ["ID", "SKU", "Change", "Type", "Timestamp", "Note"]
        ws3.append(t_headers)
        for col in range(1, len(t_headers) + 1):
            cell = ws3.cell(row=1, column=col)
            cell.font = header_font
            cell.fill = header_fill
        for tx in self.transaction_history(limit=1000):
            ws3.append(list(tx))
        for i, header in enumerate(t_headers, start=1):
            ws3.column_dimensions[get_column_letter(i)].width = max(14, len(header) + 4)

        wb.save(filename)
        return filename

    def import_excel(self, filename):
        """Upserts items from an 'Inventory' sheet with the same headers as export_excel."""
        wb = load_workbook(filename)
        ws = wb["Inventory"] if "Inventory" in wb.sheetnames else wb.active
        count = 0
        with self._connect() as conn:
            for row in ws.iter_rows(min_row=2, values_only=True):
                if not row or row[0] is None:
                    continue
                sku, name, category, qty, rp, rq, cost = row[0], row[1], row[2], row[3], row[4], row[5], row[6]
                supplier = row[8] if len(row) > 8 else None
                conn.execute("""
                    INSERT INTO items (sku, name, category, quantity, reorder_point,
                                        reorder_qty, unit_cost, supplier, last_updated)
                    VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                    ON CONFLICT(sku) DO UPDATE SET
                        name=excluded.name, category=excluded.category,
                        quantity=excluded.quantity, reorder_point=excluded.reorder_point,
                        reorder_qty=excluded.reorder_qty, unit_cost=excluded.unit_cost,
                        supplier=excluded.supplier, last_updated=excluded.last_updated
                """, (sku, name, category, qty, rp, rq, cost, supplier,
                      datetime.now().isoformat(timespec="seconds")))
                count += 1
        return count


# --------------------------------------------------------------------------- #
# Sample data (food/meal-delivery themed, for demo purposes)
# --------------------------------------------------------------------------- #

def seed_sample_data(tracker: InventoryTracker):
    sample_items = [
        ("MEA-1001", "Frozen Chicken Alfredo Tray", "Frozen Meals", 120, 40, 100, 3.85, "Reinhart FoodService"),
        ("MEA-1002", "Frozen Beef Stew Tray", "Frozen Meals", 35, 40, 100, 4.10, "Reinhart FoodService"),
        ("MEA-1003", "Vegetarian Lentil Bowl", "Frozen Meals", 80, 30, 75, 3.60, "US Foods"),
        ("PKG-2001", "Insulated Shipping Box (Medium)", "Packaging", 500, 150, 400, 1.25, "Uline"),
        ("PKG-2002", "Gel Ice Pack 16oz", "Packaging", 90, 100, 300, 0.65, "Uline"),
        ("PKG-2003", "Cold-Chain Shipping Label", "Packaging", 1200, 300, 1000, 0.05, "Uline"),
        ("SUP-3001", "Disposable Utensil Kit", "Supplies", 60, 75, 200, 0.20, "Sysco"),
        ("SUP-3002", "Nutrition Label Insert Sheet", "Supplies", 400, 100, 300, 0.03, "In-House Print"),
        ("VEH-4001", "Delivery Route Cooler Bag", "Equipment", 22, 10, 20, 18.50, "GoFoodservice"),
        ("VEH-4002", "Hand Truck / Dolly", "Equipment", 4, 3, 5, 65.00, "Grainger"),
    ]
    for sku, name, category, qty, rp, rq, cost, supplier in sample_items:
        if not tracker.item_exists(sku):
            tracker.add_item(sku, name, category, qty, rp, rq, cost, supplier)


# --------------------------------------------------------------------------- #
# CLI
# --------------------------------------------------------------------------- #

def print_items(rows):
    if not rows:
        print("  (no items found)")
        return
    print(f"  {'SKU':<10} {'Name':<32} {'Qty':>6} {'Reorder@':>9} {'Cost':>8}  Supplier")
    print("  " + "-" * 85)
    for sku, name, category, qty, rp, rq, cost, supplier, updated in rows:
        flag = " *LOW*" if qty <= rp else ""
        print(f"  {sku:<10} {name:<32} {qty:>6} {rp:>9} {cost:>8.2f}  {supplier or '-'}{flag}")


def main():
    tracker = InventoryTracker()

    menu = """
==========================================
  Inventory & Supply Chain Tracker
==========================================
 1) List all inventory
 2) Search items
 3) Add new item
 4) Receive stock (shipment in)
 5) Ship stock (order out)
 6) Adjust stock (manual count)
 7) Remove item
 8) Low stock / reorder report
 9) Transaction history
10) Total inventory value
11) Export to Excel
12) Import from Excel
13) Load sample data (demo)
 0) Exit
"""
    while True:
        print(menu)
        choice = input("Select an option: ").strip()

        try:
            if choice == "1":
                print_items(tracker.list_inventory())

            elif choice == "2":
                q = input("Search term (SKU or name): ").strip()
                print_items(tracker.search_items(q))

            elif choice == "3":
                sku = input("SKU: ").strip()
                name = input("Name: ").strip()
                category = input("Category: ").strip()
                qty = int(input("Starting quantity: ").strip() or 0)
                rp = int(input("Reorder point: ").strip() or 0)
                rq = int(input("Reorder quantity: ").strip() or 0)
                cost = float(input("Unit cost: ").strip() or 0)
                supplier = input("Supplier: ").strip()
                tracker.add_item(sku, name, category, qty, rp, rq, cost, supplier)
                print(f"Added '{sku}'.")

            elif choice == "4":
                sku = input("SKU: ").strip()
                qty = int(input("Quantity received: ").strip())
                note = input("Note (optional): ").strip()
                tracker.receive_stock(sku, qty, note)
                print("Stock received.")

            elif choice == "5":
                sku = input("SKU: ").strip()
                qty = int(input("Quantity shipped: ").strip())
                note = input("Note (optional): ").strip()
                tracker.ship_stock(sku, qty, note)
                print("Stock shipped.")

            elif choice == "6":
                sku = input("SKU: ").strip()
                new_qty = int(input("New actual quantity: ").strip())
                note = input("Note (optional): ").strip() or "Manual adjustment"
                tracker.adjust_stock(sku, new_qty, note)
                print("Stock adjusted.")

            elif choice == "7":
                sku = input("SKU to remove: ").strip()
                ok = tracker.remove_item(sku)
                print("Removed." if ok else "SKU not found.")

            elif choice == "8":
                print_items(tracker.low_stock_report())

            elif choice == "9":
                sku = input("SKU (blank for all): ").strip() or None
                for tx in tracker.transaction_history(sku=sku, limit=25):
                    tx_id, tx_sku, change, tx_type, ts, note = tx
                    sign = "+" if change >= 0 else ""
                    print(f"  [{ts}] {tx_sku:<10} {tx_type:<8} {sign}{change:<5} {note or ''}")

            elif choice == "10":
                print(f"  Total inventory value: ${tracker.inventory_value():,.2f}")

            elif choice == "11":
                fname = input("Filename [inventory_export.xlsx]: ").strip() or "inventory_export.xlsx"
                path = tracker.export_excel(fname)
                print(f"Exported to {path}")

            elif choice == "12":
                fname = input("Filename to import: ").strip()
                count = tracker.import_excel(fname)
                print(f"Imported/updated {count} rows.")

            elif choice == "13":
                seed_sample_data(tracker)
                print("Sample data loaded.")

            elif choice == "0":
                print("Goodbye.")
                break

            else:
                print("Invalid option.")

        except ValueError as e:
            print(f"Error: {e}")
        except Exception as e:
            print(f"Unexpected error: {e}")


if __name__ == "__main__":
    main()
