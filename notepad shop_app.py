import json
import os
import sys
from collections import defaultdict
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Dict, List, Tuple

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from PyQt6.QtCore import Qt
from PyQt6.QtGui import QDoubleValidator, QIntValidator, QKeySequence, QShortcut
from PyQt6.QtWidgets import (
    QApplication,
    QComboBox,
    QCompleter,
    QDialog,
    QFormLayout,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QTableWidget,
    QTableWidgetItem,
    QTextEdit,
    QVBoxLayout,
    QWidget,
)


def get_data_dir() -> str:
    """Store user config and Excel files in Documents\\ShopLedger so installed apps always have write access."""
    docs = os.path.join(os.path.expanduser("~"), "Documents")
    base = docs if os.path.isdir(docs) else os.path.expanduser("~")
    data_dir = os.path.join(base, "ShopLedger")
    os.makedirs(data_dir, exist_ok=True)
    return data_dir


CONFIG_PATH = os.path.join(get_data_dir(), "config.json")
EXCEL_PATH = os.path.join(get_data_dir(), "Shop_Sales.xlsx")
HEADERS = ["Sr. No.", "Date", "Time", "Product Name", "Price (Rs)", "Sale Entry"]


def format_price(value: Decimal) -> str:
    """Display whole numbers without trailing .00 (e.g., 400), and keep paise when present (e.g., 395.50)."""
    if value == value.to_integral_value():
        return str(int(value))
    return f"{value:.2f}"


def normalize_date_str(val) -> str:
    """Normalize Excel date cells (string, date, or datetime) to YYYY-MM-DD."""
    if isinstance(val, datetime):
        return val.strftime("%Y-%m-%d")
    if isinstance(val, date):
        return val.strftime("%Y-%m-%d")
    if val is None:
        return ""
    return str(val).strip()[:10]


def get_current_month_key() -> str:
    return datetime.now().strftime("%Y-%m")


def get_today_date_str() -> str:
    return datetime.now().strftime("%Y-%m-%d")


def load_config() -> dict:
    if os.path.exists(CONFIG_PATH):
        try:
            with open(CONFIG_PATH, "r", encoding="utf-8") as f:
                data = json.load(f)
                if data.get("owner_name") and isinstance(data.get("products"), list):
                    return data
        except Exception:
            pass
    return {}


def save_config(owner_name: str, products: List[str]) -> None:
    cleaned = []
    seen = set()
    for item in products:
        name = item.strip()
        if name and name.lower() not in seen:
            cleaned.append(name)
            seen.add(name.lower())

    with open(CONFIG_PATH, "w", encoding="utf-8") as f:
        json.dump(
            {"owner_name": owner_name.strip(), "products": cleaned},
            f,
            indent=2,
            ensure_ascii=False,
        )


def _style_new_sheet(ws) -> None:
    ws.append(HEADERS)
    header_font = Font(bold=True, color="FFFFFF")
    header_fill = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")
    for col_idx in range(1, len(HEADERS) + 1):
        cell = ws.cell(row=1, column=col_idx)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center")

    widths = {"A": 10, "B": 14, "C": 10, "D": 24, "E": 14, "F": 44}
    for col_letter, width in widths.items():
        ws.column_dimensions[col_letter].width = width


def ensure_workbook_and_sheet(month_key: str):
    if os.path.exists(EXCEL_PATH):
        wb = load_workbook(EXCEL_PATH)
        if month_key in wb.sheetnames:
            ws = wb[month_key]
        else:
            ws = wb.create_sheet(title=month_key)
            _style_new_sheet(ws)
    else:
        wb = Workbook()
        ws = wb.active
        ws.title = month_key
        _style_new_sheet(ws)
    return wb, ws


def append_sales_to_excel(
    product: str, price: Decimal, quantity: int, month_key: str
) -> List[Tuple[int, str, str, str, str, str]]:
    """Write `quantity` numbered rows into the monthly Excel sheet and return added rows."""
    wb, ws = ensure_workbook_and_sheet(month_key)

    last_sr = 0
    for row in ws.iter_rows(min_row=2, max_col=1, values_only=True):
        val = row[0]
        if isinstance(val, int) and val > last_sr:
            last_sr = val
        elif isinstance(val, str) and val.isdigit():
            last_sr = max(last_sr, int(val))

    now = datetime.now()
    date_str = now.strftime("%Y-%m-%d")
    time_str = now.strftime("%H:%M")
    price_str = format_price(price)
    numeric_price = int(price) if price == price.to_integral_value() else float(price)

    added_rows = []
    for i in range(1, quantity + 1):
        sr_no = last_sr + i
        entry_text = f"{sr_no}. {product} is sold for rs {price_str}"
        ws.append([sr_no, date_str, time_str, product, numeric_price, entry_text])
        added_rows.append((sr_no, date_str, time_str, product, price_str, entry_text))

    wb.save(EXCEL_PATH)
    wb.close()
    return added_rows


def delete_last_rows_from_excel(month_key: str, count: int) -> int:
    """Remove the last `count` non-empty rows from the given month's Excel sheet."""
    if not os.path.exists(EXCEL_PATH) or count <= 0:
        return 0

    wb = load_workbook(EXCEL_PATH)
    if month_key not in wb.sheetnames:
        wb.close()
        return 0

    ws = wb[month_key]
    data_rows = []
    for r_idx in range(2, ws.max_row + 1):
        values = [ws.cell(row=r_idx, column=c).value for c in range(1, 7)]
        if any(v is not None and str(v).strip() != "" for v in values):
            data_rows.append(r_idx)

    if not data_rows:
        wb.close()
        return 0

    to_remove = data_rows[-count:]
    for r_idx in reversed(to_remove):
        ws.delete_rows(r_idx, 1)

    wb.save(EXCEL_PATH)
    wb.close()
    return len(to_remove)


def delete_specific_row_from_excel(month_key: str, excel_row_idx: int) -> bool:
    """Delete one specific row from Excel and re-number Sr. No. and Sale Entry cleanly."""
    if not os.path.exists(EXCEL_PATH):
        return False

    wb = load_workbook(EXCEL_PATH)
    if month_key not in wb.sheetnames:
        wb.close()
        return False

    ws = wb[month_key]
    if excel_row_idx < 2 or excel_row_idx > ws.max_row:
        wb.close()
        return False

    ws.delete_rows(excel_row_idx, 1)

    # Re-number remaining rows so serial numbers stay continuous (1, 2, 3...)
    sr_no = 1
    for r_idx in range(2, ws.max_row + 1):
        values = [ws.cell(row=r_idx, column=c).value for c in range(1, 7)]
        if all(v is None or str(v).strip() == "" for v in values):
            continue

        prod = ws.cell(row=r_idx, column=4).value or ""
        price_val = ws.cell(row=r_idx, column=5).value
        try:
            price_str = format_price(Decimal(str(price_val).strip()))
        except (InvalidOperation, AttributeError):
            price_str = "" if price_val is None else str(price_val)

        ws.cell(row=r_idx, column=1, value=sr_no)
        ws.cell(row=r_idx, column=6, value=f"{sr_no}. {prod} is sold for rs {price_str}")
        sr_no += 1

    wb.save(EXCEL_PATH)
    wb.close()
    return True


def read_month_data(month_key: str) -> Tuple[List[Tuple], Decimal]:
    """Return all rows (with their exact Excel row index) and exact Decimal total for a month."""
    if not os.path.exists(EXCEL_PATH):
        return [], Decimal("0")

    wb = load_workbook(EXCEL_PATH, data_only=True)
    if month_key not in wb.sheetnames:
        wb.close()
        return [], Decimal("0")

    ws = wb[month_key]
    rows = []
    total = Decimal("0")

    for r_idx in range(2, ws.max_row + 1):
        row = [ws.cell(row=r_idx, column=c).value for c in range(1, 7)]
        if all(cell is None or str(cell).strip() == "" for cell in row):
            continue
        sr_no, date_val, time_val, prod, price_val, entry = row
        if price_val is not None and str(price_val).strip() != "":
            try:
                total += Decimal(str(price_val).strip())
            except InvalidOperation:
                pass
        rows.append((r_idx, sr_no, normalize_date_str(date_val), time_val, prod, price_val, entry))

    wb.close()
    return rows, total


def read_today_summary() -> Tuple[int, Decimal, Dict[str, Tuple[int, Decimal]]]:
    """Return (item_count, total_rs, per_product_breakdown) for today's date from the current month's sheet."""
    if not os.path.exists(EXCEL_PATH):
        return 0, Decimal("0"), {}

    current_month = get_current_month_key()
    today_str = get_today_date_str()

    wb = load_workbook(EXCEL_PATH, data_only=True)
    if current_month not in wb.sheetnames:
        wb.close()
        return 0, Decimal("0"), {}

    ws = wb[current_month]
    today_count = 0
    today_total = Decimal("0")
    breakdown: Dict[str, List] = defaultdict(lambda: [0, Decimal("0")])

    for r_idx in range(2, ws.max_row + 1):
        row = [ws.cell(row=r_idx, column=c).value for c in range(1, 7)]
        if all(cell is None or str(cell).strip() == "" for cell in row):
            continue

        _, date_val, _, prod, price_val, _ = row
        if normalize_date_str(date_val) != today_str:
            continue

        today_count += 1
        prod_name = str(prod).strip() if prod else "Unknown"
        item_price = Decimal("0")
        if price_val is not None and str(price_val).strip() != "":
            try:
                item_price = Decimal(str(price_val).strip())
            except InvalidOperation:
                item_price = Decimal("0")

        today_total += item_price
        breakdown[prod_name][0] += 1
        breakdown[prod_name][1] += item_price

    wb.close()
    clean_breakdown = {k: (v[0], v[1]) for k, v in breakdown.items()}
    return today_count, today_total, clean_breakdown


def list_available_months() -> List[str]:
    current = get_current_month_key()
    months = [current]
    if os.path.exists(EXCEL_PATH):
        try:
            wb = load_workbook(EXCEL_PATH, read_only=True)
            for name in wb.sheetnames:
                if name not in months:
                    months.append(name)
            wb.close()
        except Exception:
            pass
    return sorted(months, reverse=True)


class SetupDialog(QDialog):
    """First-run onboarding (and reusable product editor) asking owner name & product list."""

    def __init__(self, parent=None, existing_config: dict = None):
        super().__init__(parent)
        self.setWindowTitle("Shop Setup — Welcome")
        self.setMinimumWidth(460)
        self.owner_name = ""
        self.products: List[str] = []

        layout = QVBoxLayout(self)
        layout.setSpacing(12)

        heading = QLabel("Welcome! Let's set up your shop.")
        heading.setStyleSheet("font-size: 16px; font-weight: bold;")
        layout.addWidget(heading)

        form = QFormLayout()
        self.name_input = QLineEdit()
        self.name_input.setPlaceholderText("e.g., Sharma Cloth Store / Ramesh")
        form.addRow("What's your name?", self.name_input)
        layout.addLayout(form)

        layout.addWidget(
            QLabel("What are your products? (Enter one per line or separated by commas):")
        )
        self.products_input = QTextEdit()
        self.products_input.setPlaceholderText("Shirt\nJeans\nT-Shirt\nKurta\nSaree\nJacket")
        self.products_input.setMinimumHeight(150)
        layout.addWidget(self.products_input)

        if existing_config:
            self.name_input.setText(existing_config.get("owner_name", ""))
            self.products_input.setPlainText("\n".join(existing_config.get("products", [])))

        btn_row = QHBoxLayout()
        btn_row.addStretch()
        self.save_btn = QPushButton("Save & Continue")
        self.save_btn.setObjectName("primaryButton")
        self.save_btn.clicked.connect(self._validate_and_accept)
        btn_row.addWidget(self.save_btn)
        layout.addLayout(btn_row)

    def _validate_and_accept(self):
        name = self.name_input.text().strip()
        raw_text = self.products_input.toPlainText().strip()

        if not name:
            QMessageBox.warning(self, "Missing Name", "Please enter your name or shop name.")
            return

        parts = []
        for line in raw_text.splitlines():
            for piece in line.split(","):
                cleaned = piece.strip()
                if cleaned:
                    parts.append(cleaned)

        if not parts:
            QMessageBox.warning(
                self, "Missing Products", "Please enter at least one product name."
            )
            return

        self.owner_name = name
        self.products = parts
        save_config(name, parts)
        self.accept()


class ShopLedgerApp(QMainWindow):
    def __init__(self, config: dict):
        super().__init__()
        self.config = config
        self.undo_stack: List[Dict] = []

        self.setWindowTitle(f"Shop Sales Ledger — {self.config['owner_name']}")
        self.resize(1040, 700)

        self._build_ui()
        self._apply_styles()
        self._setup_shortcuts()
        self._populate_products(self.config["products"])
        self._refresh_months()
        self._load_table_for_selected_month()

    def _build_ui(self):
        root = QWidget()
        self.setCentralWidget(root)
        main_layout = QVBoxLayout(root)
        main_layout.setContentsMargins(16, 16, 16, 16)
        main_layout.setSpacing(12)

        # Top Header Bar
        header_row = QHBoxLayout()
        self.welcome_label = QLabel(f"Shop: {self.config['owner_name']}")
        self.welcome_label.setStyleSheet("font-size: 18px; font-weight: bold;")
        header_row.addWidget(self.welcome_label)
        header_row.addStretch()

        self.manage_btn = QPushButton("Edit Name / Products")
        self.manage_btn.clicked.connect(self._open_setup_editor)
        header_row.addWidget(self.manage_btn)

        self.open_excel_btn = QPushButton("Open Excel File")
        self.open_excel_btn.clicked.connect(self._open_excel_file)
        header_row.addWidget(self.open_excel_btn)
        main_layout.addLayout(header_row)

        # Input Card (The 3 Dropdown Controls)
        card = QFrame()
        card.setObjectName("cardFrame")
        card_layout = QVBoxLayout(card)
        card_layout.setContentsMargins(14, 14, 14, 14)
        card_layout.setSpacing(10)

        controls_row = QHBoxLayout()
        controls_row.setSpacing(14)

        # 1st Dropdown: Product Name (Searchable)
        col1 = QVBoxLayout()
        col1.addWidget(QLabel("1. Product Name (Search or Select):"))
        self.product_combo = QComboBox()
        self.product_combo.setEditable(True)
        self.product_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.product_combo.lineEdit().setPlaceholderText("Type or select product...")
        col1.addWidget(self.product_combo)
        controls_row.addLayout(col1, stretch=2)

        # 2nd Dropdown: Price of Article (Rs)
        col2 = QVBoxLayout()
        col2.addWidget(QLabel("2. Price of Article (Rs):"))
        self.price_combo = QComboBox()
        self.price_combo.setEditable(True)
        self.price_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        preset_prices = [
            "", "100", "150", "200", "250", "300", "350",
            "400", "500", "600", "750", "1000", "1500", "2000",
        ]
        self.price_combo.addItems(preset_prices)
        self.price_combo.lineEdit().setPlaceholderText("e.g., 395")
        price_validator = QDoubleValidator(0.01, 10000000.0, 2, self)
        price_validator.setNotation(QDoubleValidator.Notation.StandardNotation)
        self.price_combo.lineEdit().setValidator(price_validator)
        col2.addWidget(self.price_combo)
        controls_row.addLayout(col2, stretch=1)

        # 3rd Dropdown: No. of Articles
        col3 = QVBoxLayout()
        col3.addWidget(QLabel("3. No. of Articles:"))
        self.qty_combo = QComboBox()
        self.qty_combo.setEditable(True)
        self.qty_combo.setInsertPolicy(QComboBox.InsertPolicy.NoInsert)
        self.qty_combo.addItems([str(n) for n in range(1, 21)])
        self.qty_combo.setCurrentText("1")
        self.qty_combo.lineEdit().setValidator(QIntValidator(1, 500, self))
        col3.addWidget(self.qty_combo)
        controls_row.addLayout(col3, stretch=1)

        card_layout.addLayout(controls_row)

        # Action Row: Add Sale + Today's Summary + Month Selector + Total of Month
        action_row = QHBoxLayout()
        action_row.setSpacing(10)

        self.add_sale_btn = QPushButton("Add Sale to Excel")
        self.add_sale_btn.setObjectName("primaryButton")
        self.add_sale_btn.setFixedHeight(38)
        self.add_sale_btn.clicked.connect(self._add_sale)
        action_row.addWidget(self.add_sale_btn, stretch=2)

        self.today_btn = QPushButton("Today's Summary")
        self.today_btn.setObjectName("todayButton")
        self.today_btn.setFixedHeight(38)
        self.today_btn.clicked.connect(self._show_today_summary)
        action_row.addWidget(self.today_btn, stretch=1)

        action_row.addWidget(QLabel("Month:"))
        self.month_combo = QComboBox()
        self.month_combo.setMinimumWidth(105)
        self.month_combo.currentTextChanged.connect(self._load_table_for_selected_month)
        action_row.addWidget(self.month_combo)

        self.total_btn = QPushButton("Total of Month")
        self.total_btn.setObjectName("secondaryButton")
        self.total_btn.setFixedHeight(38)
        self.total_btn.clicked.connect(self._show_monthly_total)
        action_row.addWidget(self.total_btn, stretch=1)

        card_layout.addLayout(action_row)
        main_layout.addWidget(card)

        # Side-by-Side Live Readouts: Today's Total + Total of Month
        summary_row = QHBoxLayout()
        summary_row.setSpacing(12)

        self.today_output_label = QLabel("Today's Total = 0 rs (0 items)")
        self.today_output_label.setObjectName("todayBanner")
        self.today_output_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.today_output_label.setFixedHeight(48)
        summary_row.addWidget(self.today_output_label, stretch=1)

        self.total_output_label = QLabel("Total price of sold articles = 0 rs")
        self.total_output_label.setObjectName("totalBanner")
        self.total_output_label.setAlignment(Qt.AlignmentFlag.AlignCenter)
        self.total_output_label.setFixedHeight(48)
        summary_row.addWidget(self.total_output_label, stretch=1)

        main_layout.addLayout(summary_row)

        # Table Toolbar: Live Status + Undo / Delete Controls
        table_bar = QHBoxLayout()
        self.status_label = QLabel("Ready — Tip: Press Ctrl+Z to undo last sale or Delete to remove a selected row")
        self.status_label.setStyleSheet("color: #B4B4C2; font-size: 12px;")
        table_bar.addWidget(self.status_label)
        table_bar.addStretch()

        self.undo_btn = QPushButton("Undo Last Sale (Ctrl+Z)")
        self.undo_btn.setObjectName("undoButton")
        self.undo_btn.clicked.connect(self._undo_last_sale)
        table_bar.addWidget(self.undo_btn)

        self.delete_row_btn = QPushButton("Delete Selected Row")
        self.delete_row_btn.setObjectName("dangerButton")
        self.delete_row_btn.clicked.connect(self._delete_selected_row)
        table_bar.addWidget(self.delete_row_btn)
        main_layout.addLayout(table_bar)

        # Live Sales Table (mirrors Excel sheet)
        self.table = QTableWidget(0, 6)
        self.table.setHorizontalHeaderLabels(HEADERS)
        self.table.setEditTriggers(QTableWidget.EditTrigger.NoEditTriggers)
        self.table.setSelectionBehavior(QTableWidget.SelectionBehavior.SelectRows)
        self.table.setSelectionMode(QTableWidget.SelectionMode.SingleSelection)
        self.table.setAlternatingRowColors(True)
        header = self.table.horizontalHeader()
        header.setSectionResizeMode(0, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(1, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(2, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(3, QHeaderView.ResizeMode.Interactive)
        header.setSectionResizeMode(4, QHeaderView.ResizeMode.ResizeToContents)
        header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        main_layout.addWidget(self.table, stretch=1)

        # Footer path info
        self.path_label = QLabel(f"Excel file location: {EXCEL_PATH}")
        self.path_label.setStyleSheet("color: #9A9AA4; font-size: 11px;")
        main_layout.addWidget(self.path_label)

    def _setup_shortcuts(self):
        self.undo_shortcut = QShortcut(QKeySequence("Ctrl+Z"), self)
        self.undo_shortcut.activated.connect(self._undo_last_sale)

        self.delete_shortcut = QShortcut(QKeySequence(Qt.Key.Key_Delete), self.table)
        self.delete_shortcut.setContext(Qt.ShortcutContext.WidgetShortcut)
        self.delete_shortcut.activated.connect(self._delete_selected_row)

    def _apply_styles(self):
        self.setStyleSheet(
            """
            QMainWindow, QWidget {
                background-color: #141417;
                color: #F2F2F5;
                font-family: "Segoe UI", sans-serif;
                font-size: 13px;
            }
            #cardFrame {
                background-color: #1E1E24;
                border: 1px solid #2F2F38;
                border-radius: 10px;
            }
            #todayBanner {
                background-color: #14324A;
                border: 1px solid #25638A;
                border-radius: 8px;
                color: #CBE8FF;
                font-size: 15px;
                font-weight: bold;
                padding: 4px 10px;
            }
            #totalBanner {
                background-color: #163B28;
                border: 1px solid #266A46;
                border-radius: 8px;
                color: #C8F7DC;
                font-size: 15px;
                font-weight: bold;
                padding: 4px 10px;
            }
            QLineEdit, QComboBox, QTextEdit {
                background-color: #2A2A32;
                border: 1px solid #3D3D4A;
                border-radius: 6px;
                padding: 6px 8px;
                color: #FFFFFF;
            }
            QPushButton {
                background-color: #2E2E38;
                border: 1px solid #444452;
                border-radius: 6px;
                padding: 6px 14px;
                color: #FFFFFF;
            }
            QPushButton:hover {
                background-color: #3E3E4C;
            }
            #primaryButton {
                background-color: #2563EB;
                border: none;
                font-weight: bold;
                font-size: 14px;
            }
            #primaryButton:hover {
                background-color: #3B82F6;
            }
            #todayButton {
                background-color: #0369A1;
                border: none;
                font-weight: bold;
                font-size: 14px;
            }
            #todayButton:hover {
                background-color: #0284C7;
            }
            #secondaryButton {
                background-color: #15803D;
                border: none;
                font-weight: bold;
                font-size: 14px;
            }
            #secondaryButton:hover {
                background-color: #16A34A;
            }
            #undoButton {
                background-color: #B45309;
                border: none;
                font-weight: bold;
            }
            #undoButton:hover {
                background-color: #D97706;
            }
            #dangerButton {
                background-color: #991B1B;
                border: none;
                font-weight: bold;
            }
            #dangerButton:hover {
                background-color: #B91C1C;
            }
            QTableWidget {
                background-color: #1A1A20;
                alternate-background-color: #212128;
                border: 1px solid #2F2F38;
                border-radius: 6px;
                gridline-color: #2C2C34;
                selection-background-color: #2D4A7C;
            }
            QHeaderView::section {
                background-color: #262630;
                color: #FFFFFF;
                padding: 6px;
                border: none;
                font-weight: bold;
            }
            """
        )

    def _populate_products(self, products: List[str]):
        self.product_combo.clear()
        self.product_combo.addItems(products)
        completer = QCompleter(products, self.product_combo)
        completer.setCompletionMode(QCompleter.CompletionMode.PopupCompletion)
        completer.setFilterMode(Qt.MatchFlag.MatchContains)
        completer.setCaseSensitivity(Qt.CaseSensitivity.CaseInsensitive)
        self.product_combo.setCompleter(completer)

    def _refresh_months(self):
        current_selection = self.month_combo.currentText()
        months = list_available_months()
        self.month_combo.blockSignals(True)
        self.month_combo.clear()
        self.month_combo.addItems(months)
        if current_selection in months:
            self.month_combo.setCurrentText(current_selection)
        self.month_combo.blockSignals(False)

    def _refresh_today_banner(self):
        today_count, today_total, _ = read_today_summary()
        today_str = get_today_date_str()
        self.today_output_label.setText(
            f"Today's Total ({today_str}) = {format_price(today_total)} rs  ({today_count} items)"
        )

    def _open_setup_editor(self):
        dialog = SetupDialog(self, existing_config=self.config)
        if dialog.exec() == QDialog.DialogCode.Accepted:
            self.config = load_config()
            self.welcome_label.setText(f"Shop: {self.config['owner_name']}")
            self.setWindowTitle(f"Shop Sales Ledger — {self.config['owner_name']}")
            self._populate_products(self.config["products"])

    def _add_sale(self):
        product = self.product_combo.currentText().strip()
        price_text = self.price_combo.currentText().strip()
        qty_text = self.qty_combo.currentText().strip()

        if not product:
            QMessageBox.warning(self, "Invalid Product", "Please select or type a product name.")
            return

        try:
            price = Decimal(price_text)
            if price <= 0:
                raise InvalidOperation
        except InvalidOperation:
            QMessageBox.warning(self, "Invalid Price", "Please enter a valid price greater than 0.")
            return

        try:
            qty = int(qty_text)
            if qty < 1 or qty > 500:
                raise ValueError
        except ValueError:
            QMessageBox.warning(
                self, "Invalid Quantity", "Enter a whole number of articles between 1 and 500."
            )
            return

        existing_lower = {p.lower() for p in self.config["products"]}
        if product.lower() not in existing_lower:
            self.config["products"].append(product)
            save_config(self.config["owner_name"], self.config["products"])
            self._populate_products(self.config["products"])
            self.product_combo.setCurrentText(product)

        month_key = get_current_month_key()
        try:
            append_sales_to_excel(product, price, qty, month_key)
        except PermissionError:
            QMessageBox.critical(
                self,
                "Excel File Is Open",
                "Cannot save because Shop_Sales.xlsx is currently open in Excel.\n\n"
                "Please close the Excel file and click 'Add Sale to Excel' again.",
            )
            return
        except Exception as exc:
            QMessageBox.critical(self, "Save Error", f"Failed to write to Excel:\n{exc}")
            return

        price_display = format_price(price)
        self.undo_stack.append(
            {
                "month_key": month_key,
                "count": qty,
                "product": product,
                "price": price_display,
            }
        )

        self._refresh_months()
        self.month_combo.setCurrentText(month_key)
        self._load_table_for_selected_month()
        self.status_label.setText(f"Added: {qty} × {product} @ {price_display} rs")
        self.price_combo.setCurrentText("")
        self.qty_combo.setCurrentText("1")

    def _undo_last_sale(self):
        # Case 1: Undo the most recent sale batch added in this session
        if self.undo_stack:
            last_action = self.undo_stack[-1]
            try:
                removed = delete_last_rows_from_excel(
                    last_action["month_key"], last_action["count"]
                )
            except PermissionError:
                QMessageBox.critical(
                    self,
                    "Excel File Is Open",
                    "Cannot undo because Shop_Sales.xlsx is open in Excel.\n\n"
                    "Please close the Excel file and click 'Undo Last Sale' again.",
                )
                return
            except Exception as exc:
                QMessageBox.critical(self, "Undo Error", f"Failed to undo entry:\n{exc}")
                return

            self.undo_stack.pop()
            self.month_combo.setCurrentText(last_action["month_key"])
            self._load_table_for_selected_month()
            self.status_label.setText(
                f"Undone: {removed} × {last_action['product']} @ {last_action['price']} rs"
            )
            return

        # Case 2: App was restarted (session stack empty) -> offer to remove the last row in the selected month
        month_key = self.month_combo.currentText() or get_current_month_key()
        if self.table.rowCount() == 0:
            QMessageBox.information(self, "Nothing to Undo", "There are no sales in this month.")
            return

        last_entry_text = self.table.item(self.table.rowCount() - 1, 5).text()
        reply = QMessageBox.question(
            self,
            "Confirm Undo",
            f"Remove the last saved entry from {month_key}?\n\n{last_entry_text}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        try:
            removed = delete_last_rows_from_excel(month_key, 1)
        except PermissionError:
            QMessageBox.critical(
                self,
                "Excel File Is Open",
                "Cannot undo because Shop_Sales.xlsx is open in Excel.\n\n"
                "Please close the Excel file and try again.",
            )
            return
        except Exception as exc:
            QMessageBox.critical(self, "Undo Error", f"Failed to remove entry:\n{exc}")
            return

        if removed:
            self._load_table_for_selected_month()
            self.status_label.setText(f"Removed last entry: {last_entry_text}")

    def _delete_selected_row(self):
        row_idx = self.table.currentRow()
        if row_idx < 0:
            QMessageBox.information(
                self, "No Row Selected", "Click any row in the sales table first to delete it."
            )
            return

        month_key = self.month_combo.currentText() or get_current_month_key()
        excel_row_idx = self.table.item(row_idx, 0).data(Qt.ItemDataRole.UserRole)
        entry_text = self.table.item(row_idx, 5).text()

        reply = QMessageBox.question(
            self,
            "Delete Selected Row",
            f"Delete this entry and re-number remaining rows?\n\n{entry_text}",
            QMessageBox.StandardButton.Yes | QMessageBox.StandardButton.No,
            QMessageBox.StandardButton.No,
        )
        if reply != QMessageBox.StandardButton.Yes:
            return

        try:
            deleted = delete_specific_row_from_excel(month_key, excel_row_idx)
        except PermissionError:
            QMessageBox.critical(
                self,
                "Excel File Is Open",
                "Cannot delete because Shop_Sales.xlsx is open in Excel.\n\n"
                "Please close the Excel file and try again.",
            )
            return
        except Exception as exc:
            QMessageBox.critical(self, "Delete Error", f"Failed to delete row:\n{exc}")
            return

        if deleted:
            self.undo_stack = [a for a in self.undo_stack if a["month_key"] != month_key]
            self._load_table_for_selected_month()
            self.status_label.setText(f"Deleted: {entry_text}")

    def _load_table_for_selected_month(self):
        month_key = self.month_combo.currentText() or get_current_month_key()
        rows, total = read_month_data(month_key)

        self.table.setRowCount(len(rows))
        for row_idx, row_data in enumerate(rows):
            excel_row_idx = row_data[0]
            display_cols = row_data[1:]
            for col_idx, value in enumerate(display_cols):
                item = QTableWidgetItem("" if value is None else str(value))
                if col_idx == 0:
                    item.setData(Qt.ItemDataRole.UserRole, excel_row_idx)
                if col_idx in (0, 1, 2, 4):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.table.setItem(row_idx, col_idx, item)

        self.table.scrollToBottom()
        self.total_output_label.setText(
            f"Total price of sold articles = {format_price(total)} rs  ({len(rows)} items in {month_key})"
        )
        self._refresh_today_banner()

    def _show_today_summary(self):
        today_str = get_today_date_str()
        today_count, today_total, breakdown = read_today_summary()
        self._refresh_today_banner()

        if today_count == 0:
            QMessageBox.information(
                self,
                f"Today's Closing Summary ({today_str})",
                f"Today's Total = 0 rs\n\nNo articles recorded for {today_str} yet.",
            )
            return

        lines = [
            f"Date: {today_str}",
            f"Today's Total = {format_price(today_total)} rs",
            f"Total articles sold today: {today_count}",
            "",
            "Product Breakdown:",
        ]
        for prod_name, (qty, subtotal) in sorted(
            breakdown.items(), key=lambda x: x[1][1], reverse=True
        ):
            lines.append(f"• {prod_name}: {qty} pcs — {format_price(subtotal)} rs")

        QMessageBox.information(
            self,
            f"Today's Closing Summary ({today_str})",
            "\n".join(lines),
        )

    def _show_monthly_total(self):
        month_key = self.month_combo.currentText() or get_current_month_key()
        rows, total = read_month_data(month_key)
        output_text = f"Total price of sold articles = {format_price(total)} rs"
        self.total_output_label.setText(f"{output_text}  ({len(rows)} items in {month_key})")
        QMessageBox.information(
            self,
            f"Monthly Total ({month_key})",
            f"{output_text}\n\nTotal articles sold: {len(rows)}",
        )

    def _open_excel_file(self):
        if not os.path.exists(EXCEL_PATH):
            wb, _ = ensure_workbook_and_sheet(get_current_month_key())
            wb.save(EXCEL_PATH)
            wb.close()
        if os.name == "nt":
            os.startfile(EXCEL_PATH)


def main():
    app = QApplication(sys.argv)
    config = load_config()

    if not config:
        setup = SetupDialog()
        if setup.exec() != QDialog.DialogCode.Accepted:
            sys.exit(0)
        config = load_config()

    window = ShopLedgerApp(config)
    window.show()
    sys.exit(app.exec())


if __name__ == "__main__":
    main()