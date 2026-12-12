# Shop Sales Ledger

A lightweight, open-source desktop sales ledger built with **Python** and **PyQt6** for cloth stores and small retail shops on **Windows 10 and Windows 11**.

Shopkeepers can record single or multi-item sales in seconds using three dropdown menus while the software automatically logs formatted entries into monthly Microsoft Excel sheets.

---

## Features

- **First-Time Shop Setup:** Asks for your shop name and product catalog on first launch and saves them for future sessions (editable anytime).
- **3-Dropdown Fast Entry:**
  1. **Product Name:** Searchable dropdown menu—type a few letters to filter or select from your saved products.
  2. **Price of Article (Rs):** Quick-select preset prices or type an exact amount (such as `395`).
  3. **No. of Articles:** Select or enter quantity (`1` to `500`) to generate individual numbered rows automatically without re-entering the same item multiple times.
- **Automatic Monthly Excel Export:** Saves entries to `Documents\ShopLedger\Shop_Sales.xlsx` with separate tabs per month (`YYYY-MM`) formatted as:
  `1. Shirt is sold for rs 400`
- **Batch Undo & Row Deletion:**
  - **Undo Last Sale (`Ctrl+Z`):** Removes the entire last sale entry in one click.
  - **Delete Selected Row (`Delete`):** Deletes any mistyped row and automatically re-numbers all remaining serial numbers and log entries in Excel.
- **Offline Daily & Monthly Totals:**
  - **Today's Summary:** Shows today's closing cash total along with a product-by-product breakdown.
  - **Total of Month:** Computes exact monthly revenue (`Total price of sold articles = [rs]`) offline.

---

## Download & Install (Windows 10 / 11)

1. Open the [**Releases**](https://github.com/<Abhinav-OG-Dev>/ShopSalesLedger/releases) page.
2. Download **`ShopSalesLedger_Setup.exe`** from the latest release.
3. Run the installer (installs per-user without requiring Administrator permissions) and launch **Shop Sales Ledger** from your Desktop or Start Menu.

> **Note on Windows Smart App Control:** Independent open-source builds without a commercial code-signing certificate may be blocked by Windows 11 Smart App Control. If that occurs, run the app directly from source using signed Python below.

---

## Run from Source (Python)

1. Install **Python 3.10 or newer** on Windows.
2. Open Command Prompt inside the project folder and install the dependencies:
   ```bat
   python -m pip install PyQt6 openpyxl