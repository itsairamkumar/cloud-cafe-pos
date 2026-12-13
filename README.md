# Cloud Cafe & Retail POS System

A lightweight, zero-subscription **Point of Sale (POS)** web application built with a single-file frontend (`Index.html` / `index.html` for GitHub Pages) and a **Google Apps Script + Google Sheets** REST API backend (`Code.gs`).

Designed for cafes, coffee studios, and small retail shops with instant barcode checkout, dynamic UPI QR payments, 80mm thermal receipt printing, offline queue fallback, and automatic brand logo/favicon generation.

---

## Key Features

### Sale Terminal
- **Barcode Scanner & Search:** Supports USB/Bluetooth barcode scanners (global `Enter` listener + Fast Scan lock) alongside instant text search and category filter chips.
- **Responsive Menu Grid:** Container-driven layout (`1` to `4` columns) adapting cleanly across smartphones, tablets, laptops, and wide desktop displays.
- **Order Controls:** Quantity adjustments enforced against live stock, Hold & Recall orders, bill-level percentage discounts, and automatic tax calculation.
- **Payment Modes:**
  - **Cash:** Quick tender preset buttons (`500`, `1000`, `2000`, `Exact`) with real-time change due calculation.
  - **Card:** Instant card checkout recording.
  - **UPI / Mobile:** Built-in offline **ISO-18004 QR SVG generator** (`upi://pay?...`). Clicking **Complete Sale & Print** with UPI selected automatically opens an expanded customer-facing UPI QR modal and proceeds to receipt printing once payment is confirmed.

### 80mm Thermal Receipts
- Dedicated `@media print` 80mm receipt layout with shop logo monogram, receipt address/phone, itemized table, tax/discount breakdown, and Code-39 SVG barcode.

### Live Dashboard & Analytics
- Real-time daily revenue, transaction count, units sold, low-stock alerts (`< 5` units) with one-click `+10 Restock`, hourly SVG revenue bar chart, and recent 10 transactions.
- Automatic sync across Dashboard, Products, and Sales History against Google Sheets.

### Inventory & Sales Management
- **Products & Stock Manager:** Add, edit, and delete items (`Barcode`, `Name`, `Category`, `Price`, `Stock`, `ImageURL`, `UpdatedAt`) with low-stock filtering.
- **Sales History:** Date-range filtering (`Today`, `All Dates`, custom dates), sync status badges, and one-click receipt reprinting.

### White-Label Branding & Security
- **Auto Brand Logo & Favicon:** Automatically generates a monogram SVG brand logo, browser tab favicon, `apple-touch-icon`, and monochrome receipt header emblem from the configured **Shop Name**.