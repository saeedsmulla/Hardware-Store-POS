# Hardware Store POS (Counter & Inventory Suite)

A desktop billing, quotation, inventory management, and business analytics application built with **Electron**, **SQLite (`sql.js`)**, **Chart.js**, **Nodemailer**, and **Baileys (`@whiskeysockets/baileys`)** for direct one-click WhatsApp PDF and one-click Email PDF billing.

## Features Overview

### 1. Role-Based Access Control (RBAC)

* **Super Admin (`admin` / `admin123` default):** Full access to billing, inventory, pricing, item-wise GST rates, customers, vendors, bill/quotation deletion, user management, store settings, recovery key, backups, and WhatsApp linking.
* **Staff:** Access to POS billing/quotations, viewing stock/catalog, adding stock (at existing rates), viewing customer/vendor directories, and viewing/sharing bills.
* **Password Recovery:** Built-in **Forgot Password** flow on the login screen using a configurable Store Recovery Key (default: `STORE123`).

### 2. POS Billing & Quotation

* **Dual Document Modes:**
  * **Bill Mode:** Finalizes sale and automatically deducts stock quantities.
  * **Quotation Mode:** Creates a tentative quote without deducting stock or affecting revenue/profit analytics.
* **GST Support:** Toggle **With GST** / **Without GST**, and choose either **Overall GST (%)** or **Individual Item GST (%)**. Automatically splits tax into **CGST** and **SGST** on invoices.
* **Store Identity Toggle:** Print/send invoices **With Store Name** or **Without Store Name** (useful for plain estimates).
* **Discounts & Shipping:** Apply item-level discounts (`%` or `₹`), overall bill discounts (`%` or `₹`), and shipping/packaging charges.
* **Payment Mode Tracking:** Prompts for **UPI**, **Cash**, or **Card** before finalizing each bill or quotation.
* **Customer Auto-Fill:** Enter a returning customer's 10-digit mobile number to automatically fill name, email, and address.
* **Invoice Sharing & Printing:**
  * Print-ready invoice layout with amount in words, declaration, optional **Scan to Pay** QR code (shown on finalized bills, hidden on quotations), and authorised signatory block.
  * **One-Click WhatsApp PDF:** Sends the generated PDF directly to the customer's WhatsApp via Baileys (with Google Drive link / `wa.me` fallback if offline or unlinked).
  * **One-Click Email PDF:** Emails the PDF invoice directly to the customer via Gmail SMTP using a 16-character Gmail App Password.

### 3. Business Analytics & Growth

* Switch between **Daily**, **Weekly**, **Monthly**, and **Yearly** views.
* KPI cards for **Sales Revenue**, **Estimated Net Profit**, **Stock Valuation** (purchase vs. retail), and **Bills & Avg. Basket** with period-over-period growth badges.
* Interactive **Chart.js** visualizations:
  * Revenue vs. Net Profit spline chart.
  * Category Share doughnut chart (Revenue or Profit).
  * Stock Movement bar chart (Sold vs. Restocked).
  * Top Selling Products breakdown with progress bars.

### 4. Inventory, Product Catalog & Bulk Import/Export

* Maintain a **Product Catalog** with categories, units (`pcs`, `kg`, `mtr`, `box`, `set`), default purchase/selling rates, and item-wise GST %.
* **Add Stock / Restock:** Links each restock to a vendor and records a timestamped **Restock History** log.
* **Excel/CSV Bulk Import:** Drag-and-drop import for both Product Catalog and Stock Updates with a row-by-row validation preview before committing. Includes downloadable sample Excel templates.
* **Excel Exports:** One-click export of Active Stock, Product Catalog, and Customers.
* **Low Stock Alerts:** Top KPI card and popup modal highlighting items with stock `<= 5`.

### 5. Customers & Vendors

* Full directory with search, bulk delete (Super Admin), edit modals, and total bills/spend tracking (excludes quotations).

### 6. Manage (Settings, Security & Backups)

* **Store Profile & Sender Setup:** Store name, address, GSTIN, default GST %, store WhatsApp number, Gmail ID, Gmail App Password, and **Payment QR Code** upload (stored as base64 so it renders reliably in print, email PDF, and WhatsApp PDF).
* **Local Backups:** Manual backup to `.db` file (e.g., pen drive), restore from `.db` backup, CSV export of all bills, and scheduled **Daily / Weekly / Monthly** local auto-backups.
* **Google Drive Backups:** One-click Google Sign-In, custom Drive backup folder name, scheduled auto-backups, manual upload, and restore latest backup from Drive.
* **Direct WhatsApp Connection:** Scan QR code once inside **Manage** to link your store WhatsApp. Real-time IPC status sync updates the UI automatically without refreshing tabs. Use **Change Login** anytime to switch WhatsApp numbers.
* **Unsaved Changes Guard:** Prompts to save or discard changes if navigating away from **Manage** with edits pending.

## Project Structure

```
Hardware-Store-POS/
├── main.js                   # Electron main process, SQLite DB, IPC handlers, PDF generation, Baileys & Drive sync
├── preload.js                # Secure contextBridge IPC API (window.storeApi)
├── index.html                # UI layout, modals, invoice template & renderer logic
├── styles.css                # Styling, animations & print media rules
├── package.json              # Dependencies, scripts & electron-builder config
├── drive-oauth.example.json  # Safe template for Google Drive OAuth credentials
├── drive-oauth.local.json    # (Gitignored) Your local Google Drive OAuth credentials
└── .gitignore                # Excludes node_modules, dist, DBs, auth sessions & local secrets
```

*Runtime data (`hardware-store.db`, `baileys_auth/`, `bills_pdf/`, and `auto_backups/`) is stored inside Electron's `userData` directory so app updates never overwrite your store's data.*

## Setup & Installation (From Source Code)

### Prerequisites

* **Node.js** (v18+ recommended)
* **npm**
* **Git** (optional, for cloning/updates)

### 1. Clone the Repository

```bash
git clone https://github.com/saeedsmulla/Hardware-Store-POS.git
cd Hardware-Store-POS
```

### 2. Install Dependencies

```bash
npm install
```

### 3. (Optional) Configure Google Drive Backup OAuth

Google Drive backup credentials are **not** hardcoded in the public repository. To enable Google Drive backup:

1. Go to [Google Cloud Console](https://console.cloud.google.com/) → **APIs & Services → Credentials**.
2. Create an **OAuth 2.0 Client ID** of type **Desktop app** (enable the **Google Drive API**).
3. Copy `drive-oauth.example.json` to `drive-oauth.local.json`:

   ```json
   {
     "clientId": "YOUR_GOOGLE_CLIENT_ID.apps.googleusercontent.com",
     "clientSecret": "YOUR_GOOGLE_CLIENT_SECRET"
   }
   ```

   > **Note:** `drive-oauth.local.json` is listed in `.gitignore` so it is never committed to Git. You can also supply credentials via `GOOGLE_DRIVE_CLIENT_ID` and `GOOGLE_DRIVE_CLIENT_SECRET` environment variables.

### 4. Run the Application

```bash
npm start
```

* **Default Super Admin Login:** `admin` / `admin123`
* **Default Password Recovery Key:** `STORE123`

*(Change both immediately after first login under **Password** and **Manage → Password Reset Recovery Key**.)*

## How to Use & Manage Key Features

### First-Time Store Setup

1. Sign in as `admin` and open **Manage**.
2. Fill in **Store Name**, **Store Address**, **GSTIN**, **Default GST Rate (%)**, **Store WhatsApp Number**, **Sender Gmail ID**, **Gmail App Password**, and upload your **Payment QR Code** (PNG/JPG/WEBP).
3. Click **Save Store & Sender Setup**.

### Linking WhatsApp for One-Click PDF Billing

1. Open **Manage → Direct WhatsApp Billing Connection**.
2. Click **Show / Refresh QR**.
3. On your phone, open **WhatsApp → Linked Devices → Link a Device** and scan the QR code.
4. Status updates automatically to `Connected (+91...)`.
5. To switch to a different WhatsApp account later, click **Change Login**.

### One-Click Email Invoice Sending (`bills:sendEmailPdfDirect`)

Send finalized bills (and quotations) directly as a PDF attachment from the app without manually exporting and attaching files:

1. **Enable 2-Step Verification** on your Google account and generate a **16-character App Password** for Mail.
2. **Configure sender & shop settings** in **Manage → Store Profile & Sender Setup** (store name, GST number, address, sender Gmail ID, 16-character Gmail App Password, and payment QR so it renders on bills).
3. **Select a bill** in **Bill History** (or right after generating one in **POS Billing**) and click **Send PDF via Email** / **One-Click Mail**.
4. **Verify delivery:** Confirm the PDF attachment includes the line items, totals, and **Scan to Pay** QR code (hidden on quotations).

#### Troubleshooting One-Click Email

* **Missing recipient email:** Add or confirm the customer's email address on the bill/customer record before clicking send.
* **Auth / TLS rejected by mail provider:** Verify your sender Gmail ID, SMTP settings, and 16-character App Password (not your regular account password), and check `logs/main.log` if using `electron-log`.
* **QR missing in emailed PDF:** Confirm `payment_qr_data` is saved in **Manage** so `renderBillHtmlForPrint` embeds the base64 QR image cleanly.

### Creating a Bill or Quotation

1. Open **POS Billing**.
2. Select **Bill (Deducts Stock)** or **Quotation (No Stock Deducted)**.
3. Choose **With GST** (Overall or Individual Item GST) or **Without GST**, and choose **With Store Name** or **Without Store Name**.
4. Enter customer details (or type a returning 10-digit mobile number to auto-fill).
5. Search and add items, adjust quantities and optional discounts, and add shipping if needed.
6. Click **Save & View Bill / Quotation**, choose **UPI / Cash / Card**, then **Print**, **Send on WhatsApp**, or **Send PDF via Email**.

### Managing Inventory & Bulk Imports

1. Open **Inventory & Stock**.
2. Use **+ Create New Product** to register items in the catalog first.
3. Use **Add Stock to Product** (or **+ Restock** on any row) to add quantities and record vendor history.
4. For bulk uploads, click **Import Catalog** or **Import Stock**, download the sample Excel template, fill it in, drag and drop it, review valid/invalid rows, and click **Import Valid Rows Only**.

### Backups & Restoring Data

* **Local Backup:** In **Manage → Local Database Backup**, click **Manual Backup Now** to save a `.db` snapshot, or configure **Daily / Weekly / Monthly** auto-backups.
* **Google Drive Backup:** Click **Connect / Switch Google Account**, set your backup folder name, choose a schedule, or click **Upload to Drive Now** / **Restore Latest Drive Backup**.

## Packaging & Auto-Updates (Windows NSIS)

### Build Installer Locally

```bash
npm run dist
```

This outputs the Windows NSIS installer (`.exe`), `.blockmap`, and `latest.yml` inside `dist/`.

### Future Updates (Including `@whiskeysockets/baileys`)

When configured with `electron-updater` and a `publish` block in `package.json`:

1. Update the needed package(s), e.g.:

   ```bash
   npm update @whiskeysockets/baileys
   ```

2. Bump the `version` in `package.json` (e.g., `1.0.1` → `1.0.2`).
3. Run `npm run dist`.
4. Create a new GitHub Release matching the version tag (e.g., `v1.0.2`) and upload the `.exe` installer, `.blockmap`, and `latest.yml`.
5. Installed client apps automatically check for updates on launch when internet is available, download in the background, and apply them on restart without losing local database or WhatsApp session data.

## Security Notes

* Never commit `drive-oauth.local.json`, `.db` files, `baileys_auth/`, or `bills_pdf/` to a public repository.
* Always change the default `admin` password and `STORE123` recovery key before deploying to a live store.

## Author

**Saeed Mulla**

GitHub: [saeedsmulla/Hardware-Store-POS](https://github.com/saeedsmulla/Hardware-Store-POS)