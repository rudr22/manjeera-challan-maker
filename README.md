# Manjeera Challan Maker

Offline Windows desktop application for creating, managing, and printing A4 Delivery Challans for **MANJEERA PIPES PRIVATE LIMITED**.

## Features

- **Offline Windows App (`.exe`):** Runs standalone on Windows with no server, login, or internet required.
- **Organized Monthly Folders:** Saves each challan as `Challan <D.C. No.>.challan` inside `<Save folder>\<Month Year>\` (e.g., `December 2026\Challan 1.challan`).
- **Per-Month Numbering:** Each month has its own `1, 2, 3...` `D.C. No.` sequence and prevents duplicate numbers within the same month.
- **Double-Click to Open:** `.challan` files are associated with Manjeera Challan Maker so double-clicking in Windows File Explorer opens them directly in locked mode.
- **Search & Filters:** Filter saved challans by **Year**, **Month**, **From/To Date**, **D.C. No.**, **Company**, **GSTIN**, or **Vehicle No.**
- **Material Table:** Automatic `Quantity × Unit = Total` calculation (with manual override), live `S.No.`, and live totals.
- **Auto-Save & Unsaved Warning:** Auto-saves while typing once required fields and a save folder are set, and warns before closing with unsaved changes.
- **A4 Preview, Print, PDF & Excel Export:**
  - **Preview / Print:** Clean single-copy A4 challan with Manjeera Pipes logo, GSTIN, email, phone numbers, and signature blocks.
  - **Save PDF:** Exports an A4 `.pdf` directly into the challan's month folder.
  - **Export Excel:** Exports the filtered challan list to a formatted `.xlsx` workbook.
  - **Import & Delete:** Import old `.json` / `.challan` files or delete test challans with confirmation.

## Development & Build

```bash
npm install
npm start        # Run the Electron app in development
npm run build    # Build the Windows NSIS installer in dist/
```
