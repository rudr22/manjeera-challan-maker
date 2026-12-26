# Manjeera Challan Maker

An offline Windows desktop application built for **MANJEERA PIPES PRIVATE LIMITED** to streamline daily Delivery Challan creation, record-keeping, and A4 printing.

No internet connection, no subscriptions, and no cluttered menus—just open the app, enter the dispatch details, and print.

---

## Built for Everyday Dispatch Operations

- **Clean, comfortable interface:** Soft colors, a **Light / Dark** theme toggle, and color-coded action buttons so every step is clear at a glance.
- **Structured Year & Month storage:** Challans are automatically organized by **Year → Month** inside a single monthly file (e.g., `2026\December\Challans December 2026.challan`), with numbering that resets each year.
- **Direct Windows Explorer integration:** Double-clicking any monthly `.challan` file launches directly into the **Reports** view for that month—select any entry to review, edit, or reprint it immediately.
- **Safe & reliable:** Protected by a startup access lock, automatic saving while typing, locked saved records (unlockable via **Edit**), and an unsaved-changes warning before closing.
- **Print, PDF & Excel ready:** Prints a crisp A4 challan with the Manjeera Pipes letterhead and logo, exports directly to PDF, and generates formatted `.xlsx` Excel reports for accounting.

---

## Project Journey

What began as a lightweight single-page HTML prototype evolved into a complete Windows desktop application shaped around real factory dispatch workflows. Each refinement came from hands-on testing—aligning the A4 print layout to match existing company challans, upgrading plain CSV exports to formatted `.xlsx` workbooks to prevent column truncation in Excel, resolving Windows cursor and icon rendering quirks, organizing records into `Year\Month` directories, and adding startup access protection.

---

## Tech Stack

- **HTML, CSS & Vanilla JavaScript** — Lightweight UI and A4 print formatting
- **Electron** — Standalone offline Windows desktop runtime with native dialogs and `.challan` file association
- **Node.js & `fs`** — Atomic file writes, Year/Month directory management, and PDF generation
- **ExcelJS** — Styled, auto-sized `.xlsx` workbook exports
- **Electron Builder (NSIS)** — Packages the app into a standard Windows `.exe` installer

---

## Getting Started

1. Download **`Manjeera-Challan-Maker-Setup-1.1.0.exe`** from the [Latest Release](https://github.com/rudr22/manjeera-challan-maker/releases/latest).
2. Run the installer to add Desktop and Start Menu shortcuts.
   - *Tip:* If Windows SmartScreen appears on first run, right-click the installer → **Properties** → check **Unblock** → **OK** (or click **More info → Run anyway**).
3. Launch **Manjeera Challan Maker**, sign in, and choose a save folder once (such as `D:\Manjeera Challans`).
