═══════════════════════════════════════════════════════════════════
  ⚡  ZAMECO I  —  Billing Data Entry System
     Zambales I Electric Cooperative
     Version 1.0
═══════════════════════════════════════════════════════════════════

HOW TO INSTALL & RUN
────────────────────
1. Extract ALL files from the ZIP into ONE folder (keep together).
2. Double-click:  INSTALL_AND_RUN.bat
3. If Windows SmartScreen appears → click "More info" → "Run anyway"
4. The installer will:
     ✔ Check if .NET 6 SDK is installed
     ✔ Download .NET 6 SDK automatically if missing (~200MB)
     ✔ Download EPPlus (Excel library) via NuGet
     ✔ Compile and build the application
     ✔ Create a Desktop shortcut
     ✔ Launch the app

  ⏱  First run takes 2-4 minutes (compiling).
  ⚡  Subsequent launches are instant via Desktop shortcut.

═══════════════════════════════════════════════════════════════════

DATA ENTRY FIELDS
─────────────────
Consumer Information:
  • Account No.       — Consumer account number
  • Consumer Name     — Full name of consumer

Billing Period:
  • Month / Year      — Dropdown selection

Billing Charges (PHP):
  • kWh Consumed
  • Generation Charge
  • Transmission
  • Distribution
  • Lifeline Subsidy
  • Senior Citizen Discount
  • eVAT Generation
  • eVAT Transmission
  • eVAT SIR
  • TOTAL             — Auto-computed

═══════════════════════════════════════════════════════════════════

EXPORT OPTIONS
──────────────
  📊 Export .XLSX  — Full Excel workbook with formatting,
                     color-coded headers, grand totals
  📄 Export .CSV   — Plain comma-separated for any software

═══════════════════════════════════════════════════════════════════

SYSTEM REQUIREMENTS
───────────────────
  • Windows 10 / 11 (64-bit)
  • Internet connection (first install only)
  • ~300MB free disk space

═══════════════════════════════════════════════════════════════════
  For issues, check build_log.txt in the same folder.
═══════════════════════════════════════════════════════════════════
