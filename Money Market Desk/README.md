# Money Market Desk


An offline desktop utility built with Python and Tkinter for checking Money Market deal dates, desk holidays, currency settlement alerts, and managing a local Deal Log.

> **Disclaimer:** Auxiliary banking date-check tool only; not an officially verified currency settlement calendar.

---

## Features

- **4-Date Verification:** Checks `Trade Date`, `Value Date` (`T+0`, `T+1`, `T+2`), `Maturity Date`, and `Maturity T-2` (2 common business days prior to maturity).
- **Coverage:**
  - **14 Locations:** Japan, Taiwan, United States, Hong Kong, Singapore, China, United Kingdom, Germany, France, Switzerland, Australia, Canada, New Zealand, South Korea.
  - **13 Currencies:** `USD`, `JPY`, `EUR`, `GBP`, `AUD`, `CAD`, `CHF`, `SGD`, `HKD`, `TWD`, `CNY`, `NZD`, `KRW`.
- **Banking Holiday Rules:**
  - **Japan Year-End Rule:** Dec 31 – Jan 3 are automatically treated as bank holidays for Japan and `JPY`.
  - **Unverified Settlement Status:** Labels unverified dates as `No Holiday Flag (Unverified)`.
- **Interactive Holiday Calendar (`Sun – Sat`):**
  - Unified 6-color status palette aligned across the legend, draggable tags, calendar grid, result table, and Excel export.
  - Drag-and-drop manual holiday tags and right-click to clear (persisted locally at `%LOCALAPPDATA%\Downloads\money_market_custom_holidays.json`).
- **Deal Log & Interest Settings:**
  - Persists deals locally at `%LOCALAPPDATA%\Downloads\money_market_deal_log.json` with auto-generated Deal No., shorthand amount parsing (`k`/`m`/`b`), day-count convention settings, in-place editing, and Excel export.
- **Keyboard Shortcuts & Input:**
  - Auto-formats `YYYYMMDD` to `YYYY-MM-DD`; press `Enter` to run checks immediately without leaving the field.
  - Letter quick-search on dropdowns; `Ctrl + PgUp` / `Ctrl + PgDn` to switch tabs[c.
- **Excel Export:**
  - Exports single-deal reviews (`Date Checks`, `Daily Calendar`, `Notes`) and Deal Log exports (`MM Deal Log YYYYMMDD.xlsx`).

---

## Quick Start

```bash
pip install holidays openpyxl
python "Money Market Desk.py"
```