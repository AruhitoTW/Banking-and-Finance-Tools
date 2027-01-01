# Global Holiday Checker

Banking Date & Holiday Verification Tool — A single-view multi-region holiday calendar and custom holiday manager (streamlined from the original deal date checker).

> **Disclaimer**: For reference only. Verify official holiday calendars before settlement.  

---

## Key Features

- **15 Regions / Markets**: Supports `JP`, `TW`, `US`, `HK`, `SG`, `CN`, `KR`, `GB`, `DE`, `FR`, `CH`, `AU`, `CA`, `NZ`, and `EUR` (`EUR` maps to the `ECB` TARGET2 calendar).
- **Merged Japan Bank Holiday Rule**: Selecting `Japan (JP)` automatically applies the annual `12/31–01/03` bank holiday rule with no extra toggle.
- **Single & Dual Calendar Modes**: Switch between single-month and side-by-side dual-month (`Dual Calendar`) views, with independent `M1` and `M2` year/month selectors in dual mode.
- **Quick Date Jump & Holiday Overview**: Jump via `YYYYMMDD` or `YYYY-MM-DD`, inspect details on click, and navigate from `Monthly Holidays` / `Holidays (2 Months)`.
- **Custom Holidays**: Right-click a date or use the detail panel buttons to add/clear custom holidays, persisted locally in JSON.
- **One-Click Screenshot & Excel Export**:
  - `Screenshot`: Captures the calendar grid(s) and right-hand panel (single or dual mode).
  - `Export Excel`: Exports `.xlsx` sheets for the active month(s).
- **Responsive Calendar Typography**: Calendar cell text scales proportionally with window resizing/maximization and dynamically wraps.

---

## Requirements & Installation

- Python 3.x (with standard library `tkinter`)
- Required: `holidays`
- Optional:
  - `openpyxl` (Excel export)
  - `Pillow` (one-click `ImageGrab` screenshots)

```bash
pip install holidays openpyxl pillow
```
