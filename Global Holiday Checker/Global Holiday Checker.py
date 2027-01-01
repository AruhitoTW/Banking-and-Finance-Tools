import calendar
import datetime
import json
import os
import sys
import tkinter as tk
from tkinter import ttk, messagebox, filedialog

try:
    import holidays
    HOLIDAYS_IMPORT_ERROR = None
except Exception as exc:
    holidays = None
    HOLIDAYS_IMPORT_ERROR = str(exc)

try:
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    openpyxl = None

try:
    from PIL import ImageGrab
    PIL_AVAILABLE = True
except Exception:
    ImageGrab = None
    PIL_AVAILABLE = False


# =============================================================================
# Configuration & Constants
# =============================================================================
APP_TITLE = "Global Holiday Checker"
SUBTITLE_TEXT = "Banking Date & Holiday Verification Tool"
COPYRIGHT_TEXT = "© 2027 Otihura. All rights reserved."
WATERMARK_TEXT = "© 2027 Otihura. All rights reserved."
DISCLAIMER_TEXT = "For reference only. Verify official holiday calendars before settlement."

# 15 selectable regions/markets (JP automatically includes Dec 31 - Jan 3 bank rule)
REGIONS = [
    ("JP", "Japan", "JP"),
    ("TW", "Taiwan", "TW"),
    ("US", "United States", "US"),
    ("HK", "Hong Kong", "HK"),
    ("SG", "Singapore", "SG"),
    ("CN", "China", "CN"),
    ("KR", "South Korea", "KR"),
    ("GB", "United Kingdom", "GB"),
    ("DE", "Germany", "DE"),
    ("FR", "France", "FR"),
    ("CH", "Switzerland", "CH"),
    ("AU", "Australia", "AU"),
    ("CA", "Canada", "CA"),
    ("NZ", "New Zealand", "NZ"),
    ("EUR", "EUR", "ECB"),
]

REGION_MAP = {code: (label, holiday_code) for code, label, holiday_code in REGIONS}
DEFAULT_SELECTED_CODES = ["JP", "TW"]

# Aligned 4-status palette
STATUS_COLORS = {
    "Open": {
        "bg": "#D4EFDF",
        "fg": "#145A32",
        "border": "#27AE60",
    },
    "Weekend": {
        "bg": "#E5E7EB",
        "fg": "#374151",
        "border": "#6B7280",
    },
    "Holiday": {
        "bg": "#FADBD8",
        "fg": "#78281F",
        "border": "#C0392B",
    },
    "Custom": {
        "bg": "#EBDEF0",
        "fg": "#4A235A",
        "border": "#8E44AD",
    },
}

HEADER_BG = "#1B365D"
HEADER_SUB = "#BFD3EA"
ACCENT_GOLD = "#C59B27"
APP_BG = "#F2F4F7"
CARD_BG = "#FFFFFF"
BORDER_COLOR = "#D0D7DE"
TEXT_DARK = "#1F2937"
TEXT_MUTED = "#5C6B7A"
WATERMARK_COLOR = "#B8C2CC"
SELECTED_BORDER = "#1B365D"


# =============================================================================
# Custom Holiday Persistence
# =============================================================================
def get_local_downloads_dir() -> str:
    local_app_data = os.environ.get("LOCALAPPDATA")
    if local_app_data:
        folder = os.path.join(local_app_data, "Downloads")
    else:
        folder = os.path.join(os.path.expanduser("~"), "Downloads")
    os.makedirs(folder, exist_ok=True)
    return folder


def get_custom_holiday_path() -> str:
    return os.path.join(get_local_downloads_dir(), "global_custom_holidays.json")


class CustomHolidayStore:
    def __init__(self, filepath: str = None):
        self.filepath = filepath or get_custom_holiday_path()
        self.data = {}
        self.load()

    def load(self):
        if os.path.exists(self.filepath):
            try:
                with open(self.filepath, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, dict):
                    self.data = {
                        k: [str(x) for x in v]
                        for k, v in loaded.items()
                        if isinstance(v, list)
                    }
            except Exception:
                self.data = {}

    def save(self):
        try:
            parent = os.path.dirname(self.filepath)
            if parent:
                os.makedirs(parent, exist_ok=True)
            with open(self.filepath, "w", encoding="utf-8") as f:
                json.dump(self.data, f, indent=2, ensure_ascii=False)
        except Exception as exc:
            print(f"Warning: could not save custom holidays: {exc}", file=sys.stderr)

    def add_custom_holiday(self, dt: datetime.date, label: str = "Custom Holiday"):
        key = dt.strftime("%Y-%m-%d")
        tags = self.data.setdefault(key, [])
        if label not in tags:
            tags.append(label)
            self.save()

    def remove_date(self, dt: datetime.date) -> bool:
        key = dt.strftime("%Y-%m-%d")
        if key in self.data:
            del self.data[key]
            self.save()
            return True
        return False

    def get_tags(self, dt: datetime.date) -> list:
        return list(self.data.get(dt.strftime("%Y-%m-%d"), []))


# =============================================================================
# Holiday Engine
# =============================================================================
class HolidayEngine:
    def __init__(self, custom_store: CustomHolidayStore):
        self.custom_store = custom_store
        self._cache = {}
        self.last_load_error = HOLIDAYS_IMPORT_ERROR

    def _get_holidays(self, holiday_code: str, year: int):
        key = (holiday_code, year)
        if key not in self._cache:
            if holidays is None:
                self._cache[key] = {}
            else:
                loaded = {}
                try:
                    loaded = holidays.country_holidays(holiday_code, years=year)
                except Exception as exc1:
                    try:
                        loaded = holidays.financial_holidays(holiday_code, years=year)
                    except Exception as exc2:
                        try:
                            loaded = holidays.CountryHoliday(holiday_code, years=year)
                        except Exception as exc3:
                            self.last_load_error = (
                                f"{holiday_code}/{year}: {exc1} | {exc2} | {exc3}"
                            )
                            loaded = {}
                self._cache[key] = loaded
        return self._cache[key]

    @staticmethod
    def is_japan_bank_holiday(dt: datetime.date) -> bool:
        """Japan bank rule: Dec 31 to Jan 3 every year are automatically bank holidays."""
        return (dt.month == 12 and dt.day == 31) or (
            dt.month == 1 and dt.day in (1, 2, 3)
        )

    def get_region_holiday_names(self, code: str, dt: datetime.date) -> list:
        label, holiday_code = REGION_MAP[code]
        names = []
        cal = self._get_holidays(holiday_code, dt.year)
        if dt in cal:
            raw = cal.get(dt)
            if raw:
                names.append(str(raw))
        if code == "JP" and self.is_japan_bank_holiday(dt):
            jp_label = "Japan Bank Holiday (Dec 31 - Jan 3)"
            if jp_label not in names:
                names.append(jp_label)
        return names

    def evaluate_date(self, dt: datetime.date, selected_codes: list) -> dict:
        is_weekend = dt.weekday() >= 5
        custom_tags = self.custom_store.get_tags(dt)
        has_custom = len(custom_tags) > 0

        holiday_codes = []
        holiday_details = []
        for code in selected_codes:
            if code not in REGION_MAP:
                continue
            names = self.get_region_holiday_names(code, dt)
            if names:
                holiday_codes.append(code)
                label, _ = REGION_MAP[code]
                holiday_details.append(f"{label} ({code}): " + "; ".join(names))

        if has_custom:
            status = "Custom"
            short_label = ", ".join(holiday_codes + ["Custom"]) if holiday_codes else "Custom"
        elif holiday_codes:
            status = "Holiday"
            short_label = ", ".join(holiday_codes)
        elif is_weekend:
            status = "Weekend"
            short_label = "Weekend"
        else:
            status = "Open"
            short_label = "Open"

        return {
            "date": dt,
            "date_str": dt.strftime("%Y-%m-%d"),
            "weekday": dt.strftime("%a"),
            "is_weekend": is_weekend,
            "has_custom": has_custom,
            "custom_tags": custom_tags,
            "holiday_codes": holiday_codes,
            "holiday_details": holiday_details,
            "status": status,
            "short_label": short_label,
        }


# =============================================================================
# Date Parsing Helper
# =============================================================================
def parse_date_input(raw_text: str):
    text = (raw_text or "").strip()
    if not text:
        return None
    if len(text) == 8 and text.isdigit():
        try:
            return datetime.datetime.strptime(text, "%Y%m%d").date()
        except ValueError:
            return None
    try:
        return datetime.datetime.strptime(text, "%Y-%m-%d").date()
    except ValueError:
        return None


def next_year_month(year: int, month: int):
    if month == 12:
        return year + 1, 1
    return year, month + 1


# =============================================================================
# Excel Exporter
# =============================================================================
def export_calendar_to_excel(
    filepath: str,
    engine: HolidayEngine,
    year1: int,
    month1: int,
    selected_codes: list,
    dual_mode: bool = False,
    year2: int = None,
    month2: int = None,
):
    if openpyxl is None:
        raise RuntimeError("openpyxl is not installed.")

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Arial", size=13, bold=True, color="1B365D")
    meta_font = Font(name="Arial", size=9, italic=True, color="5C6B7A")
    regular_font = Font(name="Arial", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    months_to_export = [(year1, month1)]
    if dual_mode:
        if year2 is None or month2 is None:
            year2, month2 = next_year_month(year1, month1)
        months_to_export.append((year2, month2))

    regions_text = ", ".join(selected_codes) if selected_codes else "None"

    for idx, (y, m) in enumerate(months_to_export):
        ws = wb.active if idx == 0 else wb.create_sheet()
        ws.title = f"{y}-{m:02d}"
        ws["A1"] = f"{APP_TITLE} - {calendar.month_name[m]} {y}"
        ws["A1"].font = title_font
        ws["A2"] = (
            f"Regions: {regions_text} | JP includes Dec 31-Jan 3 | "
            f"EUR uses ECB TARGET2 | {COPYRIGHT_TEXT}"
        )
        ws["A2"].font = meta_font

        headers = ["Date", "Day", "Status", "Holiday Regions", "Holiday Details", "Custom Holidays"]
        for c_idx, h in enumerate(headers, start=1):
            cell = ws.cell(row=4, column=c_idx, value=h)
            cell.font = header_font
            cell.fill = header_fill
            cell.alignment = Alignment(horizontal="center", vertical="center")
            cell.border = thin_border

        _, num_days = calendar.monthrange(y, m)
        for day in range(1, num_days + 1):
            dt = datetime.date(y, m, day)
            info = engine.evaluate_date(dt, selected_codes)
            r_idx = 4 + day
            bg_hex = STATUS_COLORS.get(info["status"], {}).get("bg", "#FFFFFF").replace("#", "")
            row_fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
            vals = [
                info["date_str"],
                info["weekday"],
                info["status"],
                ", ".join(info["holiday_codes"]) or "-",
                " | ".join(info["holiday_details"]) or "-",
                ", ".join(info["custom_tags"]) or "-",
            ]
            for c_idx, val in enumerate(vals, start=1):
                cell = ws.cell(row=r_idx, column=c_idx, value=val)
                cell.font = regular_font
                cell.fill = row_fill
                cell.border = thin_border
                cell.alignment = Alignment(vertical="center", wrap_text=True)

        ws.freeze_panes = "A5"
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or "")
                max_len = max(max_len, min(len(val), 52))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    wb.save(filepath)


# =============================================================================
# Main Tkinter Application
# =============================================================================
class GlobalHolidayCheckerApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1380x900")
        self.minsize(1160, 780)
        self.configure(bg=APP_BG)

        self.custom_store = CustomHolidayStore()
        self.engine = HolidayEngine(self.custom_store)

        today = datetime.date.today()
        self.cal_year = today.year
        self.cal_month = today.month
        self.cal2_year, self.cal2_month = next_year_month(today.year, today.month)
        self.selected_cal_date = today
        self._last_selected_cal_date = today
        self.dual_mode = False

        self.region_vars = {}
        for code, _, _ in REGIONS:
            self.region_vars[code] = tk.BooleanVar(value=(code in DEFAULT_SELECTED_CODES))

        self.var_year1 = tk.StringVar(value=str(self.cal_year))
        self.var_month1 = tk.StringVar(value=f"{self.cal_month:02d}")
        self.var_year2 = tk.StringVar(value=str(self.cal2_year))
        self.var_month2 = tk.StringVar(value=f"{self.cal2_month:02d}")
        self.var_jump_date = tk.StringVar(value="")

        self._calendar_cells = {}
        self._calendar_cell_meta = {}
        self._calendar_day_labels = []
        self._calendar_short_labels = []
        self._calendar_header_labels = []
        self._calendar_today_labels = []
        self._month_holiday_dates = []
        self._syncing_ym = False
        self._cal_font_scale = 1.0
        self._resize_after_id = None

        self._setup_styles()
        self._build_header()
        self._build_regions_bar()
        self._build_nav_bar()
        self._build_body()
        self._build_footer()
        self._bind_shortcuts()
        self.bind("<Configure>", self._on_window_configure)

        self.render_calendar()

        if holidays is None:
            self.after(
                200,
                lambda: messagebox.showwarning(
                    APP_TITLE,
                    "python-holidays library is not installed or failed to load.\n"
                    "Only weekends, Japan Dec 31–Jan 3, and custom holidays "
                    "will be shown.\n\n"
                    "Install with: pip install holidays",
                ),
            )

    def _setup_styles(self):
        style = ttk.Style(self)
        style.theme_use("clam")

    def _get_selected_codes(self) -> list:
        return [code for code, _, _ in REGIONS if self.region_vars[code].get()]

    def _build_header(self):
        header = tk.Frame(self, bg=HEADER_BG, height=64)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)

        tk.Frame(header, bg=ACCENT_GOLD, height=3).pack(fill="x", side="top")

        content = tk.Frame(header, bg=HEADER_BG)
        content.pack(fill="both", expand=True, padx=20)

        tk.Label(
            content,
            text=APP_TITLE,
            font=("Arial", 18, "bold"),
            bg=HEADER_BG,
            fg="#FFFFFF",
        ).pack(side="left", pady=12)

        tk.Label(
            content,
            text=SUBTITLE_TEXT,
            font=("Arial", 10),
            bg=HEADER_BG,
            fg=HEADER_SUB,
        ).pack(side="left", padx=10, pady=16)

        self.lbl_active_regions = tk.Label(
            content,
            text="",
            font=("Arial", 9, "bold"),
            bg="#244775",
            fg="#FFFFFF",
            padx=12,
            pady=4,
        )
        self.lbl_active_regions.pack(side="right", pady=16)

    def _build_regions_bar(self):
        card = tk.Frame(
            self, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        card.pack(fill="x", padx=16, pady=(10, 6))

        top_row = tk.Frame(card, bg=CARD_BG)
        top_row.pack(fill="x", padx=14, pady=(8, 4))

        tk.Label(
            top_row,
            text="Regions / Markets",
            font=("Arial", 10, "bold"),
            bg=CARD_BG,
            fg=HEADER_BG,
        ).pack(side="left")

        tk.Label(
            top_row,
            text="JP includes Dec 31–Jan 3 bank rule  •  EUR uses ECB TARGET2",
            font=("Segoe UI", 9),
            bg=CARD_BG,
            fg="#334155",
        ).pack(side="left", padx=12)

        tk.Button(
            top_row,
            text="Clear",
            font=("Arial", 8, "bold"),
            bg="#E5E9F0",
            fg=TEXT_DARK,
            bd=0,
            padx=12,
            pady=4,
            cursor="hand2",
            command=self._clear_regions,
        ).pack(side="right", padx=(6, 0))

        tk.Button(
            top_row,
            text="Select All",
            font=("Arial", 8, "bold"),
            bg=HEADER_BG,
            fg="#FFFFFF",
            bd=0,
            padx=12,
            pady=4,
            cursor="hand2",
            command=self._select_all_regions,
        ).pack(side="right")

        grid_frame = tk.Frame(card, bg=CARD_BG)
        grid_frame.pack(fill="x", padx=14, pady=(2, 10))

        for c in range(5):
            grid_frame.columnconfigure(c, weight=1, uniform="reg_col")

        for idx, (code, label, _) in enumerate(REGIONS):
            r, c = divmod(idx, 5)
            display_text = f"{label} ({code})" if code != "EUR" else label
            cb = tk.Checkbutton(
                grid_frame,
                text=display_text,
                variable=self.region_vars[code],
                font=("Segoe UI", 10),
                bg=CARD_BG,
                fg="#0F172A",
                activebackground=CARD_BG,
                activeforeground="#0F172A",
                selectcolor="#FFFFFF",
                command=self.render_calendar,
            )
            cb.grid(row=r, column=c, sticky="w", padx=(0, 8), pady=2)

    def _build_nav_bar(self):
        bar = tk.Frame(
            self, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        bar.pack(fill="x", padx=16, pady=(0, 6))

        nav = tk.Frame(bar, bg=CARD_BG)
        nav.pack(side="left", padx=12, pady=7)

        tk.Button(
            nav, text="< Prev", font=("Arial", 9, "bold"), bg="#E5E9F0",
            fg=TEXT_DARK, bd=0, padx=10, pady=4, cursor="hand2", command=self._prev_month
        ).pack(side="left", padx=(0, 4))

        years = [str(y) for y in range(2020, 2036)]
        months = [f"{m:02d}" for m in range(1, 13)]

        # Month 1 Year/Month selectors
        self.lbl_m1_tag = tk.Label(nav, text="M1:", font=("Arial", 8, "bold"), bg=CARD_BG, fg=TEXT_MUTED)
        self.lbl_m1_tag.pack(side="left", padx=(4, 1))
        self.cb_year1 = ttk.Combobox(
            nav, textvariable=self.var_year1, values=years, state="readonly",
            font=("Arial", 9, "bold"), width=6
        )
        self.cb_year1.pack(side="left", padx=(1, 2))
        self.cb_year1.bind("<<ComboboxSelected>>", self._on_ym1_selected)

        self.cb_month1 = ttk.Combobox(
            nav, textvariable=self.var_month1, values=months, state="readonly",
            font=("Arial", 9, "bold"), width=4
        )
        self.cb_month1.pack(side="left", padx=(1, 4))
        self.cb_month1.bind("<<ComboboxSelected>>", self._on_ym1_selected)

        # Month 2 Year/Month selectors (visible in Dual Calendar mode)
        self.dual_ym_frame = tk.Frame(nav, bg=CARD_BG)
        tk.Label(self.dual_ym_frame, text="M2:", font=("Arial", 8, "bold"), bg=CARD_BG, fg=TEXT_MUTED).pack(side="left", padx=(4, 1))
        self.cb_year2 = ttk.Combobox(
            self.dual_ym_frame, textvariable=self.var_year2, values=years, state="readonly",
            font=("Arial", 9, "bold"), width=6
        )
        self.cb_year2.pack(side="left", padx=(1, 2))
        self.cb_year2.bind("<<ComboboxSelected>>", self._on_ym2_selected)

        self.cb_month2 = ttk.Combobox(
            self.dual_ym_frame, textvariable=self.var_month2, values=months, state="readonly",
            font=("Arial", 9, "bold"), width=4
        )
        self.cb_month2.pack(side="left", padx=(1, 4))
        self.cb_month2.bind("<<ComboboxSelected>>", self._on_ym2_selected)

        tk.Button(
            nav, text="Next >", font=("Arial", 9, "bold"), bg="#E5E9F0",
            fg=TEXT_DARK, bd=0, padx=10, pady=4, cursor="hand2", command=self._next_month
        ).pack(side="left", padx=(2, 6))

        tk.Button(
            nav, text="Today", font=("Arial", 9, "bold"), bg=HEADER_BG,
            fg="#FFFFFF", bd=0, padx=10, pady=4, cursor="hand2", command=self._goto_today
        ).pack(side="left", padx=(0, 8))

        self.btn_dual = tk.Button(
            nav, text="Dual Calendar", font=("Arial", 9, "bold"), bg="#E5E9F0",
            fg=TEXT_DARK, bd=0, padx=10, pady=4, cursor="hand2", command=self._toggle_dual_mode
        )
        self.btn_dual.pack(side="left", padx=(0, 12))

        tk.Label(
            nav, text="Jump:", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK
        ).pack(side="left", padx=(0, 4))

        ent_jump = tk.Entry(
            nav, textvariable=self.var_jump_date, font=("Arial", 9), width=11,
            bd=1, relief="solid"
        )
        ent_jump.pack(side="left", padx=(0, 4), ipady=2)
        ent_jump.bind("<Return>", lambda e: self._jump_to_date())

        tk.Button(
            nav, text="Go", font=("Arial", 9, "bold"), bg="#E5E9F0",
            fg=TEXT_DARK, bd=0, padx=8, pady=4, cursor="hand2", command=self._jump_to_date
        ).pack(side="left", padx=(0, 10))

        tk.Button(
            nav, text="Screenshot", font=("Arial", 9, "bold"), bg="#2980B9",
            fg="#FFFFFF", bd=0, padx=10, pady=4, cursor="hand2", command=self._take_screenshot
        ).pack(side="left", padx=(0, 6))

        tk.Button(
            nav, text="Export Excel", font=("Arial", 9, "bold"), bg="#1E7E34",
            fg="#FFFFFF", bd=0, padx=10, pady=4, cursor="hand2", command=self._export_excel
        ).pack(side="left")

        # 4-color legend
        legend = tk.Frame(bar, bg=CARD_BG)
        legend.pack(side="right", padx=12, pady=7)

        for name in ("Open", "Weekend", "Holiday", "Custom"):
            cfg = STATUS_COLORS[name]
            tk.Label(
                legend,
                text=name,
                font=("Arial", 8, "bold"),
                bg=cfg["bg"],
                fg=cfg["fg"],
                width=10,
                pady=3,
                highlightthickness=1,
                highlightbackground=cfg["border"],
            ).pack(side="left", padx=2)

    def _build_body(self):
        # Capture area: calendar grid(s) + right detail/monthly panel
        self.capture_area = tk.Frame(self, bg=APP_BG)
        self.capture_area.pack(fill="both", expand=True, padx=16, pady=(0, 6))

        self.cal_container = tk.Frame(self.capture_area, bg=APP_BG)
        self.cal_container.pack(side="left", fill="both", expand=True, padx=(0, 10))

        right_panel = tk.Frame(self.capture_area, bg=APP_BG, width=335)
        right_panel.pack(side="right", fill="y")
        right_panel.pack_propagate(False)

        # Top: Selected Date Details
        detail_card = tk.Frame(
            right_panel, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        detail_card.pack(fill="both", expand=True, pady=(0, 8))

        tk.Label(
            detail_card,
            text="Selected Date Details",
            font=("Arial", 10, "bold"),
            bg=HEADER_BG,
            fg="#FFFFFF",
            pady=7,
        ).pack(fill="x")

        self.txt_detail = tk.Text(
            detail_card, font=("Arial", 9), bg=CARD_BG, fg=TEXT_DARK,
            bd=0, wrap="word", padx=12, pady=8, height=11
        )
        self.txt_detail.pack(fill="both", expand=True)
        self.txt_detail.configure(state="disabled")

        btn_row = tk.Frame(detail_card, bg=CARD_BG)
        btn_row.pack(fill="x", padx=10, pady=(0, 8))
        tk.Button(
            btn_row, text="+ Custom Holiday", font=("Arial", 8, "bold"),
            bg=STATUS_COLORS["Custom"]["bg"], fg=STATUS_COLORS["Custom"]["fg"],
            bd=1, padx=10, pady=4, cursor="hand2", command=self._add_custom_to_selected
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            btn_row, text="Clear Custom", font=("Arial", 8, "bold"),
            bg="#E5E9F0", fg=TEXT_DARK, bd=0, padx=10, pady=4,
            cursor="hand2", command=self._clear_custom_selected
        ).pack(side="left")

        # Bottom: Monthly Holidays Overview
        month_card = tk.Frame(
            right_panel, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        month_card.pack(fill="both", expand=True)

        self.lbl_month_list_title = tk.Label(
            month_card,
            text="Monthly Holidays",
            font=("Arial", 10, "bold"),
            bg=HEADER_BG,
            fg="#FFFFFF",
            pady=7,
        )
        self.lbl_month_list_title.pack(fill="x")

        list_wrap = tk.Frame(month_card, bg=CARD_BG)
        list_wrap.pack(fill="both", expand=True, padx=8, pady=8)

        scrollbar = tk.Scrollbar(list_wrap, orient="vertical")
        self.lst_month_holidays = tk.Listbox(
            list_wrap, font=("Consolas", 9), bg=CARD_BG, fg=TEXT_DARK,
            bd=0, highlightthickness=0, activestyle="none", yscrollcommand=scrollbar.set
        )
        scrollbar.config(command=self.lst_month_holidays.yview)
        self.lst_month_holidays.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")
        self.lst_month_holidays.bind("<<ListboxSelect>>", self._on_month_list_select)

    def _build_footer(self):
        footer = tk.Frame(self, bg=APP_BG, height=30)
        footer.pack(fill="x", side="bottom", padx=16, pady=(0, 6))
        footer.pack_propagate(False)

        tk.Label(
            footer,
            text=f"{DISCLAIMER_TEXT}  |  Right-click any date to toggle Custom Holiday.",
            font=("Arial", 8),
            bg=APP_BG,
            fg=TEXT_MUTED,
        ).pack(side="left")

        tk.Label(
            footer,
            text=WATERMARK_TEXT,
            font=("Arial", 9, "bold"),
            bg=APP_BG,
            fg=WATERMARK_COLOR,
        ).pack(side="right")

    def _bind_shortcuts(self):
        self.bind_all("<Escape>", self._on_escape)
        self.bind("<Tab>", self._on_tab_restore)

    def _on_escape(self, event=None):
        if event is not None and event.widget.winfo_toplevel() is not self:
            return
        if self.selected_cal_date is not None:
            prev_dt = self.selected_cal_date
            self._last_selected_cal_date = prev_dt
            self.selected_cal_date = None
            if prev_dt in self._calendar_cells:
                prev_border = self._calendar_cell_meta[prev_dt]["border"]
                self._calendar_cells[prev_dt].configure(
                    highlightthickness=1, highlightbackground=prev_border
                )
            self._show_date_detail(None)
        self.focus_set()
        return "break"

    def _on_tab_restore(self, event=None):
        if self.focus_get() is not self:
            return
        target = self._last_selected_cal_date
        if target not in self._calendar_cells:
            today = datetime.date.today()
            target = today if today in self._calendar_cells else datetime.date(self.cal_year, self.cal_month, 1)
        if target in self._calendar_cells:
            self._select_date(target)
        return "break"

    def _sync_ym_vars(self):
        self._syncing_ym = True
        self.var_year1.set(str(self.cal_year))
        self.var_month1.set(f"{self.cal_month:02d}")
        self.var_year2.set(str(self.cal2_year))
        self.var_month2.set(f"{self.cal2_month:02d}")
        self._syncing_ym = False

    def _on_ym1_selected(self, event=None):
        if self._syncing_ym:
            return
        try:
            self.cal_year = int(self.var_year1.get())
            self.cal_month = int(self.var_month1.get())
        except ValueError:
            return
        self.render_calendar()

    def _on_ym2_selected(self, event=None):
        if self._syncing_ym:
            return
        try:
            self.cal2_year = int(self.var_year2.get())
            self.cal2_month = int(self.var_month2.get())
        except ValueError:
            return
        self.render_calendar()

    def _select_all_regions(self):
        for var in self.region_vars.values():
            var.set(True)
        self.render_calendar()

    def _clear_regions(self):
        for var in self.region_vars.values():
            var.set(False)
        self.render_calendar()

    def _prev_month(self):
        if self.cal_month == 1:
            self.cal_month = 12
            self.cal_year -= 1
        else:
            self.cal_month -= 1
        if self.dual_mode:
            if self.cal2_month == 1:
                self.cal2_month = 12
                self.cal2_year -= 1
            else:
                self.cal2_month -= 1
        else:
            self.cal2_year, self.cal2_month = next_year_month(self.cal_year, self.cal_month)
        self.render_calendar()

    def _next_month(self):
        if self.cal_month == 12:
            self.cal_month = 1
            self.cal_year += 1
        else:
            self.cal_month += 1
        if self.dual_mode:
            if self.cal2_month == 12:
                self.cal2_month = 1
                self.cal2_year += 1
            else:
                self.cal2_month += 1
        else:
            self.cal2_year, self.cal2_month = next_year_month(self.cal_year, self.cal_month)
        self.render_calendar()

    def _goto_today(self):
        today = datetime.date.today()
        self.cal_year = today.year
        self.cal_month = today.month
        self.cal2_year, self.cal2_month = next_year_month(today.year, today.month)
        self.selected_cal_date = today
        self._last_selected_cal_date = today
        self.render_calendar()

    def _toggle_dual_mode(self):
        self.dual_mode = not self.dual_mode
        if self.dual_mode:
            self.btn_dual.config(text="Single Calendar", bg=HEADER_BG, fg="#FFFFFF")
            self.cal2_year, self.cal2_month = next_year_month(self.cal_year, self.cal_month)
            self.dual_ym_frame.pack(side="left", after=self.cb_month1)
        else:
            self.btn_dual.config(text="Dual Calendar", bg="#E5E9F0", fg=TEXT_DARK)
            self.dual_ym_frame.pack_forget()
        self.render_calendar()

    def _jump_to_date(self):
        dt = parse_date_input(self.var_jump_date.get())
        if dt is None:
            messagebox.showerror(APP_TITLE, "Invalid date. Use YYYYMMDD or YYYY-MM-DD.")
            return
        self.cal_year = dt.year
        self.cal_month = dt.month
        self.cal2_year, self.cal2_month = next_year_month(dt.year, dt.month)
        self.selected_cal_date = dt
        self._last_selected_cal_date = dt
        self.render_calendar()

    def _toggle_custom_holiday(self, dt: datetime.date):
        if self.custom_store.get_tags(dt):
            self.custom_store.remove_date(dt)
        else:
            self.custom_store.add_custom_holiday(dt)
        self.selected_cal_date = dt
        self._last_selected_cal_date = dt
        self.render_calendar()

    def _add_custom_to_selected(self):
        dt = self.selected_cal_date or self._last_selected_cal_date
        if dt:
            self.custom_store.add_custom_holiday(dt)
            self.selected_cal_date = dt
            self.render_calendar()

    def _clear_custom_selected(self):
        dt = self.selected_cal_date or self._last_selected_cal_date
        if dt and self.custom_store.remove_date(dt):
            self.render_calendar()

    def _render_single_month_grid(self, parent, year: int, month: int, selected_codes: list, today: datetime.date, wrap_len: int, slot_id: int):
        card = tk.Frame(
            parent, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        card.pack(side="left", fill="both", expand=True)

        tk.Label(
            card,
            text=f"{calendar.month_name[month]} {year}",
            font=("Arial", 11, "bold"),
            bg="#E5E9F0",
            fg=HEADER_BG,
            pady=5,
        ).pack(fill="x")

        grid_frame = tk.Frame(card, bg=CARD_BG)
        grid_frame.pack(fill="both", expand=True, padx=4, pady=4)

        scale = self._compute_cal_scale()
        self._cal_font_scale = scale
        hdr_size = max(9, int(round(9 * scale)))
        day_size = max(10, int(round(10 * scale)))
        today_size = max(7, int(round(7 * scale)))
        short_size = max(8, int(round((8 if self.dual_mode else 9) * scale)))

        days_header = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
        for c, d_name in enumerate(days_header):
            grid_frame.columnconfigure(c, weight=1, uniform=f"col_{slot_id}")
            hdr_lbl = tk.Label(
                grid_frame,
                text=d_name,
                font=("Arial", hdr_size, "bold"),
                bg=HEADER_BG,
                fg="#FFFFFF",
                pady=5,
            )
            hdr_lbl.grid(row=0, column=c, sticky="nsew", padx=1, pady=1)
            self._calendar_header_labels.append(hdr_lbl)

        cal = calendar.Calendar(firstweekday=6)
        weeks = cal.monthdatescalendar(year, month)

        for r, week in enumerate(weeks, start=1):
            grid_frame.rowconfigure(r, weight=1, uniform=f"row_{slot_id}")
            for c, dt in enumerate(week):
                in_month = dt.month == month
                info = self.engine.evaluate_date(dt, selected_codes)
                cfg = STATUS_COLORS[info["status"]]

                bg_color = cfg["bg"] if in_month else "#F1F3F5"
                fg_color = cfg["fg"] if in_month else "#9AA5B1"
                default_border = cfg["border"] if in_month else "#D8DEE6"
                is_selected = dt == self.selected_cal_date
                is_today = dt == today and in_month

                cell = tk.Frame(
                    grid_frame,
                    bg=bg_color,
                    bd=0,
                    highlightthickness=2 if is_selected else 1,
                    highlightbackground=SELECTED_BORDER if is_selected else default_border,
                    cursor="hand2",
                )
                cell.grid(row=r, column=c, sticky="nsew", padx=2, pady=2)
                cell.grid_propagate(False)
                cell.columnconfigure(0, weight=1)
                cell.rowconfigure(0, weight=0)
                cell.rowconfigure(1, weight=1)

                self._calendar_cells.setdefault(dt, []).append(cell)
                self._calendar_cell_meta.setdefault(dt, []).append(default_border)

                top_cell = tk.Frame(cell, bg=bg_color)
                top_cell.grid(row=0, column=0, sticky="ew", padx=6, pady=(3, 0))

                day_lbl = tk.Label(
                    top_cell, text=str(dt.day), font=("Arial", day_size, "bold"),
                    bg=bg_color, fg=fg_color
                )
                day_lbl.pack(side="left")
                self._calendar_day_labels.append(day_lbl)

                if is_today:
                    today_lbl = tk.Label(
                        top_cell, text="TODAY", font=("Arial", today_size, "bold"),
                        bg=HEADER_BG, fg="#FFFFFF", padx=4, pady=0
                    )
                    today_lbl.pack(side="right")
                    self._calendar_today_labels.append(today_lbl)

                short_lbl = tk.Label(
                    cell,
                    text=info["short_label"] if in_month else "",
                    font=("Arial", short_size, "bold"),
                    bg=bg_color,
                    fg=fg_color,
                    anchor="center",
                    justify="center",
                    wraplength=wrap_len,
                )
                short_lbl.grid(row=1, column=0, sticky="nsew", padx=4)
                self._calendar_short_labels.append(short_lbl)

                for w in (cell, top_cell, day_lbl, short_lbl):
                    w.bind("<Button-1>", lambda e, d=dt: self._select_date(d))
                    w.bind("<Button-3>", lambda e, d=dt: self._toggle_custom_holiday(d))

                if in_month and (info["holiday_codes"] or info["has_custom"]):
                    self.lst_month_holidays.insert(
                        tk.END, f"{info['date_str']} ({info['weekday']})  {info['short_label']}"
                    )
                    self._month_holiday_dates.append(dt)

    def _compute_cal_scale(self) -> float:
        w = max(self.cal_container.winfo_width(), 1)
        h = max(self.cal_container.winfo_height(), 1)
        if w <= 1 or h <= 1:
            return self._cal_font_scale
        base_w = 1000.0 if self.dual_mode else 960.0
        base_h = 620.0
        ratio = min(w / base_w, h / base_h)
        return max(0.85, min(1.65, ratio))

    def _on_window_configure(self, event=None):
        if event is not None and event.widget is not self:
            return
        if self._resize_after_id is not None:
            self.after_cancel(self._resize_after_id)
        self._resize_after_id = self.after(60, self._apply_calendar_font_scale)

    def _apply_calendar_font_scale(self):
        self._resize_after_id = None
        new_scale = self._compute_cal_scale()
        if abs(new_scale - self._cal_font_scale) < 0.03:
            return
        self._cal_font_scale = new_scale

        hdr_size = max(9, int(round(9 * new_scale)))
        day_size = max(10, int(round(10 * new_scale)))
        today_size = max(7, int(round(7 * new_scale)))
        base_short = 8 if self.dual_mode else 9
        short_size = max(8, int(round(base_short * new_scale)))

        for lbl in self._calendar_header_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", hdr_size, "bold"))
        for lbl in self._calendar_day_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", day_size, "bold"))
        for lbl in self._calendar_today_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", today_size, "bold"))

        wrap_len = self._current_wrap_len()
        for lbl in self._calendar_short_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", short_size, "bold"), wraplength=wrap_len)

    def _current_wrap_len(self) -> int:
        w = self.cal_container.winfo_width()
        if w <= 1:
            return 65 if self.dual_mode else 120
        cols = 14 if self.dual_mode else 7
        cell_w = max(55, (w // cols) - 12)
        return cell_w

    def render_calendar(self):
        self._sync_ym_vars()
        for w in self.cal_container.winfo_children():
            w.destroy()
        self._calendar_cells.clear()
        self._calendar_cell_meta.clear()
        self._calendar_day_labels.clear()
        self._calendar_short_labels.clear()
        self._calendar_header_labels.clear()
        self._calendar_today_labels.clear()
        self._month_holiday_dates = []
        self.lst_month_holidays.delete(0, tk.END)

        selected_codes = self._get_selected_codes()
        self.lbl_active_regions.config(
            text=f"Active: {', '.join(selected_codes)}" if selected_codes else "Active: None"
        )

        today = datetime.date.today()
        months = [(self.cal_year, self.cal_month)]
        if self.dual_mode:
            months.append((self.cal2_year, self.cal2_month))
            self.lbl_month_list_title.config(text="Holidays (2 Months)")
        else:
            self.lbl_month_list_title.config(text="Monthly Holidays")

        wrap_len = 65 if self.dual_mode else 120
        for idx, (y, m) in enumerate(months):
            wrap = tk.Frame(self.cal_container, bg=APP_BG)
            wrap.pack(
                side="left",
                fill="both",
                expand=True,
                padx=(0, 8 if (self.dual_mode and idx == 0) else 0),
            )
            self._render_single_month_grid(wrap, y, m, selected_codes, today, wrap_len, idx)

        if self.lst_month_holidays.size() == 0:
            self.lst_month_holidays.insert(tk.END, "No holidays in selected period.")

        self._show_date_detail(self.selected_cal_date)

    def _set_date_highlight(self, dt: datetime.date, selected: bool):
        cells = self._calendar_cells.get(dt, [])
        borders = self._calendar_cell_meta.get(dt, [])
        for cell, default_border in zip(cells, borders):
            cell.configure(
                highlightthickness=2 if selected else 1,
                highlightbackground=SELECTED_BORDER if selected else default_border,
            )

    def _select_date(self, dt: datetime.date):
        if dt == self.selected_cal_date:
            return
        prev_dt = self.selected_cal_date
        self.selected_cal_date = dt
        if dt is not None:
            self._last_selected_cal_date = dt

        if prev_dt is not None:
            self._set_date_highlight(prev_dt, False)
        if dt is not None:
            self._set_date_highlight(dt, True)
        self._show_date_detail(dt)

    def _on_month_list_select(self, event=None):
        sel = self.lst_month_holidays.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self._month_holiday_dates):
            self._select_date(self._month_holiday_dates[idx])

    def _show_date_detail(self, dt: datetime.date):
        self.txt_detail.configure(state="normal")
        self.txt_detail.delete("1.0", tk.END)
        if dt is None:
            self.txt_detail.insert(
                "1.0",
                "No date selected.\n\nClick a date or press Tab to restore selection.",
            )
            self.txt_detail.configure(state="disabled")
            return

        selected_codes = self._get_selected_codes()
        info = self.engine.evaluate_date(dt, selected_codes)
        lines = [
            f"Date: {info['date_str']} ({dt.strftime('%A')})",
            f"Status: {info['status']}",
            "",
        ]
        if info["holiday_details"]:
            lines.append("Holidays:")
            for d_line in info["holiday_details"]:
                lines.append(f"  • {d_line}")
        elif info["is_weekend"]:
            lines.append("Weekend (Sat/Sun).")
        else:
            lines.append("No holiday flags for selected regions.")

        if info["custom_tags"]:
            lines.append("")
            lines.append("Custom Holidays:")
            for t in info["custom_tags"]:
                lines.append(f"  • {t}")

        self.txt_detail.insert("1.0", "\n".join(lines))
        self.txt_detail.configure(state="disabled")

    def _take_screenshot(self):
        if not PIL_AVAILABLE or ImageGrab is None:
            messagebox.showwarning(
                APP_TITLE,
                "Screenshot requires Pillow (PIL).\nInstall with: pip install pillow",
            )
            return

        mode_tag = "Dual" if self.dual_mode else "Single"
        default_name = f"Holiday_{mode_tag}_{self.cal_year}{self.cal_month:02d}.png"
        filepath = filedialog.asksaveasfilename(
            title="Save Calendar Screenshot",
            initialfile=default_name,
            defaultextension=".png",
            filetypes=[("PNG Image", "*.png")],
        )
        if not filepath:
            return

        self.update_idletasks()
        x = self.capture_area.winfo_rootx()
        y = self.capture_area.winfo_rooty()
        w = self.capture_area.winfo_width()
        h = self.capture_area.winfo_height()
        try:
            img = ImageGrab.grab(bbox=(x, y, x + w, y + h))
            img.save(filepath)
            messagebox.showinfo(APP_TITLE, f"Screenshot saved:\n{filepath}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Screenshot failed:\n{exc}")

    def _export_excel(self):
        suffix = "_Dual" if self.dual_mode else ""
        default_name = f"Holiday Calendar {self.cal_year}{self.cal_month:02d}{suffix}.xlsx"
        filepath = filedialog.asksaveasfilename(
            title="Export Holiday Calendar",
            initialfile=default_name,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not filepath:
            return
        try:
            export_calendar_to_excel(
                filepath,
                self.engine,
                self.cal_year,
                self.cal_month,
                self._get_selected_codes(),
                dual_mode=self.dual_mode,
                year2=self.cal2_year,
                month2=self.cal2_month,
            )
            messagebox.showinfo(APP_TITLE, f"Excel exported:\n{filepath}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Export failed:\n{exc}")


if __name__ == "__main__":
    app = GlobalHolidayCheckerApp()
    app.mainloop()
