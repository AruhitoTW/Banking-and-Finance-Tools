import calendar
import datetime
import json
import os
import re
import sys
import uuid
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


# =============================================================================
# Configuration & Constants
# =============================================================================
APP_TITLE = "Money Market Desk"
SUBTITLE_TEXT = "Date Verification & Deal Blotter"
COPYRIGHT_TEXT = "© 2027 Otihura. All rights reserved."
WATERMARK_TEXT = "© 2027 Otihura. All rights reserved."
DISCLAIMER_TEXT = (
    "Auxiliary banking date-check tool only; not an officially verified "
    "currency settlement calendar."
)

LOCATIONS = [
    "Japan",
    "Taiwan",
    "United States",
    "Hong Kong",
    "Singapore",
    "China",
    "United Kingdom",
    "Germany",
    "France",
    "Switzerland",
    "Australia",
    "Canada",
    "New Zealand",
    "South Korea",
]

LOCATION_TO_COUNTRY = {
    "Japan": "JP",
    "Taiwan": "TW",
    "United States": "US",
    "Hong Kong": "HK",
    "Singapore": "SG",
    "China": "CN",
    "United Kingdom": "GB",
    "Germany": "DE",
    "France": "FR",
    "Switzerland": "CH",
    "Australia": "AU",
    "Canada": "CA",
    "New Zealand": "NZ",
    "South Korea": "KR",
}

CURRENCIES = [
    "USD",
    "JPY",
    "EUR",
    "GBP",
    "AUD",
    "CAD",
    "CHF",
    "SGD",
    "HKD",
    "TWD",
    "CNY",
    "NZD",
    "KRW",
]

CURRENCY_TO_HOLIDAY_CODE = {
    "USD": ("country", "US"),
    "JPY": ("country", "JP"),
    "EUR": ("financial", "ECB"),
    "GBP": ("country", "GB"),
    "AUD": ("country", "AU"),
    "CAD": ("country", "CA"),
    "CHF": ("country", "CH"),
    "SGD": ("country", "SG"),
    "HKD": ("country", "HK"),
    "TWD": ("country", "TW"),
    "CNY": ("country", "CN"),
    "NZD": ("country", "NZ"),
    "KRW": ("country", "KR"),
}

OVERLAY_REGIONS = [
    ("JP", "Japan", "country", "JP"),
    ("TW", "Taiwan", "country", "TW"),
    ("US", "United States", "country", "US"),
    ("HK", "Hong Kong", "country", "HK"),
    ("SG", "Singapore", "country", "SG"),
    ("CN", "China", "country", "CN"),
    ("KR", "South Korea", "country", "KR"),
    ("GB", "United Kingdom", "country", "GB"),
    ("DE", "Germany", "country", "DE"),
    ("FR", "France", "country", "FR"),
    ("CH", "Switzerland", "country", "CH"),
    ("AU", "Australia", "country", "AU"),
    ("CA", "Canada", "country", "CA"),
    ("NZ", "New Zealand", "country", "NZ"),
    ("EUR", "EUR", "financial", "ECB"),
]
OVERLAY_REGION_MAP = {code: (label, kind, hcode) for code, label, kind, hcode in OVERLAY_REGIONS}

ACT_365_CURRENCIES = {"GBP", "HKD", "SGD", "TWD", "AUD", "NZD", "CAD", "KRW"}
DAY_COUNT_CONVENTIONS = ["Auto (Market)", "ACT/360", "ACT/365", "ACT/365.25", "30/360"]

VALUE_DATE_CONVENTIONS = ["T+0", "T+1", "T+2"]
DEAL_TYPES = ["New Borrow", "Rollover", "New Placement"]
DEAL_TYPE_CODES = {
    "New Borrow": "NB",
    "Rollover": "RO",
    "New Placement": "NP",
}
DEAL_STATUSES = ["Pending", "Live", "Matured", "Rolled Over"]

LEGACY_STATUS_MAP = {
    "未執行": "Pending",
    "執行中": "Live",
    "已執行": "Matured",
}

STATUS_COLORS = {
    "Our Desk Closed": {
        "bg": "#FDEBD0",
        "accent": "#E67E22",
        "fg": "#873600",
        "border": "#E67E22",
    },
    "Counterparty Desk Closed": {
        "bg": "#D6EAF8",
        "accent": "#2980B9",
        "fg": "#1B4F72",
        "border": "#2980B9",
    },
    "Both Desks Closed": {
        "bg": "#E5E7EB",
        "accent": "#6B7280",
        "fg": "#374151",
        "border": "#6B7280",
    },
    "Settlement Restriction Alert": {
        "bg": "#FADBD8",
        "accent": "#C0392B",
        "fg": "#78281F",
        "border": "#C0392B",
    },
    "No Holiday Flag": {
        "bg": "#D4EFDF",
        "accent": "#27AE60",
        "fg": "#145A32",
        "border": "#27AE60",
    },
    "Custom Holiday": {
        "bg": "#EBDEF0",
        "accent": "#8E44AD",
        "fg": "#4A235A",
        "border": "#8E44AD",
    },
}

DRAG_TAGS = [
    ("Our Desk Holiday", "Our Desk Closed"),
    ("Counterparty Holiday", "Counterparty Desk Closed"),
    ("Both Desks Holiday", "Both Desks Closed"),
    ("Currency Holiday", "Settlement Restriction Alert"),
    ("Custom Holiday", "Custom Holiday"),
]

HEADER_BG = "#1B365D"
ACCENT_GOLD = "#C59B27"
APP_BG = "#F2F4F7"
CARD_BG = "#FFFFFF"
BORDER_COLOR = "#D0D7DE"
TEXT_DARK = "#1F2937"
TEXT_MUTED = "#5C6B7A"
WATERMARK_COLOR = "#B8C2CC"
SELECTED_BORDER = "#1B365D"

DUE_SOON_BG = "#FFF3CD"
DUE_SOON_FG = "#7D5A00"
OVERDUE_BG = "#FADBD8"
OVERDUE_FG = "#78281F"
DONE_BG = "#E8F5E9"
DONE_FG = "#1B5E20"

MAT_BADGE_BG = "#FDE68A"
MAT_BADGE_FG = "#78350F"
T2_BADGE_BG = "#BAE6FD"
T2_BADGE_FG = "#0C4A6E"


# =============================================================================
# Local Storage Helpers (%LOCALAPPDATA%\Downloads)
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
    return os.path.join(get_local_downloads_dir(), "money_market_custom_holidays.json")


def get_deal_log_path() -> str:
    return os.path.join(get_local_downloads_dir(), "money_market_deal_log.json")


# =============================================================================
# Amount Shorthand, Accounting Format & Interest Calculation Helpers
# =============================================================================
SHORTHAND_PATTERN = re.compile(r"^\s*([+-]?\d+(?:,\d{3})*(?:\.\d+)?|\d*\.\d+)\s*([kKmMbB])?\s*$")


def parse_amount_input(raw_text: str):
    text = str(raw_text or "").strip()
    if not text:
        return None
    is_neg = False
    if text.startswith("(") and text.endswith(")"):
        is_neg = True
        text = text[1:-1].strip()
    m = SHORTHAND_PATTERN.match(text)
    if not m:
        return None
    num_str, suffix = m.group(1), m.group(2)
    try:
        val = float(num_str.replace(",", ""))
    except ValueError:
        return None
    if suffix:
        s = suffix.lower()
        if s == "k":
            val *= 1_000
        elif s == "m":
            val *= 1_000_000
        elif s == "b":
            val *= 1_000_000_000
    return -val if is_neg else val


def parse_number(raw_text: str):
    text = str(raw_text or "").strip().replace("%", "")
    if not text:
        return None
    amt = parse_amount_input(text)
    if amt is not None:
        return amt
    try:
        return float(text.replace(",", ""))
    except ValueError:
        return None


def format_accounting(val, decimals: int = 2) -> str:
    if val is None:
        return ""
    if abs(val) < 1e-12:
        return "0.00" if decimals > 0 else "0"
    if val < 0:
        return f"({abs(val):,.{decimals}f})"
    return f"{val:,.{decimals}f}"


def format_amount_display(raw_text: str) -> str:
    val = parse_amount_input(raw_text)
    if val is None:
        return str(raw_text or "").strip()
    if abs(val - round(val)) < 1e-9:
        return format_accounting(val, decimals=0)
    return format_accounting(val, decimals=2)


def format_rate_display(raw_text: str) -> str:
    val = parse_number(raw_text)
    if val is None:
        return str(raw_text or "").strip()
    return f"{val:.4f}%"


def format_interest_display(raw_text: str) -> str:
    val = parse_number(raw_text)
    if val is None:
        return str(raw_text or "").strip()
    return format_accounting(val, decimals=2)


def get_market_day_count(currency: str) -> str:
    return "ACT/365" if currency in ACT_365_CURRENCIES else "ACT/360"


def calc_30_360_days(d1: datetime.date, d2: datetime.date) -> int:
    day1 = min(d1.day, 30)
    day2 = 30 if (d2.day == 31 and day1 == 30) else min(d2.day, 30)
    return (d2.year - d1.year) * 360 + (d2.month - d1.month) * 30 + (day2 - day1)


def compute_interest_details(
    amount_val: float,
    rate_pct: float,
    value_date: datetime.date,
    maturity_date: datetime.date,
    currency: str,
    convention: str = "Auto (Market)",
    custom_days: int = None,
):
    if amount_val is None or rate_pct is None:
        return None
    conv_used = get_market_day_count(currency) if convention == "Auto (Market)" else convention
    if custom_days is not None:
        days = custom_days
    else:
        if value_date is None or maturity_date is None:
            return None
        if conv_used == "30/360":
            days = calc_30_360_days(value_date, maturity_date)
        else:
            days = (maturity_date - value_date).days
    if days <= 0:
        return None
    if conv_used == "ACT/365":
        basis = 365.0
    elif conv_used == "ACT/365.25":
        basis = 365.25
    else:
        basis = 360.0
    interest = round(amount_val * (rate_pct / 100.0) * (days / basis), 2)
    return {
        "interest": interest,
        "days": days,
        "basis": basis,
        "convention_used": conv_used,
    }


def normalize_status(raw_status: str) -> str:
    s = str(raw_status or "").strip()
    if s in LEGACY_STATUS_MAP:
        return LEGACY_STATUS_MAP[s]
    if s in DEAL_STATUSES:
        return s
    return "Pending"


# =============================================================================
# Persistence Stores
# =============================================================================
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
                    self.data = {k: list(v) for k, v in loaded.items() if isinstance(v, list)}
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

    def add_tag(self, dt: datetime.date, tag: str):
        key = dt.strftime("%Y-%m-%d")
        tags = self.data.setdefault(key, [])
        if tag not in tags:
            tags.append(tag)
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


class DealLogStore:
    def __init__(self, filepath: str = None):
        self.filepath = filepath or get_deal_log_path()
        self.records = []
        self.load()

    def load(self):
        if os.path.exists(self.filepath):
            try:
                with open(self.filepath, "r", encoding="utf-8") as f:
                    loaded = json.load(f)
                if isinstance(loaded, list):
                    self.records = [r for r in loaded if isinstance(r, dict)]
            except Exception:
                self.records = []

    def save(self):
        try:
            parent = os.path.dirname(self.filepath)
            if parent:
                os.makedirs(parent, exist_ok=True)
            with open(self.filepath, "w", encoding="utf-8") as f:
                json.dump(self.records, f, indent=2, ensure_ascii=False)
        except Exception as exc:
            print(f"Warning: could not save deal log: {exc}", file=sys.stderr)

    def generate_deal_no(
        self,
        deal_type: str = "New Borrow",
        currency: str = "JPY",
        trade_date_str: str = "",
    ) -> str:
        type_code = DEAL_TYPE_CODES.get(deal_type, "XX")
        ccy_code = (currency or "XXX").strip().upper()
        compact = (trade_date_str or "").replace("-", "").strip()
        if len(compact) == 8 and compact.isdigit():
            yymmdd = compact[2:]
        elif len(compact) == 6 and compact.isdigit():
            yymmdd = compact
        else:
            yymmdd = datetime.date.today().strftime("%y%m%d")
        prefix = f"MM{type_code}{ccy_code}{yymmdd}N"
        max_seq = 0
        for rec in self.records:
            dno = str(rec.get("deal_no", ""))
            if dno.startswith(prefix):
                tail = dno[len(prefix):]
                if tail.isdigit():
                    max_seq = max(max_seq, int(tail))
        return f"{prefix}{max_seq + 1:04d}"

    def add_record(self, record: dict) -> dict:
        deal_no = str(record.get("deal_no", "")).strip()
        if not deal_no:
            deal_no = self.generate_deal_no(
                deal_type=record.get("deal_type", "New Borrow"),
                currency=record.get("currency", "JPY"),
                trade_date_str=record.get("trade_date", ""),
            )
        entry = {
            "id": record.get("id") or str(uuid.uuid4())[:8],
            "saved_at": record.get("saved_at")
            or datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
            "deal_no": deal_no,
            "currency": record.get("currency", ""),
            "deal_type": record.get("deal_type", "").strip(),
            "our_loc": record.get("our_loc", ""),
            "cp_loc": record.get("cp_loc", ""),
            "convention": record.get("convention", ""),
            "trade_date": record.get("trade_date", ""),
            "value_date": record.get("value_date", ""),
            "maturity_date": record.get("maturity_date", ""),
            "amount": str(record.get("amount", "")).strip(),
            "rate": str(record.get("rate", "")).strip(),
            "interest": str(record.get("interest", "")).strip(),
            "day_count": record.get("day_count", "Auto (Market)"),
            "custom_days": record.get("custom_days", ""),
            "status": normalize_status(record.get("status", "Pending")),
            "remarks": str(record.get("remarks", "")).strip(),
            "next_trade_date_t2": record.get("next_trade_date_t2", ""),
        }
        self.records.append(entry)
        self.save()
        return entry

    def find_by_deal_no(self, deal_no: str, exclude_id: str = None):
        target = str(deal_no or "").strip().upper()
        if not target:
            return None
        for r in self.records:
            if exclude_id and r.get("id") == exclude_id:
                continue
            if str(r.get("deal_no", "")).strip().upper() == target:
                return r
        return None

    def update_record(self, record_id: str, record: dict):
        for idx, existing in enumerate(self.records):
            if existing.get("id") == record_id:
                deal_no = str(record.get("deal_no", "")).strip()
                if not deal_no:
                    deal_no = existing.get("deal_no") or self.generate_deal_no(
                        deal_type=record.get("deal_type", "New Borrow"),
                        currency=record.get("currency", "JPY"),
                        trade_date_str=record.get("trade_date", ""),
                    )
                updated = {
                    "id": record_id,
                    "saved_at": existing.get("saved_at")
                    or datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "updated_at": datetime.datetime.now().strftime("%Y-%m-%d %H:%M:%S"),
                    "deal_no": deal_no,
                    "currency": record.get("currency", ""),
                    "deal_type": record.get("deal_type", "").strip(),
                    "our_loc": record.get("our_loc", ""),
                    "cp_loc": record.get("cp_loc", ""),
                    "convention": record.get("convention", ""),
                    "trade_date": record.get("trade_date", ""),
                    "value_date": record.get("value_date", ""),
                    "maturity_date": record.get("maturity_date", ""),
                    "amount": str(record.get("amount", "")).strip(),
                    "rate": str(record.get("rate", "")).strip(),
                    "interest": str(record.get("interest", "")).strip(),
                    "day_count": record.get("day_count", "Auto (Market)"),
                    "custom_days": record.get("custom_days", ""),
                    "status": normalize_status(record.get("status", "Pending")),
                    "remarks": str(record.get("remarks", "")).strip(),
                    "next_trade_date_t2": record.get("next_trade_date_t2", ""),
                }
                self.records[idx] = updated
                self.save()
                return updated
        return None

    def update_status(self, record_id: str, new_status: str) -> bool:
        norm = normalize_status(new_status)
        for r in self.records:
            if r.get("id") == record_id:
                r["status"] = norm
                self.save()
                return True
        return False

    def delete_record(self, record_id: str) -> bool:
        before = len(self.records)
        self.records = [r for r in self.records if r.get("id") != record_id]
        if len(self.records) != before:
            self.save()
            return True
        return False

    def get_record(self, record_id: str):
        for r in self.records:
            if r.get("id") == record_id:
                return r
        return None

    def list_sorted(self) -> list:
        def sort_key(rec):
            status = normalize_status(rec.get("status", "Pending"))
            is_closed = 1 if status in ("Matured", "Rolled Over") else 0
            t2 = rec.get("next_trade_date_t2") or rec.get("maturity_t2") or ""
            saved = rec.get("saved_at") or ""
            return (is_closed, 0 if t2 else 1, t2 or "9999-99-99", saved)

        return sorted(self.records, key=sort_key)


# =============================================================================
# Financial Holiday & Date Calculation Engine (ECB TARGET2 for EUR)
# =============================================================================
class HolidayEngine:
    def __init__(self, custom_store: CustomHolidayStore):
        self.custom_store = custom_store
        self._cache = {}
        self.last_load_error = HOLIDAYS_IMPORT_ERROR

    def _get_holidays_by_spec(self, kind: str, code: str, year: int):
        key = (kind, code, year)
        if key not in self._cache:
            if holidays is None:
                self._cache[key] = {}
            else:
                loaded = {}
                try:
                    if kind == "financial":
                        loaded = holidays.financial_holidays(code, years=year)
                    else:
                        loaded = holidays.country_holidays(code, years=year)
                except Exception as exc1:
                    try:
                        if kind == "financial":
                            loaded = holidays.country_holidays("DE", years=year)
                        else:
                            loaded = holidays.financial_holidays(code, years=year)
                    except Exception as exc2:
                        try:
                            loaded = holidays.CountryHoliday(code, years=year)
                        except Exception as exc3:
                            self.last_load_error = f"{kind}:{code}/{year}: {exc1} | {exc2} | {exc3}"
                            loaded = {}
                self._cache[key] = loaded
        return self._cache[key]

    @staticmethod
    def is_japan_bank_holiday(dt: datetime.date) -> bool:
        return (dt.month == 12 and dt.day == 31) or (
            dt.month == 1 and dt.day in (1, 2, 3)
        )

    def _holiday_names_for_spec(self, kind: str, code: str, dt: datetime.date, is_jp: bool = False) -> list:
        names = []
        cal = self._get_holidays_by_spec(kind, code, dt.year)
        if dt in cal:
            raw = cal.get(dt)
            if raw:
                names.append(str(raw))
        if is_jp and self.is_japan_bank_holiday(dt):
            jp_label = "Japan Bank Holiday (Dec 31 - Jan 3)"
            if jp_label not in names:
                names.append(jp_label)
        return names

    def get_overlay_holiday_codes(self, dt: datetime.date, selected_codes: list) -> list:
        hits = []
        for code in selected_codes:
            if code not in OVERLAY_REGION_MAP:
                continue
            _, kind, hcode = OVERLAY_REGION_MAP[code]
            names = self._holiday_names_for_spec(kind, hcode, dt, is_jp=(code == "JP"))
            if names:
                hits.append(code)
        return hits

    def evaluate_date(
        self,
        dt: datetime.date,
        our_loc: str,
        cp_loc: str,
        currency: str,
    ) -> dict:
        is_weekend = dt.weekday() >= 5
        our_code = LOCATION_TO_COUNTRY[our_loc]
        cp_code = LOCATION_TO_COUNTRY[cp_loc]
        ccy_kind, ccy_code = CURRENCY_TO_HOLIDAY_CODE[currency]

        our_reasons = []
        cp_reasons = []
        ccy_reasons = []
        custom_reasons = []

        if is_weekend:
            day_name = dt.strftime("%A")
            our_reasons.append(f"Weekend ({day_name})")
            cp_reasons.append(f"Weekend ({day_name})")
            ccy_reasons.append(f"Weekend ({day_name})")

        for name in self._holiday_names_for_spec("country", our_code, dt, is_jp=(our_code == "JP")):
            our_reasons.append(f"{our_loc}: {name}")

        for name in self._holiday_names_for_spec("country", cp_code, dt, is_jp=(cp_code == "JP")):
            cp_reasons.append(f"{cp_loc}: {name}")

        ccy_label = "ECB TARGET2" if currency == "EUR" else currency
        for name in self._holiday_names_for_spec(ccy_kind, ccy_code, dt, is_jp=(ccy_code == "JP")):
            ccy_reasons.append(f"{ccy_label}: {name}")

        manual_tags = self.custom_store.get_tags(dt)
        for tag in manual_tags:
            if tag == "Our Desk Holiday":
                our_reasons.append("Manual: Our Desk Holiday")
            elif tag == "Counterparty Holiday":
                cp_reasons.append("Manual: Counterparty Holiday")
            elif tag == "Both Desks Holiday":
                our_reasons.append("Manual: Both Desks Holiday")
                cp_reasons.append("Manual: Both Desks Holiday")
            elif tag == "Currency Holiday":
                ccy_reasons.append(f"Manual: {currency} Currency Holiday")
            elif tag == "Custom Holiday":
                custom_reasons.append("Manual: Custom Holiday")

        our_closed = len(our_reasons) > 0
        cp_closed = len(cp_reasons) > 0
        ccy_restricted = len(ccy_reasons) > 0
        has_custom = len(custom_reasons) > 0

        if "Custom Holiday" in manual_tags and not is_weekend:
            status_category = "Custom Holiday"
            short_label = "Custom Hol"
        elif ccy_restricted and not is_weekend:
            status_category = "Settlement Restriction Alert"
            short_label = "CCY Alert"
        elif our_closed and cp_closed:
            status_category = "Both Desks Closed"
            has_non_weekend = (
                len(our_reasons) > 1 or len(cp_reasons) > 1 or len(ccy_reasons) > 1
            )
            short_label = "Weekend" if (is_weekend and not has_non_weekend) else "Both Closed"
        elif our_closed:
            status_category = "Our Desk Closed"
            short_label = "Our Closed"
        elif cp_closed:
            status_category = "Counterparty Desk Closed"
            short_label = "CP Closed"
        elif has_custom:
            status_category = "Custom Holiday"
            short_label = "Custom Hol"
        else:
            status_category = "No Holiday Flag"
            short_label = "Open"

        our_status = "Closed" if our_closed else "Open"
        cp_status = "Closed" if cp_closed else "Open"
        ccy_status = "Settlement Restriction Alert" if ccy_restricted else "No Holiday Flag (Unverified)"
        is_common_business_day = not (our_closed or cp_closed or ccy_restricted or has_custom)

        risk_parts = []
        if our_closed and cp_closed:
            risk_parts.append("Both Desks Closed")
        elif our_closed:
            risk_parts.append("Our Desk Closed")
        elif cp_closed:
            risk_parts.append("Counterparty Desk Closed")
        if ccy_restricted:
            risk_parts.append(f"{currency} Settlement Restriction Alert")
        if has_custom:
            risk_parts.append("Custom Holiday Flag")

        risk_summary = (
            "No Holiday Flag Detected (Unverified Settlement Calendar)"
            if not risk_parts
            else " | ".join(risk_parts)
        )

        all_reasons = []
        if our_reasons:
            all_reasons.append("Our Desk: " + "; ".join(our_reasons))
        if cp_reasons:
            all_reasons.append("Counterparty: " + "; ".join(cp_reasons))
        if ccy_reasons:
            all_reasons.append("Currency: " + "; ".join(ccy_reasons))
        if custom_reasons:
            all_reasons.append("Custom: " + "; ".join(custom_reasons))

        return {
            "date": dt,
            "date_str": dt.strftime("%Y-%m-%d"),
            "weekday": dt.strftime("%a"),
            "is_weekend": is_weekend,
            "our_closed": our_closed,
            "cp_closed": cp_closed,
            "ccy_restricted": ccy_restricted,
            "has_custom": has_custom,
            "is_common_business_day": is_common_business_day,
            "our_status": our_status,
            "cp_status": cp_status,
            "ccy_status": ccy_status,
            "status_category": status_category,
            "short_label": short_label,
            "risk_summary": risk_summary,
            "our_reasons": our_reasons,
            "cp_reasons": cp_reasons,
            "ccy_reasons": ccy_reasons,
            "custom_reasons": custom_reasons,
            "detail_text": "\n".join(all_reasons) if all_reasons else "No holiday flags recorded.",
            "manual_tags": manual_tags,
        }

    def calculate_value_date(self, trade_date, convention, our_loc, cp_loc, currency):
        offset = int(convention.replace("T+", ""))
        current = trade_date
        if offset == 0:
            while not self.evaluate_date(current, our_loc, cp_loc, currency)["is_common_business_day"]:
                current += datetime.timedelta(days=1)
            return current
        added = 0
        while added < offset:
            current += datetime.timedelta(days=1)
            if self.evaluate_date(current, our_loc, cp_loc, currency)["is_common_business_day"]:
                added += 1
        return current

    def calculate_maturity_t_minus_2(self, maturity_date, our_loc, cp_loc, currency):
        current = maturity_date
        subtracted = 0
        while subtracted < 2:
            current -= datetime.timedelta(days=1)
            if self.evaluate_date(current, our_loc, cp_loc, currency)["is_common_business_day"]:
                subtracted += 1
        return current


def parse_date_input(raw_text: str):
    text = str(raw_text or "").strip()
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


# =============================================================================
# Excel Exporters
# =============================================================================
def export_review_to_excel(filepath, deal_params, check_rows, engine, cal_year, cal_month):
    if openpyxl is None:
        raise RuntimeError("openpyxl is not installed.")

    wb = openpyxl.Workbook()
    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    sub_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Arial", size=13, bold=True, color="1B365D")
    bold_font = Font(name="Arial", size=10, bold=True, color="1F2937")
    regular_font = Font(name="Arial", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    ws1 = wb.active
    ws1.title = "Date Checks"
    ws1["A1"] = f"{APP_TITLE} - Deal Date & Holiday Review"
    ws1["A1"].font = title_font
    ws1["A2"] = f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {COPYRIGHT_TEXT}"
    ws1["A2"].font = Font(name="Arial", size=9, italic=True, color="5C6B7A")

    params_list = [
        ("Our Booking Location", deal_params["our_loc"]),
        ("Counterparty Location", deal_params["cp_loc"]),
        ("Money Market Currency", deal_params["currency"]),
        ("Value Date Convention", deal_params["convention"]),
        ("Trade Date", deal_params["trade_date"]),
        ("Maturity Date", deal_params["maturity_date"] or "Not Provided"),
    ]
    ws1["A4"] = "Deal Parameters"
    ws1["A4"].font = bold_font
    ws1["A4"].fill = sub_fill
    ws1["B4"].fill = sub_fill
    for idx, (label, val) in enumerate(params_list, start=5):
        c1 = ws1.cell(row=idx, column=1, value=label)
        c2 = ws1.cell(row=idx, column=2, value=val)
        c1.font = bold_font
        c2.font = regular_font
        c1.border = thin_border
        c2.border = thin_border

    start_row = 13
    headers = [
        "Date Type", "Date", "Day", "Our Desk Status", "Counterparty Status",
        "Currency Status", "Status Category", "Risk Assessment", "Holiday Details",
    ]
    for col_idx, h in enumerate(headers, start=1):
        cell = ws1.cell(row=start_row, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    for r_idx, row in enumerate(check_rows, start=start_row + 1):
        cat = row["status_category"]
        bg_hex = STATUS_COLORS.get(cat, {}).get("bg", "#FFFFFF").replace("#", "")
        row_fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        values = [
            row["label"], row["date_str"], row["weekday"], row["our_status"],
            row["cp_status"], row["ccy_status"], cat, row["risk_summary"],
            row["detail_text"].replace("\n", " | "),
        ]
        for c_idx, val in enumerate(values, start=1):
            cell = ws1.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_font
            cell.fill = row_fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    ws2 = wb.create_sheet(title="Daily Calendar")
    ws2["A1"] = f"Daily Holiday Calendar - {calendar.month_name[cal_month]} {cal_year}"
    ws2["A1"].font = title_font
    cal_headers = [
        "Date", "Day", "Status Category", "Our Desk Status", "Our Desk Reason",
        "Counterparty Status", "Counterparty Reason", "Currency Status", "Currency Reason", "Custom Holiday",
    ]
    for col_idx, h in enumerate(cal_headers, start=1):
        cell = ws2.cell(row=3, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border

    _, num_days = calendar.monthrange(cal_year, cal_month)
    for day in range(1, num_days + 1):
        dt = datetime.date(cal_year, cal_month, day)
        info = engine.evaluate_date(dt, deal_params["our_loc"], deal_params["cp_loc"], deal_params["currency"])
        r_idx = 3 + day
        cat = info["status_category"]
        bg_hex = STATUS_COLORS.get(cat, {}).get("bg", "#FFFFFF").replace("#", "")
        row_fill = PatternFill(start_color=bg_hex, end_color=bg_hex, fill_type="solid")
        vals = [
            info["date_str"], info["weekday"], cat,
            info["our_status"], "; ".join(info["our_reasons"]) or "-",
            info["cp_status"], "; ".join(info["cp_reasons"]) or "-",
            info["ccy_status"], "; ".join(info["ccy_reasons"]) or "-",
            "; ".join(info["custom_reasons"]) or "-",
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws2.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_font
            cell.fill = row_fill
            cell.border = thin_border
            cell.alignment = Alignment(vertical="center", wrap_text=True)

    ws3 = wb.create_sheet(title="Notes")
    ws3["A1"] = "Notes, Methodology & Copyright"
    ws3["A1"].font = title_font
    notes_rows = [
        ("Tool Name", APP_TITLE),
        ("Copyright", COPYRIGHT_TEXT),
        ("Disclaimer", DISCLAIMER_TEXT),
        ("Holiday Data Source", "Offline python-holidays + Japan Bank Holiday Rule (Dec 31 - Jan 3) + ECB TARGET2 (EUR) + Local Custom Holidays."),
        ("EUR Calendar Rule", "EUR uses ECB TARGET2 financial holiday calendar (with DE fallback if unavailable)."),
        ("Maturity T-2 Definition", "Two common business days prior to Maturity Date (operational reminder / rollover trigger)."),
    ]
    for idx, (k, v) in enumerate(notes_rows, start=3):
        c1 = ws3.cell(row=idx, column=1, value=k)
        c2 = ws3.cell(row=idx, column=2, value=v)
        c1.font = bold_font
        c2.font = regular_font
        c1.fill = sub_fill
        c1.border = thin_border
        c2.border = thin_border
        c2.alignment = Alignment(wrap_text=True)

    for ws in (ws1, ws2, ws3):
        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                val = str(cell.value or "")
                max_len = max(max_len, min(len(val), 48))
            ws.column_dimensions[col_letter].width = max(max_len + 4, 14)

    wb.save(filepath)


def export_deal_log_to_excel(filepath, records):
    if openpyxl is None:
        raise RuntimeError("openpyxl is not installed.")

    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Deal Log"

    header_fill = PatternFill(start_color="1B365D", end_color="1B365D", fill_type="solid")
    due_soon_fill = PatternFill(start_color=DUE_SOON_BG.replace("#", ""), end_color=DUE_SOON_BG.replace("#", ""), fill_type="solid")
    overdue_fill = PatternFill(start_color=OVERDUE_BG.replace("#", ""), end_color=OVERDUE_BG.replace("#", ""), fill_type="solid")
    done_fill = PatternFill(start_color=DONE_BG.replace("#", ""), end_color=DONE_BG.replace("#", ""), fill_type="solid")
    header_font = Font(name="Arial", size=10, bold=True, color="FFFFFF")
    title_font = Font(name="Arial", size=13, bold=True, color="1B365D")
    regular_font = Font(name="Arial", size=10, color="1F2937")
    thin_border = Border(
        left=Side(style="thin", color="CCCCCC"),
        right=Side(style="thin", color="CCCCCC"),
        top=Side(style="thin", color="CCCCCC"),
        bottom=Side(style="thin", color="CCCCCC"),
    )

    ws["A1"] = f"{APP_TITLE} - Deal Blotter / Log"
    ws["A1"].font = title_font
    ws["A2"] = f"Generated: {datetime.datetime.now().strftime('%Y-%m-%d %H:%M:%S')} | {COPYRIGHT_TEXT} | {DISCLAIMER_TEXT}"
    ws["A2"].font = Font(name="Arial", size=9, italic=True, color="5C6B7A")

    headers = [
        "Deal No.", "CCY", "Deal Type", "Trade Date", "Value Date", "Maturity Date",
        "Amount", "Rate (%)", "Interest", "Status", "Remarks", "Next Trade Date (T-2)",
    ]
    header_row = 4
    for col_idx, h in enumerate(headers, start=1):
        cell = ws.cell(row=header_row, column=col_idx, value=h)
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
        cell.border = thin_border
    ws.row_dimensions[header_row].height = 24

    today = datetime.date.today()
    accounting_fmt = '_(* #,##0.00_);_(* (#,##0.00);_(* "-"??_);_(@_)'

    for r_idx, rec in enumerate(records, start=header_row + 1):
        status = normalize_status(rec.get("status", "Pending"))
        t2_str = rec.get("next_trade_date_t2") or rec.get("maturity_t2") or ""
        t2_dt = parse_date_input(t2_str)

        row_fill = None
        if status in ("Matured", "Rolled Over"):
            row_fill = done_fill
        elif t2_dt is not None:
            delta = (t2_dt - today).days
            if delta < 0:
                row_fill = overdue_fill
            elif delta <= 5:
                row_fill = due_soon_fill

        amt_num = parse_amount_input(rec.get("amount", ""))
        rate_num = parse_number(rec.get("rate", ""))
        int_num = parse_number(rec.get("interest", ""))
        remarks_text = rec.get("remarks") or rec.get("note") or rec.get("counterparty_note") or "-"

        vals = [
            rec.get("deal_no") or rec.get("id", ""),
            rec.get("currency", ""),
            rec.get("deal_type") or rec.get("direction", "") or "-",
            rec.get("trade_date", ""),
            rec.get("value_date", ""),
            rec.get("maturity_date", "") or "-",
            amt_num if amt_num is not None else (rec.get("amount", "") or "-"),
            (rate_num / 100.0) if rate_num is not None else (rec.get("rate", "") or "-"),
            int_num if int_num is not None else (rec.get("interest", "") or "-"),
            status,
            remarks_text,
            t2_str or "-",
        ]
        for c_idx, val in enumerate(vals, start=1):
            cell = ws.cell(row=r_idx, column=c_idx, value=val)
            cell.font = regular_font
            if row_fill:
                cell.fill = row_fill
            cell.border = thin_border
            if c_idx in (7, 9) and isinstance(val, (int, float)):
                cell.number_format = accounting_fmt
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx == 8 and isinstance(val, (int, float)):
                cell.number_format = "0.0000%"
                cell.alignment = Alignment(horizontal="right", vertical="center")
            elif c_idx in (2, 4, 5, 6, 10, 12):
                cell.alignment = Alignment(horizontal="center", vertical="center")
            else:
                cell.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True)

    ws.freeze_panes = "A5"
    ws.auto_filter.ref = f"A{header_row}:L{max(header_row, header_row + len(records))}"
    col_widths = [22, 10, 16, 13, 13, 14, 20, 12, 18, 14, 28, 22]
    for idx, w in enumerate(col_widths, start=1):
        ws.column_dimensions[get_column_letter(idx)].width = w
    wb.save(filepath)


# =============================================================================
# Interest Settings Popup Dialog (Wrench Tool)
# =============================================================================
class InterestSettingsDialog(tk.Toplevel):
    def __init__(self, parent, current_convention: str, current_custom_days: str):
        super().__init__(parent)
        self.parent = parent
        self.title("Interest Calculation Settings")
        self.geometry("430x285")
        self.resizable(False, False)
        self.configure(bg=APP_BG)
        self.transient(parent)
        self.grab_set()

        self.var_conv = tk.StringVar(value=current_convention)
        self.var_days = tk.StringVar(value=current_custom_days)

        hdr = tk.Frame(self, bg=HEADER_BG, height=44)
        hdr.pack(fill="x")
        hdr.pack_propagate(False)
        tk.Label(
            hdr, text="Interest Calculation Settings", font=("Arial", 12, "bold"),
            bg=HEADER_BG, fg="#FFFFFF",
        ).pack(side="left", padx=14, pady=10)

        card = tk.Frame(self, bg=CARD_BG, bd=1, relief="solid")
        card.pack(fill="both", expand=True, padx=12, pady=10)

        tk.Label(card, text="Day-Count Convention:", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK).grid(
            row=0, column=0, sticky="w", padx=12, pady=(12, 6)
        )
        cb_conv = ttk.Combobox(
            card, textvariable=self.var_conv, values=DAY_COUNT_CONVENTIONS,
            state="readonly", font=("Arial", 9), width=22,
        )
        cb_conv.grid(row=0, column=1, sticky="w", padx=(4, 12), pady=(12, 6))
        cb_conv.bind("<<ComboboxSelected>>", lambda e: self._update_preview())

        tk.Label(card, text="Interest Days Override:", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK).grid(
            row=1, column=0, sticky="w", padx=12, pady=6
        )
        days_box = tk.Frame(card, bg=CARD_BG)
        days_box.grid(row=1, column=1, sticky="w", padx=(4, 12), pady=6)
        ent_days = tk.Entry(days_box, textvariable=self.var_days, font=("Arial", 9), width=10, bd=1, relief="solid")
        ent_days.pack(side="left")
        ent_days.bind("<KeyRelease>", lambda e: self._update_preview())
        tk.Label(days_box, text=" (blank = Auto)", font=("Arial", 8), bg=CARD_BG, fg=TEXT_MUTED).pack(side="left", padx=4)

        self.lbl_preview = tk.Label(
            card, text="", font=("Arial", 9), bg="#F8FAFC", fg=HEADER_BG,
            justify="left", anchor="w", bd=1, relief="groove", padx=10, pady=8, width=48,
        )
        self.lbl_preview.grid(row=2, column=0, columnspan=2, sticky="ew", padx=12, pady=(10, 10))

        btn_row = tk.Frame(card, bg=CARD_BG)
        btn_row.grid(row=3, column=0, columnspan=2, sticky="e", padx=12, pady=(4, 10))

        tk.Button(btn_row, text="Reset Auto", font=("Arial", 9), bg="#E5E9F0", fg=TEXT_DARK, padx=10, pady=4, bd=0, cursor="hand2", command=self._reset_auto).pack(side="left", padx=(0, 8))
        tk.Button(btn_row, text="Apply", font=("Arial", 9, "bold"), bg=HEADER_BG, fg="#FFFFFF", padx=14, pady=4, bd=0, cursor="hand2", command=self._apply).pack(side="left", padx=(0, 8))
        tk.Button(btn_row, text="Cancel", font=("Arial", 9), bg="#E5E9F0", fg=TEXT_DARK, padx=10, pady=4, bd=0, cursor="hand2", command=self.destroy).pack(side="left")

        self._update_preview()
        self.bind("<Return>", lambda e: self._apply())
        self.bind("<KP_Enter>", lambda e: self._apply())
        self.bind("<Escape>", lambda e: self.destroy())
        cb_conv.focus_set()

        self.update_idletasks()
        px = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_width()) // 2
        py = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_height()) // 2
        self.geometry(f"+{max(px, 0)}+{max(py, 0)}")

    def _parse_custom_days(self):
        raw = self.var_days.get().strip()
        if not raw:
            return None
        if raw.isdigit() and int(raw) > 0:
            return int(raw)
        return -1

    def _update_preview(self):
        cdays = self._parse_custom_days()
        if cdays == -1:
            self.lbl_preview.config(text="Invalid Days Override: please enter a positive integer.")
            return
        amt_val = parse_amount_input(self.parent.var_amount.get())
        rate_val = parse_number(self.parent.var_rate.get())
        ccy = self.parent.var_currency.get()
        val_dt = self.parent.last_check_rows[1]["date"] if len(self.parent.last_check_rows) >= 2 else None
        mat_dt = self.parent.last_check_rows[2]["date"] if len(self.parent.last_check_rows) >= 3 else None

        res = compute_interest_details(amt_val, rate_val, val_dt, mat_dt, ccy, convention=self.var_conv.get(), custom_days=cdays)
        if res is None:
            market_dc = get_market_day_count(ccy)
            self.lbl_preview.config(
                text=f"Currency: {ccy} (Market Standard: {market_dc})\nEnter Amount, Rate (%), and Maturity Date (or Days Override) to preview."
            )
        else:
            basis_str = f"{res['basis']:.2f}" if res["basis"] % 1 else f"{int(res['basis'])}"
            self.lbl_preview.config(
                text=(
                    f"Basis: {res['convention_used']}   |   Days: {res['days']}\n"
                    f"Formula: {format_accounting(amt_val, 2)} x {rate_val:.4f}% x ({res['days']} / {basis_str})\n"
                    f"Estimated Interest: {format_accounting(res['interest'], 2)} {ccy}"
                )
            )

    def _reset_auto(self):
        self.var_conv.set("Auto (Market)")
        self.var_days.set("")
        self._update_preview()

    def _apply(self):
        cdays = self._parse_custom_days()
        if cdays == -1:
            messagebox.showerror(APP_TITLE, "Days Override must be a positive integer (or blank for Auto).")
            return
        self.parent.interest_day_count = self.var_conv.get()
        self.parent.interest_custom_days = self.var_days.get().strip()
        self.parent.auto_calculate_interest()
        self.destroy()


# =============================================================================
# Main Tkinter Application
# =============================================================================
class MoneyMarketDeskApp(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("1340x920")
        self.minsize(1240, 840)
        self.configure(bg=APP_BG)

        self.custom_store = CustomHolidayStore()
        self.deal_log_store = DealLogStore()
        self.engine = HolidayEngine(self.custom_store)

        today = datetime.date.today()
        self.cal_year = today.year
        self.cal_month = today.month
        self.selected_cal_date = today
        self._last_selected_cal_date = today
        self.last_check_rows = []

        self.interest_day_count = "Auto (Market)"
        self.interest_custom_days = ""
        self.editing_deal_id = None
        self._current_auto_deal_no = ""

        self.overlay_vars = {code: tk.BooleanVar(value=False) for code, _, _, _ in OVERLAY_REGIONS}
        self.var_cal_jump = tk.StringVar(value="")
        self._cal_item_dates = []

        self._drag_tag = None
        self._drag_ghost = None
        self._calendar_cells = {}
        self._calendar_cell_meta = {}

        # Responsive scaling references
        self._ui_scale = 1.0
        self._resize_after_id = None
        self._cal_day_labels = []
        self._cal_short_labels = []
        self._cal_mat_badges = []
        self._cal_t2_badges = []
        self._cal_manual_labels = []
        self._cal_header_labels = []
        self._overlay_checks = []
        self._overlay_labels = []
        self._log_col_specs = []
        self._check_col_specs = []

        self._setup_styles()
        self._build_header()
        self._build_notebook()
        self._build_footer()
        self._bind_global_shortcuts()
        self.bind("<Configure>", self._on_window_configure)

        self.run_date_check()
        self.render_calendar()
        self.refresh_deal_log()
        self._update_active_tab_tab_style()

        if holidays is None:
            self.after(
                200,
                lambda: messagebox.showwarning(
                    APP_TITLE,
                    "python-holidays library is not installed or failed to load.\n"
                    "Only weekends, Japan Dec 31–Jan 3, and manual holidays will be shown.\n\n"
                    "Please install it with: pip install holidays",
                ),
            )

    def _compute_ui_scale(self) -> float:
        w = max(self.winfo_width(), 1)
        h = max(self.winfo_height(), 1)
        if w <= 1 or h <= 1:
            return 1.0
        ratio = min(w / 1340.0, h / 920.0)
        return max(0.92, min(1.45, ratio))

    def _setup_styles(self):
        self.style = ttk.Style(self)
        self.style.theme_use("clam")
        self._apply_ttk_styles(1.0)

    def _apply_ttk_styles(self, scale: float):
        style = self.style
        inactive_size = max(9, int(round(9 * scale)))
        active_size = max(11, int(round(12 * scale)))
        pad_x_in = max(12, int(round(14 * scale)))
        pad_y_in = max(6, int(round(7 * scale)))
        pad_x_act = max(20, int(round(24 * scale)))
        pad_y_act = max(10, int(round(12 * scale)))

        style.configure("TNotebook", background=APP_BG, borderwidth=0)
        style.configure(
            "TNotebook.Tab",
            font=("Arial", inactive_size, "bold"),
            padding=[pad_x_in, pad_y_in],
            background="#DCE3EC",
            foreground=TEXT_DARK,
        )
        style.map(
            "TNotebook.Tab",
            background=[("selected", HEADER_BG)],
            foreground=[("selected", "#FFFFFF")],
            font=[("selected", ("Arial", active_size, "bold"))],
            padding=[("selected", [pad_x_act, pad_y_act])],
        )
        style.configure("Card.TFrame", background=CARD_BG)
        style.configure("App.TFrame", background=APP_BG)

        row_h = max(28, int(round(30 * scale)))
        tree_font_size = max(9, int(round(9.5 * scale)))
        style.configure(
            "Treeview",
            font=("Arial", tree_font_size),
            rowheight=row_h,
            background="#FFFFFF",
            fieldbackground="#FFFFFF",
            foreground=TEXT_DARK,
        )
        style.configure(
            "Treeview.Heading",
            font=("Arial", max(9, int(round(9.5 * scale))), "bold"),
            background=HEADER_BG,
            foreground="#FFFFFF",
        )
        style.map("Treeview.Heading", background=[("active", "#244775")])

    def _update_active_tab_tab_style(self):
        # Force ttk tab geometry refresh so the active tab is visibly larger
        self._apply_ttk_styles(self._ui_scale)
        self.update_idletasks()

    def _on_window_configure(self, event=None):
        if event is not None and event.widget is not self:
            return
        if self._resize_after_id is not None:
            self.after_cancel(self._resize_after_id)
        self._resize_after_id = self.after(60, self._apply_responsive_layout)

    def _apply_responsive_layout(self):
        self._resize_after_id = None
        new_scale = self._compute_ui_scale()
        self._ui_scale = new_scale
        self._apply_ttk_styles(new_scale)

        # 1. Scale calendar cell texts (day, status, Mat, T-2, manual, headers)
        hdr_size = max(9, int(round(10 * new_scale)))
        day_size = max(10, int(round(11 * new_scale)))
        short_size = max(8, int(round(9 * new_scale)))
        badge_size = max(7, int(round(8 * new_scale)))
        manual_size = max(7, int(round(7.5 * new_scale)))
        ov_size = max(8, int(round(9 * new_scale)))

        for lbl in self._cal_header_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", hdr_size, "bold"))
        for lbl in self._cal_day_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", day_size, "bold"))

        wrap_len = self._current_cal_wrap_len()
        for lbl in self._cal_short_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", short_size, "bold"), wraplength=wrap_len)
        for lbl in self._cal_mat_badges:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", badge_size, "bold"))
        for lbl in self._cal_t2_badges:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", badge_size, "bold"))
        for lbl in self._cal_manual_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", manual_size, "italic"))

        for lbl in self._overlay_labels:
            if lbl.winfo_exists():
                lbl.configure(font=("Arial", ov_size, "bold"))
        for cb in self._overlay_checks:
            if cb.winfo_exists():
                cb.configure(font=("Segoe UI", ov_size))

        # 2. Proportionally stretch Treeview columns to fill available width
        self._stretch_treeview_columns(self.tree, self._check_col_specs, min_pad=16)
        self._stretch_treeview_columns(self.log_tree, self._log_col_specs, min_pad=16)

    @staticmethod
    def _stretch_treeview_columns(tree: ttk.Treeview, specs: list, min_pad: int = 16):
        if not specs or not tree.winfo_exists():
            return
        avail = tree.winfo_width() - min_pad
        base_total = sum(w for _, _, w, _ in specs)
        if avail <= base_total:
            return
        factor = avail / float(base_total)
        for col_id, _, base_w, _ in specs:
            tree.column(col_id, width=int(round(base_w * factor)))

    def _current_cal_wrap_len(self) -> int:
        w = self.cal_grid_frame.winfo_width()
        if w <= 1:
            return 110
        return max(65, (w // 7) - 16)

    def _build_header(self):
        header = tk.Frame(self, bg=HEADER_BG, height=64)
        header.pack(fill="x", side="top")
        header.pack_propagate(False)
        tk.Frame(header, bg=ACCENT_GOLD, height=3).pack(fill="x", side="top")

        tk.Label(
            header, text=APP_TITLE, font=("Arial", 18, "bold"), bg=HEADER_BG, fg="#FFFFFF",
        ).pack(side="left", padx=20, pady=12)

        tk.Label(
            header, text=SUBTITLE_TEXT, font=("Arial", 10), bg=HEADER_BG, fg="#BFD3EA",
        ).pack(side="left", padx=8, pady=16)

    def _build_notebook(self):
        self.notebook = ttk.Notebook(self)
        self.notebook.pack(fill="both", expand=True, padx=14, pady=(10, 4))

        self.tab_deal = ttk.Frame(self.notebook, style="App.TFrame")
        self.tab_calendar = ttk.Frame(self.notebook, style="App.TFrame")
        self.tab_log = ttk.Frame(self.notebook, style="App.TFrame")

        self.notebook.add(self.tab_deal, text="Deal Check")
        self.notebook.add(self.tab_calendar, text="Holiday Calendar")
        self.notebook.add(self.tab_log, text="Deal Log")

        self._build_deal_check_tab()
        self._build_holiday_calendar_tab()
        self._build_deal_log_tab()

        self.notebook.bind("<<NotebookTabChanged>>", self._on_tab_changed)

    def _build_footer(self):
        footer = tk.Frame(self, bg=APP_BG, height=34)
        footer.pack(fill="x", side="bottom", padx=14, pady=(0, 6))
        footer.pack_propagate(False)

        tk.Label(footer, text=DISCLAIMER_TEXT, font=("Arial", 8), bg=APP_BG, fg=TEXT_MUTED).pack(side="left")
        tk.Label(footer, text=WATERMARK_TEXT, font=("Arial", 9, "bold"), bg=APP_BG, fg=WATERMARK_COLOR).pack(side="right")

    def _bind_global_shortcuts(self):
        self.bind_all("<Control-Prior>", self._prev_tab)
        self.bind_all("<Control-Next>", self._next_tab)
        self.bind_class("Button", "<Return>", self._invoke_focused_button)
        self.bind_class("Button", "<KP_Enter>", self._invoke_focused_button)
        self.bind_all("<Escape>", self._on_global_escape)
        self.bind("<Tab>", self._on_root_tab)

    @staticmethod
    def _invoke_focused_button(event):
        if hasattr(event.widget, "invoke"):
            event.widget.invoke()
        return "break"

    def _on_global_escape(self, event=None):
        if event is not None and event.widget.winfo_toplevel() is not self:
            return
        idx = self.notebook.index(self.notebook.select())
        focused = self.focus_get()
        if focused is not None and hasattr(focused, "selection_clear"):
            try:
                focused.selection_clear()
            except Exception:
                pass

        if idx == 0:
            sel = self.tree.selection()
            if sel:
                self.tree.selection_remove(sel)
        elif idx == 1:
            if self.selected_cal_date is not None:
                prev_dt = self.selected_cal_date
                self._last_selected_cal_date = prev_dt
                self.selected_cal_date = None
                if prev_dt in self._calendar_cells:
                    prev_border = self._calendar_cell_meta[prev_dt]["border"]
                    self._calendar_cells[prev_dt].configure(highlightthickness=1, highlightbackground=prev_border)
                self._show_calendar_date_detail(None)
        elif idx == 2:
            sel = self.log_tree.selection()
            if sel:
                self.log_tree.selection_remove(sel)
        self.focus_set()
        return "break"

    def _on_root_tab(self, event=None):
        if self.focus_get() is not self:
            return
        idx = self.notebook.index(self.notebook.select())
        if idx == 0:
            self.cb_our_loc.focus_set()
        elif idx == 1:
            target = self._last_selected_cal_date
            if target not in self._calendar_cells:
                today = datetime.date.today()
                target = today if today in self._calendar_cells else datetime.date(self.cal_year, self.cal_month, 1)
            if target in self._calendar_cells:
                self._select_calendar_date(target)
                self._calendar_cells[target].focus_set()
        elif idx == 2:
            self._focus_deal_log_tree()
        return "break"

    def _prev_tab(self, event=None):
        tabs = self.notebook.tabs()
        if not tabs:
            return "break"
        current = self.notebook.index(self.notebook.select())
        self.notebook.select((current - 1) % len(tabs))
        return "break"

    def _next_tab(self, event=None):
        tabs = self.notebook.tabs()
        if not tabs:
            return "break"
        current = self.notebook.index(self.notebook.select())
        self.notebook.select((current + 1) % len(tabs))
        return "break"

    def _on_tab_changed(self, event=None):
        self._update_active_tab_tab_style()
        idx = self.notebook.index(self.notebook.select())
        if idx == 0:
            self.after(20, lambda: self._stretch_treeview_columns(self.tree, self._check_col_specs))
        elif idx == 1:
            self.render_calendar()
        elif idx == 2:
            self.refresh_deal_log()
            self.after(20, lambda: (self._focus_deal_log_tree(), self._stretch_treeview_columns(self.log_tree, self._log_col_specs)))

    @staticmethod
    def _bind_combobox_quick_search(combo: ttk.Combobox, options: list):
        def on_key(event):
            char = event.char
            if not char or not char.isalpha():
                return
            target = char.lower()
            for idx, item in enumerate(options):
                if item.lower().startswith(target):
                    combo.current(idx)
                    combo.event_generate("<<ComboboxSelected>>")
                    return "break"
        combo.bind("<KeyPress>", on_key)

    # -------------------------------------------------------------------------
    # Tab 1: Deal Check
    # -------------------------------------------------------------------------
    def _build_deal_check_tab(self):
        input_card = tk.Frame(
            self.tab_deal, bg=CARD_BG, bd=1, relief="solid", highlightbackground=BORDER_COLOR
        )
        input_card.pack(fill="x", padx=4, pady=(8, 8))
        input_card.columnconfigure(1, weight=1)
        input_card.columnconfigure(3, weight=1)

        tk.Label(
            input_card, text="Deal Parameters", font=("Arial", 12, "bold"), bg=CARD_BG, fg=HEADER_BG,
        ).grid(row=0, column=0, columnspan=4, sticky="w", padx=16, pady=(8, 4))

        self.var_our_loc = tk.StringVar(value="Japan")
        self.var_cp_loc = tk.StringVar(value="Taiwan")
        self.var_currency = tk.StringVar(value="JPY")
        self.var_convention = tk.StringVar(value="T+2")
        self.var_trade_date = tk.StringVar(value=datetime.date.today().strftime("%Y-%m-%d"))
        self.var_maturity_date = tk.StringVar(value="")

        self.var_deal_no = tk.StringVar(value="")
        self.var_deal_type = tk.StringVar(value="New Borrow")
        self.var_amount = tk.StringVar(value="")
        self.var_rate = tk.StringVar(value="")
        self.var_interest = tk.StringVar(value="")
        self.var_status = tk.StringVar(value="Pending")
        self.var_remarks = tk.StringVar(value="")

        label_font = ("Arial", 10, "bold")
        field_font = ("Arial", 10)
        memo_lbl_font = ("Arial", 9, "bold")
        memo_field_font = ("Arial", 9)

        tk.Label(input_card, text="Our Booking Location", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=1, column=0, sticky="w", padx=(16, 8), pady=5)
        self.cb_our_loc = ttk.Combobox(input_card, textvariable=self.var_our_loc, values=LOCATIONS, state="readonly", font=field_font, width=26)
        self.cb_our_loc.grid(row=1, column=1, sticky="ew", padx=(0, 36), pady=5)
        self._bind_combobox_quick_search(self.cb_our_loc, LOCATIONS)

        tk.Label(input_card, text="Counterparty Location", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=1, column=2, sticky="w", padx=(16, 8), pady=5)
        self.cb_cp_loc = ttk.Combobox(input_card, textvariable=self.var_cp_loc, values=LOCATIONS, state="readonly", font=field_font, width=26)
        self.cb_cp_loc.grid(row=1, column=3, sticky="ew", padx=(0, 16), pady=5)
        self._bind_combobox_quick_search(self.cb_cp_loc, LOCATIONS)

        tk.Label(input_card, text="Money Market Currency", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=2, column=0, sticky="w", padx=(16, 8), pady=5)
        self.cb_currency = ttk.Combobox(input_card, textvariable=self.var_currency, values=CURRENCIES, state="readonly", font=field_font, width=26)
        self.cb_currency.grid(row=2, column=1, sticky="ew", padx=(0, 36), pady=5)
        self._bind_combobox_quick_search(self.cb_currency, CURRENCIES)
        self.cb_currency.bind("<<ComboboxSelected>>", lambda e: (self.auto_calculate_interest(), self._refresh_auto_deal_no()))

        tk.Label(input_card, text="Value Date Convention", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=2, column=2, sticky="w", padx=(16, 8), pady=5)
        self.cb_convention = ttk.Combobox(input_card, textvariable=self.var_convention, values=VALUE_DATE_CONVENTIONS, state="readonly", font=field_font, width=26)
        self.cb_convention.grid(row=2, column=3, sticky="ew", padx=(0, 16), pady=5)
        self._bind_combobox_quick_search(self.cb_convention, VALUE_DATE_CONVENTIONS)

        tk.Label(input_card, text="Trade Date (YYYYMMDD / YYYY-MM-DD)", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=3, column=0, sticky="w", padx=(16, 8), pady=5)
        self.ent_trade_date = tk.Entry(input_card, textvariable=self.var_trade_date, font=field_font, width=28, bd=1, relief="solid")
        self.ent_trade_date.grid(row=3, column=1, sticky="ew", padx=(0, 36), pady=5)

        tk.Label(input_card, text="Maturity Date (YYYYMMDD / YYYY-MM-DD)", font=label_font, bg=CARD_BG, fg=TEXT_DARK).grid(row=3, column=2, sticky="w", padx=(16, 8), pady=5)
        self.ent_maturity_date = tk.Entry(input_card, textvariable=self.var_maturity_date, font=field_font, width=28, bd=1, relief="solid")
        self.ent_maturity_date.grid(row=3, column=3, sticky="ew", padx=(0, 16), pady=5)

        self.ent_trade_date.bind("<Return>", lambda e: self._on_date_enter(self.ent_trade_date, self.var_trade_date))
        self.ent_maturity_date.bind("<Return>", lambda e: self._on_date_enter(self.ent_maturity_date, self.var_maturity_date))
        self.ent_trade_date.bind("<FocusOut>", lambda e: self._auto_format_date(self.var_trade_date))
        self.ent_maturity_date.bind("<FocusOut>", lambda e: self._auto_format_date(self.var_maturity_date))

        memo_frame = tk.Frame(input_card, bg="#F8FAFC", bd=1, relief="groove")
        memo_frame.grid(row=4, column=0, columnspan=4, sticky="ew", padx=16, pady=(6, 4))
        memo_frame.columnconfigure(7, weight=1)

        tk.Label(memo_frame, text="Deal No. (Auto)", font=memo_lbl_font, bg="#F8FAFC", fg=HEADER_BG).grid(row=0, column=0, sticky="w", padx=(10, 4), pady=(6, 3))
        self.ent_deal_no = tk.Entry(memo_frame, textvariable=self.var_deal_no, font=memo_field_font, width=20, bd=1, relief="solid")
        self.ent_deal_no.grid(row=0, column=1, sticky="ew", padx=(0, 14), pady=(6, 3))
        self.ent_deal_no.bind("<Return>", self._on_deal_no_enter)
        self.ent_deal_no.bind("<KP_Enter>", self._on_deal_no_enter)

        tk.Label(memo_frame, text="Deal Type", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=0, column=2, sticky="w", padx=(0, 4), pady=(6, 3))
        self.cb_deal_type = ttk.Combobox(memo_frame, textvariable=self.var_deal_type, values=DEAL_TYPES, state="readonly", font=memo_field_font, width=15)
        self.cb_deal_type.grid(row=0, column=3, sticky="w", padx=(0, 14), pady=(6, 3))
        self._bind_combobox_quick_search(self.cb_deal_type, DEAL_TYPES)
        self.cb_deal_type.bind("<<ComboboxSelected>>", lambda e: self._refresh_auto_deal_no())

        tk.Label(memo_frame, text="Status", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=0, column=4, sticky="w", padx=(0, 4), pady=(6, 3))
        self.cb_status = ttk.Combobox(memo_frame, textvariable=self.var_status, values=DEAL_STATUSES, state="readonly", font=memo_field_font, width=12)
        self.cb_status.grid(row=0, column=5, sticky="w", padx=(0, 14), pady=(6, 3))
        self._bind_combobox_quick_search(self.cb_status, DEAL_STATUSES)

        tk.Label(memo_frame, text="Remarks", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=0, column=6, sticky="w", padx=(0, 4), pady=(6, 3))
        self.ent_remarks = tk.Entry(memo_frame, textvariable=self.var_remarks, font=memo_field_font, width=28, bd=1, relief="solid")
        self.ent_remarks.grid(row=0, column=7, sticky="ew", padx=(0, 10), pady=(6, 3))

        tk.Label(memo_frame, text="Amount (3k/3m/3b)", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=1, column=0, sticky="w", padx=(10, 4), pady=(3, 6))
        self.ent_amount = tk.Entry(memo_frame, textvariable=self.var_amount, font=memo_field_font, width=18, bd=1, relief="solid", justify="right")
        self.ent_amount.grid(row=1, column=1, sticky="ew", padx=(0, 14), pady=(3, 6))
        self.ent_amount.bind("<FocusOut>", self._on_amount_commit)
        self.ent_amount.bind("<Return>", self._on_amount_commit)

        tk.Label(memo_frame, text="Rate (%)", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=1, column=2, sticky="w", padx=(0, 4), pady=(3, 6))
        self.ent_rate = tk.Entry(memo_frame, textvariable=self.var_rate, font=memo_field_font, width=17, bd=1, relief="solid", justify="right")
        self.ent_rate.grid(row=1, column=3, sticky="w", padx=(0, 14), pady=(3, 6))
        self.ent_rate.bind("<FocusOut>", lambda e: self.auto_calculate_interest())
        self.ent_rate.bind("<Return>", lambda e: self.auto_calculate_interest())
        self.ent_rate.bind("<KeyRelease>", lambda e: self.auto_calculate_interest())

        tk.Label(memo_frame, text="Interest", font=memo_lbl_font, bg="#F8FAFC", fg=TEXT_DARK).grid(row=1, column=4, sticky="w", padx=(0, 4), pady=(3, 6))
        int_box = tk.Frame(memo_frame, bg="#F8FAFC")
        int_box.grid(row=1, column=5, columnspan=2, sticky="w", padx=(0, 10), pady=(3, 6))
        self.ent_interest = tk.Entry(int_box, textvariable=self.var_interest, font=memo_field_font, width=14, bd=1, relief="solid", justify="right")
        self.ent_interest.pack(side="left")
        self.btn_int_settings = tk.Button(
            int_box, text="\U0001F527", font=("Segoe UI Emoji", 9), bg="#E5E9F0", fg=HEADER_BG,
            activebackground="#CFD8E3", bd=1, relief="raised", padx=5, pady=0, cursor="hand2",
            takefocus=1, command=self._open_interest_settings,
        )
        self.btn_int_settings.pack(side="left", padx=(4, 0))
        self.lbl_interest_basis = tk.Label(memo_frame, text="Basis: Auto (ACT/360)", font=("Arial", 8), bg="#F8FAFC", fg=TEXT_MUTED)
        self.lbl_interest_basis.grid(row=1, column=7, sticky="w", padx=(0, 10), pady=(3, 6))

        btn_frame = tk.Frame(input_card, bg=CARD_BG)
        btn_frame.grid(row=5, column=0, columnspan=4, sticky="w", padx=16, pady=(6, 10))

        tk.Button(
            btn_frame, text="Check Dates", font=("Arial", 10, "bold"), bg=HEADER_BG, fg="#FFFFFF",
            activebackground="#244775", activeforeground="#FFFFFF", padx=18, pady=6, bd=0,
            highlightthickness=2, highlightbackground=CARD_BG, highlightcolor="#F59E0B",
            takefocus=1, cursor="hand2", command=self.run_date_check,
        ).pack(side="left", padx=(0, 10))

        self.btn_save_log = tk.Button(
            btn_frame, text="Save to Log", font=("Arial", 10, "bold"), bg="#2980B9", fg="#FFFFFF",
            activebackground="#1F6694", activeforeground="#FFFFFF", padx=16, pady=6, bd=0,
            highlightthickness=2, highlightbackground=CARD_BG, highlightcolor="#F59E0B",
            takefocus=1, cursor="hand2", command=self.save_to_deal_log_action,
        ).pack(side="left", padx=(0, 10))

        self.btn_cancel_edit = tk.Button(
            btn_frame, text="Cancel Edit", font=("Arial", 9, "bold"), bg="#FDEBD0", fg="#873600",
            activebackground="#F8C471", activeforeground="#873600", padx=12, pady=6, bd=0,
            highlightthickness=2, highlightbackground=CARD_BG, highlightcolor="#F59E0B",
            takefocus=1, cursor="hand2", command=self._exit_edit_mode,
        )

        tk.Button(
            btn_frame, text="Export to Excel", font=("Arial", 10, "bold"), bg="#1E7E34", fg="#FFFFFF",
            activebackground="#19692C", activeforeground="#FFFFFF", padx=16, pady=6, bd=0,
            highlightthickness=2, highlightbackground=CARD_BG, highlightcolor="#F59E0B",
            takefocus=1, cursor="hand2", command=self.export_excel_action,
        ).pack(side="left", padx=(0, 10))

        tk.Button(
            btn_frame, text="Reset Defaults", font=("Arial", 10), bg="#E5E9F0", fg=TEXT_DARK,
            padx=14, pady=6, bd=0, highlightthickness=2, highlightbackground=CARD_BG,
            highlightcolor="#F59E0B", takefocus=1, cursor="hand2", command=self.reset_defaults,
        ).pack(side="left")

        self.lbl_save_feedback = tk.Label(btn_frame, text="", font=("Arial", 9, "bold"), bg=CARD_BG, fg="#1E7E34")
        self.lbl_save_feedback.pack(side="left", padx=(14, 0))

        res_card = tk.Frame(self.tab_deal, bg=CARD_BG, bd=1, relief="solid")
        res_card.pack(fill="both", expand=True, padx=4, pady=(0, 6))

        tk.Label(res_card, text="Date & Holiday Verification Results", font=("Arial", 12, "bold"), bg=CARD_BG, fg=HEADER_BG).pack(anchor="w", padx=16, pady=(8, 4))

        self._check_col_specs = [
            ("date_type", "Date Type", 145, "w"),
            ("date", "Date", 115, "center"),
            ("day", "Day", 70, "center"),
            ("our_status", "Our Desk", 110, "center"),
            ("cp_status", "Counterparty", 120, "center"),
            ("ccy_status", "Currency Status", 220, "w"),
            ("risk", "Holiday / Risk Assessment", 440, "w"),
        ]
        cols = tuple(c[0] for c in self._check_col_specs)
        self.tree = ttk.Treeview(res_card, columns=cols, show="headings", height=4)
        for col_id, text, width, anchor in self._check_col_specs:
            self.tree.heading(col_id, text=text)
            self.tree.column(col_id, width=width, anchor=anchor)
        for cat, cfg in STATUS_COLORS.items():
            self.tree.tag_configure(cat, background=cfg["bg"], foreground=cfg["fg"])
        self.tree.pack(fill="x", padx=16, pady=(0, 6))
        self.tree.bind("<<TreeviewSelect>>", self._on_result_select)

        tk.Label(res_card, text="Detailed Holiday & Operational Notes", font=("Arial", 10, "bold"), bg=CARD_BG, fg=TEXT_DARK).pack(anchor="w", padx=16, pady=(2, 4))
        self.txt_details = tk.Text(res_card, font=("Arial", 10), height=7, bg="#F9FAFB", fg=TEXT_DARK, bd=1, relief="solid", wrap="word")
        self.txt_details.pack(fill="both", expand=True, padx=16, pady=(0, 10))
        self.txt_details.configure(state="disabled")

    def _on_amount_commit(self, event=None):
        raw = self.var_amount.get().strip()
        if raw and parse_amount_input(raw) is not None:
            self.var_amount.set(format_amount_display(raw))
        self.auto_calculate_interest()

    def _open_interest_settings(self):
        InterestSettingsDialog(self, self.interest_day_count, self.interest_custom_days)

    def auto_calculate_interest(self):
        ccy = self.var_currency.get()
        effective_dc = get_market_day_count(ccy) if self.interest_day_count == "Auto (Market)" else self.interest_day_count
        cdays = int(self.interest_custom_days) if self.interest_custom_days.isdigit() else None
        amt_val = parse_amount_input(self.var_amount.get())
        rate_val = parse_number(self.var_rate.get())
        val_dt = self.last_check_rows[1]["date"] if len(self.last_check_rows) >= 2 else None
        mat_dt = self.last_check_rows[2]["date"] if len(self.last_check_rows) >= 3 else None

        res = compute_interest_details(amt_val, rate_val, val_dt, mat_dt, ccy, convention=self.interest_day_count, custom_days=cdays)
        if res is not None:
            self.var_interest.set(format_accounting(res["interest"], decimals=2))
            day_tag = f"{res['days']}d (Custom)" if cdays is not None else f"{res['days']}d"
            self.lbl_interest_basis.config(text=f"Basis: {res['convention_used']} | {day_tag}")
        else:
            mode_tag = f"Auto ({effective_dc})" if self.interest_day_count == "Auto (Market)" else effective_dc
            override_tag = f" | {cdays}d" if cdays is not None else ""
            self.lbl_interest_basis.config(text=f"Basis: {mode_tag}{override_tag}")

    def _auto_format_date(self, var: tk.StringVar):
        raw = var.get().strip()
        if raw:
            parsed = parse_date_input(raw)
            if parsed:
                var.set(parsed.strftime("%Y-%m-%d"))

    def _on_date_enter(self, widget: tk.Entry, var: tk.StringVar):
        self._auto_format_date(var)
        self.run_date_check()
        widget.focus_set()
        widget.icursor(tk.END)
        return "break"

    def _enter_edit_mode(self, record_id: str, deal_no: str):
        self.editing_deal_id = record_id
        self.btn_save_log.config(text="Update Deal", bg="#D97706", activebackground="#B45309")
        if not self.btn_cancel_edit.winfo_ismapped():
            self.btn_cancel_edit.pack(side="left", padx=(0, 10), after=self.btn_save_log)
        self.lbl_save_feedback.config(text=f"Editing Deal: {deal_no}", fg="#B45309")

    def _refresh_auto_deal_no(self, force: bool = False):
        if self.editing_deal_id is not None:
            return
        auto_no = self.deal_log_store.generate_deal_no(
            deal_type=self.var_deal_type.get(),
            currency=self.var_currency.get(),
            trade_date_str=self.var_trade_date.get().strip(),
        )
        current = self.var_deal_no.get().strip().upper()
        if force or not current or current == self._current_auto_deal_no:
            self.var_deal_no.set(auto_no)
        self._current_auto_deal_no = auto_no

    def _on_deal_no_enter(self, event=None):
        entered = self.var_deal_no.get().strip().upper()
        self.var_deal_no.set(entered)
        if not entered:
            if self.editing_deal_id is not None:
                rec = self.deal_log_store.get_record(self.editing_deal_id)
                if rec:
                    self.var_deal_no.set(rec.get("deal_no", ""))
            else:
                self._refresh_auto_deal_no(force=True)
            return "break"
        if self.editing_deal_id is None and entered == self._current_auto_deal_no:
            return "break"

        existing = self.deal_log_store.find_by_deal_no(entered)
        if existing is not None:
            if self.editing_deal_id == existing["id"]:
                return "break"
            if messagebox.askyesno(
                f"{APP_TITLE} - Existing Deal No.",
                f"Deal No. '{existing['deal_no']}' already exists in the Deal Log.\n\nLoad and update this deal?",
            ):
                self._load_record_into_form(existing)
            else:
                self._restore_deal_no_after_reject()
            return "break"

        messagebox.showerror(
            f"{APP_TITLE} - Invalid Deal No.",
            f"Invalid Deal No.: '{entered}'.\n\nCustom Deal No. formats are not allowed.\n"
            f"Use the auto-generated Deal No. ({self._current_auto_deal_no}) for a new deal, "
            "or enter an existing Deal No. from the Deal Log to update it.",
        )
        self._restore_deal_no_after_reject()
        return "break"

    def _restore_deal_no_after_reject(self):
        if self.editing_deal_id is not None:
            cur = self.deal_log_store.get_record(self.editing_deal_id)
            if cur:
                self.var_deal_no.set(cur.get("deal_no", ""))
        else:
            self._refresh_auto_deal_no(force=True)

    def _exit_edit_mode(self, clear_feedback: bool = True):
        self.editing_deal_id = None
        self.btn_save_log.config(text="Save to Log", bg="#2980B9", activebackground="#1F6694")
        if self.btn_cancel_edit.winfo_ismapped():
            self.btn_cancel_edit.pack_forget()
        self._refresh_auto_deal_no(force=True)
        if clear_feedback:
            self.lbl_save_feedback.config(text="", fg="#1E7E34")

    def reset_defaults(self):
        self._exit_edit_mode(clear_feedback=True)
        self.var_our_loc.set("Japan")
        self.var_cp_loc.set("Taiwan")
        self.var_currency.set("JPY")
        self.var_convention.set("T+2")
        self.var_trade_date.set(datetime.date.today().strftime("%Y-%m-%d"))
        self.var_maturity_date.set("")
        self.var_deal_no.set("")
        self.var_deal_type.set("New Borrow")
        self.var_amount.set("")
        self.var_rate.set("")
        self.var_interest.set("")
        self.var_status.set("Pending")
        self.var_remarks.set("")
        self.interest_day_count = "Auto (Market)"
        self.interest_custom_days = ""
        self.lbl_save_feedback.config(text="")
        self.run_date_check()

    def run_date_check(self) -> bool:
        self._auto_format_date(self.var_trade_date)
        self._auto_format_date(self.var_maturity_date)

        trade_dt = parse_date_input(self.var_trade_date.get())
        if trade_dt is None:
            messagebox.showerror(APP_TITLE, "Invalid Trade Date. Please use YYYYMMDD or YYYY-MM-DD.")
            return False

        mat_raw = self.var_maturity_date.get().strip()
        mat_dt = None
        if mat_raw:
            mat_dt = parse_date_input(mat_raw)
            if mat_dt is None:
                messagebox.showerror(APP_TITLE, "Invalid Maturity Date. Please use YYYYMMDD or YYYY-MM-DD.")
                return False

        our_loc = self.var_our_loc.get()
        cp_loc = self.var_cp_loc.get()
        currency = self.var_currency.get()
        convention = self.var_convention.get()

        val_dt = self.engine.calculate_value_date(trade_dt, convention, our_loc, cp_loc, currency)

        rows = []
        trade_info = self.engine.evaluate_date(trade_dt, our_loc, cp_loc, currency)
        trade_info["label"] = "Trade Date"
        rows.append(trade_info)

        val_info = self.engine.evaluate_date(val_dt, our_loc, cp_loc, currency)
        val_info["label"] = f"Value Date ({convention})"
        rows.append(val_info)

        if mat_dt is not None:
            mat_info = self.engine.evaluate_date(mat_dt, our_loc, cp_loc, currency)
            mat_info["label"] = "Maturity Date"
            rows.append(mat_info)

            t2_dt = self.engine.calculate_maturity_t_minus_2(mat_dt, our_loc, cp_loc, currency)
            t2_info = self.engine.evaluate_date(t2_dt, our_loc, cp_loc, currency)
            t2_info["label"] = "Maturity T-2 (Reminder)"
            rows.append(t2_info)

        self.last_check_rows = rows

        for item in self.tree.get_children():
            self.tree.delete(item)
        for idx, row in enumerate(rows):
            self.tree.insert(
                "", "end", iid=str(idx),
                values=(row["label"], row["date_str"], row["weekday"], row["our_status"], row["cp_status"], row["ccy_status"], row["risk_summary"]),
                tags=(row["status_category"],),
            )

        lines = []
        if holidays is None:
            lines.append("[WARNING] python-holidays is not installed. Public holidays are unavailable.\n")
        for row in rows:
            lines.append(f"[{row['label']}] {row['date_str']} ({row['weekday']}) - {row['status_category']}")
            lines.append(f"  Risk: {row['risk_summary']}")
            for detail_line in row["detail_text"].splitlines():
                lines.append(f"  • {detail_line}")
            lines.append("")
        if mat_dt is None:
            lines.append("Note: Enter a Maturity Date to evaluate Maturity Date and Maturity T-2 (operational reminder).")

        self._set_details_text("\n".join(lines))
        self.auto_calculate_interest()
        self._refresh_auto_deal_no()
        return True

    def save_to_deal_log_action(self):
        self._on_amount_commit()
        if not self.run_date_check():
            return
        if len(self.last_check_rows) < 2:
            return

        flagged_rows = [r for r in self.last_check_rows if r.get("status_category") != "No Holiday Flag"]
        if flagged_rows:
            alert_lines = ["Holiday / Desk / Settlement Alert detected in this deal:\n"]
            for row in flagged_rows:
                alert_lines.append(f"• {row['label']}: {row['date_str']} ({row['weekday']}) — {row['status_category']}")
                alert_lines.append(f"  {row['risk_summary']}")
            alert_lines.append("\nDo you still want to proceed and save this deal to the Deal Log?")
            if not messagebox.askyesno(f"{APP_TITLE} - Holiday Warning", "\n".join(alert_lines), icon="warning"):
                self.lbl_save_feedback.config(text="Save cancelled due to holiday alert.")
                self.after(3500, lambda: self.lbl_save_feedback.config(text=""))
                return

        trade_row = self.last_check_rows[0]
        val_row = self.last_check_rows[1]
        mat_row = self.last_check_rows[2] if len(self.last_check_rows) >= 3 else None
        t2_row = self.last_check_rows[3] if len(self.last_check_rows) >= 4 else None

        payload = {
            "deal_no": self.var_deal_no.get().strip(),
            "currency": self.var_currency.get(),
            "deal_type": self.var_deal_type.get(),
            "our_loc": self.var_our_loc.get(),
            "cp_loc": self.var_cp_loc.get(),
            "convention": self.var_convention.get(),
            "trade_date": trade_row["date_str"],
            "value_date": val_row["date_str"],
            "maturity_date": mat_row["date_str"] if mat_row else "",
            "amount": self.var_amount.get().strip(),
            "rate": self.var_rate.get().strip(),
            "interest": self.var_interest.get().strip(),
            "day_count": self.interest_day_count,
            "custom_days": self.interest_custom_days,
            "status": self.var_status.get() or "Pending",
            "remarks": self.var_remarks.get().strip(),
            "next_trade_date_t2": t2_row["date_str"] if t2_row else "",
        }

        entered_no = payload["deal_no"].upper()
        payload["deal_no"] = entered_no
        expected_auto = self.deal_log_store.generate_deal_no(payload["deal_type"], payload["currency"], payload["trade_date"])
        self._current_auto_deal_no = expected_auto
        target_edit_id = self.editing_deal_id

        if target_edit_id is not None:
            cur_rec = self.deal_log_store.get_record(target_edit_id)
            cur_no = (cur_rec.get("deal_no", "") if cur_rec else "").upper()
            if not entered_no:
                payload["deal_no"] = cur_no
            elif entered_no != cur_no:
                existing_other = self.deal_log_store.find_by_deal_no(entered_no, exclude_id=target_edit_id)
                if existing_other is not None:
                    if not messagebox.askyesno(
                        f"{APP_TITLE} - Existing Deal No.",
                        f"Deal No. '{existing_other['deal_no']}' already exists in the Deal Log.\n\nUpdate that existing record?",
                    ):
                        return
                    target_edit_id = existing_other["id"]
                else:
                    messagebox.showerror(
                        f"{APP_TITLE} - Invalid Deal No.",
                        f"Invalid Deal No.: '{entered_no}'.\n\nCustom Deal No. formats are not allowed. "
                        f"Keep '{cur_no}' to update this deal, or click Cancel Edit for a new deal.",
                    )
                    self.var_deal_no.set(cur_no)
                    return
        else:
            if not entered_no or entered_no == expected_auto:
                payload["deal_no"] = expected_auto
            else:
                dup = self.deal_log_store.find_by_deal_no(entered_no)
                if dup is not None:
                    if not messagebox.askyesno(
                        f"{APP_TITLE} - Existing Deal No.",
                        f"Deal No. '{dup['deal_no']}' already exists in the Deal Log.\n\nUpdate the existing record instead?",
                    ):
                        return
                    target_edit_id = dup["id"]
                else:
                    messagebox.showerror(
                        f"{APP_TITLE} - Invalid Deal No.",
                        f"Invalid Deal No.: '{entered_no}'.\n\nCustom Deal No. formats are not allowed.\n"
                        f"Use the auto-generated Deal No. ({expected_auto}) for a new deal, "
                        "or enter an existing Deal No. from the Deal Log to update it.",
                    )
                    self.var_deal_no.set(expected_auto)
                    return

        if target_edit_id is not None:
            saved = self.deal_log_store.update_record(target_edit_id, payload)
            self._exit_edit_mode(clear_feedback=False)
            self.refresh_deal_log(select_id=saved["id"] if saved else None)
            self.lbl_save_feedback.config(text=f"Updated Deal ({saved['deal_no']})", fg="#1E7E34")
        else:
            saved = self.deal_log_store.add_record(payload)
            self._refresh_auto_deal_no(force=True)
            self.refresh_deal_log(select_id=saved["id"])
            self.lbl_save_feedback.config(text=f"Saved to Deal Log ({saved['deal_no']})", fg="#1E7E34")
        self.render_calendar()
        self.after(3500, lambda: self.lbl_save_feedback.config(text=""))

    def _on_result_select(self, event=None):
        sel = self.tree.selection()
        if not sel:
            return
        idx = int(sel[0])
        if 0 <= idx < len(self.last_check_rows):
            row = self.last_check_rows[idx]
            text = (
                f"[{row['label']}] {row['date_str']} ({row['weekday']})\n"
                f"Status Category: {row['status_category']}\n"
                f"Our Desk ({self.var_our_loc.get()}): {row['our_status']}\n"
                f"Counterparty ({self.var_cp_loc.get()}): {row['cp_status']}\n"
                f"Currency ({self.var_currency.get()}): {row['ccy_status']}\n"
                f"Risk Assessment: {row['risk_summary']}\n\n"
                f"Holiday Details:\n{row['detail_text']}"
            )
            self._set_details_text(text)

    def _set_details_text(self, text: str):
        self.txt_details.configure(state="normal")
        self.txt_details.delete("1.0", tk.END)
        self.txt_details.insert("1.0", text)
        self.txt_details.configure(state="disabled")

    def export_excel_action(self):
        if not self.last_check_rows and not self.run_date_check():
            return
        our_code = LOCATION_TO_COUNTRY.get(self.var_our_loc.get(), "OUR")
        cp_code = LOCATION_TO_COUNTRY.get(self.var_cp_loc.get(), "CP")
        ccy = self.var_currency.get()
        td_compact = self.var_trade_date.get().strip().replace("-", "")
        default_filename = f"MM Check {td_compact} ({ccy}, {our_code}-{cp_code}).xlsx"

        filepath = filedialog.asksaveasfilename(
            title="Export Money Market Holiday Review",
            initialfile=default_filename,
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not filepath:
            return
        try:
            deal_params = {
                "our_loc": self.var_our_loc.get(),
                "cp_loc": self.var_cp_loc.get(),
                "currency": self.var_currency.get(),
                "convention": self.var_convention.get(),
                "trade_date": self.var_trade_date.get(),
                "maturity_date": self.var_maturity_date.get().strip(),
            }
            export_review_to_excel(filepath, deal_params, self.last_check_rows, self.engine, self.cal_year, self.cal_month)
            messagebox.showinfo(APP_TITLE, f"Excel exported successfully:\n{filepath}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Excel export failed:\n{exc}")

    # -------------------------------------------------------------------------
    # Tab 2: Holiday Calendar
    # -------------------------------------------------------------------------
    def _build_holiday_calendar_tab(self):
        top_bar = tk.Frame(self.tab_calendar, bg=CARD_BG, bd=1, relief="solid")
        top_bar.pack(fill="x", padx=4, pady=(8, 4))

        nav_frame = tk.Frame(top_bar, bg=CARD_BG)
        nav_frame.pack(side="left", padx=12, pady=6)

        tk.Button(nav_frame, text="< Prev", font=("Arial", 9, "bold"), bg="#E5E9F0", bd=0, padx=10, pady=4, command=self._prev_month).pack(side="left", padx=2)
        self.lbl_month_year = tk.Label(nav_frame, text="", font=("Arial", 12, "bold"), bg=CARD_BG, fg=HEADER_BG, width=16)
        self.lbl_month_year.pack(side="left", padx=6)
        tk.Button(nav_frame, text="Next >", font=("Arial", 9, "bold"), bg="#E5E9F0", bd=0, padx=10, pady=4, command=self._next_month).pack(side="left", padx=2)
        tk.Button(nav_frame, text="Today", font=("Arial", 9), bg=HEADER_BG, fg="#FFFFFF", bd=0, padx=10, pady=4, command=self._goto_today).pack(side="left", padx=(8, 10))

        tk.Label(nav_frame, text="Jump:", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK).pack(side="left", padx=(0, 3))
        ent_jump = tk.Entry(nav_frame, textvariable=self.var_cal_jump, font=("Arial", 9), width=11, bd=1, relief="solid")
        ent_jump.pack(side="left", padx=(0, 3), ipady=2)
        ent_jump.bind("<Return>", lambda e: self._jump_calendar_date())
        tk.Button(nav_frame, text="Go", font=("Arial", 8, "bold"), bg="#E5E9F0", bd=0, padx=8, pady=4, command=self._jump_calendar_date).pack(side="left")

        legend_wrap = tk.Frame(top_bar, bg=CARD_BG)
        legend_wrap.pack(side="right", padx=12, pady=4)

        legend_frame = tk.Frame(legend_wrap, bg=CARD_BG)
        legend_frame.pack(anchor="e")
        legend_items = [
            "Our Desk Closed", "Counterparty Desk Closed", "Both Desks Closed",
            "Settlement Restriction Alert", "No Holiday Flag", "Custom Holiday",
        ]
        for idx, name in enumerate(legend_items):
            r, c = divmod(idx, 3)
            cfg = STATUS_COLORS[name]
            tk.Label(
                legend_frame, text=name, font=("Arial", 8, "bold"), bg=cfg["bg"], fg=cfg["fg"],
                width=23, height=1, bd=0, highlightthickness=1, highlightbackground=cfg["border"], anchor="center",
            ).grid(row=r, column=c, padx=2, pady=1)

        deal_legend_frame = tk.Frame(legend_wrap, bg=CARD_BG)
        deal_legend_frame.pack(anchor="e", pady=(2, 0))
        tk.Label(deal_legend_frame, text="Deal Markers:", font=("Arial", 7, "bold"), bg=CARD_BG, fg=TEXT_MUTED).pack(side="left", padx=(0, 4))
        tk.Label(
            deal_legend_frame, text="Mat (Maturity)", font=("Arial", 7, "bold"),
            bg=MAT_BADGE_BG, fg=MAT_BADGE_FG, padx=6, pady=1,
            highlightthickness=1, highlightbackground="#D97706",
        ).pack(side="left", padx=2)
        tk.Label(
            deal_legend_frame, text="T-2 (Rollover)", font=("Arial", 7, "bold"),
            bg=T2_BADGE_BG, fg=T2_BADGE_FG, padx=6, pady=1,
            highlightthickness=1, highlightbackground="#0284C7",
        ).pack(side="left", padx=2)

        overlay_bar = tk.Frame(self.tab_calendar, bg=CARD_BG, bd=1, relief="solid")
        overlay_bar.pack(fill="x", padx=4, pady=(0, 4))

        ov_top = tk.Frame(overlay_bar, bg=CARD_BG)
        ov_top.pack(fill="x", padx=10, pady=(4, 2))
        ov_lbl = tk.Label(ov_top, text="Overlay Regions (JP incl. 12/31–01/03, EUR = ECB TARGET2):", font=("Arial", 8, "bold"), bg=CARD_BG, fg=HEADER_BG)
        ov_lbl.pack(side="left")
        self._overlay_labels.append(ov_lbl)
        tk.Button(ov_top, text="Clear Overlay", font=("Arial", 8), bg="#E5E9F0", fg=TEXT_DARK, bd=0, padx=8, pady=1, cursor="hand2", command=self._clear_overlay_regions).pack(side="right")

        ov_grid = tk.Frame(overlay_bar, bg=CARD_BG)
        ov_grid.pack(fill="x", padx=10, pady=(0, 4))
        for idx, (code, label, _, _) in enumerate(OVERLAY_REGIONS):
            text = label if code == "EUR" else code
            cb = tk.Checkbutton(
                ov_grid, text=text, variable=self.overlay_vars[code], font=("Segoe UI", 8),
                bg=CARD_BG, fg=TEXT_DARK, activebackground=CARD_BG, selectcolor="#FFFFFF",
                command=self.render_calendar,
            )
            cb.grid(row=0, column=idx, sticky="w", padx=(0, 4))
            ov_grid.columnconfigure(idx, weight=1)
            self._overlay_checks.append(cb)

        drag_bar = tk.Frame(self.tab_calendar, bg=CARD_BG, bd=1, relief="solid")
        drag_bar.pack(fill="x", padx=4, pady=(0, 6))
        tk.Label(drag_bar, text="Drag to Date (Right-click to clear manual tags):", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK).pack(side="left", padx=(12, 8), pady=5)
        for tag_name, status_key in DRAG_TAGS:
            cfg = STATUS_COLORS[status_key]
            pill = tk.Label(
                drag_bar, text=tag_name, font=("Arial", 8, "bold"), bg=cfg["bg"], fg=cfg["fg"],
                padx=10, pady=3, cursor="hand2", bd=0, highlightthickness=1, highlightbackground=cfg["border"],
            )
            pill.pack(side="left", padx=4, pady=4)
            pill.bind("<ButtonPress-1>", lambda e, t=tag_name, c=cfg: self._start_drag(e, t, c))
            pill.bind("<B1-Motion>", self._on_drag_motion)
            pill.bind("<ButtonRelease-1>", self._end_drag)

        body = tk.Frame(self.tab_calendar, bg=APP_BG)
        body.pack(fill="both", expand=True, padx=4, pady=(0, 6))

        self.cal_grid_frame = tk.Frame(body, bg=CARD_BG, bd=1, relief="solid")
        self.cal_grid_frame.pack(side="left", fill="both", expand=True, padx=(0, 8))

        right_panel = tk.Frame(body, bg=APP_BG, width=350)
        right_panel.pack(side="right", fill="y")
        right_panel.pack_propagate(False)

        detail_card = tk.Frame(right_panel, bg=CARD_BG, bd=1, relief="solid")
        detail_card.pack(fill="both", expand=True, pady=(0, 6))

        tk.Label(detail_card, text="Selected Date Details", font=("Arial", 10, "bold"), bg=HEADER_BG, fg="#FFFFFF", pady=6).pack(fill="x")
        self.txt_cal_detail = tk.Text(detail_card, font=("Arial", 9), bg=CARD_BG, fg=TEXT_DARK, bd=0, wrap="word", padx=10, pady=8, height=10)
        self.txt_cal_detail.pack(fill="both", expand=True)
        self.txt_cal_detail.configure(state="disabled")

        send_row = tk.Frame(detail_card, bg=CARD_BG)
        send_row.pack(fill="x", padx=8, pady=(0, 8))
        tk.Button(
            send_row, text="Set Trade Date", font=("Arial", 8, "bold"), bg=HEADER_BG, fg="#FFFFFF",
            bd=0, padx=8, pady=4, cursor="hand2", command=self._send_date_to_trade,
        ).pack(side="left", padx=(0, 6))
        tk.Button(
            send_row, text="Set Maturity Date", font=("Arial", 8, "bold"), bg="#2980B9", fg="#FFFFFF",
            bd=0, padx=8, pady=4, cursor="hand2", command=self._send_date_to_maturity,
        ).pack(side="left")

        list_card = tk.Frame(right_panel, bg=CARD_BG, bd=1, relief="solid")
        list_card.pack(fill="both", expand=True)

        tk.Label(list_card, text="Monthly Holidays & Deals", font=("Arial", 10, "bold"), bg=HEADER_BG, fg="#FFFFFF", pady=6).pack(fill="x")
        list_wrap = tk.Frame(list_card, bg=CARD_BG)
        list_wrap.pack(fill="both", expand=True, padx=6, pady=6)
        sb = tk.Scrollbar(list_wrap, orient="vertical")
        self.lst_cal_highlights = tk.Listbox(list_wrap, font=("Consolas", 8), bg=CARD_BG, fg=TEXT_DARK, bd=0, highlightthickness=0, activestyle="none", yscrollcommand=sb.set)
        sb.config(command=self.lst_cal_highlights.yview)
        self.lst_cal_highlights.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")
        self.lst_cal_highlights.bind("<<ListboxSelect>>", self._on_cal_list_select)

    def _clear_overlay_regions(self):
        for var in self.overlay_vars.values():
            var.set(False)
        self.render_calendar()

    def _jump_calendar_date(self):
        dt = parse_date_input(self.var_cal_jump.get())
        if dt is None:
            messagebox.showerror(APP_TITLE, "Invalid date. Use YYYYMMDD or YYYY-MM-DD.")
            return
        self.cal_year = dt.year
        self.cal_month = dt.month
        self.selected_cal_date = dt
        self._last_selected_cal_date = dt
        self.render_calendar()

    def _send_date_to_trade(self):
        dt = self.selected_cal_date or self._last_selected_cal_date
        if not dt:
            return
        self.var_trade_date.set(dt.strftime("%Y-%m-%d"))
        self.run_date_check()
        self.notebook.select(0)

    def _send_date_to_maturity(self):
        dt = self.selected_cal_date or self._last_selected_cal_date
        if not dt:
            return
        self.var_maturity_date.set(dt.strftime("%Y-%m-%d"))
        self.run_date_check()
        self.notebook.select(0)

    def _build_deal_events_index(self):
        idx = {}
        for rec in self.deal_log_store.records:
            status = normalize_status(rec.get("status", "Pending"))
            if status in ("Matured", "Rolled Over"):
                continue
            mat_str = (rec.get("maturity_date") or "").strip()
            t2_str = (rec.get("next_trade_date_t2") or rec.get("maturity_t2") or "").strip()
            if mat_str:
                idx.setdefault(mat_str, {"maturity": [], "t2": []})["maturity"].append(rec)
            if t2_str:
                idx.setdefault(t2_str, {"maturity": [], "t2": []})["t2"].append(rec)
        return idx

    def _prev_month(self):
        if self.cal_month == 1:
            self.cal_month = 12
            self.cal_year -= 1
        else:
            self.cal_month -= 1
        self.render_calendar()

    def _next_month(self):
        if self.cal_month == 12:
            self.cal_month = 1
            self.cal_year += 1
        else:
            self.cal_month += 1
        self.render_calendar()

    def _goto_today(self):
        today = datetime.date.today()
        self.cal_year = today.year
        self.cal_month = today.month
        self.selected_cal_date = today
        self._last_selected_cal_date = today
        self.render_calendar()

    def render_calendar(self):
        for w in self.cal_grid_frame.winfo_children():
            w.destroy()
        self._calendar_cells.clear()
        self._calendar_cell_meta.clear()
        self._cal_item_dates = []
        self._cal_day_labels = []
        self._cal_short_labels = []
        self._cal_mat_badges = []
        self._cal_t2_badges = []
        self._cal_manual_labels = []
        self._cal_header_labels = []
        self.lst_cal_highlights.delete(0, tk.END)

        self.lbl_month_year.config(text=f"{calendar.month_name[self.cal_month]} {self.cal_year}")

        scale = self._compute_ui_scale()
        hdr_size = max(9, int(round(10 * scale)))
        day_size = max(10, int(round(11 * scale)))
        short_size = max(8, int(round(9 * scale)))
        badge_size = max(7, int(round(8 * scale)))
        manual_size = max(7, int(round(7.5 * scale)))
        wrap_len = self._current_cal_wrap_len()

        days_header = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"]
        for c, d_name in enumerate(days_header):
            self.cal_grid_frame.columnconfigure(c, weight=1, uniform="cal_col")
            hdr_lbl = tk.Label(self.cal_grid_frame, text=d_name, font=("Arial", hdr_size, "bold"), bg=HEADER_BG, fg="#FFFFFF", pady=6)
            hdr_lbl.grid(row=0, column=c, sticky="nsew", padx=1, pady=1)
            self._cal_header_labels.append(hdr_lbl)

        cal = calendar.Calendar(firstweekday=6)
        weeks = cal.monthdatescalendar(self.cal_year, self.cal_month)

        our_loc = self.var_our_loc.get()
        cp_loc = self.var_cp_loc.get()
        currency = self.var_currency.get()
        overlay_codes = [code for code, var in self.overlay_vars.items() if var.get()]
        deal_events = self._build_deal_events_index()

        for r, week in enumerate(weeks, start=1):
            self.cal_grid_frame.rowconfigure(r, weight=1, uniform="cal_row")
            for c, dt in enumerate(week):
                in_month = dt.month == self.cal_month
                info = self.engine.evaluate_date(dt, our_loc, cp_loc, currency)
                cfg = STATUS_COLORS[info["status_category"]]

                bg_color = cfg["bg"] if in_month else "#F1F3F5"
                fg_color = cfg["fg"] if in_month else "#9AA5B1"
                default_border = cfg["border"] if in_month else "#D8DEE6"
                is_selected = dt == self.selected_cal_date

                ev = deal_events.get(info["date_str"], {"maturity": [], "t2": []})
                mat_cnt = len(ev["maturity"])
                t2_cnt = len(ev["t2"])

                ov_hits = self.engine.get_overlay_holiday_codes(dt, overlay_codes) if in_month else []

                cell = tk.Frame(
                    self.cal_grid_frame, bg=bg_color, bd=0,
                    highlightthickness=2 if is_selected else 1,
                    highlightbackground=SELECTED_BORDER if is_selected else default_border,
                    cursor="hand2",
                )
                cell.grid(row=r, column=c, sticky="nsew", padx=2, pady=2)
                cell.grid_propagate(False)
                cell.columnconfigure(0, weight=1)
                cell.rowconfigure(0, weight=0)
                cell.rowconfigure(1, weight=1)
                cell.rowconfigure(2, weight=0)

                self._calendar_cells[dt] = cell
                self._calendar_cell_meta[dt] = {"border": default_border}

                top_row = tk.Frame(cell, bg=bg_color)
                top_row.grid(row=0, column=0, sticky="ew", padx=6, pady=(3, 0))
                day_lbl = tk.Label(top_row, text=str(dt.day), font=("Arial", day_size, "bold"), bg=bg_color, fg=fg_color)
                day_lbl.pack(side="left")
                self._cal_day_labels.append(day_lbl)

                badge_lbl = None
                t2_badge_lbl = None
                if in_month and t2_cnt:
                    t2_badge_lbl = tk.Label(
                        top_row, text=f"{t2_cnt} T-2", font=("Arial", badge_size, "bold"),
                        bg=T2_BADGE_BG, fg=T2_BADGE_FG, padx=3, pady=0,
                        highlightthickness=1, highlightbackground="#0284C7",
                    )
                    t2_badge_lbl.pack(side="right", padx=(2, 0))
                    self._cal_t2_badges.append(t2_badge_lbl)
                if in_month and mat_cnt:
                    badge_lbl = tk.Label(
                        top_row, text=f"{mat_cnt} Mat", font=("Arial", badge_size, "bold"),
                        bg=MAT_BADGE_BG, fg=MAT_BADGE_FG, padx=3, pady=0,
                        highlightthickness=1, highlightbackground="#D97706",
                    )
                    badge_lbl.pack(side="right")
                    self._cal_mat_badges.append(badge_lbl)

                label_parts = [info["short_label"]] if in_month else []
                if ov_hits:
                    label_parts.append(",".join(ov_hits))
                short_lbl = tk.Label(
                    cell, text="\n".join(label_parts), font=("Arial", short_size, "bold"),
                    bg=bg_color, fg=fg_color, anchor="center", justify="center", wraplength=wrap_len,
                )
                short_lbl.grid(row=1, column=0, sticky="nsew", padx=4)
                self._cal_short_labels.append(short_lbl)

                manual_text = "*Manual" if (info["manual_tags"] and in_month) else ""
                manual_lbl = tk.Label(cell, text=manual_text, font=("Arial", manual_size, "italic"), bg=bg_color, fg=fg_color, anchor="e")
                manual_lbl.grid(row=2, column=0, sticky="se", padx=5, pady=(0, 2))
                self._cal_manual_labels.append(manual_lbl)

                bind_widgets = [cell, top_row, day_lbl, short_lbl, manual_lbl]
                if badge_lbl is not None:
                    bind_widgets.append(badge_lbl)
                if t2_badge_lbl is not None:
                    bind_widgets.append(t2_badge_lbl)
                for w in bind_widgets:
                    w.bind("<Button-1>", lambda e, d=dt: self._select_calendar_date(d))
                    w.bind("<Button-3>", lambda e, d=dt: self._remove_manual_holiday(d))

                if in_month:
                    if info["status_category"] != "No Holiday Flag" or ov_hits:
                        ov_str = f" [+{','.join(ov_hits)}]" if ov_hits else ""
                        self.lst_cal_highlights.insert(tk.END, f"{info['date_str']} HOL  {info['short_label']}{ov_str}")
                        self._cal_item_dates.append(dt)
                    if mat_cnt or t2_cnt:
                        parts = []
                        if mat_cnt:
                            parts.append(f"{mat_cnt} Mat")
                        if t2_cnt:
                            parts.append(f"{t2_cnt} T-2")
                        self.lst_cal_highlights.insert(tk.END, f"{info['date_str']} DEAL {'/'.join(parts)}")
                        self._cal_item_dates.append(dt)

        if self.lst_cal_highlights.size() == 0:
            self.lst_cal_highlights.insert(tk.END, "No holidays or open deals in this month.")

        self._show_calendar_date_detail(self.selected_cal_date)

    def _on_cal_list_select(self, event=None):
        sel = self.lst_cal_highlights.curselection()
        if not sel:
            return
        idx = sel[0]
        if 0 <= idx < len(self._cal_item_dates):
            self._select_calendar_date(self._cal_item_dates[idx])

    def _select_calendar_date(self, dt: datetime.date):
        if dt == self.selected_cal_date:
            return
        prev_dt = self.selected_cal_date
        self.selected_cal_date = dt
        if dt is not None:
            self._last_selected_cal_date = dt

        if prev_dt in self._calendar_cells:
            prev_border = self._calendar_cell_meta[prev_dt]["border"]
            self._calendar_cells[prev_dt].configure(highlightthickness=1, highlightbackground=prev_border)
        if dt in self._calendar_cells:
            self._calendar_cells[dt].configure(highlightthickness=2, highlightbackground=SELECTED_BORDER)
        self._show_calendar_date_detail(dt)

    def _remove_manual_holiday(self, dt: datetime.date):
        if self.custom_store.remove_date(dt):
            self.render_calendar()
            self.run_date_check()

    def _show_calendar_date_detail(self, dt: datetime.date):
        self.txt_cal_detail.configure(state="normal")
        self.txt_cal_detail.delete("1.0", tk.END)
        if dt is None:
            self.txt_cal_detail.insert("1.0", "No date selected.\n\nClick any date or press Tab to restore selection.")
            self.txt_cal_detail.configure(state="disabled")
            return

        info = self.engine.evaluate_date(dt, self.var_our_loc.get(), self.var_cp_loc.get(), self.var_currency.get())
        overlay_codes = [code for code, var in self.overlay_vars.items() if var.get()]
        ov_hits = self.engine.get_overlay_holiday_codes(dt, overlay_codes)
        deal_events = self._build_deal_events_index().get(info["date_str"], {"maturity": [], "t2": []})

        lines = [
            f"Date: {info['date_str']} ({dt.strftime('%A')})",
            f"Category: {info['status_category']}",
            f"Our Desk ({self.var_our_loc.get()}): {info['our_status']}",
            f"Counterparty ({self.var_cp_loc.get()}): {info['cp_status']}",
            f"Currency ({self.var_currency.get()}): {info['ccy_status']}",
            "",
            info["detail_text"],
        ]
        if ov_hits:
            lines.append("")
            lines.append("Overlay Holidays: " + ", ".join(ov_hits))
        if deal_events["maturity"]:
            lines.append("")
            lines.append("Maturity Deals:")
            for r in deal_events["maturity"]:
                lines.append(f"  • {r.get('deal_no')} ({r.get('currency')} {r.get('status')})")
        if deal_events["t2"]:
            lines.append("")
            lines.append("Rollover / T-2 Reminders:")
            for r in deal_events["t2"]:
                lines.append(f"  • {r.get('deal_no')} ({r.get('currency')} {r.get('status')})")

        self.txt_cal_detail.insert("1.0", "\n".join(lines))
        self.txt_cal_detail.configure(state="disabled")

    def _start_drag(self, event, tag_name: str, cfg: dict):
        self._drag_tag = tag_name
        self._drag_ghost = tk.Toplevel(self)
        self._drag_ghost.overrideredirect(True)
        self._drag_ghost.attributes("-topmost", True)
        tk.Label(self._drag_ghost, text=tag_name, font=("Arial", 8, "bold"), bg=cfg["bg"], fg=cfg["fg"], padx=8, pady=3, bd=0, highlightthickness=1, highlightbackground=cfg["border"]).pack()
        self._drag_ghost.geometry(f"+{event.x_root + 10}+{event.y_root + 10}")

    def _on_drag_motion(self, event):
        if self._drag_ghost:
            self._drag_ghost.geometry(f"+{event.x_root + 10}+{event.y_root + 10}")

    def _end_drag(self, event):
        if self._drag_ghost:
            self._drag_ghost.destroy()
            self._drag_ghost = None
        if not self._drag_tag:
            return
        x_root, y_root = event.x_root, event.y_root
        target_date = None
        for dt, cell in self._calendar_cells.items():
            cx, cy = cell.winfo_rootx(), cell.winfo_rooty()
            if cx <= x_root <= cx + cell.winfo_width() and cy <= y_root <= cy + cell.winfo_height():
                target_date = dt
                break
        if target_date is not None:
            self.custom_store.add_tag(target_date, self._drag_tag)
            self.selected_cal_date = target_date
            self.render_calendar()
            self.run_date_check()
        self._drag_tag = None

    # -------------------------------------------------------------------------
    # Tab 3: Deal Log
    # -------------------------------------------------------------------------
    def _build_deal_log_tab(self):
        top_card = tk.Frame(self.tab_log, bg=CARD_BG, bd=1, relief="solid")
        top_card.pack(fill="x", padx=4, pady=(8, 8))

        left_box = tk.Frame(top_card, bg=CARD_BG)
        left_box.pack(side="left", padx=14, pady=10)
        tk.Label(left_box, text="Deal Log (Sorted by Next Trade Date T-2)", font=("Arial", 12, "bold"), bg=CARD_BG, fg=HEADER_BG).pack(anchor="w")
        self.lbl_log_summary = tk.Label(left_box, text="0 saved deals", font=("Arial", 8), bg=CARD_BG, fg=TEXT_MUTED)
        self.lbl_log_summary.pack(anchor="w", pady=(2, 0))

        btn_box = tk.Frame(top_card, bg=CARD_BG)
        btn_box.pack(side="right", padx=14, pady=10)

        tk.Label(btn_box, text="Set Status:", font=("Arial", 9, "bold"), bg=CARD_BG, fg=TEXT_DARK).pack(side="left", padx=(0, 4))
        self.var_quick_status = tk.StringVar(value="Live")
        self.cb_quick_status = ttk.Combobox(btn_box, textvariable=self.var_quick_status, values=DEAL_STATUSES, state="readonly", font=("Arial", 9), width=11)
        self.cb_quick_status.pack(side="left", padx=(0, 4))
        self._bind_combobox_quick_search(self.cb_quick_status, DEAL_STATUSES)

        for label, bg, cmd in [
            ("Update Status", "#2980B9", self._update_selected_status),
            ("Edit in Check", HEADER_BG, self._load_selected_deal),
            ("Export Excel", "#1E7E34", self._export_deal_log_action),
            ("Delete", "#C0392B", self._delete_selected_deal),
        ]:
            tk.Button(
                btn_box, text=label, font=("Arial", 9, "bold"), bg=bg, fg="#FFFFFF", padx=10, pady=5, bd=0,
                highlightthickness=2, highlightbackground=CARD_BG, highlightcolor="#F59E0B", takefocus=1, cursor="hand2", command=cmd,
            ).pack(side="left", padx=(0, 8))

        legend_strip = tk.Frame(self.tab_log, bg=APP_BG)
        legend_strip.pack(fill="x", padx=6, pady=(0, 4))
        tk.Label(legend_strip, text=" Highlight: ", font=("Arial", 8, "bold"), bg=APP_BG, fg=TEXT_DARK).pack(side="left")
        for text, bg, fg in [
            (" Next Trade (T-2) <= 5d ", DUE_SOON_BG, DUE_SOON_FG),
            (" Next Trade (T-2) Past ", OVERDUE_BG, OVERDUE_FG),
            (" Matured / Rolled Over ", DONE_BG, DONE_FG),
        ]:
            tk.Label(legend_strip, text=text, font=("Arial", 8, "bold"), bg=bg, fg=fg, bd=1, relief="solid").pack(side="left", padx=4)
        tk.Label(legend_strip, text="(Up/Down to select, Enter or Double-click to edit in Check, Del to delete.)", font=("Arial", 8), bg=APP_BG, fg=TEXT_MUTED).pack(side="right")

        table_card = tk.Frame(self.tab_log, bg=CARD_BG, bd=1, relief="solid")
        table_card.pack(fill="both", expand=True, padx=4, pady=(0, 6))

        self._log_col_specs = [
            ("deal_no", "Deal No.", 155, "w"),
            ("ccy", "CCY", 54, "center"),
            ("deal_type", "Deal Type", 108, "w"),
            ("trade_date", "Trade Date", 92, "center"),
            ("value_date", "Value Date", 92, "center"),
            ("maturity_date", "Maturity Date", 96, "center"),
            ("amount", "Amount", 122, "e"),
            ("rate", "Rate (%)", 78, "e"),
            ("interest", "Interest", 104, "e"),
            ("status", "Status", 86, "center"),
            ("remarks", "Remarks", 150, "w"),
            ("next_trade_t2", "Next Trade (T-2)", 112, "center"),
        ]
        log_cols = tuple(c[0] for c in self._log_col_specs)
        self.log_tree = ttk.Treeview(table_card, columns=log_cols, show="headings")
        for col_id, text, width, anchor in self._log_col_specs:
            self.log_tree.heading(col_id, text=text)
            self.log_tree.column(col_id, width=width, anchor=anchor)

        self.log_tree.tag_configure("due_soon", background=DUE_SOON_BG, foreground=DUE_SOON_FG)
        self.log_tree.tag_configure("overdue", background=OVERDUE_BG, foreground=OVERDUE_FG)
        self.log_tree.tag_configure("done", background=DONE_BG, foreground=DONE_FG)
        self.log_tree.tag_configure("normal", background="#FFFFFF", foreground=TEXT_DARK)

        vsb = ttk.Scrollbar(table_card, orient="vertical", command=self.log_tree.yview)
        hsb = ttk.Scrollbar(table_card, orient="horizontal", command=self.log_tree.xview)
        self.log_tree.configure(yscrollcommand=vsb.set, xscrollcommand=hsb.set)
        self.log_tree.grid(row=0, column=0, sticky="nsew")
        vsb.grid(row=0, column=1, sticky="ns")
        hsb.grid(row=1, column=0, sticky="ew")
        table_card.rowconfigure(0, weight=1)
        table_card.columnconfigure(0, weight=1)

        self.log_tree.configure(takefocus=1, selectmode="extended")
        self._log_anchor_iid = None
        
        def _log_children():
            return list(self.log_tree.get_children())

        def _set_log_anchor(event=None):
            sel = self.log_tree.selection()
            if sel:
                self._log_anchor_iid = sel[-1]
            else:
                foc = self.log_tree.focus()
                if foc:
                    self._log_anchor_iid = foc
        
        def _shift_select_vertical(delta: int):
            children = _log_children()
            if not children:
                return "break"
            cur = self.log_tree.focus() or (self.log_tree.selection()[-1] if self.log_tree.selection() else children[0])
            if self._log_anchor_iid not in children:
                self._log_anchor_iid = cur
            cur_idx = children.index(cur)
            next_idx = max(0, min(len(children) - 1, cur_idx + delta))
            anchor_idx = children.index(self._log_anchor_iid)
            lo, hi = sorted((anchor_idx, next_idx))
            target_iid = children[next_idx]
            self.log_tree.selection_set(children[lo : hi + 1])
            self.log_tree.focus(target_iid)
            self.log_tree.see(target_iid)
            return "break"
        
        def _ctrl_move_vertical(delta: int):
            children = _log_children()
            if not children:
                return "break"
            cur = self.log_tree.focus() or children[0]
            cur_idx = children.index(cur)
            next_idx = max(0, min(len(children) - 1, cur_idx + delta))
            target_iid = children[next_idx]
            self.log_tree.focus(target_iid)
            self.log_tree.see(target_iid)
            return "break"
        
        def _ctrl_toggle_focus_selection(event=None):
            cur = self.log_tree.focus()
            if cur:
                self.log_tree.selection_toggle(cur)
                self._log_anchor_iid = cur
            return "break"
        
        def _scroll_horizontal(delta: int):
            self.log_tree.xview_scroll(delta, "units")
            return "break"

        self.log_tree.bind("<ButtonRelease-1>", _set_log_anchor, add="+")
        self.log_tree.bind("<Shift-Up>", lambda e: _shift_select_vertical(-1))
        self.log_tree.bind("<Shift-Down>", lambda e: _shift_select_vertical(1))
        self.log_tree.bind("<Control-Up>", lambda e: _ctrl_move_vertical(-1))
        self.log_tree.bind("<Control-Down>", lambda e: _ctrl_move_vertical(1))
        self.log_tree.bind("<Control-space>", _ctrl_toggle_focus_selection)
        self.log_tree.bind("<Shift-Left>", lambda e: _scroll_horizontal(-2))
        self.log_tree.bind("<Shift-Right>", lambda e: _scroll_horizontal(2))
        self.log_tree.bind("<Control-Left>", lambda e: _scroll_horizontal(-4))
        self.log_tree.bind("<Control-Right>", lambda e: _scroll_horizontal(4))


    def _focus_deal_log_tree(self):
        self.log_tree.focus_set()
        self._ensure_log_selection()

    def _ensure_log_selection(self):
        children = self.log_tree.get_children()
        if not children:
            return
        sel = self.log_tree.selection()
        target = sel[0] if sel else children[0]
        self.log_tree.selection_set(target)
        self.log_tree.focus(target)
        self.log_tree.see(target)

    def refresh_deal_log(self, select_id: str = None):
        prev_sel = self.log_tree.selection()
        keep_id = select_id or (prev_sel[0] if prev_sel else None)
        for item in self.log_tree.get_children():
            self.log_tree.delete(item)

        records = self.deal_log_store.list_sorted()
        today = datetime.date.today()

        for rec in records:
            status = normalize_status(rec.get("status", "Pending"))
            t2_str = rec.get("next_trade_date_t2") or rec.get("maturity_t2") or ""
            t2_dt = parse_date_input(t2_str)
            tag = "normal"
            if status in ("Matured", "Rolled Over"):
                tag = "done"
            elif t2_dt is not None:
                delta = (t2_dt - today).days
                if delta < 0:
                    tag = "overdue"
                elif delta <= 5:
                    tag = "due_soon"
            remarks_text = rec.get("remarks") or rec.get("note") or rec.get("counterparty_note") or "-"
            self.log_tree.insert(
                "", "end", iid=rec["id"],
                values=(
                    rec.get("deal_no") or rec.get("id", ""),
                    rec.get("currency", ""),
                    rec.get("deal_type") or rec.get("direction", "") or "-",
                    rec.get("trade_date", ""),
                    rec.get("value_date", ""),
                    rec.get("maturity_date", "") or "-",
                    format_amount_display(rec.get("amount", "")) or "-",
                    format_rate_display(rec.get("rate", "")) or "-",
                    format_interest_display(rec.get("interest", "")) or "-",
                    status,
                    remarks_text,
                    t2_str or "-",
                ),
                tags=(tag,),
            )

        children = self.log_tree.get_children()
        if children:
            target = keep_id if (keep_id and keep_id in children) else children[0]
            self.log_tree.selection_set(target)
            self.log_tree.focus(target)
            self.log_tree.see(target)

        self.lbl_log_summary.config(text=f"{len(records)} saved deal(s) | Stored locally at: {self.deal_log_store.filepath}")

    def _update_selected_status(self):
        sel = self.log_tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "Please select one or more deals to update status.")
            return
        new_status = self.var_quick_status.get()
        for rec_id in sel:
            self.deal_log_store.update_status(rec_id, new_status)
        self.refresh_deal_log(select_id=sel[0])
        self.render_calendar()

    def _load_record_into_form(self, rec: dict):
        if rec.get("our_loc") in LOCATIONS:
            self.var_our_loc.set(rec["our_loc"])
        if rec.get("cp_loc") in LOCATIONS:
            self.var_cp_loc.set(rec["cp_loc"])
        if rec.get("currency") in CURRENCIES:
            self.var_currency.set(rec["currency"])
        if rec.get("convention") in VALUE_DATE_CONVENTIONS:
            self.var_convention.set(rec["convention"])
        self.var_trade_date.set(rec.get("trade_date", ""))
        self.var_maturity_date.set(rec.get("maturity_date", ""))
        self.var_deal_no.set(rec.get("deal_no", ""))
        if rec.get("deal_type") in DEAL_TYPES:
            self.var_deal_type.set(rec["deal_type"])
        self.var_amount.set(format_amount_display(rec.get("amount", "")))
        self.var_rate.set(rec.get("rate", ""))
        self.var_interest.set(rec.get("interest", ""))
        self.interest_day_count = rec.get("day_count", "Auto (Market)")
        self.interest_custom_days = str(rec.get("custom_days", ""))
        self.var_status.set(normalize_status(rec.get("status", "Pending")))
        self.var_remarks.set(rec.get("remarks") or rec.get("note") or rec.get("counterparty_note", ""))

        self._enter_edit_mode(rec["id"], rec.get("deal_no") or rec["id"])
        self.run_date_check()
        self.notebook.select(0)
        self.ent_rate.focus_set()

    def _load_selected_deal(self):
        sel = self.log_tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "Please select a deal from the Deal Log first.")
            return
        rec = self.deal_log_store.get_record(sel[0])
        if rec:
            self._load_record_into_form(rec)

    def _delete_selected_deal(self):
        sel = self.log_tree.selection()
        if not sel:
            messagebox.showinfo(APP_TITLE, "Please select a deal to delete.")
            return
        if not messagebox.askyesno(APP_TITLE, f"Delete {len(sel)} selected deal record(s) from local Deal Log?"):
            return
        for rec_id in sel:
            if rec_id == self.editing_deal_id:
                self._exit_edit_mode(clear_feedback=True)
            self.deal_log_store.delete_record(rec_id)
        self.refresh_deal_log()
        self.render_calendar()

    def _export_deal_log_action(self):
        records = self.deal_log_store.list_sorted()
        if not records:
            messagebox.showinfo(APP_TITLE, "Deal Log is empty. Save at least one deal first.")
            return
        today_compact = datetime.date.today().strftime("%Y%m%d")
        filepath = filedialog.asksaveasfilename(
            title="Export Deal Log to Excel",
            initialfile=f"MM Deal Log {today_compact}.xlsx",
            defaultextension=".xlsx",
            filetypes=[("Excel Workbook", "*.xlsx")],
        )
        if not filepath:
            return
        try:
            export_deal_log_to_excel(filepath, records)
            messagebox.showinfo(APP_TITLE, f"Deal Log exported successfully:\n{filepath}")
        except Exception as exc:
            messagebox.showerror(APP_TITLE, f"Deal Log export failed:\n{exc}")


if __name__ == "__main__":
    app = MoneyMarketDeskApp()
    app.mainloop()
