import os
import re
import time
import shutil
import logging
import json
from datetime import datetime
from difflib import SequenceMatcher
import openpyxl
from dotenv import load_dotenv

load_dotenv()

EXCEL_PATH   = os.getenv("EXCEL_PATH", "")
DESKTOP_PATH = os.getenv("DESKTOP_EXCEL_PATH", "")

MONTH_SHEETS = {
    1: "ינואר  ", 2: "פברואר  ", 3: "מרץ ", 4: "אפריל  ",
    5: "מאי ", 6: "יוני ", 7: "יולי ", 8: "אוגוסט ",
    9: "ספטמבר ", 10: "אוקטובר ", 11: "נובמבר  ", 12: "דצמבר "
}

BASE_YEAR = 2026  # the calendar year the un-suffixed sheets above belong to

EXPENSE_START_ROW = 6
EXPENSE_END_ROW   = 111
INCOME_START_ROW  = 117
CAT_END_ROW       = 200
COL_NAME          = 3
COL_BUDGET        = 4  # column D
COL_EXP_START     = 5
COL_EXP_END       = 35
IDX_ROW_RE        = re.compile(r"!B(\d+)")

# Cache categories per sheet to avoid repeated slow reads
_cat_cache: dict = {}  # sheet_name -> (cats, timestamp)
CACHE_TTL = 120  # seconds


def sheet_for_month(month_num, year=None):
    """Sheet name for a given month, resolved to a specific calendar year.

    The original (un-suffixed) sheets belong to BASE_YEAR; any other year
    gets its own "<month> <year>" sheet, created via create_year_sheets().
    """
    if year is None:
        year = datetime.now().year
    if year == BASE_YEAR:
        return MONTH_SHEETS[month_num]
    return f"{MONTH_SHEETS[month_num].strip()} {year}"


def current_sheet():
    now = datetime.now()
    return sheet_for_month(now.month, now.year)


def default_year_for_month(month_num, years=None):
    """The relevant year for `month_num`: the current year if that month hasn't
    fully elapsed yet this year, otherwise the next year that has sheets."""
    if years is None:
        years = available_years()
    now = datetime.now()
    for year in years:
        if year > now.year or (year == now.year and month_num >= now.month):
            return year
    return max(years)


_years_cache = None  # (years_list, timestamp)


def available_years():
    """Years that have a full set of month sheets, ascending (always includes BASE_YEAR).
    Cached briefly since this opens the whole workbook just to read sheet names."""
    global _years_cache
    now = time.time()
    if _years_cache and now - _years_cache[1] < CACHE_TTL:
        return _years_cache[0]

    wb = _load_wb(write=False)
    try:
        names = set(wb.sheetnames)
    finally:
        wb.close()
    years = {BASE_YEAR}
    for num in range(1, 13):
        prefix = MONTH_SHEETS[num].strip()
        for name in names:
            stripped = name.strip()
            if stripped == prefix:
                continue
            if stripped.startswith(prefix + " ") and stripped[len(prefix):].strip().isdigit():
                years.add(int(stripped[len(prefix):].strip()))
    result = sorted(years)
    _years_cache = (result, now)
    return result


def create_year_sheets(year):
    """Create 12 blank sheets for `year` (budget + actual both empty), copied
    from the base month-sheet structure. Existing sheets for that year are
    left as-is (safe to call again). The base year's sheets are never touched.
    Each new sheet is placed right after its base month sheet, so e.g.
    "ינואר 2027" sits right next to "ינואר", instead of being appended at
    the very end of the tab list where it's easy to miss.
    """
    wb = _load_wb(write=True)
    created, skipped, created_titles = [], [], []
    try:
        for num in range(1, 13):
            base_name = MONTH_SHEETS[num]
            new_name = sheet_for_month(num, year)
            if new_name == base_name or new_name in wb.sheetnames:
                skipped.append(new_name.strip())
                continue
            new_ws = wb.copy_worksheet(wb[base_name])
            new_ws.title = new_name
            # copy_worksheet() doesn't carry over sheet-level view settings
            src_ws = wb[base_name]
            new_ws.sheet_view.rightToLeft = src_ws.sheet_view.rightToLeft
            new_ws.freeze_panes = src_ws.freeze_panes
            new_ws.sheet_properties.tabColor = src_ws.sheet_properties.tabColor
            for row_range in [(EXPENSE_START_ROW, EXPENSE_END_ROW), (INCOME_START_ROW, CAT_END_ROW)]:
                for r in range(row_range[0], row_range[1] + 1):
                    new_ws.cell(r, COL_BUDGET).value = None
                    for c in range(COL_EXP_START, COL_EXP_END + 1):
                        new_ws.cell(r, c).value = None
            created.append(new_name.strip())
            created_titles.append(new_name)

        if created_titles:
            new_titles = set(created_titles)
            order = [n for n in wb.sheetnames if n not in new_titles]
            rebuilt = []
            for n in order:
                rebuilt.append(n)
                for num in range(1, 13):
                    if n == MONTH_SHEETS[num]:
                        candidate = sheet_for_month(num, year)
                        if candidate in new_titles:
                            rebuilt.append(candidate)
            wb._sheets = [wb[n] for n in rebuilt]
    except Exception as e:
        wb.close()
        raise IOError(f"שגיאה ביצירת גיליונות לשנת {year}: {e}") from e

    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)
    except Exception as e:
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה בשמירת הקובץ: {e}") from e
    wb.close()
    _cat_cache.clear()
    global _years_cache
    _years_cache = None
    return created, skipped


def _last_action_path():
    ep = os.getenv("EXCEL_PATH", "")
    base = os.path.dirname(ep) if ep else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "last_action.json")


def _save_last_action(action):
    try:
        path = _last_action_path()
        if action is None:
            if os.path.exists(path):
                os.unlink(path)
        else:
            with open(path, "w", encoding="utf-8") as f:
                json.dump(action, f, ensure_ascii=False)
    except Exception as e:
        logging.warning("Failed to save last action: %s", e)


def load_last_action():
    try:
        path = _last_action_path()
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return None


def _parse_name(cell_val, idx_col_b):
    if isinstance(cell_val, str) and cell_val.startswith("="):
        m = IDX_ROW_RE.search(cell_val)
        if m:
            row = int(m.group(1))
            return idx_col_b[row - 1] if 0 <= row - 1 < len(idx_col_b) else None
        return None
    return cell_val


def _index_col_b(idx_ws):
    """Column B of the I N D E X sheet as a plain list (list[row-1] == that row's value).

    Looking this up cell-by-cell is fine on a normal worksheet, but very slow on a
    read_only one (each .cell() call re-scans); reading it once in bulk avoids that.
    """
    return [row[0] for row in idx_ws.iter_rows(min_col=2, max_col=2, values_only=True)]


def _sum_entries(ws, row):
    return sum(
        float(ws.cell(row, c).value)
        for c in range(COL_EXP_START, COL_EXP_END + 1)
        if isinstance(ws.cell(row, c).value, (int, float))
    )


def _load_wb(write=False):
    try:
        # read_only mode skips building the full writable model, which is far
        # faster for a file this size (~4s -> ~0.1s) and is safe since nothing
        # on this path writes through the handle.
        return openpyxl.load_workbook(EXCEL_PATH, read_only=not write)
    except Exception as e:
        raise IOError(
            f"לא ניתן לפתוח את קובץ ה-Excel - ייתכן שנשמר כרגע, נסה שוב ({type(e).__name__})"
        ) from e


def _build_row_list(ws, idx_col_b, start_row, end_row):
    items = []
    rows = ws.iter_rows(min_row=start_row, max_row=end_row,
                         min_col=1, max_col=COL_EXP_END, values_only=True)
    for r, vals in zip(range(start_row, end_row + 1), rows):
        name = _parse_name(vals[COL_NAME - 1], idx_col_b)
        if not name or str(name).strip() in ("", "#REF!", 'סה"כ כללי', "הכנסות", "סעיפי הוצאה "):
            continue
        total = sum(
            float(v) for v in vals[COL_EXP_START - 1:COL_EXP_END] if isinstance(v, (int, float))
        )
        budget_val = vals[COL_BUDGET - 1]
        budget = float(budget_val) if isinstance(budget_val, (int, float)) and budget_val > 0 else 0
        items.append({"row": r, "name": str(name).strip(), "actual": total, "budget": budget})
    return items


def get_categories(sheet_name=None):
    if not sheet_name:
        sheet_name = current_sheet()
    now = time.time()
    cached = _cat_cache.get(sheet_name)
    if cached and now - cached[1] < CACHE_TTL:
        return cached[0]

    wb = _load_wb(write=False)
    try:
        ws  = wb[sheet_name]
        idx_col_b = _index_col_b(wb["I N D E X "])
        cats = _build_row_list(ws, idx_col_b, EXPENSE_START_ROW, EXPENSE_END_ROW)
    finally:
        wb.close()

    for c in cats:
        c.setdefault("remaining", 0)
    _cat_cache[sheet_name] = (cats, now)
    return cats


def get_status(sheet_name=None):
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=False)
    try:
        ws  = wb[sheet_name]
        idx_col_b = _index_col_b(wb["I N D E X "])
        expenses = _build_row_list(ws, idx_col_b, EXPENSE_START_ROW, EXPENSE_END_ROW)
        income   = _build_row_list(ws, idx_col_b, INCOME_START_ROW, CAT_END_ROW)
    finally:
        wb.close()

    active_expenses = [c for c in expenses if c["actual"] > 0]
    active_income   = [c for c in income   if c["actual"] > 0]
    return active_expenses, active_income, sheet_name.strip()


def find_category(query, cats=None):
    if cats is None:
        cats = get_categories()
    q = query.strip()
    best, best_score = None, 0
    for cat in cats:
        name = cat["name"]
        if q in name or name.startswith(q):
            score = 0.85
        else:
            score = SequenceMatcher(None, q, name).ratio()
        if score > best_score:
            best_score = score
            best = cat
    return best, best_score


def find_categories_multi(query, cats=None, threshold=0.5, max_results=5):
    """Return all categories that match query above threshold, sorted by score desc."""
    if cats is None:
        cats = get_categories()
    q = query.strip()
    scored = []
    for cat in cats:
        name = cat["name"]
        if q in name or name.startswith(q):
            score = 0.85
        else:
            score = SequenceMatcher(None, q, name).ratio()
        if score >= threshold:
            scored.append((score, cat))
    scored.sort(key=lambda x: -x[0])
    return [(score, cat) for score, cat in scored[:max_results]]


def _wb_save_safe(wb, path):
    """Save workbook, stripping charts that openpyxl can't round-trip.

    Legacy charts crash openpyxl serialization: 'str' has no attribute 'to_tree'.
    wb.worksheets misses ChartSheet objects; wb._sheets covers everything.
    """
    for ws in wb._sheets:
        n = len(ws._charts) if hasattr(ws, "_charts") else 0
        if n:
            logging.info("Stripping %d chart(s) from sheet %r", n, ws.title)
        if hasattr(ws, "_charts"):
            ws._charts = []
        if hasattr(ws, "_images"):
            ws._images = []

    try:
        wb.save(path)
        return
    except AttributeError as e:
        if "to_tree" not in str(e):
            raise
        logging.warning("to_tree after chart strip — full traceback:", exc_info=True)

    from openpyxl.workbook.defined_name import DefinedNameList
    wb.defined_names = DefinedNameList()
    logging.warning("Also stripped defined_names — retrying save")
    wb.save(path)


def get_monthly_summary():
    """Return expense totals for every month that has any data (for trend chart)."""
    wb = _load_wb(write=False)
    try:
        idx_col_b = _index_col_b(wb["I N D E X "])
        result = []
        for month_num, sheet_name in MONTH_SHEETS.items():
            if sheet_name not in wb.sheetnames:
                continue
            ws = wb[sheet_name]
            expenses = _build_row_list(ws, idx_col_b, EXPENSE_START_ROW, EXPENSE_END_ROW)
            active = [c for c in expenses if c["actual"] > 0]
            total_exp = sum(c["actual"] for c in active)
            total_bud = sum(c["budget"] for c in active if c.get("budget", 0) > 0)
            if total_exp > 0 or total_bud > 0:
                result.append({
                    "month_num": month_num,
                    "month_name": sheet_name.strip(),
                    "total_exp": total_exp,
                    "total_budget": total_bud,
                    "categories": active,
                })
    finally:
        wb.close()
    return result


def reset_month(sheet_name=None, clear_actual=True, clear_budget=False):
    """Clear expense/income entries (columns E-AI) and/or budget targets (column D)."""
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=True)
    ws = wb[sheet_name]
    cleared = 0
    for row_range in [(EXPENSE_START_ROW, EXPENSE_END_ROW), (INCOME_START_ROW, CAT_END_ROW)]:
        for r in range(row_range[0], row_range[1] + 1):
            if clear_actual:
                for c in range(COL_EXP_START, COL_EXP_END + 1):
                    if ws.cell(r, c).value is not None:
                        ws.cell(r, c).value = None
                        cleared += 1
            if clear_budget and ws.cell(r, COL_BUDGET).value is not None:
                ws.cell(r, COL_BUDGET).value = None
                cleared += 1
    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)
    except PermissionError:
        wb.close()
        raise
    except Exception as e:
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה באיפוס: {e}") from e
    wb.close()
    _cat_cache.pop(sheet_name, None)
    return cleared


def transfer_budget(from_row, to_row, amount, sheet_name=None, from_name="", to_name=""):
    """Move `amount` from from_row's budget target to to_row's (column D)."""
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=True)
    ws = wb[sheet_name]
    from_val = ws.cell(from_row, COL_BUDGET).value
    to_val   = ws.cell(to_row,   COL_BUDGET).value
    from_bud = float(from_val) if isinstance(from_val, (int, float)) else 0.0
    to_bud   = float(to_val)   if isinstance(to_val,   (int, float)) else 0.0
    ws.cell(from_row, COL_BUDGET, max(0.0, from_bud - float(amount)))
    ws.cell(to_row,   COL_BUDGET, to_bud + float(amount))
    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)
    except PermissionError:
        wb.close()
        raise
    except Exception as e:
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה בהעברת תקציב: {e}") from e
    wb.close()
    _cat_cache.pop(sheet_name, None)
    _save_last_action({
        "type": "budget_transfer",
        "from_row": from_row,
        "to_row": to_row,
        "amount": float(amount),
        "sheet_name": sheet_name,
        "from_name": from_name,
        "to_name": to_name,
    })


def undo_expense(row_idx, col, sheet_name=None):
    """Clear a specific expense cell (for undo). Returns the removed amount."""
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=True)
    ws = wb[sheet_name]
    amount = ws.cell(row_idx, col).value
    ws.cell(row_idx, col).value = None
    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)
    except PermissionError:
        wb.close()
        raise PermissionError("הקובץ נעול - סגור את Excel ונסה שוב")
    except Exception as e:
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה בביטול: {e}") from e
    wb.close()
    _cat_cache.pop(sheet_name, None)
    _save_last_action(None)
    return float(amount) if isinstance(amount, (int, float)) else 0.0


def _recurring_path():
    ep = os.getenv("EXCEL_PATH", "")
    base = os.path.dirname(ep) if ep else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "recurring.json")


def load_recurring() -> list:
    try:
        path = _recurring_path()
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return []


def save_recurring(items: list):
    try:
        with open(_recurring_path(), "w", encoding="utf-8") as f:
            json.dump(items, f, ensure_ascii=False, indent=2)
    except Exception as e:
        logging.warning("Failed to save recurring: %s", e)


def apply_recurring(sheet_name=None):
    """Add all recurring payments to sheet. Returns list of result dicts."""
    if not sheet_name:
        sheet_name = current_sheet()
    items = load_recurring()
    results = []
    for item in items:
        row    = item.get("row")
        amount = item.get("amount", 0)
        name   = item.get("name", "?")
        try:
            res = add_expense(row, amount, sheet_name)
            results.append({"name": name, "amount": amount, "ok": True, "result": res})
        except Exception as e:
            results.append({"name": name, "amount": amount, "ok": False, "error": str(e)})
    return results


def set_budget(row_idx, amount, sheet_name=None):
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=True)
    ws = wb[sheet_name]
    ws.cell(row_idx, COL_BUDGET, float(amount))
    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)
    except PermissionError:
        wb.close()
        raise PermissionError("הקובץ נעול - סגור את Excel ונסה שוב")
    except Exception as e:
        logging.error("שגיאה בשמירת תקציב", exc_info=True)
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה בשמירת הקובץ: {type(e).__name__} - {e}") from e
    wb.close()
    _cat_cache.pop(sheet_name, None)


def add_expense(row_idx, amount, sheet_name=None):
    if not sheet_name:
        sheet_name = current_sheet()
    wb = _load_wb(write=True)
    ws = wb[sheet_name]
    next_col = None
    for c in range(COL_EXP_START, COL_EXP_END + 1):
        if not isinstance(ws.cell(row_idx, c).value, (int, float)):
            next_col = c
            break
    if next_col is None:
        wb.close()
        raise ValueError("אין מקום פנוי בשורת הקטגוריה")

    ws.cell(row_idx, next_col, float(amount))
    actual = _sum_entries(ws, row_idx)
    budget_val = ws.cell(row_idx, COL_BUDGET).value
    budget = float(budget_val) if isinstance(budget_val, (int, float)) and budget_val > 0 else 0
    remaining = round(budget - actual, 2) if budget > 0 else 0
    tmp_path = EXCEL_PATH + ".tmp"
    try:
        _wb_save_safe(wb, tmp_path)
        os.replace(tmp_path, EXCEL_PATH)  # atomic: no partial-write corruption
    except PermissionError:
        wb.close()
        raise PermissionError("הקובץ נעול - סגור את Excel ונסה שוב")
    except Exception as e:
        logging.error("שגיאה בשמירת קובץ Excel", exc_info=True)
        wb.close()
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        raise IOError(f"שגיאה בשמירת הקובץ: {type(e).__name__} - {e}") from e
    wb.close()

    # Invalidate cache so next read reflects the new entry
    _cat_cache.pop(sheet_name, None)

    # Save for undo
    _save_last_action({
        "type": "expense",
        "row": row_idx,
        "col": next_col,
        "amount": float(amount),
        "sheet_name": sheet_name,
    })

    # Copy updated local file back to Desktop (slow, but caller runs this in background)
    if DESKTOP_PATH:
        try:
            shutil.copy2(EXCEL_PATH, DESKTOP_PATH)
        except Exception as e:
            logging.warning("Desktop sync failed: %s", e)

    return {"budget": budget, "actual": actual, "remaining": remaining, "col": next_col}
