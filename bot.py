import os
import re
import asyncio
import logging
import shutil
import json
from datetime import time as dtime, datetime
from zoneinfo import ZoneInfo
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, filters, ContextTypes,
)
from dotenv import load_dotenv
import excel_handler

logging.basicConfig(format="%(asctime)s %(levelname)s %(message)s", level=logging.INFO)
logging.getLogger("httpx").setLevel(logging.WARNING)  # suppress HTTP logs that expose bot token

_WATCHED = [
    "TELEGRAM_BOT_TOKEN", "EXCEL_PATH",
    "GOOGLE_CLIENT_ID", "GOOGLE_CLIENT_SECRET",
    "GOOGLE_REFRESH_TOKEN", "GOOGLE_DRIVE_FOLDER_ID",
]

# Log what Railway actually injected into the process before we touch dotenv
logging.info("ENV before dotenv: %s",
             {k: ("SET" if k in os.environ else "MISSING") for k in _WATCHED})

# load_dotenv never overrides existing os.environ values (override=False default),
# so Railway-injected vars always win; /data/.env fills in only what's missing.
load_dotenv("/data/.env")
load_dotenv()

logging.info("ENV after  dotenv: %s",
             {k: ("SET" if os.getenv(k) else "MISSING") for k in _WATCHED})

TOKEN = os.getenv("TELEGRAM_BOT_TOKEN")
PAGE_SIZE = 8
CHAT_ID_FILE = os.path.join(os.path.dirname(__file__), "chat_id.txt")
ISRAEL_TZ = ZoneInfo("Asia/Jerusalem")

PAY_LABELS = {"cash": "💵 מזומן", "credit": "💳 אשראי"}


def save_chat_id(chat_id: int):
    with open(CHAT_ID_FILE, "w") as f:
        f.write(str(chat_id))


def load_chat_id():
    if os.path.exists(CHAT_ID_FILE):
        with open(CHAT_ID_FILE) as f:
            return int(f.read().strip())
    return None


def _chat_ids_path() -> str:
    ep = os.getenv("EXCEL_PATH", "")
    base = os.path.dirname(ep) if ep else os.path.dirname(os.path.abspath(__file__))
    return os.path.join(base, "chat_ids.json")


def _load_chat_ids_data() -> dict:
    path = _chat_ids_path()
    if os.path.exists(path):
        try:
            with open(path) as f:
                return json.load(f)
        except Exception:
            pass
    return {"ids": [], "names": {}}


def register_chat_id(chat_id: int, name: str = ""):
    data = _load_chat_ids_data()
    if chat_id not in data["ids"]:
        data["ids"].append(chat_id)
    if name:
        data.setdefault("names", {})[str(chat_id)] = name
    try:
        with open(_chat_ids_path(), "w") as f:
            json.dump(data, f)
    except Exception as e:
        logging.warning("Failed to save chat_ids: %s", e)


def load_all_chat_ids() -> list:
    return _load_chat_ids_data().get("ids", [])


def get_user_name(chat_id: int) -> str:
    data = _load_chat_ids_data()
    return data.get("names", {}).get(str(chat_id), "")


def fmt(n):
    return f"{n:,.0f}"


def format_status(expenses, income, month_name):
    total_income   = sum(c["actual"] for c in income)
    total_expenses = sum(c["actual"] for c in expenses)
    diff = total_income - total_expenses
    diff_icon = "📈" if diff >= 0 else "📉"
    diff_sign = "+" if diff >= 0 else ""

    lines = [
        f"\U0001f4ca *דוח {month_name}*\n",
        f"💰 הכנסות (בעל + אישה): *{fmt(total_income)} ₪*",
        f"💸 הוצאות: *{fmt(total_expenses)} ₪*",
        f"{diff_icon} הפרש: *{diff_sign}{fmt(diff)} ₪*",
    ]

    if expenses:
        budgeted = [c for c in expenses if c.get("budget", 0) > 0]
        if budgeted:
            total_bud    = sum(c["budget"] for c in budgeted)
            total_act    = sum(c["actual"] for c in budgeted)
            overrun_list = sorted(
                [(c, c["actual"] - c["budget"]) for c in budgeted if c["actual"] > c["budget"]],
                key=lambda x: -x[1],
            )
            surplus_list = sorted(
                [(c, c["budget"] - c["actual"]) for c in budgeted if c["budget"] > c["actual"]],
                key=lambda x: -x[1],
            )
            total_overrun = sum(a for _, a in overrun_list)
            total_surplus = sum(a for _, a in surplus_list)
            pct_used      = int(total_act / total_bud * 100) if total_bud > 0 else 0

            lines.append("")
            lines.append("*📌 סיכום תקציב:*")
            lines.append(f"   ניצול: *{fmt(total_act)} / {fmt(total_bud)} ₪*  ({pct_used}%)")

            if overrun_list:
                lines.append(f"\n🔴 *חריגות — {fmt(total_overrun)} ₪ סה\"כ:*")
                for cat, amt in overrun_list:
                    lines.append(f"   • {cat['name'][:28]}: *+{fmt(amt)} ₪*")

            if surplus_list:
                lines.append(f"\n💚 *עודפים זמינים — {fmt(total_surplus)} ₪:*")
                for cat, amt in surplus_list[:5]:
                    lines.append(f"   • {cat['name'][:28]}: {fmt(amt)} ₪")

            if overrun_list and surplus_list:
                coverable = min(total_overrun, total_surplus)
                if coverable >= total_overrun:
                    lines.append("\n✅ *ניתן לכסות את כל החריגות מהעודפים*")
                else:
                    lines.append(
                        f"\n💡 ניתן לכסות *{fmt(coverable)} ₪* מתוך {fmt(total_overrun)} ₪"
                        f"  (נשארת חריגה של *{fmt(total_overrun - coverable)} ₪*)"
                    )
            elif overrun_list:
                lines.append(f"\n⚠️ *אין עודפים — חריגה של {fmt(total_overrun)} ₪*")

        lines.append("")
        lines.append("*הוצאות לפי קטגוריה:*")
        for c in sorted(expenses, key=lambda x: -x["actual"]):
            budget = c.get("budget", 0)
            actual = c["actual"]
            name   = c["name"]
            if budget > 0:
                remaining = budget - actual
                pct = actual / budget
                if remaining < 0:
                    lines.append(f"  🔴 {name}: {fmt(actual)} / {fmt(budget)} ₪  ⚠️ +{fmt(abs(remaining))}")
                elif pct >= 0.85:
                    lines.append(f"  🟡 {name}: {fmt(actual)} / {fmt(budget)} ₪  ({fmt(remaining)} נותר)")
                else:
                    lines.append(f"  🟢 {name}: {fmt(actual)} / {fmt(budget)} ₪  ({fmt(remaining)} נותר)")
            else:
                lines.append(f"  ▪️ {name}: {fmt(actual)} ₪")

    return "\n".join(lines)


def format_expense_result(name, amount, result, pay_type=None, month_name=None):
    pay_label = PAY_LABELS.get(pay_type, "") if pay_type else ""
    month_str = f" ({month_name.strip()})" if month_name else ""
    budget    = result.get("budget", 0)
    actual    = result.get("actual", 0)
    remaining = result.get("remaining", 0)

    if budget > 0:
        pct = actual / budget
        if remaining < 0:
            status_icon = "🔴"
        elif pct >= 0.85:
            status_icon = "🟡"
        else:
            status_icon = "🟢"
    else:
        status_icon = "✅"

    line1 = f"{status_icon} נוספו *{fmt(amount)} ₪* לקטגוריית *{name}*{month_str}"
    if pay_label:
        line1 += f" — {pay_label}"
    lines = [line1, ""]

    if budget > 0:
        pct_display = int(pct * 100)
        lines.append(f"💰 תקציב: {fmt(budget)} ₪  |  📊 בוצע: {fmt(actual)} ₪  ({pct_display}%)")
        if remaining < 0:
            lines.append(f"⚠️ *חריגה של {fmt(abs(remaining))} ₪ מהתקציב!*")
        elif pct >= 0.85:
            lines.append(f"🟡 נותרו: *{fmt(remaining)} ₪* — מתקרב לתקציב")
        else:
            lines.append(f"🟢 נותרו: *{fmt(remaining)} ₪*")
    else:
        lines.append(f"📊 סה\"כ בקטגוריה: *{fmt(actual)} ₪*")

    return "\n".join(lines)


def make_pay_keyboard(row, amount):
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("💳 אשראי", callback_data=f"pay:credit:{row}:{amount}"),
            InlineKeyboardButton("💵 מזומן",  callback_data=f"pay:cash:{row}:{amount}"),
        ],
        [InlineKeyboardButton("❌ ביטול", callback_data="cancel")],
    ])


def make_budget_cat_keyboard(cats, page=0, month_num=None):
    sorted_cats = sorted(cats, key=lambda x: x["name"])
    chunk = sorted_cats[page * PAGE_SIZE: (page + 1) * PAGE_SIZE]
    m = month_num if month_num is not None else ""
    rows = []
    for c in chunk:
        budget = c.get("budget", 0)
        bstr   = f"{fmt(budget)}₪" if budget > 0 else "ללא יעד"
        label  = f"{c['name'][:18]} [{bstr}]"
        rows.append([InlineKeyboardButton(label[:32], callback_data=f"setbud:{c['row']}:{m}")])
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("◀️ הקודם", callback_data=f"budpage:{page - 1}:{m}"))
    if (page + 1) * PAGE_SIZE < len(sorted_cats):
        nav.append(InlineKeyboardButton("הבא ▶️",   callback_data=f"budpage:{page + 1}:{m}"))
    if nav:
        rows.append(nav)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    return InlineKeyboardMarkup(rows)


def make_budget_view_month_keyboard():
    current_month = datetime.now().month
    months = excel_handler.MONTH_SHEETS
    rows, row_btns = [], []
    for num in range(1, 13):
        label = months[num].strip()
        if num == current_month:
            label = f"• {label} •"
        row_btns.append(InlineKeyboardButton(label, callback_data=f"budviewmonth:{num}"))
        if len(row_btns) == 3:
            rows.append(row_btns); row_btns = []
    if row_btns:
        rows.append(row_btns)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    return InlineKeyboardMarkup(rows)


def make_budget_month_keyboard(row, amount):
    current_month = datetime.now().month
    months = excel_handler.MONTH_SHEETS
    rows = []
    row_btns = []
    for num in range(1, 13):
        label = months[num].strip()
        if num == current_month:
            label = f"• {label} •"
        row_btns.append(InlineKeyboardButton(
            label, callback_data=f"budmonth:{num}:{row}:{amount}"
        ))
        if len(row_btns) == 3:
            rows.append(row_btns)
            row_btns = []
    if row_btns:
        rows.append(row_btns)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    return InlineKeyboardMarkup(rows)


def make_month_keyboard(pay_type, row, amount):
    current_month = datetime.now().month
    months = excel_handler.MONTH_SHEETS
    rows = []
    row_btns = []
    for num in range(1, 13):
        label = months[num].strip()
        if num == current_month:
            label = f"• {label} •"
        row_btns.append(InlineKeyboardButton(
            label, callback_data=f"month:{num}:{pay_type}:{row}:{amount}"
        ))
        if len(row_btns) == 3:
            rows.append(row_btns)
            row_btns = []
    if row_btns:
        rows.append(row_btns)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    return InlineKeyboardMarkup(rows)


async def send_daily_report(context: ContextTypes.DEFAULT_TYPE):
    chat_ids = load_all_chat_ids()
    if not chat_ids:
        fallback = load_chat_id()
        if fallback:
            chat_ids = [fallback]
    if not chat_ids:
        return
    try:
        expenses, income, month = excel_handler.get_status()
    except Exception as e:
        logging.error("daily report failed: %s", e)
        return
    if not expenses and not income:
        return
    text = format_status(expenses, income, month)
    for cid in chat_ids:
        try:
            await context.bot.send_message(chat_id=cid, text=text, parse_mode="Markdown")
        except Exception as e:
            logging.warning("Daily report to %s failed: %s", cid, e)


def make_cat_keyboard(cats, amount, page=0):
    # Sort: categories with existing expenses first, then alphabetically
    sorted_cats = sorted(cats, key=lambda x: (-x["actual"], x["name"]))
    chunk = sorted_cats[page * PAGE_SIZE: (page + 1) * PAGE_SIZE]

    rows = []
    pair = []
    for c in chunk:
        label = c["name"][:22]
        pair.append(InlineKeyboardButton(label, callback_data=f"cat:{c['row']}:{amount}"))
        if len(pair) == 2:
            rows.append(pair); pair = []
    if pair:
        rows.append(pair)

    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("◀️ הקודם", callback_data=f"page:{page-1}:{amount}"))
    if (page + 1) * PAGE_SIZE < len(sorted_cats):
        nav.append(InlineKeyboardButton("הבא ▶️",   callback_data=f"page:{page+1}:{amount}"))
    if nav:
        rows.append(nav)

    return InlineKeyboardMarkup(rows)


async def cmd_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    chat_id = update.effective_chat.id
    first_name = (update.effective_user.first_name or "") if update.effective_user else ""
    save_chat_id(chat_id)
    register_chat_id(chat_id, first_name)
    await update.message.reply_text(
        "שלום! אני בוט ניהול התקציב המשפחתי \U0001f4b0\n\n"
        "פקודות:\n"
        "• /status - דוח מצב חודשי\n"
        "• /trend - גרף מגמה שנתי עם חריגות\n"
        "• /pie - עוגת התפלגות הוצאות + איפה לחסוך\n"
        "• /dashboard - ויזואליזציה + ניתוח חריגות\n"
        "• /budget - עדכון יעדי תקציב לפי קטגוריה\n"
        "• /recurring - תשלומים קבועים (משכנתא, מנויים...)\n"
        "• /applyrecurring - הוסף כל התשלומים הקבועים לחודש\n"
        "• /resetmonth - איפוס יעד/ביצוע לחודש נבחר\n"
        "• /newyear - ארכוב ופתיחת שנה חדשה (כל 12 החודשים)\n"
        "• /undo - בטל את ההוצאה/העברה האחרונה\n"
        "• /export - הורד קובץ האקסל\n\n"
        "הוספת הוצאה:\n"
        "• שלח `קטגוריה סכום` (לדוגמה: `דלק 150`)\n"
        "• או רק סכום ואני אציג רשימת קטגוריות\n\n"
        "✅ נרשמת לדוח יומי אוטומטי בשעה 08:00"
    )


async def cmd_dashboard(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        expenses, income, month = excel_handler.get_status()
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה: {e}")
        return

    active = [c for c in expenses if c["actual"] > 0]
    if not active:
        await update.message.reply_text("אין נתוני הוצאות לחודש הנוכחי")
        return

    active.sort(key=lambda x: -x["actual"])
    total_exp = sum(c["actual"] for c in active)
    total_inc = sum(c["actual"] for c in income)
    diff = total_inc - total_exp
    pct = (total_exp / total_inc * 100) if total_inc > 0 else 0
    diff_icon = "📈" if diff >= 0 else "📉"
    diff_sign = "+" if diff >= 0 else ""
    max_val = active[0]["actual"] if active else 1
    BAR_W = 9

    lines = [
        f"📊 *דוח {month}*\n",
        f"💰 הכנסות:  *{fmt(total_inc)} ₪*",
        f"💸 הוצאות:  *{fmt(total_exp)} ₪*  ({pct:.0f}%)",
        f"{diff_icon} נותר:     *{diff_sign}{fmt(diff)} ₪*",
        "",
        "━━━━━━━━━━━━━━━━━━━━━━",
    ]

    RLM = "‏"  # Right-to-Left Mark — forces RTL paragraph direction

    overruns = []
    for c in active[:15]:
        actual = c["actual"]
        budget = c.get("budget", 0)
        name   = c["name"]

        if budget > 0:
            pct    = actual / budget
            filled = min(int(pct * BAR_W), BAR_W)
            bar    = "█" * filled + "░" * (BAR_W - filled)
            bar_label = f"{fmt(actual)} / {fmt(budget)} ₪  ({int(pct * 100)}%)"
            if actual > budget:
                icon = "🔴"
                overruns.append((name, actual - budget, budget))
            elif pct >= 0.85:
                icon = "🟡"
            else:
                icon = "🟢"
        else:
            filled    = max(1, int((actual / max_val) * BAR_W))
            bar       = "█" * filled + "░" * (BAR_W - filled)
            bar_label = f"{fmt(actual)} ₪"
            icon      = "▪️"

        lines.append(f"{RLM}{icon} *{name}*")
        lines.append(f"   {bar} {bar_label}")
        if budget > 0 and actual > budget:
            lines.append(f"{RLM}   ⚠️ חריגה: +{fmt(actual - budget)} ₪")
        elif budget > 0 and pct >= 0.85 and actual <= budget:
            lines.append(f"{RLM}   🟡 נותר: {fmt(int(budget - actual))} ₪")

    lines.append("━━━━━━━━━━━━━━━━━━━━━━")

    if overruns:
        overruns.sort(key=lambda x: -x[1])
        lines.append("\n⚠️ *חריגות מהתקציב:*")
        for name, over, budget in overruns:
            pct_over = (over / budget * 100)
            lines.append(f"  • {name}: +{fmt(over)} ₪  ({pct_over:.0f}% מעל)")

    top3 = [c["name"] for c in active[:3]]
    lines.append(f"\n🎯 *לאן לשים דגש:* {', '.join(top3)}")

    await update.message.reply_text("\n".join(lines))


async def cmd_upload(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Accept an Excel file sent to the bot and save it as the budget file."""
    saved_id = load_chat_id()
    if saved_id and update.effective_chat.id != saved_id:
        return  # ignore unknown senders

    doc = update.message.document if update.message else None
    if not doc or not doc.file_name.endswith(".xlsx"):
        await update.message.reply_text("📎 שלח קובץ Excel (.xlsx) כקובץ מצורף")
        return

    excel_path = os.getenv("EXCEL_PATH", "")
    if not excel_path:
        await update.message.reply_text("⚠️ EXCEL_PATH לא מוגדר")
        return

    tmp_path = excel_path + ".upload.xlsx"  # must end in .xlsx so openpyxl accepts it
    try:
        tg_file = await context.bot.get_file(doc.file_id)
        await tg_file.download_to_drive(tmp_path)

        # Validate before replacing — catch corrupted uploads early
        import openpyxl as _openpyxl
        try:
            _openpyxl.load_workbook(tmp_path, read_only=True).close()
        except Exception as val_err:
            os.unlink(tmp_path)
            await update.message.reply_text(f"⚠️ הקובץ שנשלח לא תקין (xlsx פגום): {val_err}")
            return

        os.replace(tmp_path, excel_path)  # atomic swap — no partial-write corruption
        excel_handler._cat_cache.clear()
        size_kb = doc.file_size / 1024
        await update.message.reply_text(
            f"✅ קובץ האקסל עודכן בהצלחה ({size_kb:.0f} KB)\n"
            f"השתמש ב-/status לבדוק שהנתונים נכונים"
        )
    except Exception as e:
        try:
            os.unlink(tmp_path)
        except OSError:
            pass
        await update.message.reply_text(f"⚠️ שגיאה בהעלאת הקובץ: {e}")


async def cmd_export(update: Update, context: ContextTypes.DEFAULT_TYPE):
    excel_path = os.getenv("EXCEL_PATH", "")
    if not excel_path or not os.path.exists(excel_path):
        await update.message.reply_text("⚠️ קובץ האקסל לא נמצא")
        return
    await update.message.reply_document(
        document=open(excel_path, "rb"),
        filename="תקציב_משפחתי_2026.xlsx",
        caption="📊 קובץ תקציב משפחתי עדכני",
    )


async def cmd_status(update: Update, context: ContextTypes.DEFAULT_TYPE):
    try:
        expenses, income, month = excel_handler.get_status()
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה בקריאת הנתונים: {e}")
        return
    if not expenses and not income:
        await update.message.reply_text("לא נמצאו נתונים לחודש הנוכחי")
        return
    budgeted  = [c for c in expenses if c.get("budget", 0) > 0]
    overruns  = [c for c in budgeted if c["actual"] > c["budget"]]
    surpluses = [c for c in budgeted if c["budget"] > c["actual"]]
    kb = (
        InlineKeyboardMarkup([[InlineKeyboardButton("⚖️ אזן תקציב", callback_data="rebalance")]])
        if overruns and surpluses else None
    )
    await update.message.reply_text(
        format_status(expenses, income, month), parse_mode="Markdown", reply_markup=kb
    )


async def cmd_backup(update: Update, context: ContextTypes.DEFAULT_TYPE):
    excel_path = os.getenv("EXCEL_PATH", "")
    if not excel_path or not os.path.exists(excel_path):
        await update.message.reply_text("⚠️ קובץ האקסל לא נמצא")
        return

    # Diagnostic: show which Drive vars are actually visible to the process
    drive_vars = {
        "GOOGLE_CLIENT_ID":     os.getenv("GOOGLE_CLIENT_ID"),
        "GOOGLE_CLIENT_SECRET": os.getenv("GOOGLE_CLIENT_SECRET"),
        "GOOGLE_REFRESH_TOKEN": os.getenv("GOOGLE_REFRESH_TOKEN"),
        "GOOGLE_DRIVE_FOLDER_ID": os.getenv("GOOGLE_DRIVE_FOLDER_ID"),
    }
    missing = [k for k, v in drive_vars.items() if not v]
    logging.info("Drive vars visible to process: %s",
                 {k: ("SET" if v else "MISSING") for k, v in drive_vars.items()})

    if missing:
        await update.message.reply_text(
            f"⚠️ משתני סביבה חסרים לבוט (לא מוגדרים ב-/data/.env):\n"
            + "\n".join(f"  • {k}" for k in missing)
            + "\n\nהוסף אותם ל-/data/.env ב-Railway Shell"
        )
        return

    await update.message.reply_text("⏳ מגבה ל-Google Drive...")
    import drive_backup
    success, msg = drive_backup.backup_to_drive(excel_path)
    await update.message.reply_text(msg)


async def cmd_budget(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Ask which month's budget targets to view/update."""
    kb = make_budget_view_month_keyboard()
    await update.message.reply_text(
        "💰 *יעדי תקציב*\n\nבחר חודש לצפייה ועדכון:",
        reply_markup=kb, parse_mode="Markdown"
    )


async def cmd_resetmonth(update: Update, context: ContextTypes.DEFAULT_TYPE):
    current_month = datetime.now().month
    months = excel_handler.MONTH_SHEETS
    rows, row_btns = [], []
    for num in range(1, 13):
        label = months[num].strip()
        if num == current_month:
            label = f"• {label} •"
        row_btns.append(InlineKeyboardButton(label, callback_data=f"resetmonth:{num}"))
        if len(row_btns) == 3:
            rows.append(row_btns); row_btns = []
    if row_btns:
        rows.append(row_btns)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    await update.message.reply_text(
        "🗑️ *איפוס חודש*\n\n"
        "בחר את החודש שרוצה לאפס:\n"
        "_(בשלב הבא תבחר מה בדיוק לאפס — יעד, ביצוע, או הכל)_",
        reply_markup=InlineKeyboardMarkup(rows),
        parse_mode="Markdown",
    )


async def cmd_newyear(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Archive the current file, then reset all 12 months for a fresh year."""
    year = datetime.now().year
    await update.message.reply_text(
        f"🎊 *פתיחת שנה חדשה*\n\n"
        f"זה יארכיב קודם את כל נתוני {year} (יישלח אליך קובץ מלא),\n"
        f"ורק אחר כך יאפס את *כל 12 החודשים* יחד.\n\n"
        f"מה לאפס בכל החודשים?",
        reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("📊 ביצוע (הוצאות) בלבד", callback_data="newyearwhat:actual")],
            [InlineKeyboardButton("🎯 יעד (תקציב) בלבד",     callback_data="newyearwhat:budget")],
            [InlineKeyboardButton("🗑️ הכל (יעד + ביצוע)",    callback_data="newyearwhat:both")],
            [InlineKeyboardButton("❌ ביטול", callback_data="cancel")],
        ]),
        parse_mode="Markdown",
    )


async def cmd_who(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Show all registered users (those who did /start)."""
    data = _load_chat_ids_data()
    ids   = data.get("ids", [])
    names = data.get("names", {})
    if not ids:
        await update.message.reply_text(
            "❌ אף משתמש לא רשום עדיין!\n\n"
            "שניכם צריכים לשלוח /start לבוט כדי להירשם ולקבל התראות."
        )
        return
    lines = [f"👥 *משתמשים רשומים ({len(ids)}):*\n"]
    for cid in ids:
        name = names.get(str(cid), "(ללא שם)")
        me   = " ← אתה" if cid == update.effective_chat.id else ""
        lines.append(f"  • {name} (ID: `{cid}`){me}")
    if len(ids) == 1:
        lines.append("\n⚠️ רק אדם אחד רשום — הצד השני צריך לשלוח /start!")
    else:
        lines.append("\n✅ שניכם רשומים — התראות יעבדו")
    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")


async def cmd_debug(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Diagnose Excel file: list sheet names and check expected sheets exist."""
    import traceback
    import openpyxl

    excel_path = os.getenv("EXCEL_PATH", "")
    data_dir = os.path.dirname(excel_path) or "/data"
    lines = [f"📁 EXCEL_PATH: {excel_path}"]

    # List all files in /data to surface backups
    try:
        data_files = sorted(os.listdir(data_dir))
        lines.append(f"\n📂 קבצים ב-{data_dir}:")
        for f in data_files:
            fp = os.path.join(data_dir, f)
            sz = os.path.getsize(fp) / 1024
            lines.append(f"  {f}  ({sz:.0f} KB)")
    except Exception as dir_err:
        lines.append(f"  (שגיאה בקריאת תיקייה: {dir_err})")

    if not excel_path:
        lines.append("❌ EXCEL_PATH לא מוגדר")
        await update.message.reply_text("\n".join(lines), parse_mode="Markdown")
        return

    if not os.path.exists(excel_path):
        lines.append(f"❌ הקובץ לא קיים: `{excel_path}`")
        await update.message.reply_text("\n".join(lines), parse_mode="Markdown")
        return

    size_kb = os.path.getsize(excel_path) / 1024
    lines.append(f"📦 גודל: {size_kb:.0f} KB")

    try:
        wb = openpyxl.load_workbook(excel_path, read_only=True)
        sheet_names = wb.sheetnames
        wb.close()
        lines.append(f"\n✅ הקובץ נפתח בהצלחה")
        lines.append(f"📋 גיליונות ({len(sheet_names)}):")
        for s in sheet_names:
            lines.append(f"  • `{repr(s)}`")

        expected_index = "I N D E X "
        if expected_index in sheet_names:
            lines.append(f"\n✅ גיליון INDEX נמצא: `{repr(expected_index)}`")
        else:
            lines.append(f"\n❌ גיליון INDEX חסר! מחפש: `{repr(expected_index)}`")
            idx_like = [s for s in sheet_names if "index" in s.lower() or "INDEX" in s]
            if idx_like:
                lines.append(f"   אולי: {idx_like}")

        current = excel_handler.current_sheet()
        if current in sheet_names:
            lines.append(f"✅ גיליון חודש נוכחי נמצא: `{repr(current)}`")
        else:
            lines.append(f"❌ גיליון חודש נוכחי חסר! מחפש: `{repr(current)}`")

    except Exception as e:
        lines.append(f"\n❌ שגיאה בפתיחת הקובץ:")
        lines.append(f"```\n{traceback.format_exc()}\n```")

    await update.message.reply_text("\n".join(lines), parse_mode="Markdown")


async def _handle_multiline(update: Update, context: ContextTypes.DEFAULT_TYPE, lines: list):
    """Process multiple 'category amount' lines in one message as a batch."""
    loop = asyncio.get_event_loop()
    try:
        cats = excel_handler.get_categories()
        sheet_name = excel_handler.current_sheet()
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה: {e}")
        return

    results = []
    successes = []
    sender_id = update.effective_chat.id
    sender_name = get_user_name(sender_id) or "בן/בת זוג"

    for line in lines:
        nums = re.findall(r"\d+(?:\.\d+)?", line)
        if not nums:
            results.append(f"⚠️ '{line[:20]}': אין מספר")
            continue
        amount = float(nums[0])
        cat_query = re.sub(r"\d+(?:\.\d+)?", "", line)
        cat_query = re.sub(r"\b(שקל|שקלים|ש\"ח|שח|₪|על|ב|ל)\b", "", cat_query).strip()
        if not cat_query:
            results.append(f"⚠️ {fmt(amount)} ₪: לא זוהתה קטגוריה")
            continue

        matches = excel_handler.find_categories_multi(cat_query, cats)
        if not matches:
            results.append(f"⚠️ '{cat_query}': קטגוריה לא נמצאה")
            continue
        if len(matches) > 1 and matches[0][0] < 75:
            names = " / ".join(c["name"] for _, c in matches[:3])
            results.append(f"⚠️ '{cat_query}': לא ברור — {names}?")
            continue

        _, cat = matches[0]
        try:
            result = await loop.run_in_executor(
                None, excel_handler.add_expense, cat["row"], amount, sheet_name
            )
            remaining = result.get("remaining", 0)
            budget    = result.get("budget", 0)
            over = f" ⚠️ חריגה {fmt(abs(remaining))} ₪" if budget > 0 and remaining < 0 else ""
            results.append(f"✅ *{cat['name']}* — {fmt(amount)} ₪{over}")
            successes.append({"name": cat["name"], "amount": amount})
        except Exception as exc:
            results.append(f"⚠️ *{cat['name']}*: {exc}")

    await update.message.reply_text(
        f"*הוספת {len(successes)} הוצאות ({sheet_name.strip()}):*\n" + "\n".join(results),
        parse_mode="Markdown",
    )

    if successes:
        notif_lines = "\n".join(f"  • {s['name']}: {fmt(s['amount'])} ₪" for s in successes)
        notif = (
            f"📢 *{sender_name}* הוסיף/ה {len(successes)} הוצאות ({sheet_name.strip()}):\n"
            f"{notif_lines}"
        )
        for other_id in load_all_chat_ids():
            if other_id != sender_id:
                try:
                    await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                except Exception as e:
                    logging.warning("Batch notification to %s failed: %s", other_id, e)


async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text.strip()

    # Recurring payment flow: waiting for amount after user picked a category
    if context.user_data.get("pending_recurring_cat"):
        nums = re.findall(r"\d+(?:\.\d+)?", text)
        if not nums:
            await update.message.reply_text("נא לשלוח סכום חודשי (מספר בלבד, לדוגמה: 150)")
            return
        amount = float(nums[0])
        pr = context.user_data.pop("pending_recurring_cat")
        items = excel_handler.load_recurring()
        if any(i["row"] == pr["row"] for i in items):
            await update.message.reply_text(f"⚠️ *{pr['name']}* כבר קיים ברשימת התשלומים הקבועים", parse_mode="Markdown")
            return
        items.append({"row": pr["row"], "name": pr["name"], "amount": amount})
        excel_handler.save_recurring(items)
        await update.message.reply_text(
            f"✅ *{pr['name']}* — *{fmt(amount)} ₪/חודש* נוסף לתשלומים הקבועים\n"
            f"סה\"כ {len(items)} תשלומים קבועים\n\n"
            f"השתמש ב-/applyrecurring להחלתם על החודש הנוכחי",
            parse_mode="Markdown",
        )
        return

    # Budget update flow: waiting for amount after user picked a category
    if context.user_data.get("pending_budget"):
        nums = re.findall(r"\d+(?:\.\d+)?", text)
        if not nums:
            await update.message.reply_text("נא לשלוח סכום (מספר בלבד, לדוגמה: 4000)")
            return
        amount = float(nums[0])
        pb = context.user_data.pop("pending_budget")
        month_num = pb.get("month_num")
        if month_num is None:
            kb = make_budget_month_keyboard(pb["row"], amount)
            await update.message.reply_text(
                f"💰 *{pb['name']}* — *{fmt(amount)} ₪*\nבחר חודש לעדכון:",
                reply_markup=kb, parse_mode="Markdown"
            )
            return
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        loop = asyncio.get_event_loop()
        try:
            await loop.run_in_executor(None, excel_handler.set_budget, pb["row"], amount, sheet_name)
        except Exception as exc:
            logging.error("set_budget failed: %s", exc)
            await update.message.reply_text(f"⚠️ שגיאה בשמירת תקציב: {exc}")
            return
        kb = InlineKeyboardMarkup([
            [InlineKeyboardButton(f"✏️ עדכן שוב את {pb['name'][:20]}", callback_data=f"setbud:{pb['row']}:{month_num}")],
            [InlineKeyboardButton(f"📋 קטגוריה אחרת ({sheet_name.strip()})", callback_data=f"budviewmonth:{month_num}")],
        ])
        await update.message.reply_text(
            f"✅ *תקציב עודכן*\n"
            f"קטגוריה: *{pb['name']}*\n"
            f"חודש: {sheet_name.strip()}\n"
            f"יעד חדש: *{fmt(amount)} ₪*",
            parse_mode="Markdown",
            reply_markup=kb,
        )
        return

    # Multi-line batch: each line must contain at least one digit
    lines = [l.strip() for l in text.split("\n") if l.strip()]
    if len(lines) > 1 and all(re.search(r"\d", l) for l in lines):
        await _handle_multiline(update, context, lines)
        return

    numbers = re.findall(r"\d+(?:\.\d+)?", text)

    if not numbers:
        await cmd_status(update, context)
        return

    amount = float(numbers[0])
    cat_query = re.sub(r"\d+(?:\.\d+)?", "", text)
    cat_query = re.sub(r"\b(שקל|שקלים|ש\"ח|שח|₪|על|ב|ל)\b", "", cat_query).strip()

    try:
        cats = excel_handler.get_categories()
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה בקריאת קטגוריות: {e}")
        return

    if cat_query:
        # Try full query first, then word-by-word
        matches = excel_handler.find_categories_multi(cat_query, cats)
        if not matches:
            for word in cat_query.split():
                if len(word) > 1:
                    word_matches = excel_handler.find_categories_multi(word, cats)
                    for item in word_matches:
                        if item not in matches:
                            matches.append(item)
            matches.sort(key=lambda x: -x[0])
            matches = matches[:5]

        if len(matches) == 1:
            # Single match — go straight to payment keyboard
            _, cat = matches[0]
            context.user_data["pending_name"] = cat["name"]
            kb = make_pay_keyboard(cat["row"], amount)
            await update.message.reply_text(
                f"*{cat['name']}* — *{fmt(amount)} ₪*\nבחר סוג תשלום:",
                reply_markup=kb, parse_mode="Markdown"
            )
            return
        elif len(matches) > 1:
            # Multiple matches — let user pick
            btns = [
                [InlineKeyboardButton(cat["name"][:30], callback_data=f"cat:{cat['row']}:{amount}")]
                for _, cat in matches
            ]
            btns.append([InlineKeyboardButton("📋 כל הקטגוריות", callback_data=f"page:0:{amount}")])
            await update.message.reply_text(
                f"מצאתי כמה קטגוריות עבור *{fmt(amount)} ₪* — בחר:",
                reply_markup=InlineKeyboardMarkup(btns), parse_mode="Markdown"
            )
            return

    kb = make_cat_keyboard(cats, amount, page=0)
    await update.message.reply_text(
        f"בחר קטגוריה עבור *{fmt(amount)} ₪*:",
        reply_markup=kb, parse_mode="Markdown"
    )


async def _do_add_expense(query, context, month_num, pay_type, row, amount, name, pay_label, sheet_name):
    """Save an expense to Excel, confirm to sender, and forward to other users."""
    sender_id = query.message.chat_id
    await query.edit_message_text(f"⏳ שומר {fmt(amount)} ₪...")

    loop = asyncio.get_event_loop()
    try:
        result = await loop.run_in_executor(None, excel_handler.add_expense, row, amount, sheet_name)
    except Exception as exc:
        logging.error("add_expense failed: %s", exc)
        await query.edit_message_text(f"⚠️ שגיאה בשמירה לאקסל: {exc}")
        return

    col = result.get("col")
    undo_kb = (
        InlineKeyboardMarkup([[
            InlineKeyboardButton("↩️ בטל הוספה", callback_data=f"undoexp:{row}:{col}:{month_num}")
        ]])
        if col else None
    )
    await query.edit_message_text(
        format_expense_result(name, amount, result, pay_type, sheet_name),
        parse_mode="Markdown",
        reply_markup=undo_kb,
    )

    sender_name  = get_user_name(sender_id) or "בן/בת זוג"
    budget       = result.get("budget", 0)
    remaining    = result.get("remaining", 0)
    overrun_note = (
        f"\n⚠️ *חריגה של {fmt(abs(remaining))} ₪ מהתקציב ב-{name}!*"
        if budget > 0 and remaining < 0 else ""
    )
    notif = (
        f"📢 *{sender_name}* הוסיף/ה: *{fmt(amount)} ₪*"
        f" ל-*{name}* ({sheet_name.strip()}) — {pay_label}{overrun_note}"
    )
    for other_id in load_all_chat_ids():
        if other_id != sender_id:
            try:
                await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
            except Exception as e:
                logging.warning("Forward notification to %s failed: %s", other_id, e)


async def handle_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    try:
        await query.answer()
    except Exception:
        return  # callback expired (>10 min old)
    data = query.data

    if data == "cancel":
        context.user_data.pop("pending_name", None)
        await query.edit_message_text("❌ בוטל")
        return

    if data.startswith("cat:"):
        # cat:row:amount → show pay type keyboard
        parts  = data.split(":")
        row    = int(parts[1])
        amount = float(parts[2])
        try:
            cats = excel_handler.get_categories()
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        cat  = next((c for c in cats if c["row"] == row), None)
        name = cat["name"] if cat else f"שורה {row}"
        context.user_data["pending_name"] = name
        kb = make_pay_keyboard(row, amount)
        await query.edit_message_text(
            f"*{name}* — *{fmt(amount)} ₪*\nבחר סוג תשלום:",
            reply_markup=kb, parse_mode="Markdown"
        )

    elif data.startswith("pay:"):
        # pay:type:row:amount → show month keyboard
        parts     = data.split(":")
        pay_type  = parts[1]
        row       = int(parts[2])
        amount    = float(parts[3])
        name      = context.user_data.get("pending_name", f"שורה {row}")
        pay_label = PAY_LABELS.get(pay_type, pay_type)
        kb = make_month_keyboard(pay_type, row, amount)
        await query.edit_message_text(
            f"*{name}* — *{fmt(amount)} ₪* ({pay_label})\nבחר חודש:",
            reply_markup=kb, parse_mode="Markdown"
        )

    elif data.startswith("month:"):
        # month:month_num:pay_type:row:amount → check budget, then add expense
        parts      = data.split(":")
        month_num  = int(parts[1])
        pay_type   = parts[2]
        row        = int(parts[3])
        amount     = float(parts[4])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        name       = context.user_data.pop("pending_name", f"שורה {row}")
        pay_label  = PAY_LABELS.get(pay_type, pay_type)

        # Budget pre-check: warn if this expense pushes close to or over the target
        try:
            cats = excel_handler.get_categories(sheet_name)
            cat  = next((c for c in cats if c["row"] == row), None)
        except Exception:
            cat = None

        if cat and cat.get("budget", 0) > 0:
            budget    = cat["budget"]
            actual    = cat["actual"]
            after     = actual + amount
            pct_after = after / budget

            confirm_btn = InlineKeyboardButton(
                "✅ הוסף בכל זאת" if after > budget else "✅ הוסף",
                callback_data=f"confirmexp:{month_num}:{pay_type}:{row}:{amount}",
            )
            cancel_btn = InlineKeyboardButton("❌ ביטול", callback_data="cancel")

            if after > budget:
                overrun = after - budget
                # Find categories with budget surplus (underspent), top 3
                surplus = sorted(
                    [c for c in cats if c.get("budget", 0) > 0
                     and c["actual"] < c["budget"] and c["row"] != row],
                    key=lambda x: -(x["budget"] - x["actual"]),
                )[:3]

                kb_rows = []
                if surplus:
                    for sc in surplus:
                        avail    = sc["budget"] - sc["actual"]
                        transfer = min(overrun, avail)
                        label    = f"💸 מ-{sc['name'][:14]} (עודף {fmt(avail)} ₪)"
                        cb       = f"transferbud:{sc['row']}:{row}:{transfer}:{month_num}:{pay_type}:{amount}"
                        kb_rows.append([InlineKeyboardButton(label, callback_data=cb)])

                kb_rows.append([confirm_btn])
                kb_rows.append([cancel_btn])

                surplus_hint = (
                    "\n\n💡 *קטגוריות עם עודף — לחץ להעברת תקציב:*"
                    if surplus else ""
                )
                await query.edit_message_text(
                    f"🔴 *שים לב — חריגה מהתקציב!*\n\n"
                    f"קטגוריה: *{name}*  ({sheet_name.strip()})\n"
                    f"💰 יעד:          {fmt(budget)} ₪\n"
                    f"📊 בוצע עד כה:  {fmt(actual)} ₪\n"
                    f"➕ הוספה:        {fmt(amount)} ₪\n"
                    f"─────────────────\n"
                    f"🔴 סה\"כ אחרי: *{fmt(after)} ₪*  (חריגה של *{fmt(overrun)} ₪*)"
                    f"{surplus_hint}",
                    reply_markup=InlineKeyboardMarkup(kb_rows),
                    parse_mode="Markdown",
                )
                return

            if pct_after >= 0.75:
                await query.edit_message_text(
                    f"🟡 *שים לב — מתקרב לגבול התקציב*\n\n"
                    f"קטגוריה: *{name}*  ({sheet_name.strip()})\n"
                    f"💰 יעד:          {fmt(budget)} ₪\n"
                    f"📊 בוצע עד כה:  {fmt(actual)} ₪\n"
                    f"➕ הוספה:        {fmt(amount)} ₪\n"
                    f"─────────────────\n"
                    f"🟡 סה\"כ אחרי: *{fmt(after)} ₪*  (נותר *{fmt(budget - after)} ₪*)\n\n"
                    f"להמשיך?",
                    reply_markup=InlineKeyboardMarkup([[confirm_btn], [cancel_btn]]),
                    parse_mode="Markdown",
                )
                return

        await _do_add_expense(query, context, month_num, pay_type, row, amount, name, pay_label, sheet_name)

    elif data.startswith("transferbud:"):
        # transferbud:from_row:to_row:transfer_amt:month_num:pay_type:expense_amount
        parts          = data.split(":")
        from_row       = int(parts[1])
        to_row         = int(parts[2])
        transfer_amt   = float(parts[3])
        month_num      = int(parts[4])
        pay_type       = parts[5]
        expense_amount = float(parts[6])
        sheet_name     = excel_handler.MONTH_SHEETS[month_num]
        pay_label      = PAY_LABELS.get(pay_type, pay_type)
        sender_id      = query.message.chat_id

        try:
            cats      = excel_handler.get_categories(sheet_name)
            from_cat  = next((c for c in cats if c["row"] == from_row), None)
            to_cat    = next((c for c in cats if c["row"] == to_row),   None)
            from_name = from_cat["name"] if from_cat else f"שורה {from_row}"
            to_name   = to_cat["name"]   if to_cat   else f"שורה {to_row}"
        except Exception:
            from_name, to_name = f"שורה {from_row}", f"שורה {to_row}"

        await query.edit_message_text(f"⏳ מעביר תקציב ושומר הוצאה...")

        loop = asyncio.get_event_loop()
        try:
            await loop.run_in_executor(
                None, excel_handler.transfer_budget,
                from_row, to_row, transfer_amt, sheet_name, from_name, to_name
            )
        except Exception as exc:
            logging.error("transfer_budget failed: %s", exc)
            await query.edit_message_text(f"⚠️ שגיאה בהעברת תקציב: {exc}")
            return

        try:
            result = await loop.run_in_executor(
                None, excel_handler.add_expense, to_row, expense_amount, sheet_name
            )
        except Exception as exc:
            logging.error("add_expense after transfer failed: %s", exc)
            await query.edit_message_text(
                f"⚠️ תקציב הועבר אבל שגיאה בהוספת הוצאה: {exc}"
            )
            return

        await query.edit_message_text(
            f"✅ *בוצע*\n\n"
            f"💸 הועבר *{fmt(transfer_amt)} ₪* מ-*{from_name}* ל-*{to_name}*\n"
            f"➕ נוסף: *{fmt(expense_amount)} ₪* ל-*{to_name}*"
            f" ({sheet_name.strip()}) — {pay_label}\n\n"
            f"📊 סה\"כ: *{fmt(result['actual'])} ₪* / יעד *{fmt(result['budget'])} ₪*",
            parse_mode="Markdown",
        )

        sender_name = get_user_name(sender_id) or "בן/בת זוג"
        notif = (
            f"📢 *{sender_name}* העביר/ה {fmt(transfer_amt)} ₪ מ-*{from_name}* ל-*{to_name}*"
            f" והוסיף/ה *{fmt(expense_amount)} ₪* ({sheet_name.strip()}) — {pay_label}"
        )
        for other_id in load_all_chat_ids():
            if other_id != sender_id:
                try:
                    await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                except Exception as e:
                    logging.warning("Forward to %s failed: %s", other_id, e)

    elif data.startswith("confirmexp:"):
        # User confirmed after seeing overrun / near-budget warning
        parts      = data.split(":")
        month_num  = int(parts[1])
        pay_type   = parts[2]
        row        = int(parts[3])
        amount     = float(parts[4])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        pay_label  = PAY_LABELS.get(pay_type, pay_type)
        try:
            cats = excel_handler.get_categories(sheet_name)
            cat  = next((c for c in cats if c["row"] == row), None)
            name = cat["name"] if cat else f"שורה {row}"
        except Exception:
            name = f"שורה {row}"
        await _do_add_expense(query, context, month_num, pay_type, row, amount, name, pay_label, sheet_name)

    elif data == "rebalance":
        sheet_name = excel_handler.current_sheet()
        try:
            cats = excel_handler.get_categories(sheet_name)
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        budgeted = [c for c in cats if c.get("budget", 0) > 0]
        overruns = sorted(
            [c for c in budgeted if c["actual"] > c["budget"]],
            key=lambda x: -(x["actual"] - x["budget"]),
        )
        if not overruns:
            await query.edit_message_text("✅ *אין חריגות — התקציב מאוזן!*", parse_mode="Markdown")
            return
        ov     = overruns[0]
        ov_amt = ov["actual"] - ov["budget"]
        top_surplus = sorted(
            [c for c in budgeted if c["budget"] > c["actual"] and c["row"] != ov["row"]],
            key=lambda x: -(x["budget"] - x["actual"]),
        )[:3]
        if not top_surplus:
            lines = [f"• {c['name'][:25]}: +{fmt(c['actual'] - c['budget'])} ₪" for c in overruns]
            await query.edit_message_text(
                f"🔴 *{len(overruns)} חריגות — אין עודפים להעברה*\n\n" + "\n".join(lines),
                parse_mode="Markdown",
            )
            return
        current_month = datetime.now().month
        kb_rows = []
        for sc in top_surplus:
            avail    = sc["budget"] - sc["actual"]
            transfer = min(ov_amt, avail)
            label    = f"💸 מ-{sc['name'][:14]} ({fmt(avail)} ₪ עודף)"
            cb       = f"budtransfer:{sc['row']}:{ov['row']}:{transfer}:{current_month}"
            kb_rows.append([InlineKeyboardButton(label, callback_data=cb)])
        kb_rows.append([InlineKeyboardButton("✓ סיים", callback_data="cancel")])
        await query.edit_message_text(
            f"⚖️ *איזון תקציב* — {len(overruns)} חריגות\n\n"
            f"🔴 *{ov['name']}*\n"
            f"   יעד: {fmt(ov['budget'])} ₪  |  בוצע: {fmt(ov['actual'])} ₪\n"
            f"   חריגה: *+{fmt(ov_amt)} ₪*\n\n"
            f"העבר תקציב מ:",
            reply_markup=InlineKeyboardMarkup(kb_rows),
            parse_mode="Markdown",
        )

    elif data.startswith("budtransfer:"):
        parts      = data.split(":")
        from_row   = int(parts[1])
        to_row     = int(parts[2])
        amount     = float(parts[3])
        month_num  = int(parts[4])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        sender_id  = query.message.chat_id
        try:
            cats      = excel_handler.get_categories(sheet_name)
            from_name = next((c["name"] for c in cats if c["row"] == from_row), f"שורה {from_row}")
            to_name   = next((c["name"] for c in cats if c["row"] == to_row),   f"שורה {to_row}")
        except Exception:
            from_name, to_name = f"שורה {from_row}", f"שורה {to_row}"
        await query.edit_message_text("⏳ מעביר תקציב...")
        loop = asyncio.get_event_loop()
        try:
            await loop.run_in_executor(
                None, excel_handler.transfer_budget,
                from_row, to_row, amount, sheet_name, from_name, to_name
            )
        except Exception as exc:
            await query.edit_message_text(f"⚠️ שגיאה: {exc}")
            return
        # Check remaining overruns
        try:
            cats_after   = excel_handler.get_categories(sheet_name)
            bud_after    = [c for c in cats_after if c.get("budget", 0) > 0]
            still_over   = [c for c in bud_after if c["actual"] > c["budget"]]
            still_surplus = [c for c in bud_after if c["budget"] > c["actual"]]
        except Exception:
            still_over, still_surplus = [], []
        kb_next = None
        if still_over and still_surplus:
            kb_next = InlineKeyboardMarkup([[
                InlineKeyboardButton(f"⚖️ המשך — עוד {len(still_over)} חריגות", callback_data="rebalance"),
                InlineKeyboardButton("✓ סיים", callback_data="cancel"),
            ]])
        await query.edit_message_text(
            f"✅ *הועבר {fmt(amount)} ₪ מ-{from_name} ל-{to_name}*\n\n"
            + (f"נותרו {len(still_over)} חריגות" if still_over else "🎉 כל החריגות טופלו!"),
            reply_markup=kb_next,
            parse_mode="Markdown",
        )
        sender_name = get_user_name(sender_id) or "בן/בת זוג"
        notif = (
            f"📢 *{sender_name}* העביר/ה *{fmt(amount)} ₪*"
            f" מ-*{from_name}* ל-*{to_name}* (איזון תקציב)"
        )
        for other_id in load_all_chat_ids():
            if other_id != sender_id:
                try:
                    await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                except Exception as e:
                    logging.warning("Forward to %s failed: %s", other_id, e)

    elif data.startswith("budviewmonth:"):
        month_num  = int(data.split(":")[1])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        try:
            cats = excel_handler.get_categories(sheet_name)
        except Exception as e:
            await query.edit_message_text(f"⚠️ שגיאה בקריאת קטגוריות: {e}")
            return
        with_budget    = sum(1 for c in cats if c.get("budget", 0) > 0)
        without_budget = len(cats) - with_budget
        header = (
            f"💰 *יעדי תקציב — {sheet_name.strip()}*\n"
            f"קטגוריות עם יעד: {with_budget}  |  ללא יעד: {without_budget}\n\n"
            f"בחר קטגוריה לעדכון:"
        )
        kb = make_budget_cat_keyboard(cats, page=0, month_num=month_num)
        await query.edit_message_text(header, reply_markup=kb, parse_mode="Markdown")

    elif data.startswith("setbud:"):
        parts     = data.split(":")
        row       = int(parts[1])
        month_num = int(parts[2]) if len(parts) > 2 and parts[2] else None
        sheet_name = excel_handler.MONTH_SHEETS[month_num] if month_num else None
        try:
            cats = excel_handler.get_categories(sheet_name)
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        cat = next((c for c in cats if c["row"] == row), None)
        name   = cat["name"] if cat else f"שורה {row}"
        budget = cat.get("budget", 0) if cat else 0
        context.user_data["pending_budget"] = {"row": row, "name": name, "month_num": month_num}
        month_label = f" ({sheet_name.strip()})" if sheet_name else ""
        current_str = f"\nיעד נוכחי: *{fmt(budget)} ₪*" if budget > 0 else "\nעדיין לא הוגדר יעד"
        await query.edit_message_text(
            f"💰 *{name}*{month_label}{current_str}\n\nשלח את הסכום החדש (₪):",
            parse_mode="Markdown"
        )

    elif data.startswith("resetmonth:"):
        month_num  = int(data.split(":")[1])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        await query.edit_message_text(
            f"🗑️ *איפוס חודש {sheet_name.strip()}*\n\nמה לאפס?",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("📊 ביצוע (הוצאות) בלבד", callback_data=f"resetwhat:{month_num}:actual")],
                [InlineKeyboardButton("🎯 יעד (תקציב) בלבד",     callback_data=f"resetwhat:{month_num}:budget")],
                [InlineKeyboardButton("🗑️ הכל (יעד + ביצוע)",    callback_data=f"resetwhat:{month_num}:both")],
                [InlineKeyboardButton("❌ ביטול", callback_data="cancel")],
            ]),
            parse_mode="Markdown",
        )

    elif data.startswith("resetwhat:"):
        parts      = data.split(":")
        month_num  = int(parts[1])
        mode       = parts[2]
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        desc = {
            "actual": "• כל ההוצאות שנרשמו יימחקו\n• יעדי התקציב (עמודה D) יישמרו",
            "budget": "• יעדי התקציב (עמודה D) יימחקו\n• ההוצאות שנרשמו יישמרו",
            "both":   "• כל ההוצאות וגם יעדי התקציב יימחקו",
        }[mode]
        await query.edit_message_text(
            f"⚠️ *אתה עומד לאפס את חודש {sheet_name.strip()}*\n\n"
            f"{desc}\n"
            f"• *אין דרך חזרה!*\n\n"
            f"בטוח שרוצה להמשיך?",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("🗑️ כן, אפס", callback_data=f"confirmreset:{month_num}:{mode}")],
                [InlineKeyboardButton("❌ ביטול", callback_data="cancel")],
            ]),
            parse_mode="Markdown",
        )

    elif data.startswith("confirmreset:"):
        parts      = data.split(":")
        month_num  = int(parts[1])
        mode       = parts[2] if len(parts) > 2 else "actual"
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        clear_actual = mode in ("actual", "both")
        clear_budget = mode in ("budget", "both")
        await query.edit_message_text(f"⏳ מאפס את חודש {sheet_name.strip()}...")
        loop = asyncio.get_event_loop()
        try:
            cleared = await loop.run_in_executor(
                None, excel_handler.reset_month, sheet_name, clear_actual, clear_budget
            )
        except Exception as exc:
            logging.error("reset_month failed: %s", exc)
            await query.edit_message_text(f"⚠️ שגיאה באיפוס: {exc}")
            return
        saved_note = {
            "actual": "יעדי התקציב נשמרו",
            "budget": "ההוצאות נשמרו",
            "both":   "הכל אופס",
        }[mode]
        await query.edit_message_text(
            f"✅ *חודש {sheet_name.strip()} אופס*\n\n"
            f"נמחקו {cleared} ערכים\n"
            f"{saved_note}",
            parse_mode="Markdown",
        )

    elif data.startswith("newyearwhat:"):
        mode = data.split(":")[1]
        year = datetime.now().year
        desc = {
            "actual": "• כל ההוצאות שנרשמו ב-12 החודשים יימחקו\n• יעדי התקציב יישמרו",
            "budget": "• יעדי התקציב ב-12 החודשים יימחקו\n• ההוצאות שנרשמו יישמרו",
            "both":   "• כל ההוצאות וגם יעדי התקציב ב-12 החודשים יימחקו",
        }[mode]
        await query.edit_message_text(
            f"⚠️ *פתיחת שנה חדשה*\n\n"
            f"• תחילה יישלח אליך ארכיון מלא של נתוני {year}\n"
            f"{desc}\n"
            f"• *אין דרך חזרה!*\n\n"
            f"בטוח שרוצה להמשיך?",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("🎊 כן, פתח שנה חדשה", callback_data=f"confirmnewyear:{mode}")],
                [InlineKeyboardButton("❌ ביטול", callback_data="cancel")],
            ]),
            parse_mode="Markdown",
        )

    elif data.startswith("confirmnewyear:"):
        mode = data.split(":")[1]
        clear_actual = mode in ("actual", "both")
        clear_budget = mode in ("budget", "both")
        year = datetime.now().year

        excel_path = os.getenv("EXCEL_PATH", "")
        if not excel_path or not os.path.exists(excel_path):
            await query.edit_message_text("⚠️ קובץ האקסל לא נמצא")
            return

        await query.edit_message_text("⏳ יוצר ארכיון...")
        archive_name = f"תקציב_ארכיון_{year}.xlsx"
        archive_path = os.path.join(os.path.dirname(excel_path), archive_name)
        try:
            shutil.copy2(excel_path, archive_path)
        except Exception as exc:
            logging.error("newyear archive copy failed: %s", exc)
            await query.edit_message_text(f"⚠️ שגיאה ביצירת ארכיון: {exc}")
            return

        try:
            await context.bot.send_document(
                chat_id=query.message.chat_id,
                document=open(archive_path, "rb"),
                filename=archive_name,
                caption=f"📦 ארכיון מלא של נתוני {year} — שמור את הקובץ הזה במקום בטוח",
            )
        except Exception as exc:
            logging.error("newyear archive send failed: %s", exc)

        drive_note = ""
        try:
            import drive_backup
            ok, msg = drive_backup.backup_to_drive(archive_path)
            drive_note = f"\n{msg}" if ok else f"\n⚠️ גיבוי ל-Drive לא בוצע: {msg}"
        except Exception as exc:
            drive_note = f"\n⚠️ גיבוי ל-Drive נכשל: {exc}"

        await query.edit_message_text("⏳ מאפס את כל 12 החודשים...")
        loop = asyncio.get_event_loop()
        total_cleared = 0
        errors = []
        for num in range(1, 13):
            sheet_name = excel_handler.MONTH_SHEETS[num]
            try:
                cleared = await loop.run_in_executor(
                    None, excel_handler.reset_month, sheet_name, clear_actual, clear_budget
                )
                total_cleared += cleared
            except Exception as exc:
                errors.append(f"{sheet_name.strip()}: {exc}")

        saved_note = {
            "actual": "יעדי התקציב נשמרו",
            "budget": "ההוצאות נשמרו",
            "both":   "הכל אופס",
        }[mode]
        summary = (
            f"✅ *שנה חדשה נפתחה!*\n\n"
            f"📦 ארכיון {year} נשלח אליך למעלה{drive_note}\n\n"
            f"🗑️ אופסו 12 החודשים — {saved_note}\n"
            f"נמחקו {total_cleared} ערכים בסה\"כ"
        )
        if errors:
            summary += "\n\n⚠️ שגיאות:\n" + "\n".join(errors)
        await query.edit_message_text(summary, parse_mode="Markdown")

    elif data.startswith("undoexp:"):
        # undoexp:row:col:month_num — undo the specific expense cell written
        parts      = data.split(":")
        row        = int(parts[1])
        col        = int(parts[2])
        month_num  = int(parts[3])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        sender_id  = query.message.chat_id
        loop = asyncio.get_event_loop()
        try:
            removed = await loop.run_in_executor(
                None, excel_handler.undo_expense, row, col, sheet_name
            )
        except Exception as exc:
            logging.error("undo_expense failed: %s", exc)
            await query.edit_message_text(f"⚠️ שגיאה בביטול: {exc}")
            return
        await query.edit_message_text(
            f"↩️ *בוטל* — {fmt(removed)} ₪ הוסרו ({sheet_name.strip()})",
            parse_mode="Markdown",
        )
        sender_name = get_user_name(sender_id) or "בן/בת זוג"
        notif = f"↩️ *{sender_name}* ביטל/ה הוספת *{fmt(removed)} ₪* ({sheet_name.strip()})"
        for other_id in load_all_chat_ids():
            if other_id != sender_id:
                try:
                    await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                except Exception as e:
                    logging.warning("Forward undo notif to %s failed: %s", other_id, e)

    elif data == "executeundo":
        action = excel_handler.load_last_action()
        if not action:
            await query.edit_message_text("אין פעולה לביטול")
            return
        sender_id = query.message.chat_id
        loop = asyncio.get_event_loop()
        atype = action.get("type")
        amount = action.get("amount", 0)
        sheet_name = action.get("sheet_name", excel_handler.current_sheet())
        if atype == "expense":
            try:
                removed = await loop.run_in_executor(
                    None, excel_handler.undo_expense,
                    action["row"], action["col"], sheet_name
                )
            except Exception as exc:
                await query.edit_message_text(f"⚠️ שגיאה: {exc}")
                return
            await query.edit_message_text(
                f"✅ *בוטל* — {fmt(removed)} ₪ הוסרו ({sheet_name.strip()})",
                parse_mode="Markdown",
            )
            sender_name = get_user_name(sender_id) or "בן/בת זוג"
            notif = f"↩️ *{sender_name}* ביטל/ה הוספת *{fmt(removed)} ₪* ({sheet_name.strip()})"
        elif atype == "budget_transfer":
            from_row = action["from_row"]
            to_row   = action["to_row"]
            from_n   = action.get("from_name", f"שורה {from_row}")
            to_n     = action.get("to_name",   f"שורה {to_row}")
            try:
                await loop.run_in_executor(
                    None, excel_handler.transfer_budget,
                    to_row, from_row, amount, sheet_name, to_n, from_n
                )
                excel_handler._save_last_action(None)
            except Exception as exc:
                await query.edit_message_text(f"⚠️ שגיאה: {exc}")
                return
            await query.edit_message_text(
                f"✅ *בוטלה ההעברה* — {fmt(amount)} ₪ הוחזרו\nמ-*{to_n}* ל-*{from_n}*",
                parse_mode="Markdown",
            )
            sender_name = get_user_name(sender_id) or "בן/בת זוג"
            notif = (
                f"↩️ *{sender_name}* ביטל/ה העברת *{fmt(amount)} ₪*"
                f" מ-*{from_n}* ל-*{to_n}*"
            )
        else:
            await query.edit_message_text("לא ניתן לבטל פעולה זו")
            return
        for other_id in load_all_chat_ids():
            if other_id != sender_id:
                try:
                    await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                except Exception as e:
                    logging.warning("Forward undo notif to %s failed: %s", other_id, e)

    elif data.startswith("reccat:"):
        # User picked a category from recurring keyboard → ask for amount
        parts = data.split(":")
        row   = int(parts[1])
        try:
            cats = excel_handler.get_categories()
            cat  = next((c for c in cats if c["row"] == row), None)
            name = cat["name"] if cat else f"שורה {row}"
        except Exception:
            name = f"שורה {row}"
        context.user_data["pending_recurring_cat"] = {"row": row, "name": name}
        await query.edit_message_text(
            f"🔄 *{name}*\n\nכמה ₪ לחודש? (שלח מספר)",
            parse_mode="Markdown",
        )

    elif data.startswith("recpage:"):
        page = int(data.split(":")[1])
        try:
            cats = excel_handler.get_categories()
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        kb = _make_recurring_cat_keyboard(cats, page=page)
        await query.edit_message_reply_markup(kb)

    elif data.startswith("addrec:"):
        # addrec:row:amount — user picked a category for recurring
        parts  = data.split(":")
        row    = int(parts[1])
        amount = float(parts[2])
        try:
            cats = excel_handler.get_categories()
            cat  = next((c for c in cats if c["row"] == row), None)
            name = cat["name"] if cat else f"שורה {row}"
        except Exception:
            name = f"שורה {row}"
        context.user_data["pending_recurring"] = {"row": row, "name": name, "amount": amount}
        await query.edit_message_text(
            f"🔄 להוסיף כתשלום קבוע חודשי?\n\n*{name}* — *{fmt(amount)} ₪*",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ כן, הוסף", callback_data="confirmaddrec")],
                [InlineKeyboardButton("❌ ביטול",     callback_data="cancel")],
            ]),
            parse_mode="Markdown",
        )

    elif data == "confirmaddrec":
        pr = context.user_data.pop("pending_recurring", None)
        if not pr:
            await query.edit_message_text("⚠️ אין נתונים ממתינים")
            return
        items = excel_handler.load_recurring()
        if any(i["row"] == pr["row"] for i in items):
            await query.edit_message_text(
                f"⚠️ *{pr['name']}* כבר קיים ברשימה", parse_mode="Markdown"
            )
            return
        items.append({"row": pr["row"], "name": pr["name"], "amount": pr["amount"]})
        excel_handler.save_recurring(items)
        await query.edit_message_text(
            f"✅ *{pr['name']}* — *{fmt(pr['amount'])} ₪* נוסף לתשלומים הקבועים\n"
            f"סה\"כ {len(items)} תשלומים קבועים",
            parse_mode="Markdown",
        )

    elif data.startswith("delrec:"):
        idx   = int(data.split(":")[1])
        items = excel_handler.load_recurring()
        if idx < 0 or idx >= len(items):
            await query.edit_message_text("⚠️ פריט לא נמצא")
            return
        removed = items.pop(idx)
        excel_handler.save_recurring(items)
        await query.edit_message_text(
            f"🗑️ *{removed['name']}* — {fmt(removed['amount'])} ₪ הוסר מהתשלומים הקבועים\n"
            f"נותרו {len(items)} תשלומים",
            parse_mode="Markdown",
        )

    elif data == "applyallrec":
        items = excel_handler.load_recurring()
        if not items:
            await query.edit_message_text("אין תשלומים קבועים")
            return
        sender_id = query.message.chat_id
        sheet = excel_handler.current_sheet()
        await query.edit_message_text(f"⏳ מוסיף {len(items)} תשלומים...")
        loop = asyncio.get_event_loop()
        results = await loop.run_in_executor(None, excel_handler.apply_recurring, sheet)
        ok   = [r for r in results if r["ok"]]
        fail = [r for r in results if not r["ok"]]
        lines = [f"✅ *הוחלו {len(ok)}/{len(results)} תשלומים קבועים לחודש {sheet.strip()}:*\n"]
        for r in ok:
            lines.append(f"  ✓ *{r['name']}* — {fmt(r['amount'])} ₪")
        if fail:
            lines.append("\n⚠️ *שגיאות:*")
            for r in fail:
                lines.append(f"  ✗ {r['name']}: {r.get('error', '?')}")
        total_ok = sum(r["amount"] for r in ok)
        lines.append(f"\n💸 *סה\"כ נוסף: {fmt(total_ok)} ₪*")
        await query.edit_message_text("\n".join(lines), parse_mode="Markdown")

        if ok:
            sender_name = get_user_name(sender_id) or "בן/בת זוג"
            notif = (
                f"🔄 *{sender_name}* החיל/ה {len(ok)} תשלומים קבועים"
                f" לחודש {sheet.strip()} — סה\"כ *{fmt(total_ok)} ₪*"
            )
            for other_id in load_all_chat_ids():
                if other_id != sender_id:
                    try:
                        await context.bot.send_message(chat_id=other_id, text=notif, parse_mode="Markdown")
                    except Exception as e:
                        logging.warning("Forward recurring notif to %s failed: %s", other_id, e)

    elif data.startswith("budpage:"):
        parts     = data.split(":")
        page      = int(parts[1])
        month_num = int(parts[2]) if len(parts) > 2 and parts[2] else None
        sheet_name = excel_handler.MONTH_SHEETS[month_num] if month_num else None
        try:
            cats = excel_handler.get_categories(sheet_name)
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        kb = make_budget_cat_keyboard(cats, page=page, month_num=month_num)
        await query.edit_message_reply_markup(kb)

    elif data.startswith("budmonth:"):
        parts      = data.split(":")
        month_num  = int(parts[1])
        row        = int(parts[2])
        amount     = float(parts[3])
        sheet_name = excel_handler.MONTH_SHEETS[month_num]
        pb         = context.user_data.pop("pending_budget", None)
        name       = pb["name"] if pb else f"שורה {row}"

        await query.edit_message_text(f"⏳ מעדכן תקציב...")

        loop = asyncio.get_event_loop()
        try:
            await loop.run_in_executor(None, excel_handler.set_budget, row, amount, sheet_name)
        except Exception as exc:
            logging.error("set_budget failed: %s", exc)
            await query.edit_message_text(f"⚠️ שגיאה בשמירת תקציב: {exc}")
            return

        await query.edit_message_text(
            f"✅ *תקציב עודכן*\n"
            f"קטגוריה: *{name}*\n"
            f"חודש: {sheet_name.strip()}\n"
            f"יעד חדש: *{fmt(amount)} ₪*",
            parse_mode="Markdown"
        )

    elif data.startswith("page:"):
        parts = data.split(":")
        try:
            cats = excel_handler.get_categories()
        except Exception as e:
            await query.edit_message_text(f"⚠️ {e}")
            return
        kb = make_cat_keyboard(cats, float(parts[2]), page=int(parts[1]))
        await query.edit_message_reply_markup(kb)


async def cmd_pie(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Send a pie chart: category distribution + budget utilization for current month."""
    await update.message.reply_text("⏳ מייצר תרשים התפלגות...")
    loop = asyncio.get_event_loop()
    try:
        expenses, _income, month = await loop.run_in_executor(None, excel_handler.get_status)
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה בקריאת נתונים: {e}")
        return

    active = [c for c in expenses if c["actual"] > 0]
    if not active:
        await update.message.reply_text("אין נתוני הוצאות לחודש הנוכחי")
        return

    try:
        import trend_chart
        png_bytes = await loop.run_in_executor(None, trend_chart.generate_pie, active, month)
    except Exception as e:
        logging.error("generate_pie failed: %s", e, exc_info=True)
        await update.message.reply_text(f"⚠️ שגיאה ביצירת גרף: {e}")
        return

    total_exp  = sum(c["actual"] for c in active)
    total_bud  = sum(c.get("budget", 0) for c in active if c.get("budget", 0) > 0)
    overrun    = [c for c in active if c.get("budget", 0) > 0 and c["actual"] > c["budget"]]
    caption    = [f"🥧 *התפלגות הוצאות — {month}*", f"סה\"כ: *{fmt(total_exp)} ₪*"]
    if total_bud > 0:
        caption.append(f"ניצול תקציב: *{int(total_exp / total_bud * 100)}%*")
    if overrun:
        caption.append(f"🔴 {len(overrun)} קטגוריות חריגות")
    import io as _io
    await context.bot.send_photo(
        chat_id=update.effective_chat.id,
        photo=_io.BytesIO(png_bytes),
        caption="\n".join(caption),
        parse_mode="Markdown",
    )


async def cmd_trend(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Send a trend chart image: monthly totals + top YTD categories."""
    await update.message.reply_text("⏳ מייצר דוח מגמה...")
    loop = asyncio.get_event_loop()
    try:
        monthly_data = await loop.run_in_executor(None, excel_handler.get_monthly_summary)
    except Exception as e:
        await update.message.reply_text(f"⚠️ שגיאה בקריאת נתונים: {e}")
        return

    if not monthly_data:
        await update.message.reply_text("אין נתונים לדוח מגמה")
        return

    try:
        import trend_chart
        png_bytes = await loop.run_in_executor(None, trend_chart.generate, monthly_data)
    except Exception as e:
        logging.error("trend_chart.generate failed: %s", e, exc_info=True)
        await update.message.reply_text(f"⚠️ שגיאה ביצירת גרף: {e}")
        return

    months_with_data = len(monthly_data)
    total_ytd = sum(m["total_exp"] for m in monthly_data)
    budget_ytd = sum(m["total_budget"] for m in monthly_data)
    overrun_months = sum(1 for m in monthly_data if m["total_exp"] > m["total_budget"] > 0)

    caption_lines = [f"📊 *דוח מגמה* — {months_with_data} חודשים"]
    if budget_ytd > 0:
        pct = int(total_ytd / budget_ytd * 100)
        caption_lines.append(
            f"סה\"כ YTD: *{fmt(total_ytd)} ₪*  /  תקציב: *{fmt(budget_ytd)} ₪*  ({pct}%)"
        )
        if overrun_months > 0:
            caption_lines.append(f"🔴 חריגה ב-{overrun_months} חודשים")
        else:
            caption_lines.append("🟢 ללא חריגות")
    else:
        caption_lines.append(f"סה\"כ YTD: *{fmt(total_ytd)} ₪*")

    import io
    await context.bot.send_photo(
        chat_id=update.effective_chat.id,
        photo=io.BytesIO(png_bytes),
        caption="\n".join(caption_lines),
        parse_mode="Markdown",
    )


async def cmd_undo(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Show the last recorded action and offer to undo it."""
    action = excel_handler.load_last_action()
    if not action:
        await update.message.reply_text("אין פעולה לביטול")
        return
    atype = action.get("type")
    amount = action.get("amount", 0)
    if atype == "expense":
        sheet = action.get("sheet_name", "").strip()
        desc = f"הוספת *{fmt(amount)} ₪* בחודש {sheet}"
    elif atype == "budget_transfer":
        from_n = action.get("from_name") or f"שורה {action.get('from_row')}"
        to_n   = action.get("to_name")   or f"שורה {action.get('to_row')}"
        desc = f"העברת *{fmt(amount)} ₪* מ-*{from_n}* ל-*{to_n}*"
    else:
        desc = "פעולה לא ידועה"
    await update.message.reply_text(
        f"↩️ *פעולה אחרונה:*\n{desc}\n\nלבטל?",
        reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ כן, בטל", callback_data="executeundo")],
            [InlineKeyboardButton("❌ השאר", callback_data="cancel")],
        ]),
        parse_mode="Markdown",
    )


async def cmd_recurring(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """List recurring payments with delete buttons."""
    items = excel_handler.load_recurring()
    if not items:
        await update.message.reply_text(
            "אין תשלומים קבועים מוגדרים.\n\n"
            "הוסף עם: /addrecurring <קטגוריה> <סכום>\n"
            "לדוגמה: `/addrecurring דלק 150`",
            parse_mode="Markdown",
        )
        return
    total  = sum(i["amount"] for i in items)
    sheet  = excel_handler.current_sheet().strip()
    lines  = [f"🔄 *תשלומים קבועים — {len(items)} פריטים ({fmt(total)} ₪/חודש):*\n"]
    kb_rows = []
    for i, item in enumerate(items):
        lines.append(f"  {i+1}. *{item['name']}* — {fmt(item['amount'])} ₪")
        kb_rows.append([InlineKeyboardButton(
            f"❌ מחק: {item['name'][:20]}", callback_data=f"delrec:{i}"
        )])
    kb_rows.append([InlineKeyboardButton(
        f"✅ החל הכל לחודש {sheet}", callback_data="applyallrec"
    )])
    await update.message.reply_text(
        "\n".join(lines),
        reply_markup=InlineKeyboardMarkup(kb_rows),
        parse_mode="Markdown",
    )


def _make_recurring_cat_keyboard(cats, page=0):
    """Category keyboard for recurring payment selection (same layout as expense keyboard)."""
    sorted_cats = sorted(cats, key=lambda x: x["name"])
    chunk = sorted_cats[page * PAGE_SIZE: (page + 1) * PAGE_SIZE]
    rows = []
    pair = []
    for c in chunk:
        pair.append(InlineKeyboardButton(c["name"][:22], callback_data=f"reccat:{c['row']}:{page}"))
        if len(pair) == 2:
            rows.append(pair); pair = []
    if pair:
        rows.append(pair)
    nav = []
    if page > 0:
        nav.append(InlineKeyboardButton("◀️ הקודם", callback_data=f"recpage:{page-1}"))
    if (page + 1) * PAGE_SIZE < len(sorted_cats):
        nav.append(InlineKeyboardButton("הבא ▶️",   callback_data=f"recpage:{page+1}"))
    if nav:
        rows.append(nav)
    rows.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
    return InlineKeyboardMarkup(rows)


async def cmd_addrecurring(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Add a recurring payment — interactive keyboard flow or /addrecurring <category> <amount>."""
    args  = context.args or []
    nums  = [a for a in args if re.match(r"^\d+(?:\.\d+)?$", a)]
    words = [a for a in args if not re.match(r"^\d+(?:\.\d+)?$", a)]

    try:
        cats = excel_handler.get_categories()
    except Exception as e:
        await update.message.reply_text(f"⚠️ {e}")
        return

    # No args → interactive keyboard
    if not args:
        kb = _make_recurring_cat_keyboard(cats)
        await update.message.reply_text(
            "🔄 *תשלום קבוע חדש*\n\nבחר קטגוריה:",
            reply_markup=kb, parse_mode="Markdown",
        )
        return

    # Args provided but missing category or amount → inline shortcut
    if not nums or not words:
        await update.message.reply_text(
            "שלח: `/addrecurring שם_קטגוריה סכום`\n"
            "לדוגמה: `/addrecurring דלק 150`\n\n"
            "או /addrecurring בלי args לבחירה מהרשימה",
            parse_mode="Markdown",
        )
        return

    amount    = float(nums[0])
    cat_query = " ".join(words)
    matches   = excel_handler.find_categories_multi(cat_query, cats)
    if not matches:
        await update.message.reply_text(f"❌ לא נמצאה קטגוריה עבור '{cat_query}'")
        return

    if len(matches) == 1:
        _, cat = matches[0]
        context.user_data["pending_recurring"] = {"row": cat["row"], "name": cat["name"], "amount": amount}
        await update.message.reply_text(
            f"🔄 להוסיף כתשלום קבוע חודשי?\n\n*{cat['name']}* — *{fmt(amount)} ₪*",
            reply_markup=InlineKeyboardMarkup([
                [InlineKeyboardButton("✅ כן, הוסף", callback_data="confirmaddrec")],
                [InlineKeyboardButton("❌ ביטול",     callback_data="cancel")],
            ]),
            parse_mode="Markdown",
        )
    else:
        btns = [
            [InlineKeyboardButton(cat["name"][:30], callback_data=f"addrec:{cat['row']}:{amount}")]
            for _, cat in matches[:5]
        ]
        btns.append([InlineKeyboardButton("❌ ביטול", callback_data="cancel")])
        await update.message.reply_text(
            "נמצאו כמה קטגוריות — בחר:",
            reply_markup=InlineKeyboardMarkup(btns),
            parse_mode="Markdown",
        )


async def cmd_applyrecurring(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """Apply all recurring payments to the current month."""
    items = excel_handler.load_recurring()
    if not items:
        await update.message.reply_text("אין תשלומים קבועים מוגדרים.\nהוסף עם /addrecurring")
        return
    total = sum(i["amount"] for i in items)
    sheet = excel_handler.current_sheet().strip()
    lines = [f"🔄 *להחיל {len(items)} תשלומים קבועים לחודש {sheet}?*\n"]
    for item in items:
        lines.append(f"  • *{item['name']}* — {fmt(item['amount'])} ₪")
    lines.append(f"\n*סה\"כ: {fmt(total)} ₪*")
    await update.message.reply_text(
        "\n".join(lines),
        reply_markup=InlineKeyboardMarkup([
            [InlineKeyboardButton("✅ החל הכל", callback_data="applyallrec")],
            [InlineKeyboardButton("❌ ביטול",   callback_data="cancel")],
        ]),
        parse_mode="Markdown",
    )


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE):
    logging.error("Exception in handler: %s", context.error, exc_info=context.error)


async def on_startup(app):
    """Sync Desktop→local and warm the category cache before polling starts."""
    desktop = os.getenv("DESKTOP_EXCEL_PATH", "")
    local   = os.getenv("EXCEL_PATH", "")
    if desktop and local and os.path.exists(desktop):
        try:
            shutil.copy2(desktop, local)
            logging.info("סונכרן קובץ Excel מהדסקטופ")
        except Exception as e:
            logging.warning("סנכרון מהדסקטופ נכשל: %s", e)
    loop = asyncio.get_event_loop()
    try:
        await loop.run_in_executor(None, excel_handler.get_categories)
        logging.info("קטגוריות נטענו לזיכרון")
    except Exception as e:
        logging.warning("טעינת קטגוריות נכשלה: %s", e, exc_info=True)


def main():
    if not TOKEN:
        raise RuntimeError("חסר TELEGRAM_BOT_TOKEN ב-.env")
    app = Application.builder().token(TOKEN).post_init(on_startup).build()
    app.add_handler(CommandHandler("start",      cmd_start))
    app.add_handler(CommandHandler("status",     cmd_status))
    app.add_handler(CommandHandler("dashboard",  cmd_dashboard))
    app.add_handler(CommandHandler("trend",          cmd_trend))
    app.add_handler(CommandHandler("pie",            cmd_pie))
    app.add_handler(CommandHandler("recurring",      cmd_recurring))
    app.add_handler(CommandHandler("addrecurring",   cmd_addrecurring))
    app.add_handler(CommandHandler("applyrecurring", cmd_applyrecurring))
    app.add_handler(CommandHandler("budget",         cmd_budget))
    app.add_handler(CommandHandler("export",     cmd_export))
    app.add_handler(CommandHandler("backup",     cmd_backup))
    app.add_handler(CommandHandler("resetmonth", cmd_resetmonth))
    app.add_handler(CommandHandler("newyear",    cmd_newyear))
    app.add_handler(CommandHandler("undo",       cmd_undo))
    app.add_handler(CommandHandler("who",        cmd_who))
    app.add_handler(CommandHandler("debug",      cmd_debug))
    app.add_handler(MessageHandler(filters.Document.FileExtension("xlsx"), cmd_upload))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    app.add_handler(CallbackQueryHandler(handle_callback))
    app.add_error_handler(error_handler)

    if app.job_queue:
        app.job_queue.run_daily(send_daily_report, time=dtime(8, 0, tzinfo=ISRAEL_TZ))
        print("דוח יומי מוגדר לשעה 08:00 שעון ישראל")
    else:
        print("אזהרה: JobQueue לא זמין - התקן apscheduler")

    print("הבוט פועל...")
    app.run_polling(drop_pending_updates=True)


if __name__ == "__main__":
    main()
