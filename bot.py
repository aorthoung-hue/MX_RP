import asyncio
import io
import os
import re
import json
import traceback
from datetime import datetime
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from gspread_formatting import set_column_width
from aiohttp import web
from telegram import Update
from telegram.ext import ApplicationBuilder, MessageHandler, ContextTypes, filters

# ==================== ပတ်ဝန်းကျင် ကိန်းရှင်များ ====================
BOT_TOKEN = os.environ["BOT_TOKEN"]
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
GOOGLE_CREDENTIALS = os.environ.get("GOOGLE_CREDENTIALS", None)

# Environment variable မှ ယူရန် (အလွတ်ထားပါက Group အားလုံးကို လက်ခံမည်)
_chat_id_env = os.environ.get("TARGET_CHAT_ID", "").strip()
ALLOWED_CHAT_IDS = {int(x.strip()) for x in _chat_id_env.split(",") if x.strip()}

_thread_id_env = os.environ.get("TARGET_THREAD_ID", "").strip()
TARGET_THREAD_ID = int(_thread_id_env) if _thread_id_env else None

SKIP_SHEETS = {"don't delete", "total jobs", "summary", "9", "10", "template", "config", "sheet1", "sheet2"}
DATA_START_ROW = 6
EXCEL_LOCK = asyncio.Lock()

SCOPES = [
    "https://www.googleapis.com/auth/spreadsheets",
    "https://www.googleapis.com/auth/drive",
]

PORT = int(os.environ.get("PORT", 10000))
WEBHOOK_URL = os.environ.get("WEBHOOK_URL", "").rstrip("/")


def log(msg: str):
    """Render Logs ထဲတွင် ချက်ချင်းပေါ်စေရန် flush=True ဖြင့် ထုတ်ပေးသည်"""
    print(msg, flush=True)


# ==================== Google Sheets ချိတ်ဆက်မှု ====================
def get_gspread_client():
    if GOOGLE_CREDENTIALS:
        creds_dict = json.loads(GOOGLE_CREDENTIALS)
        creds = Credentials.from_service_account_info(creds_dict, scopes=SCOPES)
    else:
        creds = Credentials.from_service_account_file("credentials.json", scopes=SCOPES)
    return gspread.authorize(creds)


# ==================== အထောက်အကူ function များ ====================
def is_allowed_chat(update: Update) -> bool:
    msg = update.effective_message
    if not msg:
        return False
    if ALLOWED_CHAT_IDS and msg.chat_id not in ALLOWED_CHAT_IDS:
        return False
    if TARGET_THREAD_ID is not None and msg.message_thread_id != TARGET_THREAD_ID:
        return False
    return True


def clean_sheet_title(name: str) -> str:
    cleaned = re.sub(r'[\\/*?:\[\]]+', "", name).strip()
    return cleaned[:31]


def normalize_job_no(value) -> str:
    if value is None:
        return ""
    s = str(value).strip()
    if s.endswith(".0"):
        s = s[:-2]
    return s.upper()


def parse_day(date_val):
    """ရက်စွဲကနေ ရက်ကို ခိုင်မာစွာ ထုတ်ယူပါ"""
    if date_val is None or str(date_val).strip() == "":
        return None

    if isinstance(date_val, (int, float)):
        try:
            return int(float(date_val))
        except Exception:
            return None

    s = str(date_val).strip()

    try:
        return int(float(s))
    except ValueError:
        pass

    try:
        dt = pd.to_datetime(s, errors="coerce")
        if pd.notna(dt):
            return dt.day
    except Exception:
        pass

    return None


def find_next_row(ws) -> int:
    all_vals = ws.get_all_values()
    last_used = DATA_START_ROW - 1
    for idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
        row = all_vals[idx]
        def has_val(i):
            return i < len(row) and row[i] is not None and str(row[i]).strip() != ""
        if has_val(3) or has_val(4) or has_val(2):
            last_used = idx + 1
    return last_used + 1


def existing_job_nos(ws) -> set:
    jobs = set()
    all_vals = ws.get_all_values()
    for idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
        row = all_vals[idx]
        if len(row) > 3 and row[3] is not None:
            val = normalize_job_no(row[3])
            if val:
                jobs.add(val)
    return jobs


def extract_member_rows(df_raw: pd.DataFrame) -> list:
    header_idx = None
    for idx, row in df_raw.iterrows():
        row_strs = [str(x).strip().lower() for x in row.values if pd.notna(x)]
        has_job = any("job" in s and "no" in s for s in row_strs)
        has_model = any("model" in s for s in row_strs)
        if has_job and has_model:
            header_idx = idx
            break
    if header_idx is None:
        return []

    headers = [str(x).strip() if pd.notna(x) else "" for x in df_raw.iloc[header_idx]]
    body = df_raw.iloc[header_idx + 1:].copy()
    body.columns = headers

    col_month = next((c for c in body.columns if c.lower() == "month"), None)
    col_date = next((c for c in body.columns if c.lower() == "date"), None)
    col_job = next((c for c in body.columns if "job" in c.lower()), None)
    col_model = next((c for c in body.columns if "model" in c.lower()), None)
    col_symptom = next((c for c in body.columns if "symptom" in c.lower()), None)
    col_defect = next((c for c in body.columns if "defect" in c.lower()), None)
    col_desc = next((c for c in body.columns if "repair" in c.lower()), None)
    col_status = next((c for c in body.columns if c.lower() == "status"), None)

    if not col_job or not col_model:
        return []

    default_month = datetime.now().strftime("%b").upper()
    rows_out = []
    for _, r in body.iterrows():
        job_val = r.get(col_job)
        model_val = r.get(col_model)
        if pd.isna(job_val) and pd.isna(model_val):
            continue
        job_str = "" if pd.isna(job_val) else str(job_val).strip()
        model_str = "" if pd.isna(model_val) else str(model_val).strip()
        if not job_str and not model_str:
            continue
        if job_str.endswith(".0"):
            job_str = job_str[:-2]

        month_val = default_month if (not col_month or pd.isna(r.get(col_month)) or str(r.get(col_month)).strip() == "") else str(r.get(col_month)).strip().upper()
        date_val = None if (not col_date or pd.isna(r.get(col_date))) else r.get(col_date)
        symptom_val = None if (not col_symptom or pd.isna(r.get(col_symptom))) else str(r.get(col_symptom)).strip()
        defect_val = None if (not col_defect or pd.isna(r.get(col_defect))) else str(r.get(col_defect)).strip()
        desc_val = None if (not col_desc or pd.isna(r.get(col_desc))) else str(r.get(col_desc)).strip()
        status_val = None if (not col_status or pd.isna(r.get(col_status))) else str(r.get(col_status)).strip()

        rows_out.append([month_val, date_val, job_str, model_str, symptom_val, defect_val, desc_val, status_val])
    return rows_out


def ensure_engineer_sheet(sh, eng_name: str):
    try:
        return sh.worksheet(eng_name)
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=eng_name, rows=1000, cols=9)
        headers = ["No", "Month", "Date", "Job/ CS No.", "Model Code", "Symptom", "Defect", "Repair Description", "Status"]
        ws.update(values=[headers], range_name="A5:I5")
        return ws


def col_letter(n: int) -> str:
    result = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def rebuild_summary_sheet(sh):
    """Summary sheet ကို လ တစ်ခုစီအတွက် တန်းခွဲပြီး ပြန်လည်တည်ဆောက်"""
    all_sheets = sh.worksheets()
    eng_sheets = [ws.title for ws in all_sheets if ws.title.strip().lower() not in SKIP_SHEETS]

    log(f"[DEBUG] Engineer sheets: {eng_sheets}")

    try:
        summary_ws = sh.worksheet("Summary")
        sh.del_worksheet(summary_ws)
    except gspread.WorksheetNotFound:
        pass

    summary_ws = sh.add_worksheet(title="Summary", rows=2000, cols=35, index=0)

    days = list(range(1, 32))
    header_row = ["Engineer Name", "Month"] + [str(d) for d in days] + ["Total Jobs"]
    summary_ws.update(values=[header_row], range_name="A1:AH1")

    summary_ws.format("A1:AH1", {
        "backgroundColor": {"red": 0.118, "green": 0.227, "blue": 0.373},
        "textFormat": {"foregroundColor": {"red": 1, "green": 1, "blue": 1}, "bold": True, "fontSize": 10},
        "horizontalAlignment": "CENTER"
    })

    if not eng_sheets:
        log("[DEBUG] No engineer sheets found")
        return

    all_data_rows = []

    for eng_name in eng_sheets:
        ws_eng = sh.worksheet(eng_name)
        all_vals = ws_eng.get_all_values()

        log(f"[DEBUG] Sheet: {eng_name}, total rows: {len(all_vals)}")

        months_in_sheet = set()
        for r_idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
            row = all_vals[r_idx]
            if len(row) > 1 and row[1] and str(row[1]).strip():
                months_in_sheet.add(str(row[1]).strip().upper())

        log(f"[DEBUG] Months in {eng_name}: {months_in_sheet}")

        for month in sorted(months_in_sheet):
            row_data = [eng_name, month]
            total = 0

            for d in days:
                cnt = 0
                for r_idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
                    row = all_vals[r_idx]
                    if len(row) < 3:
                        continue
                    m = str(row[1]).strip().upper() if len(row) > 1 and row[1] else ""
                    date_val = row[2] if len(row) > 2 else ""

                    day_num = parse_day(date_val)

                    if m == month and day_num == d:
                        cnt += 1

                row_data.append(cnt)
                total += cnt

            row_data.append(total)
            all_data_rows.append(row_data)

        all_data_rows.append([])
        all_data_rows.append([])

    if all_data_rows:
        end_row = 1 + len(all_data_rows)
        summary_ws.update(values=all_data_rows, range_name=f"A2:AH{end_row}")
        log(f"[DEBUG] Summary written: {len(all_data_rows)} rows")

    set_column_width(summary_ws, 'A', 160)
    set_column_width(summary_ws, 'B', 90)
    for i in range(3, 34):
        letter = col_letter(i)
        set_column_width(summary_ws, letter, 40)
    set_column_width(summary_ws, 'AH', 90)


def merge_excel_bytes_into_total(raw_bytes: bytes) -> dict:
    xl = pd.ExcelFile(io.BytesIO(raw_bytes))
    gc = get_gspread_client()
    sh = gc.open_by_key(SPREADSHEET_ID)

    added_total = 0
    skipped_total = 0
    updated_sheets = []

    for raw_sheet_name in xl.sheet_names:
        clean_name = clean_sheet_title(raw_sheet_name)
        if not clean_name or clean_name.lower() in SKIP_SHEETS:
            continue

        df_raw = pd.read_excel(xl, sheet_name=raw_sheet_name, header=None)
        extracted = extract_member_rows(df_raw)
        if not extracted:
            log(f"[DEBUG] Sheet '{raw_sheet_name}' skipped: no valid rows extracted")
            continue

        is_new_sheet = False
        try:
            ws_t = sh.worksheet(clean_name)
        except gspread.WorksheetNotFound:
            ws_t = ensure_engineer_sheet(sh, clean_name)
            is_new_sheet = True

        seen_jobs = existing_job_nos(ws_t)
        next_r = find_next_row(ws_t)
        added_sheet = 0

        rows_to_write = []
        for month_val, date_val, job_str, model_str, symptom_val, defect_val, desc_val, status_val in extracted:
            norm_job = normalize_job_no(job_str)
            if norm_job and norm_job in seen_jobs:
                log(f"[SKIP] sheet={clean_name} job='{job_str}' norm='{norm_job}' already exists")
                skipped_total += 1
                continue
            seq_no = next_r - DATA_START_ROW + 1
            row = [seq_no, month_val, date_val, job_str, model_str, symptom_val, defect_val, desc_val, status_val]
            rows_to_write.append(row)
            if norm_job:
                seen_jobs.add(norm_job)
            next_r += 1
            added_sheet += 1
            added_total += 1

        if rows_to_write:
            end_row = next_r - 1
            start_row = end_row - len(rows_to_write) + 1
            ws_t.update(values=rows_to_write, range_name=f"A{start_row}:I{end_row}")
            tag = " [New Sheet]" if is_new_sheet else ""
            updated_sheets.append(f"{clean_name} (+{added_sheet}){tag}")

    if added_total > 0:
        rebuild_summary_sheet(sh)

    return {
        "added_rows": added_total,
        "skipped_duplicates": skipped_total,
        "sheets": updated_sheets,
    }


# ==================== Telegram handlers ====================
async def handle_excel_document(update: Update, context: ContextTypes.DEFAULT_TYPE):
    msg = update.effective_message
    if not msg:
        return

    doc = msg.document
    doc_name = doc.file_name if doc else None
    log(f"[DEBUG] Incoming doc: chat_id={msg.chat_id} thread_id={msg.message_thread_id} file={doc_name}")

    if not is_allowed_chat(update):
        log(f"[DEBUG] Ignored: expected chat_id={ALLOWED_CHAT_IDS}, thread_id={TARGET_THREAD_ID}")
        return

    if not doc or not (doc_name or "").lower().endswith((".xlsx", ".xls")):
        log("[DEBUG] Ignored: not an Excel document")
        return

    log(f"[DEBUG] Attempting get_file: bot_id={context.bot.id} file_id={doc.file_id} size={doc.file_size}")

    tg_file = None
    for attempt in range(3):
        try:
            tg_file = await context.bot.get_file(doc.file_id)
            break
        except Exception as exc:
            log(f"[ERROR] get_file attempt {attempt + 1}/3 failed: {exc}")
            if attempt < 2:
                await asyncio.sleep(1.5)

    if not tg_file:
        log(f"[ERROR] Giving up on file_id={doc.file_id} after 3 attempts.")
        return

    buf = io.BytesIO()
    try:
        await tg_file.download_to_memory(out=buf)
    except Exception as exc:
        log(f"[ERROR] download_to_memory failed: {exc}")
        traceback.print_exc()
        return

    raw_bytes = buf.getvalue()

    async with EXCEL_LOCK:
        try:
            result = await asyncio.to_thread(merge_excel_bytes_into_total, raw_bytes)
        except Exception as exc:
            log(f"[ERROR] merge_excel_bytes_into_total failed: {exc}")
            traceback.print_exc()
            return

    sheets_summary = ", ".join(result["sheets"]) if result["sheets"] else "မရှိ"
    await msg.reply_text(
        f"🫶 ကျေးဇူးပါ။\n"
        f"   ဖုန်းပြုပြင် ဆရာဝန်ကြီးရေ: {sheets_summary}"
    )


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
    """Unhandled error များကို Render Logs ထဲတွင်သာ ထုတ်ပြမည်"""
    log(f"[ERROR] Exception while handling update: {context.error}")
    traceback.print_exception(type(context.error), context.error, context.error.__traceback__)


# ==================== aiohttp handlers ====================
async def health_handler(request):
    return web.Response(text="OK", status=200)


async def webhook_handler(request):
    try:
        data = await request.json()
        update = Update.de_json(data, application.bot)
        await application.update_queue.put(update)
        return web.Response(text="OK", status=200)
    except Exception as exc:
        log(f"[ERROR] webhook handler: {exc}")
        traceback.print_exc()
        return web.Response(text="Error", status=500)


# ==================== ပင်မ ====================
application = None


async def main():
    global application

    log(f"[INFO] Starting bot with ALLOWED_CHAT_IDS={ALLOWED_CHAT_IDS}, TARGET_THREAD_ID={TARGET_THREAD_ID}")

    application = ApplicationBuilder().token(BOT_TOKEN).build()
    application.add_handler(MessageHandler(filters.Document.ALL, handle_excel_document))
    application.add_error_handler(error_handler)

    if not WEBHOOK_URL:
        log("[INFO] Bot သည် Polling မုဒ်ဖြင့် စတင်နေပါသည်...")
        await application.run_polling()
        return

    log(f"[INFO] Bot သည် Webhook မုဒ်ဖြင့် စတင်နေပါသည်: {WEBHOOK_URL}")
    await application.bot.set_webhook(url=f"{WEBHOOK_URL}/webhook")
    log(f"[INFO] Webhook set to: {WEBHOOK_URL}/webhook")

    aio_app = web.Application()
    aio_app.router.add_get("/", health_handler)
    aio_app.router.add_get("/health", health_handler)
    aio_app.router.add_post("/webhook", webhook_handler)

    runner = web.AppRunner(aio_app)
    await runner.setup()
    site = web.TCPSite(runner, "0.0.0.0", PORT)
    await site.start()
    log(f"[INFO] HTTP server running on 0.0.0.0:{PORT}")

    async with application:
        await application.start()
        await asyncio.Event().wait()


if __name__ == "__main__":
    asyncio.run(main())
