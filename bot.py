import asyncio
import io
import os
import re
import json
import traceback
from datetime import datetime
import openpyxl
import pandas as pd
import gspread
from google.oauth2.service_account import Credentials
from gspread_formatting import set_column_widths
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

SKIP_SHEETS = {
    "don't delete", "total jobs", "summary", "9", "10",
    "template", "config", "sheet1", "sheet2",
    "mx team reply", "mx team ph no"
}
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

    if isinstance(date_val, datetime):
        return date_val.day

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


def find_next_row(all_vals: list) -> int:
    last_used = DATA_START_ROW - 1
    for idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
        row = all_vals[idx]
        def has_val(i):
            return i < len(row) and row[i] is not None and str(row[i]).strip() != ""
        if has_val(3) or has_val(4) or has_val(2):
            last_used = idx + 1
    return last_used + 1


def existing_jobs_map(all_vals: list) -> dict:
    """ရှိနှင့်ပြီးသား Job No. များကို {norm_job: {"row_num": int, "col_j": str}} အဖြစ် ပြန်ပေးသည်"""
    jobs = {}
    for idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
        row = all_vals[idx]
        if len(row) > 3 and row[3] is not None:
            val = normalize_job_no(row[3])
            if val:
                col_j_val = str(row[9]).strip() if len(row) > 9 and row[9] is not None else ""
                jobs[val] = {
                    "row_num": idx + 1,
                    "col_j": col_j_val
                }
    return jobs


def read_sheet_rows_fast(ws) -> list:
    """openpyxl read_only ဖြင့် ဖတ်ပြီး အလွတ်တန်း ၁၀၀ ကျော်ပါက ချက်ချင်းရပ်ပေးသည်"""
    if not hasattr(ws, "iter_rows"):
        return []
    rows = []
    empty_streak = 0
    for row in ws.iter_rows(max_col=15, values_only=True):
        row_list = list(row)
        if any(v is not None and str(v).strip() != "" for v in row_list):
            rows.append(row_list)
            empty_streak = 0
        else:
            rows.append(row_list)
            empty_streak += 1
            if empty_streak > 100 and len(rows) > 20:
                break
    return rows


def extract_member_rows_from_list(rows: list) -> list:
    header_idx = None
    for idx, row in enumerate(rows[:30]):
        row_strs = [str(x).strip().lower() for x in row if x is not None]
        has_job = any("job" in s and "no" in s for s in row_strs)
        has_model = any("model" in s for s in row_strs)
        if has_job and has_model:
            header_idx = idx
            break
    if header_idx is None:
        return []

    headers = [str(x).strip().lower() if x is not None else "" for x in rows[header_idx]]

    def find_col(pred):
        for i, h in enumerate(headers):
            if pred(h):
                return i
        return None

    idx_month = find_col(lambda h: h == "month")
    idx_date = find_col(lambda h: h == "date")
    idx_job = find_col(lambda h: "job" in h)
    idx_model = find_col(lambda h: "model" in h)
    idx_symptom = find_col(lambda h: "symptom" in h)
    idx_defect = find_col(lambda h: "defect" in h)
    idx_desc = find_col(lambda h: "repair" in h)
    idx_status = find_col(lambda h: h == "status")
    idx_col_j = find_col(lambda h: "adjust" in h or "remark" in h or "note" in h)
    if idx_col_j is None and idx_status is not None:
        idx_col_j = idx_status + 1

    if idx_job is None or idx_model is None:
        return []

    default_month = datetime.now().strftime("%b").upper()
    rows_out = []

    def get_cell(r, col_idx):
        if col_idx is None or col_idx >= len(r):
            return None
        return r[col_idx]

    for r in rows[header_idx + 1:]:
        job_val = get_cell(r, idx_job)
        model_val = get_cell(r, idx_model)

        job_str = "" if job_val is None else str(job_val).strip()
        model_str = "" if model_val is None else str(model_val).strip()
        if not job_str and not model_str:
            continue
        if job_str.endswith(".0"):
            job_str = job_str[:-2]

        m_raw = get_cell(r, idx_month)
        month_val = default_month if (m_raw is None or str(m_raw).strip() == "") else str(m_raw).strip().upper()

        d_raw = get_cell(r, idx_date)
        if isinstance(d_raw, datetime):
            date_val = d_raw.day
        else:
            date_val = d_raw

        sym_raw = get_cell(r, idx_symptom)
        symptom_val = "" if sym_raw is None else str(sym_raw).strip()

        def_raw = get_cell(r, idx_defect)
        defect_val = "" if def_raw is None else str(def_raw).strip()

        desc_raw = get_cell(r, idx_desc)
        desc_val = "" if desc_raw is None else str(desc_raw).strip()

        st_raw = get_cell(r, idx_status)
        status_val = "" if st_raw is None else str(st_raw).strip()

        col_j_raw = get_cell(r, idx_col_j)
        col_j_val = "" if (col_j_raw is None or str(col_j_raw).strip() == "") else str(col_j_raw).strip()

        rows_out.append([
            month_val, date_val, job_str, model_str,
            symptom_val, defect_val, desc_val, status_val, col_j_val
        ])
    return rows_out


def ensure_engineer_sheet(sh, eng_name: str):
    headers = [
        "No", "Month", "Date", "Job/ CS No.", "Model Code",
        "Symptom", "Defect", "Repair Description", "Status", "Adjustment"
    ]
    try:
        ws = sh.worksheet(eng_name)
        if ws.col_count < 10:
            ws.add_cols(10 - ws.col_count)
        j5_val = ws.acell("J5").value
        if not j5_val or str(j5_val).strip() == "":
            ws.update(values=[["Adjustment"]], range_name="J5")
        return ws
    except gspread.WorksheetNotFound:
        ws = sh.add_worksheet(title=eng_name, rows=1000, cols=10)
        ws.update(values=[headers], range_name="A5:J5")
        return ws


def col_letter(n: int) -> str:
    result = ""
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result = chr(65 + rem) + result
    return result


def rebuild_summary_sheet(sh):
    """Summary sheet ကို Batch request ဖြင့် API ခေါ်ဆိုမှု အနည်းဆုံးဖြစ်အောင် ပြန်လည်တည်ဆောက်"""
    all_sheets = sh.worksheets()
    eng_sheets = [ws for ws in all_sheets if ws.title.strip().lower() not in SKIP_SHEETS]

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
        return

    all_data_rows = []

    for ws_eng in eng_sheets:
        eng_name = ws_eng.title
        all_vals = ws_eng.get_all_values()

        months_in_sheet = set()
        for r_idx in range(DATA_START_ROW - 1, min(len(all_vals), 5000)):
            row = all_vals[r_idx]
            if len(row) > 1 and row[1] and str(row[1]).strip():
                months_in_sheet.add(str(row[1]).strip().upper())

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

    # Column အကျယ်အားလုံးကို Batch request ၁ ကြိမ်တည်းဖြင့် သတ်မှတ်မည် (429 Quota Error ကာကွယ်ရန်)
    widths = [('A', 160), ('B', 90), ('AH', 90)]
    for i in range(3, 34):
        widths.append((col_letter(i), 40))
    set_column_widths(summary_ws, widths)


def merge_excel_bytes_into_total(raw_bytes: bytes) -> dict:
    wb = openpyxl.load_workbook(io.BytesIO(raw_bytes), read_only=True, data_only=True)
    gc = get_gspread_client()
    sh = gc.open_by_key(SPREADSHEET_ID)

    added_total = 0
    updated_col_j_total = 0
    skipped_total = 0
    updated_sheets = []

    try:
        existing_titles = {w.title for w in sh.worksheets()}

        for raw_sheet_name in wb.sheetnames:
            clean_name = clean_sheet_title(raw_sheet_name)
            if not clean_name or clean_name.lower() in SKIP_SHEETS:
                continue

            ws_xl = wb[raw_sheet_name]
            if not hasattr(ws_xl, "iter_rows"):
                log(f"[DEBUG] Sheet '{raw_sheet_name}' skipped: Chartsheet")
                continue

            rows_list = read_sheet_rows_fast(ws_xl)
            extracted = extract_member_rows_from_list(rows_list)
            if not extracted:
                log(f"[DEBUG] Sheet '{raw_sheet_name}' skipped: no valid rows extracted")
                continue

            is_new_sheet = clean_name not in existing_titles
            ws_t = ensure_engineer_sheet(sh, clean_name)
            existing_titles.add(clean_name)

            all_vals = ws_t.get_all_values()
            jobs_map = existing_jobs_map(all_vals)
            next_r = find_next_row(all_vals)

            added_sheet = 0
            updated_j_sheet = 0
            rows_to_write = []
            col_j_updates = []

            for month_val, date_val, job_str, model_str, symptom_val, defect_val, desc_val, status_val, col_j_val in extracted:
                norm_job = normalize_job_no(job_str)

                if norm_job and norm_job in jobs_map:
                    existing_info = jobs_map[norm_job]
                    if col_j_val and not existing_info["col_j"]:
                        col_j_updates.append({
                            "range": f"J{existing_info['row_num']}",
                            "values": [[col_j_val]]
                        })
                        existing_info["col_j"] = col_j_val
                        updated_j_sheet += 1
                        updated_col_j_total += 1
                    else:
                        skipped_total += 1
                    continue

                seq_no = next_r - DATA_START_ROW + 1
                row = [
                    seq_no, month_val, date_val, job_str, model_str,
                    symptom_val, defect_val, desc_val, status_val, col_j_val
                ]
                rows_to_write.append(row)
                if norm_job:
                    jobs_map[norm_job] = {"row_num": next_r, "col_j": col_j_val}
                next_r += 1
                added_sheet += 1
                added_total += 1

            if col_j_updates:
                ws_t.batch_update(col_j_updates)
                log(f"[DEBUG] Sheet '{clean_name}': updated {updated_j_sheet} Column J cells")

            if rows_to_write:
                end_row = next_r - 1
                start_row = end_row - len(rows_to_write) + 1
                ws_t.update(values=rows_to_write, range_name=f"A{start_row}:J{end_row}")

            if added_sheet > 0 or updated_j_sheet > 0:
                tag = " [New Sheet]" if is_new_sheet else ""
                parts = []
                if added_sheet > 0:
                    parts.append(f"+{added_sheet}")
                if updated_j_sheet > 0:
                    parts.append(f"Adj:{updated_j_sheet}")
                updated_sheets.append(f"{clean_name} ({', '.join(parts)}){tag}")
    finally:
        wb.close()

    if added_total > 0:
        rebuild_summary_sheet(sh)

    return {
        "added_rows": added_total,
        "updated_col_j": updated_col_j_total,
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
        return

    if not doc or not (doc_name or "").lower().endswith((".xlsx", ".xls")):
        return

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
        f"မှန်လှပါ🙏။\n"
        f"ကြီးမားမြင့်မြတ်လှစွာသော ရေမြေ့အရှင်သခင် ဖုန်းပြုပြင်ဆရာဝန်ကြီးရေ: {sheets_summary}"
    )


async def error_handler(update: object, context: ContextTypes.DEFAULT_TYPE) -> None:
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


async def setup_webhook_with_retry(bot, url: str):
    for attempt in range(1, 11):
        try:
            await bot.set_webhook(url=url)
            log(f"[INFO] Webhook successfully set to: {url}")
            return
        except Exception as exc:
            log(f"[WARN] set_webhook attempt {attempt}/10 failed ({exc}), retrying in 5s...")
            await asyncio.sleep(5)
    log("[ERROR] Failed to set webhook after 10 attempts.")


async def main():
    global application

    log(f"[INFO] Starting bot with ALLOWED_CHAT_IDS={ALLOWED_CHAT_IDS}, TARGET_THREAD_ID={TARGET_THREAD_ID}")

    application = (
        ApplicationBuilder()
        .token(BOT_TOKEN)
        .connect_timeout(30.0)
        .read_timeout(30.0)
        .write_timeout(30.0)
        .pool_timeout(30.0)
        .build()
    )
    application.add_handler(MessageHandler(filters.Document.ALL, handle_excel_document))
    application.add_error_handler(error_handler)

    if not WEBHOOK_URL:
        log("[INFO] Bot သည် Polling မုဒ်ဖြင့် စတင်နေပါသည်...")
        await application.run_polling()
        return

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
        asyncio.create_task(setup_webhook_with_retry(application.bot, f"{WEBHOOK_URL}/webhook"))
        await asyncio.Event().wait()


if __name__ == "__main__":
    asyncio.run(main())
