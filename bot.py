import os
import json
import logging
import re
import io
import asyncio
import threading
import time
from collections import OrderedDict
from http.server import HTTPServer, BaseHTTPRequestHandler
from datetime import datetime
from telegram import Update
from telegram.ext import Application, MessageHandler, filters, ContextTypes
import google.generativeai as genai
import gspread
from google.oauth2.service_account import Credentials
import openpyxl

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
SHEET_NAME = os.environ.get("SHEET_NAME", "Продажи с 20 окт 26")
INVENTORY_SHEET = os.environ.get("INVENTORY_SHEET", "Опись")
GOOGLE_CREDS_JSON = os.environ["GOOGLE_CREDS_JSON"]
PORT = int(os.environ.get("PORT", 8080))

# ─── HEALTH CHECK ─────────────────────────────────────────────────────────────

class HealthHandler(BaseHTTPRequestHandler):
    def do_GET(self):
        self.send_response(200)
        self.end_headers()
        self.wfile.write(b"OK")
    def log_message(self, format, *args):
        pass

def run_health_server():
    server = HTTPServer(("0.0.0.0", PORT), HealthHandler)
    server.serve_forever()

# ─── GOOGLE SHEETS ────────────────────────────────────────────────────────────

_gc = None
_spreadsheet = None

def get_client():
    global _gc, _spreadsheet
    try:
        if _gc is None or _spreadsheet is None:
            raise Exception("reconnect")
        _spreadsheet.title  # проверяем живое ли соединение
    except Exception:
        logger.info("Переподключаемся к Google Sheets...")
        _gc = None
        _spreadsheet = None
        creds_dict = json.loads(GOOGLE_CREDS_JSON)
        scopes = ["https://spreadsheets.google.com/feeds", "https://www.googleapis.com/auth/drive"]
        creds = Credentials.from_service_account_info(creds_dict, scopes=scopes)
        _gc = gspread.authorize(creds)
        _spreadsheet = _gc.open_by_key(SPREADSHEET_ID)
    return _spreadsheet

def get_main_sheet():
    return get_client().worksheet(SHEET_NAME)

def get_inventory_sheet():
    return get_client().worksheet(INVENTORY_SHEET)

def sheets_call_with_retry(func, retries=4, wait=20):
    for attempt in range(retries):
        try:
            return func()
        except Exception as e:
            if "429" in str(e) and attempt < retries - 1:
                logger.warning(f"Лимит Sheets, жду {wait} сек")
                time.sleep(wait)
            else:
                raise

# ─── GEMINI ───────────────────────────────────────────────────────────────────

def gemini_generate(prompt_or_content, retries=3, wait=30):
    for attempt in range(retries):
        try:
            response = gemini_model.generate_content(prompt_or_content)
            _ = response.text
            return response
        except Exception as e:
            err = str(e)
            if "429" in err and attempt < retries - 1:
                logger.warning(f"Лимит Gemini, жду {wait} сек (попытка {attempt+1}/{retries})")
                time.sleep(wait)
            elif "finish_reason" in err or "Part" in err:
                logger.warning("Gemini вернул пустой ответ")
                return None
            else:
                raise
    return None

# ─── ПОИСК В ОПИСИ ────────────────────────────────────────────────────────────

def normalize(s: str) -> str:
    s = s.lower()
    replacements = {'а':'a','е':'e','о':'o','р':'p','с':'c','х':'x','у':'y','в':'b','к':'k','м':'m','т':'t'}
    return ''.join(replacements.get(c, c) for c in s)

def extract_article_raw(name: str):
    m = re.search(r'арт[.\s]*\(?\s*([^\s\),]+(?:\s+[^\s\),]+)*)', name, re.IGNORECASE)
    if m:
        return m.group(1).strip().rstrip(')')
    return None

def find_in_inventory(item_name: str):
    """
    Ищем товар в листе Опись по артикулу как токену.
    Возвращает название из описи или None.
    """
    article_raw = extract_article_raw(item_name)
    if not article_raw:
        logger.info(f"Артикул не найден в названии: {item_name}")
        return None

    article_norm = normalize(article_raw)
    article_escaped = re.escape(article_norm)
    pattern = re.compile(r'(?<![a-z0-9])' + article_escaped + r'(?![a-z0-9])', re.IGNORECASE)

    try:
        inv_sheet = get_inventory_sheet()
        all_values = sheets_call_with_retry(lambda: inv_sheet.col_values(1))
    except Exception as e:
        logger.error(f"Ошибка чтения описи: {e}")
        return None

    candidates = []
    for i, cell in enumerate(all_values):
        if i == 0 or not cell.strip():
            continue
        if pattern.search(normalize(cell)):
            candidates.append((i + 1, cell))

    logger.info(f"Артикул '{article_raw}' — кандидатов: {len(candidates)}")

    if not candidates:
        return None
    if len(candidates) == 1:
        return candidates[0][1]

    # Несколько кандидатов — Gemini выбирает
    candidates_text = "\n".join([f"{row}. {name}" for row, name in candidates[:30]])
    prompt = f"""Найди в списке товар который ТОЧНО соответствует запросу.
Сопоставляй по артикулу, названию, цвету и размеру.
Игнорируй различия в регистре и русских/латинских буквах.
Если не уверен — отвечай null.

Товар: {item_name}

Кандидаты (номер строки. название):
{candidates_text}

Верни ТОЛЬКО номер строки подходящего товара, или null."""

    try:
        response = gemini_generate(prompt)
        if not response:
            return candidates[0][1]
        result = response.text.strip()
        if result.lower() == "null":
            return None
        m = re.search(r'\d+', result)
        if m:
            row_num = int(m.group())
            found = next((name for row, name in candidates if row == row_num), None)
            return found
    except Exception as e:
        logger.error(f"Ошибка Gemini при выборе: {e}")
    return candidates[0][1]

# ─── ЗАПИСЬ В ТАБЛИЦУ ─────────────────────────────────────────────────────────

def get_next_row(sheet):
    """Находим первую пустую строку по столбцу C."""
    values = sheets_call_with_retry(lambda: sheet.col_values(3))  # столбец C
    return len(values) + 1

def append_sales(items: list):
    main_sheet = get_main_sheet()
    next_row = get_next_row(main_sheet)
    updates = []
    results = []

    for i, item in enumerate(items):
        row = next_row + i
        name_from_inv = find_in_inventory(item["name"])
        final_name = name_from_inv if name_from_inv else item["name"]
        found = name_from_inv is not None

        # C=наименование, D=количество, E=цена
        updates.append({
            'range': f'C{row}:E{row}',
            'values': [[final_name, item["qty"], item["price"]]]
        })
        results.append((found, final_name))
        time.sleep(0.5)

    sheets_call_with_retry(lambda: main_sheet.batch_update(updates, value_input_option='USER_ENTERED'))
    logger.info(f"Добавлено {len(items)} строк начиная со строки {next_row}")
    return next_row, len(items), results

# ─── РАСПОЗНАВАНИЕ ИЗОБРАЖЕНИЙ ────────────────────────────────────────────────

genai.configure(api_key=GEMINI_API_KEY)
gemini_model = genai.GenerativeModel("gemini-3.1-flash-lite-preview")

PROMPT_TEMPLATE = """Ты помощник, который извлекает данные о продажах из изображений для магазина детских товаров.

На входе — фото чека, скриншот кассовой программы, или фото этикетки товара с ценой в подписи. Чек может быть разбит на несколько фото — обрабатывай их все как одну покупку.

Верни ТОЛЬКО валидный JSON массив объектов без пояснений и без ```json блоков.
Каждый объект:
{{
  "name": "полное наименование товара как на этикетке/чеке, включая размер и артикул если есть (формат: Наименование, р.XX, арт. XXXXX)",
  "qty": число (количество штук),
  "price": число (ИТОГОВАЯ сумма по позиции = количество x цена за штуку, может быть дробным с копейками)
}}

Правила извлечения цены:
- В чеке строка выглядит так: КОЛ-ВО х ЦЕНА_ЗА_ШТ = ИТОГ
- Пример: "2.000 х 390.00=780.00" -> qty=2, price=780 (берём ИТОГ, не цену за штуку!)
- В поле price всегда пиши ИТОГОВУЮ сумму по позиции (правая часть после знака =)
- ВАЖНО: не теряй цифры! 590.00 -> price=590, 1000.00 -> price=1000, 260.00 -> price=260

Правила карточной оплаты:
- Если рядом с напечатанным итогом чека написана другая сумма от руки — разница вычитается из самой дорогой позиции
- Разница = напечатанный итог МИНУС рукописная сумма

Другие правила:
1. СКРИНШОТ КАССЫ: брать наименование и итоговую сумму по позиции.
2. ФОТО ЭТИКЕТКИ: название с этикетки включая размер и артикул, цена из подписи, qty=1.
3. ФОТО БЕЗ ЭТИКЕТКИ: определи что за товар по внешнему виду, запиши описательное название, цену из подписи, qty=1.
4. Если несколько товаров — вернуть массив из нескольких объектов.
5. Количество всегда 1, если не указано иное.
6. Дату НЕ включай.{caption_part}{date_part}

Извлеки данные о продажах из всех переданных фото."""

def extract_sales_from_images(images: list, current_date: str = "") -> list:
    captions = [cap for _, cap in images if cap]
    caption_part = f"\nПодписи к фото: {'; '.join(captions)}" if captions else ""
    date_part = f"\nДата продажи: {current_date}" if current_date else ""
    prompt = PROMPT_TEMPLATE.format(caption_part=caption_part, date_part=date_part)

    content = [prompt]
    for image_bytes, _ in images:
        content.append({"mime_type": "image/jpeg", "data": image_bytes})

    response = gemini_generate(content)
    if not response:
        raise ValueError("Gemini не смог обработать изображение")
    raw = response.text.strip()
    raw = re.sub(r"```json|```", "", raw).strip()
    items = json.loads(raw)
    return items if isinstance(items, list) else [items]

# ─── ИМПОРТ ПОЗИЦИЙ ИЗ ОТЧЁТА ОФД ─────────────────────────────────────────────

SERVICE_SHEET = os.environ.get("SERVICE_SHEET", "Загружено чеков")

# Цвета чеков (фиолетовый первым). Соседние чеки всегда разного цвета.
RECEIPT_COLORS = [
    (0.82, 0.72, 0.95),  # фиолетовый
    (1.00, 0.95, 0.60),  # жёлтый
    (0.72, 0.90, 0.72),  # зелёный
    (1.00, 0.80, 0.60),  # оранжевый
    (0.70, 0.85, 0.98),  # голубой
    (0.98, 0.76, 0.86),  # розовый
    (0.65, 0.90, 0.88),  # бирюзовый
    (0.85, 0.95, 0.60),  # салатовый
]

OFD_COLUMNS = {
    'fp': 'ФП',
    'doc': 'Номер документа',
    'kind': 'Признак расчета (тег 1054)',
    'dt': 'Дата/время',
    'name': 'Наименование',
    'qty': 'Количество единиц измерения в чеке',
    'sum': 'Сумма товара',
    'pos': 'Номер товара в чеке',
}

def _num(x):
    try:
        return float(x or 0)
    except (TypeError, ValueError):
        return 0.0

def _clean(x):
    f = float(x)
    return int(f) if f == int(f) else round(f, 2)

def _key_part(x):
    try:
        return str(int(float(x)))
    except (TypeError, ValueError):
        return str(x).strip()

def parse_ofd_positions(file_bytes: bytes) -> list:
    """Читает выгрузку ОФД с позициями. Возвращает чеки по порядку времени:
    [{key, dt, refund, items: [(name, qty, sum), ...]}]"""
    wb = openpyxl.load_workbook(io.BytesIO(file_bytes), data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        raise ValueError("Файл пустой")
    headers = [str(h).strip() if h is not None else '' for h in rows[0]]
    idx = {}
    missing = []
    for k, title in OFD_COLUMNS.items():
        if title in headers:
            idx[k] = headers.index(title)
        else:
            missing.append(title)
    if missing:
        raise ValueError(
            "В файле нет колонок с наименованиями товаров (" + ", ".join(missing[:3]) +
            "). Похоже, это обычная выгрузка чеков без позиций."
        )

    receipts = OrderedDict()
    for row in rows[1:]:
        dt = row[idx['dt']]
        name = row[idx['name']]
        if not isinstance(dt, datetime) or not name:
            continue
        key = f"{_key_part(row[idx['fp']])}-{_key_part(row[idx['doc']])}"
        refund = 'возврат' in str(row[idx['kind']] or '').lower()
        rec = receipts.setdefault(key, {'key': key, 'dt': dt, 'refund': refund, 'items': []})
        qty = _num(row[idx['qty']])
        total = _num(row[idx['sum']])
        if refund:
            qty, total = -abs(qty), -abs(total)
        rec['items'].append((_num(row[idx['pos']]), str(name).strip(), qty, total))

    result = sorted(receipts.values(), key=lambda r: r['dt'])
    for r in result:
        r['items'] = [(n, q, t) for _, n, q, t in sorted(r['items'], key=lambda x: x[0])]
    return result

def build_import_plan(receipts: list, done_keys: set, start_row: int, color_base: int):
    """Чистая функция: решает какие строки писать и каким цветом красить."""
    new = [r for r in receipts if r['key'] not in done_keys]
    skipped = len(receipts) - len(new)
    values, color_ranges = [], []
    row = start_row
    for i, rec in enumerate(new):
        first = row
        for name, qty, total in rec['items']:
            values.append([rec['dt'].strftime('%d.%m.%Y'), name, _clean(qty), _clean(total)])
            row += 1
        color_ranges.append((first, row - 1, RECEIPT_COLORS[(color_base + i) % len(RECEIPT_COLORS)]))
    return new, skipped, values, color_ranges

def get_service_sheet():
    sp = get_client()
    try:
        return sp.worksheet(SERVICE_SHEET)
    except gspread.WorksheetNotFound:
        return sheets_call_with_retry(lambda: sp.add_worksheet(title=SERVICE_SHEET, rows=5000, cols=2))

def import_ofd_report(file_bytes: bytes) -> dict:
    receipts = parse_ofd_positions(file_bytes)
    if not receipts:
        raise ValueError("В файле не нашлось ни одного чека с товарами")

    service = get_service_sheet()
    done_keys = set(k for k in sheets_call_with_retry(lambda: service.col_values(1)) if k)
    main_sheet = get_main_sheet()
    start_row = get_next_row(main_sheet)

    new, skipped, values, color_ranges = build_import_plan(receipts, done_keys, start_row, len(done_keys))
    result = {
        'receipts': len(new), 'items': len(values), 'skipped': skipped,
        'sum': sum(v[3] for v in values),
        'refunds': sum(1 for r in new if r['refund']),
        'date_from': min(r['dt'] for r in receipts), 'date_to': max(r['dt'] for r in receipts),
        'start_row': start_row, 'end_row': start_row + len(values) - 1,
    }
    if not values:
        return result

    end_row = start_row + len(values) - 1
    sheets_call_with_retry(lambda: main_sheet.update(
        f'B{start_row}:E{end_row}', values, value_input_option='USER_ENTERED'))

    requests = [{
        'repeatCell': {
            'range': {'sheetId': main_sheet.id, 'startRowIndex': a - 1, 'endRowIndex': b,
                      'startColumnIndex': 1, 'endColumnIndex': 5},
            'cell': {'userEnteredFormat': {'backgroundColor': {'red': c[0], 'green': c[1], 'blue': c[2]}}},
            'fields': 'userEnteredFormat.backgroundColor',
        }
    } for a, b, c in color_ranges]
    sheets_call_with_retry(lambda: main_sheet.spreadsheet.batch_update({'requests': requests}))

    # Запоминаем внесённые чеки, чтобы повторная загрузка не задвоила продажи
    sheets_call_with_retry(lambda: service.append_rows([[r['key']] for r in new]))
    logger.info(f"ОФД: внесено {len(new)} чеков, {len(values)} позиций, строки {start_row}-{end_row}")
    return result

def format_import_result(r: dict) -> str:
    if r['items'] == 0:
        return (f"ℹ️ Все {r['skipped']} чеков из файла уже были внесены раньше — ничего не добавлено.")
    lines = [
        f"✅ Внесено: {r['receipts']} чеков, {r['items']} позиций на {format(r['sum'], ',.0f').replace(',', ' ')} ₽",
        f"📅 Период: {r['date_from']:%d.%m}–{r['date_to']:%d.%m.%Y}",
        f"📍 Строки {r['start_row']}–{r['end_row']} на листе «{SHEET_NAME}»",
        "🎨 Каждый чек выделен своим цветом",
    ]
    if r['refunds']:
        lines.append(f"↩️ Возвратов: {r['refunds']} (внесены со знаком минус)")
    if r['skipped']:
        lines.append(f"⏭ Пропущено {r['skipped']} чеков — они уже были внесены раньше")
    return "\n".join(lines)

async def handle_ofd_file(msg, context):
    await msg.reply_text("⏳ Читаю отчёт ОФД...")
    try:
        file = await context.bot.get_file(msg.document.file_id)
        file_bytes = bytes(await file.download_as_bytearray())
        result = await asyncio.to_thread(import_ofd_report, file_bytes)
        await msg.reply_text(format_import_result(result))
    except ValueError as e:
        await msg.reply_text(f"❌ {e}")
    except Exception as e:
        logger.error(f"Ошибка импорта ОФД: {e}", exc_info=True)
        await msg.reply_text(f"❌ Ошибка: {str(e)[:200]}")

# ─── ОБРАБОТЧИКИ TELEGRAM ─────────────────────────────────────────────────────

chat_dates: dict = {}
media_group_buffer: dict = {}

def parse_date_from_text(text: str):
    patterns = [
        r"\b(\d{2}\.\d{2}\.\d{4})\b",
        r"\b(\d{2}\.\d{2}\.\d{2})\b",
    ]
    for p in patterns:
        m = re.search(p, text)
        if m:
            return m.group(1)
    return None

async def process_images(images: list, current_date: str, reply_msg):
    try:
        items = extract_sales_from_images(images, current_date)
        if not items:
            await reply_msg.reply_text("❌ Не удалось распознать товары.")
            return
        for item in items:
            item["date"] = current_date

        start_row, count, results = append_sales(items)

        lines = [f"✅ Добавлено {count} позиц{'ия' if count==1 else 'ии' if count in [2,3,4] else 'ий'} (строки {start_row}–{start_row+count-1}):"]
        for item, (found, final_name) in zip(items, results):
            status = "📂" if found else "⚠️"
            lines.append(f"  {status} {final_name} — {item['price']} руб. × {item['qty']} шт.")

        await reply_msg.reply_text("\n".join(lines))

    except json.JSONDecodeError as e:
        logger.error(f"JSON parse error: {e}")
        await reply_msg.reply_text("❌ Ошибка распознавания. Попробуй ещё раз.")
    except Exception as e:
        logger.error(f"Error: {e}", exc_info=True)
        await reply_msg.reply_text(f"❌ Ошибка: {str(e)[:200]}")

async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    import asyncio
    msg = update.message
    if not msg:
        return

    chat_id = msg.chat_id

    if msg.text:
        date = parse_date_from_text(msg.text)
        if date:
            chat_dates[chat_id] = date
            logger.info(f"Чат {chat_id}: установлена дата {date}")
        return

    if not msg.photo and not msg.document:
        return

    if msg.document and (msg.document.file_name or '').lower().endswith('.xlsx'):
        await handle_ofd_file(msg, context)
        return

    current_date = chat_dates.get(chat_id, datetime.now().strftime("%d.%m.%y"))
    caption = msg.caption or ""

    if msg.photo:
        file = await context.bot.get_file(msg.photo[-1].file_id)
    else:
        file = await context.bot.get_file(msg.document.file_id)

    image_bytes = bytes(await file.download_as_bytearray())

    if msg.media_group_id:
        group_id = msg.media_group_id
        if group_id not in media_group_buffer:
            media_group_buffer[group_id] = {
                "photos": [],
                "first_msg": msg,
                "date": current_date,
            }
            async def process_group(gid=group_id):
                await asyncio.sleep(5)
                if gid not in media_group_buffer:
                    return
                group = media_group_buffer.pop(gid)
                n = len(group["photos"])
                await group["first_msg"].reply_text(f"⏳ Распознаю продажу ({n} фото)...")
                await process_images(group["photos"], group["date"], group["first_msg"])
            asyncio.create_task(process_group())

        media_group_buffer[group_id]["photos"].append((image_bytes, caption))
        return

    await msg.reply_text("⏳ Распознаю продажу...")
    await process_images([(image_bytes, caption)], current_date, msg)

# ─── ЗАПУСК ───────────────────────────────────────────────────────────────────

async def main():
    t = threading.Thread(target=run_health_server, daemon=True)
    t.start()
    logger.info(f"Health check сервер запущен на порту {PORT}")

    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(MessageHandler(filters.ALL, handle_message))
    logger.info("Бот запущен!")
    async with app:
        await app.start()
        await app.updater.start_polling(drop_pending_updates=True)
        await asyncio.Event().wait()

if __name__ == "__main__":
    asyncio.run(main())
