import os
import json
import logging
import re
import threading
import time
from http.server import HTTPServer, BaseHTTPRequestHandler
from datetime import datetime
from telegram import Update
from telegram.ext import Application, MessageHandler, filters, ContextTypes
import google.generativeai as genai
import gspread
from google.oauth2.service_account import Credentials

logging.basicConfig(level=logging.INFO, format='%(asctime)s - %(levelname)s - %(message)s')
logger = logging.getLogger(__name__)

TELEGRAM_TOKEN = os.environ["TELEGRAM_TOKEN"]
GEMINI_API_KEY = os.environ["GEMINI_API_KEY"]
SPREADSHEET_ID = os.environ["SPREADSHEET_ID"]
SHEET_NAME = os.environ.get("SHEET_NAME", "Продажи с 12 окт 26")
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

def main():
    t = threading.Thread(target=run_health_server, daemon=True)
    t.start()
    logger.info(f"Health check сервер запущен на порту {PORT}")

    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(MessageHandler(filters.ALL, handle_message))
    logger.info("Бот запущен!")
    app.run_polling(drop_pending_updates=True)

if __name__ == "__main__":
    main()
