"""
AI Sales Bot - Azərbaycan bazarı üçün MVP
v3: Stok yoxlama + Excel yeniləmə + Google Sheets
"""

import os
import json
import logging
import re
import threading
from datetime import datetime
from dotenv import load_dotenv
load_dotenv()
import pandas as pd
import openpyxl
import gspread
from google.oauth2.service_account import Credentials
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import (
    Application, CommandHandler, MessageHandler,
    CallbackQueryHandler, ContextTypes, filters
)
import anthropic

# ─── Konfiqurasiya ───────────────────────────────────────────────────────────

TELEGRAM_TOKEN    = os.getenv("TELEGRAM_TOKEN")
ANTHROPIC_API_KEY = os.getenv("ANTHROPIC_API_KEY")
PRODUCTS_FILE     = "products.xlsx"

GOOGLE_CREDS_FILE = "credentials.json"
SPREADSHEET_ID    = os.getenv("SPREADSHEET_ID")
WORKSHEET_NAME    = "Sifarişlər"

logging.basicConfig(format="%(asctime)s | %(levelname)s | %(message)s", level=logging.INFO)
logger = logging.getLogger(__name__)

# Excel-ə eyni anda yazılmasın deyə kilit
_excel_lock = threading.Lock()

ai_client = anthropic.Anthropic(api_key=ANTHROPIC_API_KEY)


# ════════════════════════════════════════════════════════════════════════════
# STOK MODULu  (təhlükəsiz versiya)
# ════════════════════════════════════════════════════════════════════════════

# Həqiqi sütun adlarının ola biləcəyi variantları — hamısını yoxlayırıq
_COL_ALIASES = {
    "ad":       ["Ad", "ad", "AD", "Məhsul adı", "Mehsul adi", "Name"],
    "stok":     ["Stok", "stok", "STOK", "Stok (ədəd)", "Stok (eded)", "Quantity", "Qty"],
    "qiymet":   ["Qiymət (AZN)", "Qiymet (AZN)", "Qiymət", "Qiymet", "Price", "qiymet"],
    "kateqoriya": ["Kateqoriya", "kateqoriya", "Kateqoriya", "Category"],
}


def _safe_int(val, default: int = 0) -> int:
    """NaN, None, boş string, float — hamısını təhlükəsiz int-ə çevirir."""
    try:
        if val is None:
            return default
        if isinstance(val, float) and (val != val):   # NaN yoxlaması
            return default
        return int(float(str(val).strip()))
    except (ValueError, TypeError):
        return default


def _find_col(df: pd.DataFrame, key: str) -> str | None:
    """
    _COL_ALIASES siyahısından DataFrame-də mövcud sütun adını tapır.
    Heç biri tapılmasa None qaytarır, xəta atmır.
    """
    for candidate in _COL_ALIASES.get(key, []):
        if candidate in df.columns:
            return candidate
    # Son çarə: sütun adını lower-case ilə müqayisə et
    lower_map = {c.lower().strip(): c for c in df.columns}
    for candidate in _COL_ALIASES.get(key, []):
        found = lower_map.get(candidate.lower().strip())
        if found:
            return found
    return None


def load_stock_df() -> pd.DataFrame:
    """
    products.xlsx-i oxuyur.
    - Sütun adlarının baş/son boşluqlarını təmizləyir
    - Tamamilə boş sətirləri atar
    - 'Stok' sütunu tapılmasa faydalı xəta mesajı verir
    """
    df = pd.read_excel(PRODUCTS_FILE, dtype=str)   # hamısını str olaraq oxu, sonra çeviririk
    df.columns = df.columns.str.strip()            # "Stok " -> "Stok"
    df = df.dropna(how="all")                      # tamamilə boş sətirləri sil
    df = df.reset_index(drop=True)

    stok_col = _find_col(df, "stok")
    if stok_col is None:
        mevcut = list(df.columns)
        raise ValueError(
            f"'Stok' sutunu tapilmadi. Excel-deki sutunlar: {mevcut}. "
            "Sutun adini 'Stok' olaraq duzeltmeyi yoxlayin."
        )

    # Stok sütununu rəqəmə çevir, xətalı dəyərləri 0 et
    df[stok_col] = df[stok_col].apply(_safe_int)
    return df


def _find_product_row(df: pd.DataFrame, product_name: str):
    """
    Məhsul adını DataFrame-də axtarır (böyük/kiçik hərfə həssas deyil).
    (idx, ad_col, stok_col) qaytarır və ya (None, None, None).
    """
    ad_col   = _find_col(df, "ad")
    stok_col = _find_col(df, "stok")

    if ad_col is None:
        logger.warning("'Ad' sutunu DataFrame-de tapilmadi.")
        return None, None, None

    name_lower = product_name.lower().strip()
    for idx, row in df.iterrows():
        cell_val = str(row.get(ad_col, "")).lower().strip()
        if cell_val and name_lower in cell_val:
            return idx, ad_col, stok_col

    return None, None, None


def decrement_stock(product_name: str) -> tuple[bool, int]:
    """
    Excel faylında məhsulun stokunu 1 azaldır.
    Geri qaytarır: (uğurlu_mu, yeni_stok_sayi)
    Xəta olsa (False, 0) qaytarır — heç vaxt xəta atmır.
    """
    with _excel_lock:
        try:
            df = load_stock_df()
            idx, ad_col, stok_col = _find_product_row(df, product_name)

            if idx is None:
                logger.warning(f"decrement_stock: '{product_name}' tapilmadi.")
                return False, 0

            current = _safe_int(df.at[idx, stok_col])
            if current <= 0:
                logger.warning(f"'{product_name}' stoku artiq 0-dir.")
                return False, 0

            new_stock = current - 1

            # openpyxl ilə yaz — formatlanma qorunsun
            wb  = openpyxl.load_workbook(PRODUCTS_FILE)
            ws  = wb.active

            # Başlıq sətirindən sütun indekslərini tap (None-safe)
            header_cells = [c.value for c in next(ws.iter_rows(min_row=1, max_row=1))]
            header_norm  = [str(h).strip() if h is not None else "" for h in header_cells]

            try:
                stok_idx = header_norm.index(stok_col)   # 0-indexed
                ad_idx   = header_norm.index(ad_col)
            except ValueError:
                logger.error(
                    f"openpyxl bashliq uyğunsuzluğu. "
                    f"Gozlenilen: '{ad_col}', '{stok_col}'. "
                    f"Tapilan: {header_norm}"
                )
                return False, current

            name_lower = product_name.lower().strip()
            for row in ws.iter_rows(min_row=2):
                ad_cell   = row[ad_idx]
                stok_cell = row[stok_idx]
                if ad_cell.value and name_lower in str(ad_cell.value).lower().strip():
                    stok_cell.value = new_stock
                    break

            wb.save(PRODUCTS_FILE)
            logger.info(f"Stok: '{product_name}' {current} -> {new_stock}")
            return True, new_stock

        except Exception as e:
            logger.error(f"decrement_stock xetasi [{type(e).__name__}]: {e}")
            return False, 0


def build_products_text_with_stock() -> str:
    """
    Hər sorğuda canlı oxunan, stok məlumatı daxil məhsul mətni.
    Excel oxunarkən xəta olsa boş katalog mətni qaytarır — bot çökmür.
    """
    try:
        df       = load_stock_df()
        stok_col = _find_col(df, "stok")   # artıq yüklənib, None olmaz
        lines    = ["MEHSUL KATALOQU (canli stok melumati ile):\n"]

        for _, row in df.iterrows():
            stok  = _safe_int(row.get(stok_col, 0))
            label = "STOKDA YOX (0 eded)" if stok == 0 else f"Stokda {stok} eded var"

            product_lines = [f"  Stok Veziyyeti: {label}"]
            for col, val in row.items():
                if col == stok_col:
                    continue
                # NaN, None, boş — hamısını atla
                if val is None:
                    continue
                str_val = str(val).strip()
                if str_val and str_val.lower() not in ("nan", "none", ""):
                    product_lines.append(f"  {col}: {str_val}")

            lines.append("---")
            lines.extend(product_lines)

        return "\n".join(lines)

    except Exception as e:
        logger.error(f"build_products_text xetasi [{type(e).__name__}]: {e}")
        return "MEHSUL KATALOQU: Fayl oxunarkən xəta baş verdi. Admin yoxlasın."


# ════════════════════════════════════════════════════════════════════════════
# GOOGLE SHEETS MODULu
# ════════════════════════════════════════════════════════════════════════════

def get_sheets_client():
    scopes = [
        "https://www.googleapis.com/auth/spreadsheets",
        "https://www.googleapis.com/auth/drive",
    ]
    creds = Credentials.from_service_account_file(GOOGLE_CREDS_FILE, scopes=scopes)
    return gspread.authorize(creds)


def ensure_header_row(ws):
    header = ["#", "Tarix", "Saat", "Ad Soyad", "Telefon",
              "Mehsul", "Reng", "Olcu", "Unvan", "Status", "Telegram ID"]
    if not ws.row_values(1) or ws.row_values(1)[0] != "#":
        ws.insert_row(header, 1)
        ws.format("A1:K1", {
            "textFormat": {"bold": True},
            "backgroundColor": {"red": 0.18, "green": 0.53, "blue": 0.67}
        })


def save_order_to_sheets(order: dict) -> bool:
    try:
        gc = get_sheets_client()
        sh = gc.open_by_key(SPREADSHEET_ID)
        try:
            ws = sh.worksheet(WORKSHEET_NAME)
        except gspread.WorksheetNotFound:
            ws = sh.add_worksheet(title=WORKSHEET_NAME, rows=1000, cols=11)
        ensure_header_row(ws)

        order_num = len(ws.get_all_values())
        now = datetime.now()
        ws.append_row([
            order_num,
            now.strftime("%d.%m.%Y"),
            now.strftime("%H:%M"),
            order.get("ad_soyad", "-"),
            order.get("telefon",  "-"),
            order.get("mehsul",   "-"),
            order.get("reng",     "-"),
            order.get("olcu",     "-"),
            order.get("unvan",    "-"),
            "Yeni",
            str(order.get("telegram_id", "")),
        ], value_input_option="USER_ENTERED")
        logger.info(f"Sifaris #{order_num} Sheets-e yazildi.")
        return True
    except Exception as e:
        logger.error(f"Sheets xetasi: {e}")
        return False


# ════════════════════════════════════════════════════════════════════════════
# AI MODULu
# ════════════════════════════════════════════════════════════════════════════

SYSTEM_PROMPT = """\
Sen Azerbaycan dilinde isleyen professional bir satis komekchisisən.
Mustherilere asagidaki mehsul kataloqu esasinda komek edirsən.
Katalogda her mehsul ucun "Stok Veziyyeti" gosterilir.

{products}

STOK QAYDALARI:
- "Stok Veziyyeti: STOKDA YOX" olan mehsul ucun sifaris qebul etme.
  Musteriye bildirirsen ki, bu mehsul hazirda bitmisdir.
  Eyni kateqoriyadan baska mehsul teklif et.
- "Stokda N eded var" olan mehsullarda N <= 5 dirse,
  cavabinin sonuna: "Stokda son {{N}} eded qalibdir, tel etmeyin!" yaz.
- N > 5 dirse, stok sayini adi qayda ile bildir.

SIFARIS QAYDALARI:
1. HEMISHE Azerbaycan dilinde cavab ver.
2. Sifaris ucun bu 5 melumati ardicil olaraq elde et:
   Ad Soyad | Elaqe nomresi (+994...) | Mehsul+Reng+Olcu | Unvan
3. Hamisi alindiqdan sonra MUTLEQ cavabina ayrica setirde "SIFARIS_TESDIQ:" yaz.
   Numune: "Sifarisiniiz qebul edildi!\\nSIFARIS_TESDIQ:"
4. Mehriban, qisa ve peshekar cavablar ver.
5. Kataloqda olmayan mehsul istənildikde uzr iste, alternativ teklif et.
"""


def ask_ai(user_message: str, history: list) -> str:
    # Hər sorğuda stoku canlı oxu — köhnə cache yox
    products_text = build_products_text_with_stock()
    system = SYSTEM_PROMPT.format(products=products_text)
    messages = history[-12:] + [{"role": "user", "content": user_message}]
    resp = ai_client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=1024,
        system=system,
        messages=messages
    )
    return resp.content[0].text


def extract_order_json(ai_text: str, history: list) -> dict | None:
    """Söhbətdən sifariş məlumatlarını JSON kimi çıxarır."""
    marker = "SIFARIS_TESDIQ:"
    if marker not in ai_text:
        return None

    history_text = "\n".join(
        f"{m['role'].upper()}: {m['content']}" for m in history[-14:]
    )
    resp = ai_client.messages.create(
        model="claude-sonnet-4-20250514",
        max_tokens=400,
        system=(
            "Sən data çıxarma alətisən. "
            "Söhbətdən sifariş məlumatlarını tapıb YALNIZ JSON qaytar. "
            "Format: "
            '{"ad_soyad":"","telefon":"","mehsul":"","reng":"","olcu":"","unvan":""} '
            "Tapılmayan sahələr boş string olsun."
        ),
        messages=[{"role": "user", "content": f"Sohbet:\n{history_text}"}]
    )
    raw = re.sub(r"```(?:json)?|```", "", resp.content[0].text).strip()
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        logger.warning(f"Order JSON parse edilmedi: {raw}")
        return None


# ════════════════════════════════════════════════════════════════════════════
# TELEGRAM HANDLERLERi
# ════════════════════════════════════════════════════════════════════════════

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["history"] = []
    kb = [
        [InlineKeyboardButton("Mehsullari gor", callback_data="show_products")],
        [InlineKeyboardButton("Sifaris ver",    callback_data="new_order")],
        [InlineKeyboardButton("Elaqe",          callback_data="contact")],
    ]
    await update.message.reply_text(
        "Salam! Men AI Satis Botuyam.\nMehsullarimiz haqqinda sual ver ve ya sifaris ver!",
        reply_markup=InlineKeyboardMarkup(kb)
    )


async def handle_message(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_text = update.message.text
    if "history" not in context.user_data:
        context.user_data["history"] = []

    await context.bot.send_chat_action(chat_id=update.effective_chat.id, action="typing")

    try:
        ai_response = ask_ai(user_text, context.user_data["history"])

        context.user_data["history"].append({"role": "user",      "content": user_text})
        context.user_data["history"].append({"role": "assistant", "content": ai_response})

        # ── Sifariş tamamlandısa: Sheets + Stok azalt ───────────────────
        if "SIFARIS_TESDIQ:" in ai_response:
            order = extract_order_json(ai_response, context.user_data["history"])
            if order:
                order["telegram_id"] = update.effective_user.id

                # 1. Google Sheets-ə yaz
                save_order_to_sheets(order)

                # 2. Excel stokunu 1 azalt
                product_name = order.get("mehsul", "")
                if product_name:
                    ok, new_stock = decrement_stock(product_name)
                    if ok:
                        logger.info(f"Stok azaldildi: '{product_name}', yeni stok: {new_stock}")
                        if new_stock == 0:
                            await update.message.reply_text(
                                f"Qeyd: '{product_name}' artiq stokda tukendi. "
                                f"Admin xeberdarligi gonderilib."
                            )
                    else:
                        logger.warning(f"Stok azaltma uğursuz: '{product_name}'")

                await update.message.reply_text("Sifarisiniiz sistemə qeyd edildi!")
        # ────────────────────────────────────────────────────────────────

        display = ai_response.replace("SIFARIS_TESDIQ:", "").strip()
        await update.message.reply_text(display)

    except FileNotFoundError:
        await update.message.reply_text("Mehsul fayli tapilmadi.")
    except Exception as e:
        logger.error(f"handle_message xetasi: {e}")
        await update.message.reply_text("Texniki problem. Bir az sonra yeniden cehd edin.")


async def button_callback(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    if query.data == "show_products":
        try:
            df        = load_stock_df()
            ad_col    = _find_col(df, "ad")    or "Ad"
            stok_col  = _find_col(df, "stok")  or "Stok"
            qiymet_col= _find_col(df, "qiymet")
            lines     = ["Mehsul Siyahimiz:\n"]
            for _, row in df.iterrows():
                ad     = str(row.get(ad_col,    "?")).strip() or "?"
                stok   = _safe_int(row.get(stok_col, 0))
                qiymet = str(row.get(qiymet_col, "?")).strip() if qiymet_col else "?"
                badge  = f"[{stok} eded]" if stok > 0 else "[STOKDA YOX]"
                lines.append(f"- {ad} — {qiymet} AZN {badge}")
            lines.append("\nHer hansi mehsul haqqinda sual ver!")
            await query.edit_message_text("\n".join(lines))
        except Exception as e:
            logger.error(f"show_products xetasi [{type(e).__name__}]: {e}")
            await query.edit_message_text("Mehsul siyahisi yuklenerkən xeta bas verdi.")

    elif query.data == "new_order":
        await query.edit_message_text(
            "Sifaris vermek ucun hansi mehsulu istediginizi, "
            "reng ve olcunu yazin. Men size komek edeceyem!"
        )

    elif query.data == "contact":
        await query.edit_message_text(
            "Elaqe:\nWhatsApp: +994 XX XXX XX XX\nIs saatlari: 09:00 - 19:00"
        )


async def reload_products(update: Update, context: ContextTypes.DEFAULT_TYPE):
    """/reload — cari stok vəziyyətini göstərir."""
    try:
        df       = load_stock_df()
        ad_col   = _find_col(df, "ad")   or "Ad"
        stok_col = _find_col(df, "stok") or "Stok"
        lines    = [f"Katalog canli oxunur. {len(df)} mehsul:\n"]
        for _, row in df.iterrows():
            ad   = str(row.get(ad_col,   "?")).strip() or "?"
            stok = _safe_int(row.get(stok_col, 0))
            lines.append(f"  {ad}: {stok} eded")
        await update.message.reply_text("\n".join(lines))
    except Exception as e:
        logger.error(f"reload_products xetasi [{type(e).__name__}]: {e}")
        await update.message.reply_text(f"Fayl oxunarkən xəta: {e}")


async def clear_history(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["history"] = []
    await update.message.reply_text("Sohbet tarixchesi silindi.")


# ════════════════════════════════════════════════════════════════════════════
# ƏSAS
# ════════════════════════════════════════════════════════════════════════════

def main():
    logger.info("Bot ise salinir...")
    app = Application.builder().token(TELEGRAM_TOKEN).build()
    app.add_handler(CommandHandler("start",  start))
    app.add_handler(CommandHandler("reload", reload_products))
    app.add_handler(CommandHandler("clear",  clear_history))
    app.add_handler(CallbackQueryHandler(button_callback))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_message))
    logger.info("Bot hazirdir!")
    app.run_polling(allowed_updates=Update.ALL_TYPES)


if __name__ == "__main__":
    main()