import os
from datetime import datetime
from collections import defaultdict

from openpyxl import Workbook, load_workbook
from telegram import ReplyKeyboardMarkup, Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ConversationHandler,
    ContextTypes,
    filters,
)

# =========================
# НАСТРОЙКИ
# =========================
BOT_TOKEN = "8790520113:AAH6DKEqBY39XoqO6dWpWqRRrsE6mFD2SE8"
EXCEL_FILE = "/root/sklad/sklad.xlsx"

PRODUCTS = [
    "Яблоко", "Банан", "Апельсин", "Мандарин",
    "Картофель", "Лук", "Морковь", "Огурец",
    "Помидор", "Капуста", "Перец", "Виноград"
]

UNITS = ["кг", "ящики", "мешки", "сетки", "шт"]
SUPPLIERS = ["Москва", "Базар 1", "Базар 2", "Фермер", "Опт"]
DESTINATIONS = ["Машина 1", "Машина 2", "Точка 1", "Точка 2", "Клиент"]
SPOILAGE_REASONS = ["гниль", "повреждение", "мягкий товар", "плесень", "другое"]
ZONES = ["Холодильник 1", "Холодильник 2", "Машина 1", "Машина 2", "Склад"]

MENU = ReplyKeyboardMarkup(
    [
        ["Приход", "Расход"],
        ["Списание", "Температура"],
        ["Остатки"],
    ],
    resize_keyboard=True,
)

# =========================
# СОСТОЯНИЯ
# =========================
(
    PR_PRODUCT,
    PR_TOTAL,
    PR_SPOILAGE,
    PR_UNIT,
    PR_SUPPLIER,

    RS_PRODUCT,
    RS_QTY,
    RS_UNIT,
    RS_DEST,

    SP_PRODUCT,
    SP_QTY,
    SP_UNIT,
    SP_REASON,

    TM_ZONE,
    TM_VALUE,
) = range(15)


# =========================
# EXCEL ЛОГИКА
# =========================
def init_workbook():
    if os.path.exists(EXCEL_FILE):
        return

    wb = Workbook()

    ws1 = wb.active
    ws1.title = "Приход"
    ws1.append([
        "ID", "Дата", "Время", "Товар", "Общее_кол-во", "Гниль",
        "Годное_кол-во", "Ед", "Поставщик", "Кто"
    ])

    ws2 = wb.create_sheet("Расход")
    ws2.append([
        "ID", "Дата", "Время", "Товар", "Кол-во",
        "Ед", "Куда", "Кто"
    ])

    ws3 = wb.create_sheet("Списание")
    ws3.append([
        "ID", "Дата", "Время", "Товар", "Кол-во",
        "Ед", "Причина", "Кто"
    ])

    ws4 = wb.create_sheet("Температура")
    ws4.append([
        "ID", "Дата", "Время", "Зона", "Температура", "Кто"
    ])

    ws5 = wb.create_sheet("Остатки")
    ws5.append([
        "Товар", "Ед", "Приход_годного", "Расход", "Списание", "Остаток"
    ])

    wb.save(EXCEL_FILE)


def load_wb():
    return load_workbook(EXCEL_FILE)


def next_id(sheet_name: str) -> str:
    wb = load_wb()
    ws = wb[sheet_name]
    value = ws.max_row
    wb.close()

    prefix_map = {
        "Приход": "PR",
        "Расход": "RS",
        "Списание": "SP",
        "Температура": "TM",
    }
    prefix = prefix_map.get(sheet_name, "ID")
    return f"{prefix}-{value:05d}"


def safe_save_workbook(wb):
    try:
        wb.save(EXCEL_FILE)
        return True
    except PermissionError:
        return False


def append_prihod(product, total_qty, spoilage, unit, supplier, user_name):
    wb = load_wb()
    ws = wb["Приход"]

    now = datetime.now()
    rec_id = next_id("Приход")
    good_qty = total_qty - spoilage

    ws.append([
        rec_id,
        now.strftime("%d.%m.%Y"),
        now.strftime("%H:%M"),
        product,
        total_qty,
        spoilage,
        good_qty,
        unit,
        supplier,
        user_name,
    ])

    ok = safe_save_workbook(wb)
    wb.close()

    if ok:
        recalc_ostatki()
    return ok


def append_rashod(product, qty, unit, dest, user_name):
    wb = load_wb()
    ws = wb["Расход"]

    now = datetime.now()
    rec_id = next_id("Расход")

    ws.append([
        rec_id,
        now.strftime("%d.%m.%Y"),
        now.strftime("%H:%M"),
        product,
        qty,
        unit,
        dest,
        user_name,
    ])

    ok = safe_save_workbook(wb)
    wb.close()

    if ok:
        recalc_ostatki()
    return ok


def append_spisanie(product, qty, unit, reason, user_name):
    wb = load_wb()
    ws = wb["Списание"]

    now = datetime.now()
    rec_id = next_id("Списание")

    ws.append([
        rec_id,
        now.strftime("%d.%m.%Y"),
        now.strftime("%H:%M"),
        product,
        qty,
        unit,
        reason,
        user_name,
    ])

    ok = safe_save_workbook(wb)
    wb.close()

    if ok:
        recalc_ostatki()
    return ok


def append_temperature(zone, temp_value, user_name):
    wb = load_wb()
    ws = wb["Температура"]

    now = datetime.now()
    rec_id = next_id("Температура")

    ws.append([
        rec_id,
        now.strftime("%d.%m.%Y"),
        now.strftime("%H:%M"),
        zone,
        temp_value,
        user_name,
    ])

    ok = safe_save_workbook(wb)
    wb.close()
    return ok


def recalc_ostatki():
    wb = load_wb()

    ws_pr = wb["Приход"]
    ws_rs = wb["Расход"]
    ws_sp = wb["Списание"]
    ws_os = wb["Остатки"]

    incoming = defaultdict(float)
    outgoing = defaultdict(float)
    writeoff = defaultdict(float)
    units = {}

    for row in ws_pr.iter_rows(min_row=2, values_only=True):
        if not row or not row[3]:
            continue
        product = str(row[3]).strip()
        qty_good = float(row[6] or 0)
        unit = str(row[7]).strip() if row[7] else ""
        incoming[product] += qty_good
        units[product] = unit

    for row in ws_rs.iter_rows(min_row=2, values_only=True):
        if not row or not row[3]:
            continue
        product = str(row[3]).strip()
        qty = float(row[4] or 0)
        unit = str(row[5]).strip() if row[5] else ""
        outgoing[product] += qty
        if product not in units:
            units[product] = unit

    for row in ws_sp.iter_rows(min_row=2, values_only=True):
        if not row or not row[3]:
            continue
        product = str(row[3]).strip()
        qty = float(row[4] or 0)
        unit = str(row[5]).strip() if row[5] else ""
        writeoff[product] += qty
        if product not in units:
            units[product] = unit

    if ws_os.max_row > 1:
        ws_os.delete_rows(2, ws_os.max_row - 1)

    all_products = sorted(set(list(incoming.keys()) + list(outgoing.keys()) + list(writeoff.keys())))

   for product in all_products:
    inc = incoming.get(product, 0)
    out = outgoing.get(product, 0)
    sp = writeoff.get(product, 0)
    balance = inc - out - sp

    if balance <= 0.000001:
        continue

    ws_os.append([
        product,
        units.get(product, ""),
        inc,
        out,
        sp,
        balance,
    ])

    safe_save_workbook(wb)
    wb.close()


def get_ostatki_text() -> str:
    wb = load_wb()
    ws = wb["Остатки"]

    rows = list(ws.iter_rows(min_row=2, values_only=True))
    wb.close()

    if not rows:
        return "Пока остатков нет."

    lines = ["Текущие остатки:\n"]
    for row in rows:
        product, unit, inc, out, sp, balance = row
        lines.append(f"{product}: {balance} {unit}")

    return "\n".join(lines)


def get_current_balance(product: str) -> float:
    wb = load_wb()
    ws = wb["Остатки"]

    balance = 0.0
    for row in ws.iter_rows(min_row=2, values_only=True):
        if not row or not row[0]:
            continue
        if str(row[0]).strip().lower() == product.strip().lower():
            balance = float(row[5] or 0)
            break

    wb.close()
    return balance


# =========================
# ВСПОМОГАТЕЛЬНОЕ
# =========================
def username_from_update(update: Update) -> str:
    user = update.effective_user
    if user.username:
        return f"@{user.username}"
    full_name = " ".join(filter(None, [user.first_name, user.last_name]))
    return full_name or str(user.id)


def make_keyboard(items):
    rows = []
    row = []
    for i, item in enumerate(items, 1):
        row.append(item)
        if i % 2 == 0:
            rows.append(row)
            row = []
    if row:
        rows.append(row)
    rows.append(["Отмена"])
    return ReplyKeyboardMarkup(rows, resize_keyboard=True)


def parse_number(text: str):
    try:
        return float(str(text).replace(",", "."))
    except ValueError:
        return None


# =========================
# БАЗОВЫЕ КОМАНДЫ
# =========================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "Бот учёта склада запущен.\nВыбери действие:",
        reply_markup=MENU,
    )


async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data.clear()
    await update.message.reply_text("Действие отменено.", reply_markup=MENU)
    return ConversationHandler.END


async def menu_router(update: Update, context: ContextTypes.DEFAULT_TYPE):
    text = update.message.text

    if text == "Остатки":
        await update.message.reply_text(get_ostatki_text(), reply_markup=MENU)
        return

    await update.message.reply_text("Выбери кнопку из меню.", reply_markup=MENU)


# =========================
# ПРИХОД
# =========================
async def prihod_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Выбери товар:", reply_markup=make_keyboard(PRODUCTS))
    return PR_PRODUCT


async def prihod_product(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["product"] = update.message.text.strip()
    await update.message.reply_text("Введи общее количество:", reply_markup=make_keyboard(["Отмена"]))
    return PR_TOTAL


async def prihod_total(update: Update, context: ContextTypes.DEFAULT_TYPE):
    qty = parse_number(update.message.text)
    if qty is None or qty < 0:
        await update.message.reply_text("Введи число, например: 50 или 12.5")
        return PR_TOTAL

    context.user_data["total_qty"] = qty
    await update.message.reply_text("Введи количество гнили (если нет — 0):", reply_markup=make_keyboard(["Отмена"]))
    return PR_SPOILAGE


async def prihod_spoilage(update: Update, context: ContextTypes.DEFAULT_TYPE):
    spoilage = parse_number(update.message.text)
    if spoilage is None or spoilage < 0:
        await update.message.reply_text("Введи число, например: 0 или 3.5")
        return PR_SPOILAGE

    total_qty = context.user_data["total_qty"]
    if spoilage > total_qty:
        await update.message.reply_text("Гниль не может быть больше общего количества.")
        return PR_SPOILAGE

    context.user_data["spoilage"] = spoilage
    await update.message.reply_text("Выбери единицу измерения:", reply_markup=make_keyboard(UNITS))
    return PR_UNIT


async def prihod_unit(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["unit"] = update.message.text.strip()
    await update.message.reply_text("Выбери поставщика / базар:", reply_markup=make_keyboard(SUPPLIERS))
    return PR_SUPPLIER


async def prihod_supplier(update: Update, context: ContextTypes.DEFAULT_TYPE):
    supplier = update.message.text.strip()
    context.user_data["supplier"] = supplier

    product = context.user_data["product"]
    total_qty = context.user_data["total_qty"]
    spoilage = context.user_data["spoilage"]
    unit = context.user_data["unit"]
    user_name = username_from_update(update)

    ok = append_prihod(
        product=product,
        total_qty=total_qty,
        spoilage=spoilage,
        unit=unit,
        supplier=supplier,
        user_name=user_name,
    )

    if not ok:
        await update.message.reply_text(
            "❌ Не удалось записать в Excel. Скорее всего файл открыт. Закрой Excel и попробуй снова.",
            reply_markup=MENU,
        )
        context.user_data.clear()
        return ConversationHandler.END

    good = total_qty - spoilage
    context.user_data.clear()

    await update.message.reply_text(
        f"✅ Приход записан\nТовар: {product}\nГодное количество: {good} {unit}",
        reply_markup=MENU,
    )
    return ConversationHandler.END


# =========================
# РАСХОД
# =========================
async def rashod_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Выбери товар:", reply_markup=make_keyboard(PRODUCTS))
    return RS_PRODUCT


async def rashod_product(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["product"] = update.message.text.strip()
    await update.message.reply_text("Введи количество:", reply_markup=make_keyboard(["Отмена"]))
    return RS_QTY


async def rashod_qty(update: Update, context: ContextTypes.DEFAULT_TYPE):
    qty = parse_number(update.message.text)
    if qty is None or qty < 0:
        await update.message.reply_text("Введи число.")
        return RS_QTY

    product = context.user_data["product"]
    current_balance = get_current_balance(product)
    if qty > current_balance:
        await update.message.reply_text(
            f"Недостаточно остатка.\nСейчас доступно: {current_balance}"
        )
        return RS_QTY

    context.user_data["qty"] = qty
    await update.message.reply_text("Выбери единицу измерения:", reply_markup=make_keyboard(UNITS))
    return RS_UNIT


async def rashod_unit(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["unit"] = update.message.text.strip()
    await update.message.reply_text("Куда ушло?", reply_markup=make_keyboard(DESTINATIONS))
    return RS_DEST


async def rashod_dest(update: Update, context: ContextTypes.DEFAULT_TYPE):
    dest = update.message.text.strip()
    user_name = username_from_update(update)

    ok = append_rashod(
        product=context.user_data["product"],
        qty=context.user_data["qty"],
        unit=context.user_data["unit"],
        dest=dest,
        user_name=user_name,
    )

    if not ok:
        await update.message.reply_text(
            "❌ Не удалось записать в Excel. Скорее всего файл открыт. Закрой Excel и попробуй снова.",
            reply_markup=MENU,
        )
        context.user_data.clear()
        return ConversationHandler.END

    context.user_data.clear()
    await update.message.reply_text("✅ Расход записан", reply_markup=MENU)
    return ConversationHandler.END


# =========================
# СПИСАНИЕ
# =========================
async def spisanie_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Выбери товар:", reply_markup=make_keyboard(PRODUCTS))
    return SP_PRODUCT


async def spisanie_product(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["product"] = update.message.text.strip()
    await update.message.reply_text("Введи количество:", reply_markup=make_keyboard(["Отмена"]))
    return SP_QTY


async def spisanie_qty(update: Update, context: ContextTypes.DEFAULT_TYPE):
    qty = parse_number(update.message.text)
    if qty is None or qty < 0:
        await update.message.reply_text("Введи число.")
        return SP_QTY

    product = context.user_data["product"]
    current_balance = get_current_balance(product)
    if qty > current_balance:
        await update.message.reply_text(
            f"Недостаточно остатка.\nСейчас доступно: {current_balance}"
        )
        return SP_QTY

    context.user_data["qty"] = qty
    await update.message.reply_text("Выбери единицу измерения:", reply_markup=make_keyboard(UNITS))
    return SP_UNIT


async def spisanie_unit(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["unit"] = update.message.text.strip()
    await update.message.reply_text("Выбери причину:", reply_markup=make_keyboard(SPOILAGE_REASONS))
    return SP_REASON


async def spisanie_reason(update: Update, context: ContextTypes.DEFAULT_TYPE):
    reason = update.message.text.strip()
    user_name = username_from_update(update)

    ok = append_spisanie(
        product=context.user_data["product"],
        qty=context.user_data["qty"],
        unit=context.user_data["unit"],
        reason=reason,
        user_name=user_name,
    )

    if not ok:
        await update.message.reply_text(
            "❌ Не удалось записать в Excel. Скорее всего файл открыт. Закрой Excel и попробуй снова.",
            reply_markup=MENU,
        )
        context.user_data.clear()
        return ConversationHandler.END

    context.user_data.clear()
    await update.message.reply_text("✅ Списание записано", reply_markup=MENU)
    return ConversationHandler.END


# =========================
# ТЕМПЕРАТУРА
# =========================
async def temp_start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text("Выбери зону:", reply_markup=make_keyboard(ZONES))
    return TM_ZONE


async def temp_zone(update: Update, context: ContextTypes.DEFAULT_TYPE):
    context.user_data["zone"] = update.message.text.strip()
    await update.message.reply_text("Введи температуру, например: 4 или -1", reply_markup=make_keyboard(["Отмена"]))
    return TM_VALUE


async def temp_value(update: Update, context: ContextTypes.DEFAULT_TYPE):
    value = parse_number(update.message.text)
    if value is None:
        await update.message.reply_text("Введи число, например: 4 или -1")
        return TM_VALUE

    user_name = username_from_update(update)

    ok = append_temperature(
        zone=context.user_data["zone"],
        temp_value=value,
        user_name=user_name,
    )

    if not ok:
        await update.message.reply_text(
            "❌ Не удалось записать в Excel. Скорее всего файл открыт. Закрой Excel и попробуй снова.",
            reply_markup=MENU,
        )
        context.user_data.clear()
        return ConversationHandler.END

    context.user_data.clear()
    await update.message.reply_text("✅ Температура записана", reply_markup=MENU)
    return ConversationHandler.END


# =========================
# MAIN
# =========================
def main():
    init_workbook()

    app = Application.builder().token(BOT_TOKEN).build()

    prihod_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^Приход$"), prihod_start)],
        states={
            PR_PRODUCT: [MessageHandler(filters.TEXT & ~filters.COMMAND, prihod_product)],
            PR_TOTAL: [MessageHandler(filters.TEXT & ~filters.COMMAND, prihod_total)],
            PR_SPOILAGE: [MessageHandler(filters.TEXT & ~filters.COMMAND, prihod_spoilage)],
            PR_UNIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, prihod_unit)],
            PR_SUPPLIER: [MessageHandler(filters.TEXT & ~filters.COMMAND, prihod_supplier)],
        },
        fallbacks=[MessageHandler(filters.Regex("^Отмена$"), cancel)],
    )

    rashod_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^Расход$"), rashod_start)],
        states={
            RS_PRODUCT: [MessageHandler(filters.TEXT & ~filters.COMMAND, rashod_product)],
            RS_QTY: [MessageHandler(filters.TEXT & ~filters.COMMAND, rashod_qty)],
            RS_UNIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, rashod_unit)],
            RS_DEST: [MessageHandler(filters.TEXT & ~filters.COMMAND, rashod_dest)],
        },
        fallbacks=[MessageHandler(filters.Regex("^Отмена$"), cancel)],
    )

    spisanie_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^Списание$"), spisanie_start)],
        states={
            SP_PRODUCT: [MessageHandler(filters.TEXT & ~filters.COMMAND, spisanie_product)],
            SP_QTY: [MessageHandler(filters.TEXT & ~filters.COMMAND, spisanie_qty)],
            SP_UNIT: [MessageHandler(filters.TEXT & ~filters.COMMAND, spisanie_unit)],
            SP_REASON: [MessageHandler(filters.TEXT & ~filters.COMMAND, spisanie_reason)],
        },
        fallbacks=[MessageHandler(filters.Regex("^Отмена$"), cancel)],
    )

    temp_conv = ConversationHandler(
        entry_points=[MessageHandler(filters.Regex("^Температура$"), temp_start)],
        states={
            TM_ZONE: [MessageHandler(filters.TEXT & ~filters.COMMAND, temp_zone)],
            TM_VALUE: [MessageHandler(filters.TEXT & ~filters.COMMAND, temp_value)],
        },
        fallbacks=[MessageHandler(filters.Regex("^Отмена$"), cancel)],
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(prihod_conv)
    app.add_handler(rashod_conv)
    app.add_handler(spisanie_conv)
    app.add_handler(temp_conv)
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, menu_router))

    print("Бот запущен...")
    app.run_polling()


if __name__ == "__main__":
    main()