import random
from telegram import Update, InlineKeyboardButton, InlineKeyboardMarkup
from telegram.ext import ApplicationBuilder, CommandHandler, MessageHandler, ContextTypes, CallbackQueryHandler, filters
from openpyxl import Workbook, load_workbook

TOKEN = "8677923810:AAHeXjBLs6ysKlZqEZSOwoqvnBVnQlnOxa0"  
ADMIN_ID = 6654835556
FILE_NAME = "finished.xlsx"

# ======================
# ሽልማት
# ======================
ሽልማታት = {
    "ብብር 50": "12,500 Birr",
    "ብብር 100": "25,000 Birr",
    "ብብር 200": "50,000 Birr"
}

# ======================
# PRICE LEVELS
# ======================
TICKET_TYPES = {
    "50": 50,
    "100": 100,
    "200": 200
}

# ======================
# TICKET POOLS
# ======================
TICKET_POOLS = {
    "50": [f"EM50-{str(i).zfill(4)}" for i in range(1, 351)],
    "100": [f"EM100-{str(i).zfill(4)}" for i in range(1, 351)],
    "200": [f"EM200-{str(i).zfill(4)}" for i in range(1, 351)],
}

temp_user = {}

# ======================
# YES / NO KEYBOARD
# ======================
def yes_no_keyboard():
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("🟢 እወ ይደሊ/ YES", callback_data="yes"),
            InlineKeyboardButton("🔴 NO", callback_data="no")
        ]
    ])

# ======================
# PRICE SELECTION
# ======================
def price_keyboard():
    return InlineKeyboardMarkup([
        [
            InlineKeyboardButton("በዓል/ባለ 50 Birr", callback_data="price_50"),
            InlineKeyboardButton("በዓል/ባለ 100 Birr", callback_data="price_100"),
            InlineKeyboardButton("በዓል/ባለ 200 Birr", callback_data="price_200"),
        ]
    ])

# ======================
# INIT EXCEL
# ======================
def init_excel():
    try:
        load_workbook(FILE_NAME)
    except:
        wb = Workbook()
        default = wb.active
        wb.remove(default)

        for t in ["50", "100", "200"]:
            ws = wb.create_sheet(f"Sheet{t}")
            ws.append(["Phone", "Ticket", "Price", "Status"])

        wb.save(FILE_NAME)

# ======================
# GET USED TICKETS
# ======================
def get_used_tickets(price):
    try:
        wb = load_workbook(FILE_NAME)
    except Exception as e:
        print("Excel error:", e)
        return set()

    ws = wb[f"Sheet{price}"]

    used = set()
    for row in ws.iter_rows(min_row=2, values_only=True):
        if row[3] in ["approved", "pending"]:
            used.add(row[1])

    return used

# ======================
# GET REMAINING
# ======================
def get_remaining(price):
    used = get_used_tickets(price)
    total = len(TICKET_POOLS[price])
    return total - len(used)

# ======================
# ASSIGN TICKETS
# ======================
def assign_tickets(price, count):
    used = get_used_tickets(price)
    available = list(set(TICKET_POOLS[price]) - used)

    if len(available) < count:
        return None

    return random.sample(available, count)

# ======================
# SAVE TO EXCEL (APPROVED)
# ======================
def save_to_excel(phone, tickets, price):
    wb = load_workbook(FILE_NAME)
    ws = wb[f"Sheet{price}"]

    for t in tickets:
        ws.append([phone, t, price, "approved"])

    wb.save(FILE_NAME)

# ======================
# SAVE PENDING
# ======================
def save_pending(phone, tickets, price):
    wb = load_workbook(FILE_NAME)
    ws = wb[f"Sheet{price}"]

    for t in tickets:
        ws.append([phone, t, price, "pending"])

    wb.save(FILE_NAME)

# ======================
# START
# ======================
async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):
    await update.message.reply_text(
        "🎉 ትኬት ትደልዩ ዶ?\nDo you want a ticket?",
        reply_markup=yes_no_keyboard()
    )

# ======================
# BUTTON HANDLER
# ======================
async def button(update: Update, context: ContextTypes.DEFAULT_TYPE):
    query = update.callback_query
    await query.answer()

    user_id = query.from_user.id
    data = query.data

    # ADMIN
    if data.startswith("approve_") or data.startswith("reject_"):

        if user_id != ADMIN_ID:
            await query.answer("❌ Not allowed", show_alert=True)
            return

        target_id = int(data.split("_")[1])

        if target_id not in temp_user:
            await query.edit_message_text("❗ Data missing")
            return

        user = temp_user[target_id]

        if data.startswith("approve_"):
            save_to_excel(user["phone"], user["assigned_tickets"], user["price"])

            await context.bot.send_message(
                target_id,
                "✅ ምክፋሎም ተረጋጊፁ/Payment Confirmed!\n\n🎟 Your Tickets:\n" +
                "\n".join(user["assigned_tickets"])
            )

            await context.bot.send_message(
                target_id,
                "ተወሳኪ ትኬት ትደልዩ ዶ/Do you want more tickets?",
                reply_markup=yes_no_keyboard()
            )

            await query.edit_message_text("✅ Approved")

        else:
            await context.bot.send_message(target_id, "❌ Payment Rejected")
            await query.edit_message_text("❌ Rejected")

        temp_user.pop(target_id, None)
        return

    # USER FLOW
    elif data == "yes":
        temp_user[user_id] = {}

        message = (
            "🎉 ደረጃታት ሎተሪ/ Lottery Levels\n\n"

            "💰 በዓል/ባለ 50 Birr\n"
            f"🏆 ሽልማት: {ሽልማታት['ብብር 50']}\n\n"

            "💰 በዓል/ባለ 100 Birr\n"
            f"🏆 ሽልማት: {ሽልማታት['ብብር 100']}\n\n"

            "💰 በዓል/ባለ 200 Birr\n"
            f"🏆 ሽልማት: {ሽልማታት['ብብር 200']}\n\n"

            "📞 ስልኪ ቁፅርኩም/Enter phone number:"
        )

        await query.edit_message_text(message)

    elif data == "no":
        await query.edit_message_text("👍 Okay!")

    elif data.startswith("price_"):
        price = data.split("_")[1]
        temp_user[user_id]["price"] = price

        remaining = get_remaining(price)

        if remaining <= 0:
            await query.edit_message_text("❌ Tickets Sold Out!")
            return

        await query.edit_message_text(
            f"🎟 Price: {price} Birr\n"
            f"📊 ዝተረፈ በዝሒ ትኬት/Remaining: {remaining}\n\n"
            "በዝሒ ትኬት/How many tickets?"
        )

    elif data.startswith("paid_"):
        target_id = int(data.split("_")[1])
        user = temp_user[target_id]

        keyboard = [
            [
                InlineKeyboardButton("✅ Approve", callback_data=f"approve_{target_id}"),
                InlineKeyboardButton("❌ Reject", callback_data=f"reject_{target_id}")
            ]
        ]

        await context.bot.send_message(
            ADMIN_ID,
            f"📢 Payment Request\n\n"
            f"📞 Phone: {user['phone']}\n"
            f"💰 Price: {user['price']} Birr\n"
            f"💵 Total: {user['total']} Birr\n\n"
            f"🎟 Tickets:\n" + "\n".join(user["assigned_tickets"]),
            reply_markup=InlineKeyboardMarkup(keyboard)
        )

        await query.edit_message_text("⏳ Waiting approval...")

# ======================
# HANDLE TEXT
# ======================
async def handle_text(update: Update, context: ContextTypes.DEFAULT_TYPE):
    user_id = update.message.from_user.id
    text = update.message.text

    if user_id not in temp_user:
        await update.message.reply_text("❗ Press /start first")
        return

    if "phone" not in temp_user[user_id]:
        if not text.isdigit() or len(text) < 9:
            await update.message.reply_text("❗ Enter valid phone number")
            return

        temp_user[user_id]["phone"] = text
        await update.message.reply_text("Select ticket price:", reply_markup=price_keyboard())

    elif "tickets" not in temp_user[user_id]:

        if "price" not in temp_user[user_id]:
            await update.message.reply_text("❗ Select price first")
            return

        if not text.isdigit():
            await update.message.reply_text("❗ Send valid number")
            return

        price = temp_user[user_id]["price"]
        count = int(text)

        remaining = get_remaining(price)

        if remaining < count:
            await update.message.reply_text(f"❌ Only {remaining} tickets left!")
            return

        tickets = assign_tickets(price, count)

        if not tickets:
            await update.message.reply_text("❌ Not enough tickets available")
            return

        total = count * int(price)

        temp_user[user_id]["tickets"] = count
        temp_user[user_id]["total"] = total
        temp_user[user_id]["assigned_tickets"] = tickets

        # SAVE AS PENDING (IMPORTANT FIX)
        save_pending(temp_user[user_id]["phone"], tickets, price)

        keyboard = [
            [InlineKeyboardButton("✅ ከፊለ እየ/I Have Paid", callback_data=f"paid_{user_id}")]
        ]

        await update.message.reply_text(
            "🎟 Your Tickets:\n" + "\n".join(tickets) +
            f"\n\n💰 Total: {total} birr\n\n"
            "💳 በዚ ዝስዕብ ይክፈሉ/Payment Methods:\n"
            "Asgedom Mezgebo\n"
            "CBE: 1000108968943\n"
            "LIB: 00310622320-01\n"
            "WEGAGEN: 0055811830101\n"
            "TELE-BIRR: 0914746511\n"
            "CBE-BIRR: 0914746511",
            reply_markup=InlineKeyboardMarkup(keyboard)
        )

# ======================
# MAIN
# ======================
def main():
    init_excel()

    app = ApplicationBuilder().token(TOKEN).build()

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CallbackQueryHandler(button))
    app.add_handler(MessageHandler(filters.TEXT & ~filters.COMMAND, handle_text))

    print("🚀 Bot running")
    app.run_polling()

if __name__ == "__main__":
    main()
