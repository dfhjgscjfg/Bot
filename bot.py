import re
import io
import csv
import asyncio
import requests

from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters
)

from openpyxl import Workbook


# =====================================
# CONFIGURATION
# =====================================

BOT_TOKEN = "8602726770:AAHNiTNIlwKTlRG_l3YTSBzbntzE2QWryeg"

CHECK_DELAY = 1.5

HEADERS = {
    "User-Agent": "Mozilla/5.0"
}


# =====================================
# GOOGLE SHEET CSV READER
# =====================================

def read_google_sheet(sheet_url):

    match = re.search(
        r"/spreadsheets/d/([a-zA-Z0-9_-]+)",
        sheet_url
    )

    if not match:
        raise ValueError("Invalid Google Sheet URL")

    sheet_id = match.group(1)

    gid_match = re.search(r"gid=(\d+)", sheet_url)
    gid = gid_match.group(1) if gid_match else "0"

    csv_url = (
        f"https://docs.google.com/spreadsheets/d/"
        f"{sheet_id}/export?format=csv&gid={gid}"
    )

    response = requests.get(
        csv_url,
        headers=HEADERS,
        timeout=30
    )

    response.raise_for_status()

    if "text/html" in response.headers.get(
        "Content-Type", ""
    ):
        raise ValueError(
            "Sheet is not publicly readable. "
            "Set Anyone with the link to Viewer."
        )

    content = response.content.decode("utf-8-sig")

    reader = csv.DictReader(io.StringIO(content))

    rows = []

    for row in reader:

        normalized = {
            str(key).strip().lower(): value
            for key, value in row.items()
            if key
        }

        username = (
            normalized.get("username")
            or normalized.get("user name")
            or normalized.get("twitter username")
            or ""
        ).strip().lstrip("@")

        email = normalized.get("email", "").strip()

        if username:
            rows.append({
                "username": username,
                "email": email
            })

    return rows


# =====================================
# PUBLIC X CHECKER
# =====================================

def check_username(username):

    url = f"https://x.com/{username}"

    try:

        response = requests.get(
            url,
            headers=HEADERS,
            timeout=15,
            allow_redirects=True
        )

        page = response.text.lower()

        if response.status_code in (403, 404, 429):
            return "Unknown"

        if (
            "account suspended" in page
            or "this account has been suspended" in page
        ):
            return "Suspended"

        if (
            "account is locked" in page
            or "this account is locked" in page
        ):
            return "Locked"

        if response.status_code == 200:

            title = re.search(
                r"<title[^>]*>(.*?)</title>",
                page,
                re.DOTALL
            )

            if title:

                title_text = title.group(1)

                if username.lower() in title_text:
                    return "OK"

        return "Unknown"

    except requests.RequestException:

        return "Unknown"


# =====================================
# PROGRESS BAR
# =====================================

def make_progress(current, total):

    filled = int((current / total) * 15)

    bar = "🟦" * filled + "⬜" * (15 - filled)

    return bar


# =====================================
# EXCEL EXPORT
# =====================================

def create_excel(accounts):

    wb = Workbook()

    ws = wb.active
    ws.title = "OK Accounts"

    ws.append([
        "Email",
        "Username",
        "Status",
        "Profile URL"
    ])

    for account in accounts:

        ws.append([
            account["email"],
            account["username"],
            "OK",
            f"https://x.com/{account['username']}"
        ])

    output = io.BytesIO()

    wb.save(output)

    output.seek(0)

    return output


# =====================================
# START COMMAND
# =====================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):

    context.user_data["waiting"] = True

    await update.message.reply_text(
        "🤖 X ACCOUNT CHECKER BOT\n\n"
        "স্বাগতম!\n\n"
        "আপনার Google Sheet Link পাঠান।\n\n"
        "Sheet অবশ্যই Anyone with the link → Viewer হতে হবে।"
    )


# =====================================
# CANCEL COMMAND
# =====================================

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):

    context.user_data["waiting"] = False

    await update.message.reply_text(
        "❌ Checking cancelled."
    )


# =====================================
# PROCESS SHEET
# =====================================

async def process_sheet(update, sheet_url):

    msg = await update.message.reply_text(
        "⏳ Google Sheet Reading..."
    )

    try:

        accounts = await asyncio.to_thread(
            read_google_sheet,
            sheet_url
        )

    except Exception as error:

        await msg.edit_text(
            f"❌ Sheet Error:\n{str(error)[:300]}"
        )
        return

    if not accounts:

        await msg.edit_text(
            "❌ Username পাওয়া যায়নি।"
        )
        return

    total = len(accounts)

    counts = {
        "OK": 0,
        "Suspended": 0,
        "Locked": 0,
        "Unknown": 0
    }

    ok_accounts = []

    await msg.edit_text(
        f"🚀 CHECKING STARTED\n\n"
        f"Total: {total}\n"
        f"Checked: 0/{total}\n"
        f"{make_progress(0, total)}"
    )

    for index, account in enumerate(accounts, 1):

        # Allow user cancellation
        if context_cancelled(update):
            break

        username = account["username"]

        status = await asyncio.to_thread(
            check_username,
            username
        )

        counts[status] += 1

        if status == "OK":
            ok_accounts.append(account)

        if index % 3 == 0 or index == total:

            progress = (
                f"🔍 CHECKING ACCOUNTS\n\n"
                f"Current: @{username}\n\n"
                f"Progress: {index}/{total}\n"
                f"{make_progress(index, total)}\n\n"
                f"🟢 OK: {counts['OK']}\n"
                f"🔴 Suspended: {counts['Suspended']}\n"
                f"🟡 Locked: {counts['Locked']}\n"
                f"⚪ Unknown: {counts['Unknown']}"
            )

            try:
                await msg.edit_text(progress)
            except Exception:
                pass

        await asyncio.sleep(CHECK_DELAY)

    summary = (
        "✅ CHECKING FINISHED\n\n"
        f"Total: {total}\n"
        f"🟢 OK: {counts['OK']}\n"
        f"🔴 Suspended: {counts['Suspended']}\n"
        f"🟡 Locked: {counts['Locked']}\n"
        f"⚪ Unknown: {counts['Unknown']}"
    )

    await msg.edit_text(summary)

    if ok_accounts:

        excel = create_excel(ok_accounts)

        excel.name = "OK_Accounts.xlsx"

        await update.message.reply_document(
            document=excel,
            filename="OK_Accounts.xlsx",
            caption=f"📁 OK Accounts: {len(ok_accounts)}"
        )

    else:

        await update.message.reply_text(
            "কোনো নিশ্চিত OK Account পাওয়া যায়নি।"
        )


# =====================================
# MESSAGE HANDLER
# =====================================

async def receive_message(update, context):

    if not context.user_data.get("waiting"):
        return

    sheet_url = update.message.text.strip()

    if not sheet_url.startswith(
        "https://docs.google.com/spreadsheets/"
    ):

        await update.message.reply_text(
            "❌ সঠিক Google Sheet Link দিন।"
        )
        return

    context.user_data["waiting"] = False

    await process_sheet(update, sheet_url)


def context_cancelled(update):
    return False


# =====================================
# MAIN
# =====================================

def main():

    if BOT_TOKEN == "YOUR_TELEGRAM_BOT_TOKEN":
        raise ValueError("Bot Token বসাও!")

    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .build()
    )

    app.add_handler(CommandHandler("start", start))
    app.add_handler(CommandHandler("cancel", cancel))

    app.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            receive_message
        )
    )

    print("BOT STARTED SUCCESSFULLY")

    app.run_polling()


if __name__ == "__main__":
    main()
