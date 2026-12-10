
import os
import re
import io
import csv
import asyncio
import logging
import requests

from urllib.parse import urlparse, parse_qs

from openpyxl import Workbook
from telegram import Update
from telegram.ext import (
    Application,
    CommandHandler,
    MessageHandler,
    ContextTypes,
    filters
)


# ==========================================
# CONFIGURATION
# ==========================================

BOT_TOKEN = os.getenv("BOT_TOKEN", "")

CHECK_DELAY = 2
PROGRESS_UPDATE_EVERY = 3

HEADERS = {
    "User-Agent": "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s - %(levelname)s - %(message)s"
)

logger = logging.getLogger(__name__)


# ==========================================
# GOOGLE SHEET URL
# ==========================================

def parse_sheet_url(url):

    match = re.search(
        r"/spreadsheets/d/([a-zA-Z0-9_-]+)",
        url
    )

    if not match:
        raise ValueError("Invalid Google Sheet URL")

    sheet_id = match.group(1)

    params = parse_qs(urlparse(url).query)

    gid = params.get("gid", ["0"])[0]

    return sheet_id, gid


# ==========================================
# GOOGLE SHEET READER
# ==========================================

def read_google_sheet(url):

    sheet_id, gid = parse_sheet_url(url)

    csv_urls = [
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}",
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&gid={gid}"
    ]

    errors = []

    for csv_url in csv_urls:

        try:

            response = requests.get(
                csv_url,
                headers=HEADERS,
                timeout=30
            )

            response.raise_for_status()

            content = response.content.decode(
                "utf-8-sig",
                errors="replace"
            )

            if "<html" in content[:1000].lower():
                errors.append("Sheet is not publicly accessible")
                continue

            reader = csv.DictReader(
                io.StringIO(content)
            )

            if not reader.fieldnames:
                continue

            rows = []

            for row in reader:

                data = {
                    str(k).strip().lower(): (v or "").strip()
                    for k, v in row.items()
                    if k
                }

                username = (
                    data.get("username")
                    or data.get("user name")
                    or data.get("twitter username")
                    or ""
                ).strip().lstrip("@")

                email = data.get("email", "")

                if username:

                    rows.append({
                        "username": username,
                        "email": email
                    })

            if rows:
                return rows

        except Exception as error:

            errors.append(str(error))

    raise ValueError(
        "Could not read Google Sheet. "
        "Check sharing permission and Username column. "
        + " | ".join(errors)
    )


# ==========================================
# PUBLIC X PROFILE CHECKER
# ==========================================

def check_username(username):

    url = f"https://x.com/{username}"

    try:

        response = requests.get(
            url,
            headers=HEADERS,
            timeout=20,
            allow_redirects=True
        )

        page = response.text.lower()

        if (
            "this account has been suspended" in page
            or "account suspended" in page
        ):
            return "Suspended"

        if (
            "this account is locked" in page
            or "account is locked" in page
        ):
            return "Locked"

        if response.status_code != 200:
            return "Unknown"

        title = re.search(
            r"<title[^>]*>(.*?)</title>",
            page,
            re.DOTALL
        )

        if title and username.lower() in title.group(1):
            return "OK"

        return "Unknown"

    except requests.RequestException:

        return "Unknown"


# ==========================================
# PROGRESS BAR
# ==========================================

def progress_bar(current, total):

    if total <= 0:
        return "⬜" * 15

    filled = int(current / total * 15)

    return "🟦" * filled + "⬜" * (15 - filled)


# ==========================================
# EXCEL EXPORT
# ==========================================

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

        username = account["username"]

        ws.append([
            account["email"],
            username,
            "OK",
            f"https://x.com/{username}"
        ])

    ws.freeze_panes = "A2"

    output = io.BytesIO()

    wb.save(output)

    output.seek(0)

    return output


# ==========================================
# START COMMAND
# ==========================================

async def start(update: Update, context: ContextTypes.DEFAULT_TYPE):

    context.user_data["waiting"] = True

    await update.message.reply_text(
        "🤖 X ACCOUNT CHECKER\n\n"
        "Welcome!\n\n"
        "📊 Send your Google Sheet link.\n\n"
        "Sheet Permission:\n"
        "Anyone with the link → Viewer\n\n"
        "Required column: Username\n\n"
        "Use /cancel to cancel checking."
    )


# ==========================================
# CANCEL COMMAND
# ==========================================

async def cancel(update: Update, context: ContextTypes.DEFAULT_TYPE):

    event = context.user_data.get("cancel_event")

    if event and not event.is_set():

        event.set()

        await update.message.reply_text(
            "🛑 Cancellation requested."
        )

    else:

        context.user_data["waiting"] = False

        await update.message.reply_text(
            "No active checking process."
        )


# ==========================================
# CHECKING ENGINE
# ==========================================

async def run_checking(
    application,
    chat_id,
    sheet_url,
    cancel_event
):

    try:

        message = await application.bot.send_message(
            chat_id=chat_id,
            text="📥 Reading Google Sheet..."
        )

        accounts = await asyncio.to_thread(
            read_google_sheet,
            sheet_url
        )

        total = len(accounts)

        if total == 0:

            await message.edit_text(
                "❌ No usernames found."
            )

            return

        counts = {
            "OK": 0,
            "Suspended": 0,
            "Locked": 0,
            "Unknown": 0
        }

        ok_accounts = []

        await message.edit_text(
            "🚀 CHECKING STARTED\n\n"
            f"Total: {total}\n"
            f"Checked: 0/{total}\n"
            f"{progress_bar(0, total)}"
        )

        for index, account in enumerate(accounts, 1):

            if cancel_event.is_set():
                break

            username = account["username"]

            status = await asyncio.to_thread(
                check_username,
                username
            )

            counts[status] += 1

            if status == "OK":
                ok_accounts.append(account)

            if (
                index % PROGRESS_UPDATE_EVERY == 0
                or index == total
            ):

                progress = (
                    "🔍 ACCOUNT CHECKING\n\n"
                    f"Current: @{username}\n\n"
                    f"Progress: {index}/{total}\n"
                    f"{progress_bar(index, total)}\n\n"
                    f"🟢 OK: {counts['OK']}\n"
                    f"🔴 Suspended: {counts['Suspended']}\n"
                    f"🟡 Locked: {counts['Locked']}\n"
                    f"⚪ Unknown: {counts['Unknown']}"
                )

                try:
                    await message.edit_text(progress)
                except Exception:
                    pass

            await asyncio.sleep(CHECK_DELAY)

        checked = sum(counts.values())

        title = (
            "🛑 CHECKING CANCELLED"
            if cancel_event.is_set()
            else "✅ CHECKING COMPLETED"
        )

        summary = (
            f"{title}\n\n"
            f"Total: {total}\n"
            f"Checked: {checked}\n\n"
            f"🟢 OK: {counts['OK']}\n"
            f"🔴 Suspended: {counts['Suspended']}\n"
            f"🟡 Locked: {counts['Locked']}\n"
            f"⚪ Unknown: {counts['Unknown']}"
        )

        await message.edit_text(summary)

        if ok_accounts:

            excel = await asyncio.to_thread(
                create_excel,
                ok_accounts
            )

            await application.bot.send_document(
                chat_id=chat_id,
                document=excel,
                filename="OK_Accounts.xlsx",
                caption=(
                    f"📁 OK Accounts Report\n"
                    f"Total: {len(ok_accounts)}"
                )
            )

        else:

            await application.bot.send_message(
                chat_id=chat_id,
                text="No confirmed OK accounts found."
            )

    except Exception as error:

        logger.exception("Checking error")

        await application.bot.send_message(
            chat_id=chat_id,
            text=f"❌ Error: {str(error)[:1500]}"
        )


# ==========================================
# RECEIVE GOOGLE SHEET LINK
# ==========================================

async def receive_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    if not context.user_data.get("waiting"):

        await update.message.reply_text(
            "Please send /start first."
        )

        return

    sheet_url = update.message.text.strip()

    if not sheet_url.startswith(
        "https://docs.google.com/spreadsheets/"
    ):

        await update.message.reply_text(
            "❌ Invalid Google Sheet link."
        )

        return

    old_event = context.user_data.get("cancel_event")

    if old_event and not old_event.is_set():

        await update.message.reply_text(
            "⚠️ A checking job is already running."
        )

        return

    context.user_data["waiting"] = False

    event = asyncio.Event()

    context.user_data["cancel_event"] = event

    await update.message.reply_text(
        "📥 Link received!\n"
        "Starting checker..."
    )

    task = context.application.create_task(
        run_checking(
            context.application,
            update.effective_chat.id,
            sheet_url,
            event
        )
    )

    context.user_data["checking_task"] = task


# ==========================================
# MAIN
# ==========================================

def main():

    if not BOT_TOKEN:

        raise ValueError(
            "BOT_TOKEN is missing in Railway Variables"
        )

    app = (
        Application.builder()
        .token(BOT_TOKEN)
        .concurrent_updates(True)
        .build()
    )

    app.add_handler(
        CommandHandler("start", start)
    )

    app.add_handler(
        CommandHandler("cancel", cancel)
    )

    app.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            receive_message
        )
    )

    logger.info("Telegram Bot Started")

    app.run_polling(
        drop_pending_updates=True
    )


if __name__ == "__main__":
    main()
