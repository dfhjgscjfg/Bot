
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


# ==================================================
# CONFIGURATION
# ==================================================

BOT_TOKEN = "8602726770:AAHNiTNIlwKTlRG_l3YTSBzbntzE2QWryeg"

CHECK_DELAY = 1.5
PROGRESS_UPDATE_EVERY = 3

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    )
}

logging.basicConfig(
    format="%(asctime)s - %(levelname)s - %(message)s",
    level=logging.INFO
)

logger = logging.getLogger(__name__)


# ==================================================
# GOOGLE SHEET URL PARSER
# ==================================================

def parse_sheet_url(sheet_url):

    match = re.search(
        r"/spreadsheets/d/([a-zA-Z0-9_-]+)",
        sheet_url
    )

    if not match:
        raise ValueError("Invalid Google Sheet URL")

    sheet_id = match.group(1)

    parsed = urlparse(sheet_url)
    params = parse_qs(parsed.query)

    gid = params.get("gid", ["0"])[0]

    return sheet_id, gid


# ==================================================
# GOOGLE SHEET CSV READER
# ==================================================

def read_google_sheet(sheet_url):

    sheet_id, gid = parse_sheet_url(sheet_url)

    urls = [

        (
            "https://docs.google.com/spreadsheets/d/"
            f"{sheet_id}/export?format=csv&gid={gid}"
        ),

        (
            "https://docs.google.com/spreadsheets/d/"
            f"{sheet_id}/gviz/tq?tqx=out:csv&gid={gid}"
        )
    ]

    errors = []

    for csv_url in urls:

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

            if (
                "<html" in content[:1000].lower()
                or "<!doctype html" in content[:1000].lower()
            ):
                errors.append("Google returned an HTML page.")
                continue

            reader = csv.DictReader(
                io.StringIO(content)
            )

            if not reader.fieldnames:
                errors.append("No column headers found.")
                continue

            rows = []

            for row in reader:

                normalized = {
                    str(key).strip().lower(): (
                        value or ""
                    ).strip()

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

            if rows:
                return rows

            errors.append(
                "Username column not found or no usernames available."
            )

        except Exception as error:

            errors.append(str(error))

    raise ValueError(
        "Google Sheet could not be read.\n"
        + "\n".join(errors)
        + "\n\nCheck Anyone with the link → Viewer permission "
        "and the correct sheet tab."
    )


# ==================================================
# PUBLIC X ACCOUNT CHECKER
# ==================================================

def check_username(username):

    profile_url = f"https://x.com/{username}"

    try:

        response = requests.get(
            profile_url,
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

        title_match = re.search(
            r"<title[^>]*>(.*?)</title>",
            page,
            re.DOTALL
        )

        if title_match:

            title = title_match.group(1)

            if (
                f"@{username.lower()}" in title
                or username.lower() in title
            ):
                return "OK"

        return "Unknown"

    except requests.RequestException:

        return "Unknown"


# ==================================================
# PROGRESS BAR
# ==================================================

def progress_bar(current, total):

    if total == 0:
        return "⬜" * 15

    filled = int((current / total) * 15)

    return (
        "🟦" * filled
        + "⬜" * (15 - filled)
    )


# ==================================================
# EXCEL EXPORT
# ==================================================

def create_excel(accounts):

    workbook = Workbook()

    sheet = workbook.active
    sheet.title = "OK Accounts"

    sheet.append([
        "Email",
        "Username",
        "Status",
        "Profile URL"
    ])

    for account in accounts:

        username = account["username"]

        sheet.append([
            account["email"],
            username,
            "OK",
            f"https://x.com/{username}"
        ])

    sheet.freeze_panes = "A2"

    output = io.BytesIO()

    workbook.save(output)

    output.seek(0)

    return output


# ==================================================
# START COMMAND
# ==================================================

async def start(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    context.user_data["waiting"] = True

    await update.message.reply_text(
        "🤖 X ACCOUNT CHECKER\n\n"
        "স্বাগতম!\n\n"
        "📊 Google Sheet-এর লিংক পাঠান।\n\n"
        "⚙️ Sheet Permission:\n"
        "Anyone with the link → Viewer\n\n"
        "শুধু Username এবং Email কলাম ব্যবহার করা হবে।\n\n"
        "❌ Cancel করতে /cancel লিখুন।"
    )


# ==================================================
# CANCEL COMMAND
# ==================================================

async def cancel(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    context.user_data["waiting"] = False

    event = context.user_data.get("cancel_event")

    if event:
        event.set()

        await update.message.reply_text(
            "🛑 Checking cancel request received."
        )

    else:

        await update.message.reply_text(
            "বর্তমানে কোনো Checking চলছে না।"
        )


# ==================================================
# CHECKING PROCESS
# ==================================================

async def run_checking(
    application,
    chat_id,
    user_id,
    sheet_url,
    cancel_event
):

    message = None

    try:

        message = await application.bot.send_message(
            chat_id=chat_id,
            text="⏳ Reading Google Sheet..."
        )

        # Read sheet without blocking Telegram

        accounts = await asyncio.to_thread(
            read_google_sheet,
            sheet_url
        )

        if not accounts:

            await message.edit_text(
                "❌ কোনো Username পাওয়া যায়নি।"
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

        await message.edit_text(
            "🚀 CHECKING STARTED\n\n"
            f"📊 Total Accounts: {total}\n"
            "✅ Checked: 0\n\n"
            f"{progress_bar(0, total)}"
        )

        # Main checking loop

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

            # Update progress

            if (
                index % PROGRESS_UPDATE_EVERY == 0
                or index == total
            ):

                progress_text = (
                    "🔍 ACCOUNT CHECKING\n\n"

                    f"👤 Current: @{username}\n\n"

                    f"📊 Progress: {index}/{total}\n"

                    f"{progress_bar(index, total)}\n\n"

                    f"🟢 OK: {counts['OK']}\n"
                    f"🔴 Suspended: {counts['Suspended']}\n"
                    f"🟡 Locked: {counts['Locked']}\n"
                    f"⚪ Unknown: {counts['Unknown']}"
                )

                try:

                    await message.edit_text(
                        progress_text
                    )

                except Exception:
                    pass

            await asyncio.sleep(CHECK_DELAY)

        # Final summary

        was_cancelled = cancel_event.is_set()

        summary = (
            "🛑 CHECKING CANCELLED\n\n"
            if was_cancelled
            else "✅ CHECKING COMPLETED\n\n"
        )

        summary += (
            f"📊 Total: {total}\n"
            f"🔎 Checked: {sum(counts.values())}\n\n"

            f"🟢 OK: {counts['OK']}\n"
            f"🔴 Suspended: {counts['Suspended']}\n"
            f"🟡 Locked: {counts['Locked']}\n"
            f"⚪ Unknown: {counts['Unknown']}\n\n"

            f"📁 Exportable OK: {len(ok_accounts)}"
        )

        await message.edit_text(summary)

        # Excel export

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
                    "📁 OK Accounts Report\n"
                    f"Total: {len(ok_accounts)}\n"
                    "Contains Email, Username, Status and URL."
                )
            )

        else:

            await application.bot.send_message(
                chat_id=chat_id,
                text="ℹ️ কোনো নিশ্চিত OK Account পাওয়া যায়নি।"
            )

    except Exception as error:

        logger.exception("Checking failed")

        await application.bot.send_message(
            chat_id=chat_id,
            text=(
                "❌ ERROR\n\n"
                f"{str(error)[:2500]}"
            )
        )

    finally:

        # Reset user state

        # Only reset if this is still the current job.
        # The caller manages the event reference.
        pass


# ==================================================
# RECEIVE GOOGLE SHEET LINK
# ==================================================

async def receive_message(
    update: Update,
    context: ContextTypes.DEFAULT_TYPE
):

    if not context.user_data.get("waiting"):

        await update.message.reply_text(
            "প্রথমে /start দিন।"
        )

        return

    sheet_url = update.message.text.strip()

    if not sheet_url.startswith(
        "https://docs.google.com/spreadsheets/"
    ):

        await update.message.reply_text(
            "❌ সঠিক Google Sheet URL পাঠান।"
        )

        return

    context.user_data["waiting"] = False

    # Stop duplicate jobs

    old_event = context.user_data.get("cancel_event")

    if old_event and not old_event.is_set():

        await update.message.reply_text(
            "⚠️ একটি কাজ ইতোমধ্যে চলছে।"
        )

        return

    cancel_event = asyncio.Event()

    context.user_data["cancel_event"] = cancel_event

    await update.message.reply_text(
        "📥 Sheet link received!\n"
        "⏳ Checking will start shortly..."
    )

    # Run as background task so /cancel can work

    task = context.application.create_task(
        run_checking(
            context.application,
            update.effective_chat.id,
            update.effective_user.id,
            sheet_url,
            cancel_event
        )
    )

    context.user_data["checking_task"] = task


# ==================================================
# MAIN APPLICATION
# ==================================================

def main():

    if (
        not BOT_TOKEN
        or BOT_TOKEN == "YOUR_BOT_TOKEN"
    ):

        raise ValueError(
            "Please add your Telegram Bot Token."
        )

    application = (
        Application.builder()
        .token(BOT_TOKEN)
        .concurrent_updates(True)
        .build()
    )

    application.add_handler(
        CommandHandler("start", start)
    )

    application.add_handler(
        CommandHandler("cancel", cancel)
    )

    application.add_handler(
        MessageHandler(
            filters.TEXT & ~filters.COMMAND,
            receive_message
        )
    )

    print("================================")
    print("TELEGRAM BOT STARTED")
    print("================================")

    application.run_polling(
        drop_pending_updates=True
    )


# ==================================================
# RUN
# ==================================================

if __name__ == "__main__":

    main()
