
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
# CONFIG
# ==========================================

BOT_TOKEN = os.getenv("BOT_TOKEN", "").strip()

CHECK_DELAY = 2
PROGRESS_EVERY = 3

HEADERS = {
    "User-Agent": (
        "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
        "AppleWebKit/537.36 Chrome/120.0 Safari/537.36"
    )
}

logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s"
)

logger = logging.getLogger(__name__)


# ==========================================
# GOOGLE SHEET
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


def read_sheet(url):

    sheet_id, gid = parse_sheet_url(url)

    urls = [
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/export?format=csv&gid={gid}",
        f"https://docs.google.com/spreadsheets/d/{sheet_id}/gviz/tq?tqx=out:csv&gid={gid}"
    ]

    last_error = "Unable to read sheet"

    for csv_url in urls:

        try:

            response = requests.get(
                csv_url,
                headers=HEADERS,
                timeout=25
            )

            response.raise_for_status()

            content = response.content.decode(
                "utf-8-sig",
                errors="replace"
            )

            if "<html" in content[:1000].lower():
                last_error = "Sheet is not publicly accessible"
                continue

            reader = csv.DictReader(
                io.StringIO(content)
            )

            if not reader.fieldnames:
                last_error = "Sheet has no headers"
                continue

            headers = {
                str(h).strip().lower(): h
                for h in reader.fieldnames
                if h
            }

            username_col = (
                headers.get("username")
                or headers.get("user name")
                or headers.get("twitter username")
            )

            email_col = headers.get("email")

            if not username_col:
                last_error = "Username column not found"
                continue

            accounts = []
            seen = set()

            for row in reader:

                username = (
                    row.get(username_col) or ""
                ).strip().lstrip("@")

                email = (
                    row.get(email_col) or ""
                ).strip() if email_col else ""

                if not username:
                    continue

                if not re.fullmatch(
                    r"[A-Za-z0-9_]{1,15}",
                    username
                ):
                    continue

                if username.lower() in seen:
                    continue

                seen.add(username.lower())

                accounts.append({
                    "username": username,
                    "email": email
                })

            if accounts:
                return accounts

            last_error = "No valid usernames found"

        except Exception as error:
            last_error = str(error)

    raise ValueError(last_error)


# ==========================================
# PUBLIC PROFILE CHECK
# ==========================================

def check_account(username):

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

def make_progress(current, total):

    if not total:
        return "⬜" * 15

    filled = int(current / total * 15)

    return (
        "🟦" * filled
        + "⬜" * (15 - filled)
    )


# ==========================================
# EXCEL EXPORT
# ==========================================

def export_excel(accounts):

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


# ==========================================
# START
# ==========================================

async def start(update, context):

    context.user_data["waiting"] = True

    await update.message.reply_text(
        "🤖 X PUBLIC ACCOUNT CHECKER\n\n"
        "Welcome!\n\n"
        "📊 Send your Google Sheet URL.\n\n"
        "Required column:\n"
        "Username\n\n"
        "Optional column:\n"
        "Email\n\n"
        "Sheet Permission:\n"
        "Anyone with the link → Viewer\n\n"
        "Use /cancel to stop checking."
    )


# ==========================================
# CANCEL
# ==========================================

async def cancel(update, context):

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

async def checking_engine(
    application,
    chat_id,
    accounts,
    event
):

    message = await application.bot.send_message(
        chat_id,
        "🚀 Checking started..."
    )

    total = len(accounts)

    counts = {
        "OK": 0,
        "Suspended": 0,
        "Locked": 0,
        "Unknown": 0
    }

    ok_accounts = []

    try:

        for index, account in enumerate(accounts, 1):

            if event.is_set():
                break

            username = account["username"]

            status = await asyncio.to_thread(
                check_account,
                username
            )

            counts[status] += 1

            if status == "OK":
                ok_accounts.append(account)

            if (
                index % PROGRESS_EVERY == 0
                or index == total
            ):

                text = (
                    "🔍 CHECKING ACCOUNTS\n\n"
                    f"Current: @{username}\n"
                    f"Progress: {index}/{total}\n\n"
                    f"{make_progress(index, total)}\n\n"
                    f"🟢 OK: {counts['OK']}\n"
                    f"🔴 Suspended: {counts['Suspended']}\n"
                    f"🟡 Locked: {counts['Locked']}\n"
                    f"⚪ Unknown: {counts['Unknown']}"
                )

                try:
                    await message.edit_text(text)
                except Exception:
                    pass

            await asyncio.sleep(CHECK_DELAY)

        await message.edit_text(
            (
                "🛑 CHECKING CANCELLED"
                if event.is_set()
                else "✅ CHECKING COMPLETED"
            )
            + "\n\n"
            + f"Total: {total}\n"
            + f"Checked: {sum(counts.values())}\n\n"
            + f"🟢 OK: {counts['OK']}\n"
            + f"🔴 Suspended: {counts['Suspended']}\n"
            + f"🟡 Locked: {counts['Locked']}\n"
            + f"⚪ Unknown: {counts['Unknown']}"
        )

        if ok_accounts:

            excel = await asyncio.to_thread(
                export_excel,
                ok_accounts
            )

            await application.bot.send_document(
                chat_id=chat_id,
                document=excel,
                filename="OK_Accounts.xlsx",
                caption=(
                    f"📁 OK Report\n"
                    f"Total: {len(ok_accounts)}"
                )
            )

        else:

            await application.bot.send_message(
                chat_id,
                "No confirmed OK accounts found."
            )

    except Exception:

        logger.exception("Checking engine failed")

        await application.bot.send_message(
            chat_id,
            "❌ Checking failed. Please check Railway logs."
        )


# ==========================================
# RECEIVE SHEET
# ==========================================

async def receive_sheet(update, context):

    if not context.user_data.get("waiting"):

        await update.message.reply_text(
            "Please send /start first."
        )

        return

    url = update.message.text.strip()

    if not url.startswith(
        "https://docs.google.com/spreadsheets/"
    ):

        await update.message.reply_text(
            "❌ Invalid Google Sheet URL."
        )

        return

    previous = context.user_data.get("cancel_event")

    if previous and not previous.is_set():

        await update.message.reply_text(
            "⚠️ A checking task is already running."
        )

        return

    context.user_data["waiting"] = False

    status_message = await update.message.reply_text(
        "📥 Reading Google Sheet..."
    )

    try:

        accounts = await asyncio.to_thread(
            read_sheet,
            url
        )

    except Exception as error:

        context.user_data["waiting"] = True

        await status_message.edit_text(
            f"❌ Sheet Error:\n{str(error)[:2000]}"
        )

        return

    event = asyncio.Event()

    context.user_data["cancel_event"] = event

    await status_message.edit_text(
        f"✅ Sheet loaded!\n"
        f"Total usernames: {len(accounts)}\n"
        f"Starting checking..."
    )

    task = context.application.create_task(
        checking_engine(
            context.application,
            update.effective_chat.id,
            accounts,
            event
        )
    )

    context.user_data["checking_task"] = task


# ==========================================
# MAIN
# ==========================================

def main():

    if not BOT_TOKEN:

        raise RuntimeError(
            "BOT_TOKEN missing. Set BOT_TOKEN in Railway Variables."
        )

    application = (
        Application.builder()
        .token(BOT_TOKEN)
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
            receive_sheet
        )
    )

    logger.info("Bot starting...")

    application.run_polling(
        drop_pending_updates=True
    )


if __name__ == "__main__":
    main()
