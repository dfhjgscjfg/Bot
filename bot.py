#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""
X Username Checker Telegram Bot — single-file version.

1) Put your NEW Telegram bot token in BOT_TOKEN below.
2) Upload only this file to your GitHub repository.
3) Set the Railway start command to: python bot.py

The bot uses only Python's standard library. No requirements.txt or Railway
environment variables are needed.

Important:
- Google Sheets must be shared as "Anyone with the link: Viewer".
- X may block automated/public profile requests. The bot reports UNKNOWN
  whenever it cannot verify a result; it does not guess that an account is valid.
"""

import csv
import io
import json
import os
import re
import sys
import time
import zipfile
import logging
import urllib.request
import urllib.parse
import urllib.error
import xml.sax.saxutils as xml_escape
from datetime import datetime, timezone
from concurrent.futures import ThreadPoolExecutor, as_completed

# ===================== BOT CONFIGURATION =====================
BOT_TOKEN = "8602726770:AAHNiTNIlwKTlRG_l3YTSBzbntzE2QWryeg"

# Delay between X profile checks (seconds). Keep this conservative.
CHECK_DELAY_SECONDS = 1.5
MAX_USERNAMES_PER_RUN = 3000
REQUEST_TIMEOUT = 25
# ============================================================

API_BASE = "https://api.telegram.org/bot" + BOT_TOKEN
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s | %(levelname)s | %(message)s",
    handlers=[logging.StreamHandler(sys.stdout)],
)
log = logging.getLogger("x_checker")
busy_chats = set()


class BotError(Exception):
    pass


def telegram_call(method, payload=None, files=None, timeout=60):
    """Call Telegram Bot API using only urllib."""
    url = API_BASE + "/" + method
    payload = payload or {}

    if files:
        boundary = "----XCheckerBoundary7MA4YWxkTrZu0gW"
        body = bytearray()
        for key, value in payload.items():
            body.extend(("--" + boundary + "\r\n").encode())
            body.extend(('Content-Disposition: form-data; name="%s"\r\n\r\n' % key).encode())
            body.extend(str(value).encode())
            body.extend(b"\r\n")
        for field, (filename, content, content_type) in files.items():
            body.extend(("--" + boundary + "\r\n").encode())
            body.extend(
                ('Content-Disposition: form-data; name="%s"; filename="%s"\r\n' %
                 (field, filename)).encode()
            )
            body.extend(("Content-Type: %s\r\n\r\n" % content_type).encode())
            body.extend(content)
            body.extend(b"\r\n")
        body.extend(("--" + boundary + "--\r\n").encode())
        req = urllib.request.Request(
            url, data=bytes(body),
            headers={"Content-Type": "multipart/form-data; boundary=" + boundary},
            method="POST",
        )
    else:
        data = urllib.parse.urlencode(payload).encode() if payload else None
        req = urllib.request.Request(url, data=data, method="POST" if data else "GET")

    try:
        with urllib.request.urlopen(req, timeout=timeout) as response:
            raw = response.read()
        result = json.loads(raw.decode("utf-8", errors="replace"))
    except urllib.error.HTTPError as exc:
        detail = exc.read().decode("utf-8", errors="replace")[:500]
        raise BotError("Telegram API HTTP %s: %s" % (exc.code, detail))
    except Exception as exc:
        raise BotError("Telegram connection error: %s" % exc)

    if not result.get("ok"):
        raise BotError(result.get("description", "Telegram API returned an unknown error"))
    return result.get("result")


def send_message(chat_id, text, reply_markup=None):
    payload = {"chat_id": chat_id, "text": text}
    if reply_markup:
        payload["reply_markup"] = json.dumps(reply_markup, ensure_ascii=False)
    return telegram_call("sendMessage", payload)


def send_document(chat_id, filename, content, caption=""):
    return telegram_call(
        "sendDocument",
        {"chat_id": chat_id, "caption": caption},
        {"document": (filename, content,
                      "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet")},
        timeout=90,
    )


def answer_callback(callback_id, text=""):
    try:
        telegram_call("answerCallbackQuery", {"callback_query_id": callback_id, "text": text})
    except Exception:
        pass


def google_csv_url(sheet_url):
    """Convert a public Google Sheets URL to a CSV export URL."""
    parsed = urllib.parse.urlparse(sheet_url.strip())
    if parsed.scheme not in ("http", "https") or "docs.google.com" not in parsed.netloc:
        raise BotError("এটি Google Sheets-এর সঠিক URL নয়।")
    match = re.search(r"/spreadsheets/d/([a-zA-Z0-9_-]+)", parsed.path)
    if not match:
        raise BotError("Google Sheet ID খুঁজে পাইনি। পুরো Google Sheets URL পাঠাও।")
    sheet_id = match.group(1)
    query = urllib.parse.parse_qs(parsed.query)
    gid = query.get("gid", ["0"])[0]
    return (
        "https://docs.google.com/spreadsheets/d/%s/export?format=csv&gid=%s"
        % (sheet_id, urllib.parse.quote(str(gid), safe=""))
    )


def fetch_sheet_usernames(sheet_url):
    export_url = google_csv_url(sheet_url)
    req = urllib.request.Request(
        export_url,
        headers={"User-Agent": "Mozilla/5.0 XUsernameChecker/1.0"},
    )
    try:
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as response:
            raw = response.read()
    except urllib.error.HTTPError as exc:
        if exc.code in (401, 403):
            raise BotError(
                "Google Sheet private আছে। Share → General access → Anyone with the link → Viewer করো।"
            )
        raise BotError("Google Sheet ডাউনলোড হয়নি (HTTP %s)। URL ও Sheet access পরীক্ষা করো।" % exc.code)
    except Exception as exc:
        raise BotError("Google Sheet পড়তে সমস্যা হয়েছে: %s" % exc)

    text = raw.decode("utf-8-sig", errors="replace")
    if "<html" in text[:500].lower() or "accounts.google.com" in text[:1000].lower():
        raise BotError(
            "Google Sheets CSV পাওয়া যায়নি। Sheet-টি Anyone with the link: Viewer করে আবার URL পাঠাও।"
        )

    rows = list(csv.reader(io.StringIO(text)))
    if not rows:
        raise BotError("Google Sheet খালি।")

    header = [cell.strip().lower().replace(" ", "").replace("_", "") for cell in rows[0]]
    username_col = None
    for candidate in ("username", "usernames", "screenname", "handle", "xusername", "twitterusername"):
        if candidate in header:
            username_col = header.index(candidate)
            break

    start_row = 1 if username_col is not None else 0
    if username_col is None:
        # If there is no recognizable header, treat the first column as usernames.
        username_col = 0

    usernames = []
    seen = set()
    for row in rows[start_row:]:
        if username_col >= len(row):
            continue
        value = row[username_col].strip()
        value = value.lstrip("@").strip()
        if not value or value.lower() in ("username", "user name", "n/a", "none"):
            continue
        if re.fullmatch(r"[A-Za-z0-9_]{1,15}", value):
            key = value.lower()
            if key not in seen:
                seen.add(key)
                usernames.append(value)
    if not usernames:
        raise BotError("Username কলামে কোনো সঠিক X username পাওয়া যায়নি।")
    if len(usernames) > MAX_USERNAMES_PER_RUN:
        usernames = usernames[:MAX_USERNAMES_PER_RUN]
    return usernames


def check_x_username(username):
    """Conservative public-page check. Unknown is used whenever evidence is weak."""
    url = "https://x.com/" + urllib.parse.quote(username, safe="")
    req = urllib.request.Request(
        url,
        headers={
            "User-Agent": (
                "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
                "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/120 Safari/537.36"
            ),
            "Accept": "text/html,application/xhtml+xml",
            "Accept-Language": "en-US,en;q=0.9",
        },
    )
    try:
        with urllib.request.urlopen(req, timeout=REQUEST_TIMEOUT) as response:
            status = response.status
            html = response.read(1_500_000).decode("utf-8", errors="ignore")
    except urllib.error.HTTPError as exc:
        html = exc.read(500_000).decode("utf-8", errors="ignore")
        status = exc.code
    except Exception:
        return "UNKNOWN"

    low = html.lower()
    if any(marker in low for marker in (
        "account has been suspended", "this account has been suspended",
        "account suspended", "аккаунт заблокирован",
    )):
        return "SUSPENDED"
    if any(marker in low for marker in (
        "your account is locked", "account is temporarily locked",
        "this account is locked", "verify your identity",
    )):
        return "LOCKED"

    if status == 404:
        return "UNKNOWN"
    if status in (401, 403, 429, 500, 502, 503):
        return "UNKNOWN"

    # A profile title or canonical profile URL containing the exact handle is
    # a positive signal. Login walls and generic app shells are not enough.
    escaped = re.escape(username.lower())
    title_match = re.search(
        r"<title[^>]*>(.*?)</title>", html, flags=re.I | re.S
    )
    title = re.sub(r"\s+", " ", title_match.group(1)).lower() if title_match else ""
    canonical_match = re.search(
        r'<link[^>]+rel=["\']canonical["\'][^>]+href=["\']([^"\']+)',
        html, flags=re.I
    )
    canonical = canonical_match.group(1).lower() if canonical_match else ""
    if (re.search(r"@" + escaped + r"\b", title) or
            re.search(r"x\.com/" + escaped + r"(?:[/?\"'])", canonical)):
        return "OK"
    return "UNKNOWN"


def make_xlsx(results):
    """Create a minimal valid XLSX workbook using only the Python standard library."""
    output = io.BytesIO()
    headers = ["Username", "Status", "Checked At (UTC)"]
    now = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M:%S")
    rows = [headers] + [[u, status, now] for u, status in results]

    def col_letter(n):
        out = ""
        while n:
            n, rem = divmod(n - 1, 26)
            out = chr(65 + rem) + out
        return out

    sheet_rows = []
    for r_idx, row in enumerate(rows, 1):
        cells = []
        for c_idx, value in enumerate(row, 1):
            ref = "%s%d" % (col_letter(c_idx), r_idx)
            safe = xml_escape.escape(str(value))
            cells.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, safe))
        sheet_rows.append('<row r="%d">%s</row>' % (r_idx, "".join(cells)))

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<sheetData>' + "".join(sheet_rows) + '</sheetData></worksheet>'
    )
    workbook_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        '<sheets><sheet name="X Results" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_root = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
        'Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
        'Target="styles.xml"/>'
        '</Relationships>'
    )
    root_rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" '
        'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
        'Target="xl/workbook.xml"/>'
        '</Relationships>'
    )
    content_types = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '</Types>'
    )
    styles = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/></cellXfs>'
        '</styleSheet>'
    )
    with zipfile.ZipFile(output, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_root)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)
        zf.writestr("xl/styles.xml", styles)
    return output.getvalue()


def run_check(chat_id, sheet_url):
    try:
        send_message(chat_id, "📥 Google Sheet পড়ছি...")
        usernames = fetch_sheet_usernames(sheet_url)
        total = len(usernames)
        send_message(
            chat_id,
            "✅ মোট %dটি unique username পেয়েছি।\n"
            "এখন X-এর public profile পরীক্ষা শুরু হচ্ছে।\n"
            "⚠️ X বাধা দিলে ফলাফল UNKNOWN হবে।" % total,
        )

        results = []
        counts = {"OK": 0, "SUSPENDED": 0, "LOCKED": 0, "UNKNOWN": 0}
        for index, username in enumerate(usernames, 1):
            status = check_x_username(username)
            results.append((username, status))
            counts[status] += 1

            if index % 10 == 0 or index == total:
                send_message(
                    chat_id,
                    "⏳ Progress: %d/%d\n"
                    "OK: %d | Suspended: %d\n"
                    "Locked: %d | Unknown: %d"
                    % (index, total, counts["OK"], counts["SUSPENDED"],
                       counts["LOCKED"], counts["UNKNOWN"]),
                )
            time.sleep(CHECK_DELAY_SECONDS)

        file_data = make_xlsx(results)
        filename = "x_username_results_%s.xlsx" % datetime.now().strftime("%Y%m%d_%H%M%S")
        summary = (
            "সম্পন্ন ✅\n"
            "Total: %d\nOK: %d\nSuspended: %d\nLocked: %d\nUnknown: %d\n\n"
            "মনে রেখো: UNKNOWN মানে X থেকে নিশ্চিত তথ্য পাওয়া যায়নি।"
            % (total, counts["OK"], counts["SUSPENDED"], counts["LOCKED"], counts["UNKNOWN"])
        )
        send_document(chat_id, filename, file_data, summary)
    except BotError as exc:
        send_message(chat_id, "❌ সমস্যা: " + str(exc))
    except Exception as exc:
        log.exception("Unexpected job error")
        send_message(chat_id, "❌ অপ্রত্যাশিত সমস্যা হয়েছে: %s" % str(exc)[:700])


def help_text():
    return (
        "👋 X Username Checker Bot\n\n"
        "ব্যবহার:\n"
        "1) Google Sheet-এ Username নামে একটি কলাম রাখো।\n"
        "2) Sheet Share করে Anyone with the link → Viewer করো।\n"
        "3) Google Sheets-এর পুরো URL এখানে পাঠাও।\n"
        "4) বট Username পরীক্ষা করে Excel ফাইল পাঠাবে।\n\n"
        "Status:\n"
        "🟢 OK = পাবলিক পেজে প্রোফাইলের ইতিবাচক প্রমাণ পাওয়া গেছে\n"
        "🔴 SUSPENDED = suspension-এর স্পষ্ট বার্তা পাওয়া গেছে\n"
        "🔒 LOCKED = locked-এর স্পষ্ট বার্তা পাওয়া গেছে\n"
        "⚪ UNKNOWN = নিশ্চিতভাবে যাচাই করা যায়নি\n\n"
        "/start — শুরু\n/help — সাহায্য\n\n"
        "শুধু নিজের বা অনুমতিপ্রাপ্ত পাবলিক username পরীক্ষা করো।"
    )


def handle_message(message):
    chat = message.get("chat", {})
    chat_id = chat.get("id")
    text = (message.get("text") or "").strip()
    if not chat_id or not text:
        return

    if text.startswith("/start") or text.startswith("/help"):
        send_message(chat_id, help_text())
        return

    if text.startswith("/"):
        send_message(chat_id, "এই command চিনি না। /help লিখে নিয়ম দেখো।")
        return

    if chat_id in busy_chats:
        send_message(chat_id, "⏳ তোমার আগের Sheet-এর কাজ চলছে। শেষ হলে নতুন URL পাঠাও।")
        return

    if "docs.google.com/spreadsheets" not in text:
        send_message(chat_id, "একটি Google Sheets URL পাঠাও। নিয়ম জানতে /help লিখো।")
        return

    busy_chats.add(chat_id)
    try:
        run_check(chat_id, text)
    finally:
        busy_chats.discard(chat_id)


def main():
    if not BOT_TOKEN or BOT_TOKEN == "PASTE_YOUR_NEW_TELEGRAM_BOT_TOKEN_HERE":
        print("ERROR: bot.py-এর উপরের BOT_TOKEN লাইনে নতুন Telegram bot token বসাও।")
        return
    if ":" not in BOT_TOKEN or len(BOT_TOKEN) < 25:
        print("ERROR: BOT_TOKEN format ঠিক নয়। BotFather থেকে token কপি করো।")
        return

    try:
        me = telegram_call("getMe", timeout=20)
        log.info("Bot started: @%s", me.get("username", "unknown"))
    except Exception as exc:
        log.error("Bot token/API check failed: %s", exc)
        return

    offset = None
    log.info("Polling started. Railway start command: python bot.py")
    while True:
        try:
            payload = {"timeout": 30}
            if offset is not None:
                payload["offset"] = offset
            updates = telegram_call("getUpdates", payload, timeout=40)
            for update in updates:
                offset = update["update_id"] + 1
                if "message" in update:
                    handle_message(update["message"])
                elif "callback_query" in update:
                    answer_callback(update["callback_query"]["id"])
        except KeyboardInterrupt:
            log.info("Bot stopped by keyboard interrupt.")
            break
        except Exception as exc:
            log.warning("Polling error; retrying in 5 seconds: %s", exc)
            time.sleep(5)


if __name__ == "__main__":
    main()
