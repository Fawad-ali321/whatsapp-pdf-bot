"""SheetWala: WhatsApp PDF/photo to Excel bot (official WhatsApp Cloud API)."""
import hashlib
import hmac
import logging
import os
import queue
import re
import tempfile
import threading

import requests
from dotenv import load_dotenv
from flask import Flask, abort, request

from converter import ConversionError, convert
from store import Store

load_dotenv()
logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)s %(message)s")
log = logging.getLogger("sheetwala")


def env(name, default=None):
    value = os.environ.get(name, default)
    if value is None or (default is None and not value):
        raise RuntimeError(f"Missing required setting: {name}")
    return value


TOKEN, PHONE_ID = env("WHATSAPP_TOKEN"), env("PHONE_NUMBER_ID")
APP_SECRET, VERIFY_TOKEN = env("APP_SECRET"), env("VERIFY_TOKEN")
OWNERS = {re.sub(r"\D", "", n) for n in env("OWNER_NUMBERS").split(",") if n.strip()}
GRAPH = f"https://graph.facebook.com/{env('GRAPH_VERSION', 'v26.0')}"
BRAND = env("BRAND_NAME", "SheetWala")
PRICE_TEXT = env("PRICE_TEXT", "Contact us for pricing.").replace("\\n", "\n")
PAYMENT_INFO = env("PAYMENT_INFO", "").replace("\\n", "\n")
TRIAL = int(env("TRIAL_LIMIT", "5"))
MAX_PAGES = int(env("MAX_PAGES", "10"))
MAX_MB = int(env("MAX_FILE_MB", "8"))
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

store = Store(env("DATABASE_URL", ""), env("DB_PATH", "sheetwala.db"), TRIAL)
jobs = queue.Queue(maxsize=20)
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024


def api(method, url, **kwargs):
    headers = {"Authorization": f"Bearer {TOKEN}"}
    response = requests.request(method, url, headers=headers, timeout=60, **kwargs)
    response.raise_for_status()
    return response


def send(to, kind, content):
    api("POST", f"{GRAPH}/{PHONE_ID}/messages",
        json={"messaging_product": "whatsapp", "to": to, "type": kind, kind: content})


def say(to, body):
    try:
        send(to, "text", {"body": body})
    except requests.RequestException as exc:
        log.warning("Message to ...%s failed: %s", to[-4:], exc)


def help_text(phone):
    u = store.user(phone)
    return (f"Welcome to {BRAND}!\nSend a PDF or a clear photo and get an Excel file back.\n\n"
            f"Free conversions left: {u['trial_left']}\nPaid conversions left: {u['credits']}\n"
            f"Limit: {MAX_PAGES} pages / {MAX_MB} MB per file.\n\n"
            "Type PRICE, BALANCE or HELP.\nYour files are deleted right after processing.")


def price_text():
    pay = f"\n\n{PAYMENT_INFO}" if PAYMENT_INFO else ""
    return f"{PRICE_TEXT}{pay}\n\nAfter paying, send: PAID <transaction ID>"


def owner_command(sender, text):
    parts = text.split()
    cmd = parts[0].lower()
    number = re.sub(r"\D", "", parts[1]) if len(parts) > 1 else ""
    if cmd == "/add" and number and len(parts) == 3 and parts[2].isdecimal() and 0 < int(parts[2]) <= 10000:
        store.add_credits(number, int(parts[2]))
        say(number, f"Payment confirmed. {parts[2]} conversions added. Thank you!")
        reply = f"Added {parts[2]} to {number}. Balance: {store.user(number)['credits']}"
    elif cmd == "/balance" and number:
        reply = str(store.user(number))
    elif cmd in ("/block", "/unblock") and number:
        store.block(number, cmd == "/block")
        reply = f"{number}: {cmd[1:]}ed"
    elif cmd == "/pending":
        reply = "\n".join(f"{p}  {t}" for p, t in store.pending()) or "No pending payments."
    elif cmd == "/stats":
        reply = "Users: %d\nFiles converted: %d" % store.stats()
    else:
        reply = "/add <number> <count>\n/balance <number>\n/pending\n/stats\n/block <number>\n/unblock <number>"
    say(sender, reply)


def handle_text(sender, body):
    text = body.strip()
    word = text.lower()
    paid = re.match(r"(?i)^paid\s+([A-Za-z0-9-]{6,40})$", text)
    if sender in OWNERS and text.startswith("/"):
        owner_command(sender, text)
    elif paid:
        if store.add_payment(sender, paid.group(1).upper()):
            say(sender, "Thank you. Your payment will be checked and you will get a confirmation here.")
            for owner in OWNERS:
                say(owner, f"Payment claim from {sender}\nTID: {paid.group(1).upper()}\n"
                           f"Verify it, then send: /add {sender} <count>")
        else:
            say(sender, "This transaction ID was already submitted, or you have too many pending requests.")
    elif word in ("price", "rates", "rate"):
        say(sender, price_text())
    elif word == "balance":
        u = store.user(sender)
        say(sender, f"Free left: {u['trial_left']}\nPaid left: {u['credits']}")
    else:
        say(sender, help_text(sender))


def enqueue(msg_id, sender, media, is_image):
    name = media.get("filename") or ("photo.jpg" if is_image else "file.pdf")
    if not is_image and name.lower().endswith((".jpg", ".jpeg", ".png", ".webp")):
        is_image = True
    elif not is_image and not name.lower().endswith(".pdf"):
        return say(sender, "Please send a PDF file or a photo.")
    if sender not in OWNERS:
        if not store.reserve(msg_id, sender):
            return say(sender, f"Your free conversions are used up.\n\n{price_text()}")
    try:
        jobs.put_nowait((msg_id, sender, media["id"], name, is_image))
    except queue.Full:
        store.finish(msg_id, False)
        say(sender, "The service is busy. Please send your file again in a few minutes.")


def process(msg_id, sender, media_id, name, is_image):
    ok = False
    try:
        with tempfile.TemporaryDirectory() as tmp:
            meta = api("GET", f"{GRAPH}/{media_id}").json()
            if int(meta.get("file_size", 0)) > MAX_MB * 1024 * 1024:
                raise ConversionError(f"This file is larger than {MAX_MB} MB.")
            source, target = os.path.join(tmp, "input"), os.path.join(tmp, "output.xlsx")
            with open(source, "wb") as f:
                f.write(api("GET", meta["url"]).content)
            info = convert(source, target, is_image, MAX_PAGES)
            with open(target, "rb") as f:
                uploaded = api("POST", f"{GRAPH}/{PHONE_ID}/media", data={"messaging_product": "whatsapp"},
                               files={"file": ("data.xlsx", f, XLSX)}).json()["id"]
            caption = f"Done! {info['pages']} page(s), {info['lines']} lines.\nTotal check: {info['status']}"
            if info["status"] == "MISMATCH":
                caption += " - see the Check sheet."
            if info["ocr"]:
                caption += "\nRead by OCR: please verify the figures."
            if sender not in OWNERS:
                u = store.user(sender)
                caption += f"\nRemaining: {u['trial_left']} free, {u['credits']} paid."
            out = os.path.splitext(os.path.basename(name))[0] + ".xlsx"
            send(sender, "document", {"id": uploaded, "filename": out, "caption": caption})
            ok = True
    except ConversionError as exc:
        say(sender, f"{exc}\nThis file was not counted.")
    except Exception:
        log.exception("Conversion failed")
        say(sender, "Sorry, the conversion failed. This file was not counted. Please try again.")
    finally:
        store.finish(msg_id, ok)


def handle(msg):
    sender, msg_id, kind = msg["from"], msg["id"], msg.get("type")
    if not store.claim(msg_id, sender) or store.user(sender)["blocked"]:
        return
    if kind == "text":
        handle_text(sender, msg["text"].get("body", ""))
    elif kind in ("document", "image"):
        enqueue(msg_id, sender, msg[kind], kind == "image")
    else:
        say(sender, help_text(sender))


def worker():
    while True:
        job = jobs.get()
        try:
            process(*job)
        except Exception:
            log.exception("Worker error")
        finally:
            jobs.task_done()


@app.get("/")
def health():
    return f"{BRAND} is running."


@app.get("/webhook")
def verify():
    if request.args.get("hub.mode") == "subscribe" and hmac.compare_digest(
            request.args.get("hub.verify_token", "").encode(), VERIFY_TOKEN.encode()):
        return request.args.get("hub.challenge", ""), 200, {"Content-Type": "text/plain"}
    abort(403)


@app.post("/webhook")
def incoming():
    expected = "sha256=" + hmac.new(APP_SECRET.encode(), request.get_data(), hashlib.sha256).hexdigest()
    if not hmac.compare_digest(expected.encode(), request.headers.get("X-Hub-Signature-256", "").encode()):
        abort(403)
    data = request.get_json(silent=True) or {}
    # An error here returns 500, so Meta retries instead of losing the message.
    for entry in data.get("entry", []):
        for change in entry.get("changes", []):
            value = change.get("value", {})
            if value.get("metadata", {}).get("phone_number_id") == PHONE_ID:
                for msg in value.get("messages", []):
                    handle(msg)
    return {"ok": True}


store.recover()
threading.Thread(target=worker, daemon=True).start()

if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
