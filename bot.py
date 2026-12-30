"""WhatsApp PDF-to-Excel bot.

Powered by the official WhatsApp Business Cloud API (free tier).
What it does:
  1. Receives a PDF document sent to your WhatsApp number.
  2. Extracts tables / line items from the PDF.
  3. Sends back a verified Excel (.xlsx) file.

Setup: copy .env.example to .env, fill the 3 values,
then follow SETUP_URDU.md (numbered steps, no CLI needed).
"""
import json
import os
import tempfile
import threading

import requests
from dotenv import load_dotenv
from flask import Flask, jsonify, request

from pdf_to_excel import pdf_to_excel, image_to_excel

load_dotenv()

WHATSAPP_TOKEN = os.environ.get("WHATSAPP_TOKEN", "")
PHONE_NUMBER_ID = os.environ.get("PHONE_NUMBER_ID", "")
VERIFY_TOKEN = os.environ.get("VERIFY_TOKEN", "fawad123")
GRAPH = "https://graph.facebook.com/v21.0"

app = Flask(__name__)
_seen_ids = set()
_seen_lock = threading.Lock()
_process_lock = threading.Lock()  # one OCR job at a time (512MB RAM)


def _headers(json_only=True):
    h = {"Authorization": f"Bearer {WHATSAPP_TOKEN}"}
    if json_only:
        h["Content-Type"] = "application/json"
    return h


def api_url(path=""):
    return f"{GRAPH}/{PHONE_NUMBER_ID}{path}"


def send_text(to, body):
    requests.post(
        api_url("/messages"),
        headers=_headers(),
        json={
            "messaging_product": "whatsapp",
            "to": to,
            "type": "text",
            "text": {"body": body},
        },
        timeout=30,
    )


def send_document(to, media_id, filename, caption=""):
    requests.post(
        api_url("/messages"),
        headers=_headers(),
        json={
            "messaging_product": "whatsapp",
            "to": to,
            "type": "document",
            "document": {
                "id": media_id,
                "filename": filename,
                "caption": caption,
            },
        },
        timeout=30,
    )


def download_media(media_id, suffix=".pdf"):
    """Download a WhatsApp media file, return local temp path."""
    meta = requests.get(
        f"{GRAPH}/{media_id}", headers=_headers(), timeout=30
    ).json()
    file_url = meta["url"]
    data = requests.get(file_url, headers=_headers(), timeout=120).content
    tmp = tempfile.NamedTemporaryFile(delete=False, suffix=suffix)
    tmp.write(data)
    tmp.close()
    return tmp.name


def upload_media(path):
    """Upload a file to WhatsApp, return its media id."""
    with open(path, "rb") as f:
        resp = requests.post(
            api_url("/media"),
            headers={"Authorization": f"Bearer {WHATSAPP_TOKEN}"},
            files={
                "file": (
                    os.path.basename(path),
                    f,
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                )
            },
            data={"messaging_product": "whatsapp"},
            timeout=120,
        ).json()
    return resp["id"]


WELCOME = (
    "Hello! This is SheetWala.\n\n"
    "Send your PDF (text or scanned) or a photo of any document in this chat, "
    "and I will convert it into a clean Excel (.xlsx) file and send it back.\n\n"
    "Commands:\n"
    "• Send a PDF or photo = get your Excel file\n"
    "• HELP = see this message again\n"
    "• PRICE = pricing information\n\nYour first 2 conversions are free."
)

PRICE = (
    "SheetWala Pricing:\n"
    "• 1-10 pages: Rs. 500\n"
    "• 11-50 pages: Rs. 1,500\n"
    "• 50+ pages / bulk: Rs. 3,000\n\n"
    "Your file is delivered right after payment."
)


FREE_LIMIT = 2
PAYMENT_INFO = os.environ.get("PAYMENT_INFO", "")
UNLOCK_CODE = os.environ.get("UNLOCK_CODE", "")
OWNER_NUMBERS = {n.strip() for n in os.environ.get("OWNER_NUMBERS", "").split(",") if n.strip()}
_USAGE_FILE = os.path.join(tempfile.gettempdir(), "sheetwala_usage.json")
_usage_lock = threading.Lock()
# Persistent store (free Upstash Redis) so the free-trial count survives
# Render restarts/redeploys. Falls back to a local file if not configured.
UPSTASH_URL = os.environ.get("UPSTASH_REDIS_REST_URL", "").rstrip("/")
UPSTASH_TOKEN = os.environ.get("UPSTASH_REDIS_REST_TOKEN", "")


def _usage():
    if UPSTASH_URL and UPSTASH_TOKEN:
        try:
            r = requests.get(
                UPSTASH_URL + "/get/sheetwala_usage",
                headers={"Authorization": "Bearer " + UPSTASH_TOKEN},
                timeout=10,
            )
            val = r.json().get("result")
            return json.loads(val) if val else {}
        except Exception as e:
            print("USAGE LOAD ERROR:", e)
    try:
        with open(_USAGE_FILE) as f:
            return json.load(f)
    except Exception:
        return {}


def _save_usage(data):
    if UPSTASH_URL and UPSTASH_TOKEN:
        try:
            requests.post(
                UPSTASH_URL + "/set/sheetwala_usage",
                headers={"Authorization": "Bearer " + UPSTASH_TOKEN},
                data=json.dumps(data),
                timeout=10,
            )
            return
        except Exception as e:
            print("USAGE SAVE ERROR:", e)
    try:
        with open(_USAGE_FILE, "w") as f:
            json.dump(data, f)
    except Exception:
        pass


def check_trial(sender):
    """True if this sender may convert now; otherwise sends payment message."""
    if sender in OWNER_NUMBERS:
        return True
    with _usage_lock:
        data = _usage()
        rec = data.get(sender, {"used": 0, "unlocked": False})
        if rec.get("unlocked") or rec.get("used", 0) < FREE_LIMIT:
            rec["used"] = rec.get("used", 0) + 1
            data[sender] = rec
            _save_usage(data)
            return True
    msg = (
        "Your 2 free conversions are complete.\n\n"
        + PRICE + "\n\n"
    )
    if PAYMENT_INFO:
        msg += "To continue, please pay here:\n" + PAYMENT_INFO + "\n\n"
    msg += "After payment, send your payment screenshot here and you will receive an unlock code."
    send_text(sender, msg)
    return False


def handle_text(sender, body):
    text = (body or "").strip().lower()
    if UNLOCK_CODE and text == UNLOCK_CODE.strip().lower():
        with _usage_lock:
            data = _usage()
            rec = data.get(sender, {"used": 0})
            rec["unlocked"] = True
            data[sender] = rec
            _save_usage(data)
        send_text(sender, "Thank you! Your SheetWala access is now unlocked. Please send your PDF or photo.")
    elif text in ("price", "rates", "rate"):
        send_text(sender, PRICE)
    else:
        send_text(sender, WELCOME)


def handle_document(sender, doc):
    filename = doc.get("filename", "file.pdf")
    lower = filename.lower()
    if lower.endswith((".jpg", ".jpeg", ".png", ".webp")):
        # Photo sent as a document (full quality) — same OCR path.
        handle_image(sender, doc)
        return
    if not lower.endswith(".pdf"):
        send_text(sender, "Please send a PDF or a photo of your invoice, and I will convert it to Excel.")
        return
    if not check_trial(sender):
        return
    send_text(sender, "PDF received. Converting it to Excel, please wait a moment...")
    pdf_path = xlsx_path = None
    try:
        pdf_path = download_media(doc["id"])
        xlsx_path = pdf_path.replace(".pdf", ".xlsx")
        info = pdf_to_excel(pdf_path, xlsx_path)
        media_id = upload_media(xlsx_path)
        caption = (
            f"Done! {info['rows']} rows, {info['pages']} pages.\n"
            f"{info['note']}"
        )
        out_name = os.path.splitext(os.path.basename(filename))[0] + ".xlsx"
        send_document(sender, media_id, out_name, caption)
    except Exception as exc:  # keep the bot alive, tell the user
        send_text(
            sender,
            "Sorry, I could not extract data from this PDF. "
            "Please try sending another PDF.",
        )
        print("ERROR:", exc)
    finally:
        for p in (pdf_path, xlsx_path):
            if p and os.path.exists(p):
                os.remove(p)


def handle_image(sender, image):
    if not check_trial(sender):
        return
    send_text(sender, "Photo received. Reading it and building your Excel file, please wait a moment...")
    img_path = xlsx_path = None
    try:
        img_path = download_media(image["id"], suffix=".jpg")
        xlsx_path = img_path.replace(".jpg", ".xlsx")
        info = image_to_excel(img_path, xlsx_path)
        media_id = upload_media(xlsx_path)
        caption = (
            f"Done! {info['rows']} rows.\n"
            f"{info['note']}"
        )
        send_document(sender, media_id, "photo-data.xlsx", caption)
    except Exception as exc:
        send_text(
            sender,
            "Sorry, I could not read data from this photo. "
            "Please try a clear, straight photo.",
        )
        print("IMAGE ERROR:", exc)
    finally:
        for pth in (img_path, xlsx_path):
            if pth and os.path.exists(pth):
                os.remove(pth)


@app.route("/webhook", methods=["GET"])
def verify():
    mode = request.args.get("hub.mode")
    token = request.args.get("hub.verify_token")
    challenge = request.args.get("hub.challenge")
    if mode == "subscribe" and token == VERIFY_TOKEN:
        return challenge, 200
    return "forbidden", 403


def _process(msg):
    sender = msg["from"]
    mtype = msg.get("type")
    try:
        if mtype == "text":
            handle_text(sender, msg["text"].get("body", ""))
        elif mtype == "document":
            handle_document(sender, msg["document"])
        elif mtype == "image":
            handle_image(sender, msg["image"])
        else:
            send_text(
                sender,
                "I process PDFs and invoice photos. "
                "Please send your PDF or photo, or type HELP.",
            )
    except Exception as exc:
        print("PROCESS ERROR:", exc)


@app.route("/webhook", methods=["POST"])
def incoming():
    # Reply to Meta immediately; OCR can take a minute and Meta
    # retries (duplicating replies) if we make it wait.
    data = request.get_json(force=True, silent=True) or {}
    try:
        value = data["entry"][0]["changes"][0]["value"]
        for msg in value.get("messages", []):
            mid = msg.get("id", "")
            with _seen_lock:
                if mid in _seen_ids:
                    continue
                _seen_ids.add(mid)
            def _run(m=msg):
                with _process_lock:
                    _process(m)
            threading.Thread(target=_run, daemon=True).start()
    except Exception as exc:
        print("WEBHOOK ERROR:", exc)
    return jsonify({"ok": True})


@app.route("/", methods=["GET"])
def home():
    return "WhatsApp PDF-to-Excel bot is running."


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
