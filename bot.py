"""SheetWala: WhatsApp PDF / photo / scan / handwriting to Excel bot (official WhatsApp Cloud API)."""
import collections
import gc
import hashlib
import hmac
import logging
import os
import queue
import re
import sys
import tempfile
import threading
import time

import requests
from dotenv import load_dotenv
from flask import Flask, abort, request

from converter import ConversionError, convert, count_pages
from store import Store

load_dotenv()
logging.basicConfig(
    level=logging.INFO,
    format="%(asctime)s %(levelname)s %(message)s",
    stream=sys.stdout,
    force=True,
)
log = logging.getLogger("sheetwala")


def _log(msg):
    """Unbuffered log line guaranteed to show up immediately in Render/Docker logs."""
    print(f"[sheetwala] {msg}", file=sys.stdout, flush=True)


def env(name, default=None):
    value = os.environ.get(name, default)
    if value is None or (default is None and not value):
        raise RuntimeError(f"Missing required setting: {name}")
    return value


def env_bool(name, default="false"):
    return os.environ.get(name, default).strip().lower() in ("1", "true", "yes", "on")


TOKEN, PHONE_ID = env("WHATSAPP_TOKEN"), env("PHONE_NUMBER_ID")
APP_SECRET, VERIFY_TOKEN = env("APP_SECRET"), env("VERIFY_TOKEN")
OWNERS = {re.sub(r"\D", "", n) for n in env("OWNER_NUMBERS").split(",") if n.strip()}
GRAPH = f"https://graph.facebook.com/{env('GRAPH_VERSION', 'v26.0')}"
BRAND = env("BRAND_NAME", "SheetWala")
DEFAULT_PRICE_TEXT = (
    "Plans / Packages:\n"
    "• Starter: 20 pages - Rs. 500\n"
    "• Standard: 50 pages - Rs. 1,100\n"
    "• Business: 100 pages - Rs. 2,000"
)
PRICE_TEXT = ((os.environ.get("PRICE_TEXT") or "").strip() or DEFAULT_PRICE_TEXT).replace("\\n", "\n")
PAYMENT_INFO = env("PAYMENT_INFO", "").replace("\\n", "\n")
TRIAL = int(env("TRIAL_LIMIT", "5"))
MAX_PAGES = int(env("MAX_PAGES", "10"))
MAX_MB = int(env("MAX_FILE_MB", "8"))
RATE_LIMIT_PER_MIN = int(env("RATE_LIMIT_PER_MIN", "12"))
SEND_PROCESSING_MSG = env_bool("SEND_PROCESSING_MSG", "false")
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"

PDF_MIMES = {"application/pdf", "application/x-pdf"}
IMAGE_MIMES = {"image/jpeg", "image/jpg", "image/png", "image/webp"}
IMAGE_EXTS = (".jpg", ".jpeg", ".png", ".webp")
HEIC_EXTS = (".heic", ".heif")
HEIC_MIMES = {"image/heic", "image/heif"}
PAID_RE = re.compile(r"(?i)^paid[\s:#-]+([A-Za-z0-9-]{6,40})$")

store = Store(env("DATABASE_URL", ""), env("DB_PATH", "sheetwala.db"), TRIAL)
app = Flask(__name__)
app.config["MAX_CONTENT_LENGTH"] = 1024 * 1024

_rate_lock = threading.Lock()
_rate_hits = collections.defaultdict(collections.deque)
_rate_warned = {}

# Fork-safe per-job thread tracking (no global pre-fork queue mutex or daemon thread!)
MAX_CONCURRENT_JOBS = int(os.environ.get("MAX_CONCURRENT_JOBS", "2"))
_job_lock = threading.Lock()
_job_threads = []
_job_pid = None
_recovered_pid = None
_convert_lock = None
_convert_lock_pid = None
_last_job = "none"
_last_error = ""


def _get_convert_lock():
    """Serialize heavy conversions per-PID so RAM stays well below 512 MB on free hosting."""
    global _convert_lock, _convert_lock_pid
    pid = os.getpid()
    with _job_lock:
        if _convert_lock is None or _convert_lock_pid != pid:
            _convert_lock = threading.Lock()
            _convert_lock_pid = pid
        return _convert_lock


class _JobTracker:
    """Keeps `jobs.join()` / `jobs.qsize()` API for tests and health checks."""
    def qsize(self):
        with _job_lock:
            _prune_jobs_locked()
            return len(_job_threads)

    def join(self, timeout=30):
        deadline = time.monotonic() + timeout
        while True:
            with _job_lock:
                _prune_jobs_locked()
                pending = list(_job_threads)
            if not pending or time.monotonic() >= deadline:
                return
            for t in pending:
                t.join(timeout=max(0.05, deadline - time.monotonic()))


jobs = _JobTracker()


def _prune_jobs_locked():
    global _job_threads, _job_pid
    pid = os.getpid()
    if _job_pid != pid:
        _job_threads = []
        _job_pid = pid
    else:
        _job_threads = [t for t in _job_threads if t.is_alive()]


def _recover_once_per_pid():
    global _recovered_pid
    pid = os.getpid()
    if _recovered_pid != pid:
        _recovered_pid = pid
        if int(os.environ.get("WEB_CONCURRENCY", "1") or "1") > 1:
            _log("WARNING: WEB_CONCURRENCY > 1 detected! Keep --workers 1.")
        try:
            store.recover()
        except Exception as exc:
            _log(f"RECOVER_WARN pid={pid}: {exc}")


def api(method, url, **kwargs):
    headers = {"Authorization": f"Bearer {TOKEN}"}
    response = requests.request(method, url, headers=headers, timeout=60, **kwargs)
    response.raise_for_status()
    return response


def _error_detail(exc):
    resp = getattr(exc, "response", None)
    if resp is None:
        return str(exc)
    try:
        err = resp.json().get("error", {})
        code = err.get("code")
        msg = err.get("message", resp.text[:200])
        if code == 131047:
            return "24-hour WhatsApp reply window expired (code 131047)"
        return f"API error {code}: {msg}" if code else msg
    except Exception:
        return resp.text[:200] if getattr(resp, "text", None) else str(exc)


def send(to, kind, content):
    api(
        "POST",
        f"{GRAPH}/{PHONE_ID}/messages",
        json={"messaging_product": "whatsapp", "to": to, "type": kind, kind: content},
    )


def say(to, body):
    """Send a text message. Returns (ok, error_detail)."""
    try:
        send(to, "text", {"body": body})
        return True, ""
    except Exception as exc:
        detail = _error_detail(exc)
        log.warning("Message to ...%s failed: %s", to[-4:], detail)
        return False, detail


def _allow_rate(sender):
    """Per-user sliding window limiter to protect Meta message quota from spam."""
    if sender in OWNERS or RATE_LIMIT_PER_MIN <= 0:
        return True, False
    now = time.monotonic()
    cutoff = now - 60.0
    with _rate_lock:
        dq = _rate_hits[sender]
        while dq and dq[0] < cutoff:
            dq.popleft()
        if len(dq) >= RATE_LIMIT_PER_MIN:
            should_warn = (now - _rate_warned.get(sender, 0.0)) >= 60.0
            if should_warn:
                _rate_warned[sender] = now
            return False, should_warn
        dq.append(now)
        return True, False


def _safe_xlsx_name(name):
    base = os.path.splitext(os.path.basename(name or "converted"))[0]
    base = re.sub(r'[\\/:*?"<>|\x00-\x1f]+', "_", base).strip(" ._")
    if not base:
        base = "converted"
    return base[:80] + ".xlsx"


def _download_limited(url, dest_path, max_bytes):
    """Stream download to disk while enforcing max_bytes even if file_size metadata is absent."""
    resp = api("GET", url, stream=True)
    try:
        total = 0
        with open(dest_path, "wb") as f:
            if hasattr(resp, "iter_content"):
                for chunk in resp.iter_content(chunk_size=65536):
                    if not chunk:
                        continue
                    total += len(chunk)
                    if total > max_bytes:
                        raise ConversionError(f"This file is larger than {MAX_MB} MB.")
                    f.write(chunk)
            else:
                raw = resp.content
                if len(raw) > max_bytes:
                    raise ConversionError(f"This file is larger than {MAX_MB} MB.")
                f.write(raw)
    finally:
        if hasattr(resp, "close"):
            resp.close()


def help_text(phone):
    u = store.user(phone)
    ai_note = "Printed, scanned, mobile photos & handwritten bills supported." if os.environ.get(
        "GEMINI_API_KEY", ""
    ).strip() else "PDFs, scanned pages & clear printed photos supported."
    return (
        f"Welcome to {BRAND}!\n"
        f"Send a PDF or a clear photo and get an Excel file back.\n"
        f"{ai_note}\n\n"
        f"Free pages left: {u['trial_left']}\n"
        f"Paid pages left: {u['credits']}\n"
        f"Limit: {MAX_PAGES} pages / {MAX_MB} MB per file.\n\n"
        f"{PRICE_TEXT}\n\n"
        "1 page = 1 credit (photo = 1 page, 5-page PDF = 5 pages).\n"
        "Type PLAN (for payment details), BALANCE or HELP.\n"
        "Your files are deleted right after processing."
    )


def price_text():
    pay = f"\n\n{PAYMENT_INFO}" if PAYMENT_INFO else ""
    return f"{PRICE_TEXT}{pay}\n\nAfter paying, send: PAID <transaction ID>"


def _admin_help():
    return (
        "/add <number> <count> [txid]\n"
        "/reject <txid> [reason]\n"
        "/balance <number>\n"
        "/pending\n"
        "/stats\n"
        "/block <number>\n"
        "/unblock <number>\n"
        "/help"
    )


def owner_command(sender, text):
    parts = text.split()
    cmd = parts[0].lower()
    number = re.sub(r"\D", "", parts[1]) if len(parts) > 1 else ""

    if cmd == "/add" and number and len(parts) in (3, 4) and parts[2].isdecimal() and 0 < int(parts[2]) <= 10000:
        txid = parts[3].upper() if len(parts) == 4 else None
        approved_txid = store.add_credits(number, int(parts[2]), txid=txid)
        ok, err = say(number, f"Payment confirmed. {parts[2]} pages added. Thank you!")
        tx_note = f" (approved {approved_txid})" if approved_txid else (
            f" (warning: TXID {txid} not pending)" if txid else ""
        )
        reply = f"Added {parts[2]} to {number}{tx_note}. Balance: {store.user(number)['credits']}"
        if not ok:
            reply += f"\nWarning: customer was NOT notified ({err}). Please inform them manually."
    elif cmd == "/reject" and len(parts) >= 2:
        txid = parts[1].upper()
        reason = " ".join(parts[2:]).strip()
        phone = store.reject_payment(txid)
        if not phone:
            reply = f"No pending payment found for TXID {txid}."
        else:
            msg = f"Your payment claim ({txid}) could not be verified."
            if reason:
                msg += f" Reason: {reason}"
            msg += " Please double-check and send the correct transaction ID."
            ok, err = say(phone, msg)
            reply = f"Rejected {txid} for {phone}."
            if not ok:
                reply += f"\nWarning: customer was NOT notified ({err})."
    elif cmd == "/balance" and number:
        reply = str(store.user(number))
    elif cmd in ("/block", "/unblock") and number:
        store.block(number, cmd == "/block")
        reply = f"{number}: {cmd[1:]}ed"
    elif cmd == "/pending":
        reply = "\n".join(f"{p}  {t}" for p, t in store.pending()) or "No pending payments."
    elif cmd == "/stats":
        users, done = store.stats()
        pending = store.pending_count()
        reply = f"Users: {users}\nFiles converted: {done}\nPending payments: {pending}"
    else:
        reply = _admin_help()
    say(sender, reply)


def handle_text(sender, body):
    text = body.strip()
    word = text.lower()
    paid = PAID_RE.match(text)
    if sender in OWNERS and text.startswith("/"):
        owner_command(sender, text)
    elif paid:
        txid = paid.group(1).upper()
        if store.add_payment(sender, txid):
            say(sender, "Thank you. Your payment will be checked and you will get a confirmation here.")
            for owner in OWNERS:
                say(
                    owner,
                    f"Payment claim from {sender}\nTID: {txid}\n"
                    f"Verify in your app, then:\n/add {sender} <count> {txid}\nor /reject {txid}",
                )
        else:
            say(sender, "This transaction ID was already submitted, or you have too many pending requests.")
    elif word in (
        "price", "prices", "pricing", "rate", "rates", "plan", "plans",
        "package", "packages", "pkg", "charges", "fee", "fees", "cost",
    ):
        say(sender, price_text())
    elif word == "balance":
        u = store.user(sender)
        say(sender, f"Free pages left: {u['trial_left']}\nPaid pages left: {u['credits']}")
    else:
        say(sender, help_text(sender))


def enqueue(msg_id, sender, media, is_image):
    name = media.get("filename") or ("photo.jpg" if is_image else "file.pdf")
    lower = name.lower()
    mime = (media.get("mime_type") or "").split(";", 1)[0].strip().lower()

    if not is_image:
        if mime in HEIC_MIMES or lower.endswith(HEIC_EXTS):
            return say(sender, "HEIC format is not supported. Please send it as a normal WhatsApp photo, JPG, PNG, or PDF.")
        if mime in IMAGE_MIMES or lower.endswith(IMAGE_EXTS):
            is_image = True
        elif mime in PDF_MIMES or (mime in ("", "application/octet-stream") and lower.endswith(".pdf")):
            is_image = False
        elif not lower.endswith(".pdf"):
            return say(sender, "Please send a PDF file or a clear photo (JPG, PNG, WEBP).")
        else:
            return say(sender, "This file type is not supported. Please send a PDF or a clear photo.")

    if sender in OWNERS:
        store.mark_owner_job(msg_id)
    else:
        u = store.user(sender)
        if u["trial_left"] + u["credits"] <= 0:
            return say(sender, f"Your free pages are used up.\n\n{price_text()}")

    _recover_once_per_pid()
    with _job_lock:
        _prune_jobs_locked()
        if len(_job_threads) >= max(MAX_CONCURRENT_JOBS, 1) * 4:
            return say(sender, "The service is busy. Please send your file again in a few minutes.")
        t = threading.Thread(
            target=process,
            args=(msg_id, sender, media["id"], name, is_image),
            daemon=True,
            name=f"job-{msg_id[-6:]}",
        )
        _job_threads.append(t)
        qcount = len(_job_threads)
    t.start()

    _log(f"DISPATCHED pid={os.getpid()} job={msg_id[-8:]} from=...{sender[-4:]} is_image={is_image} mime={mime or '-'} active={qcount}")
    if SEND_PROCESSING_MSG:
        say(sender, "Received! Converting your file to Excel, please wait...")


def process(msg_id, sender, media_id, name, is_image):
    global _last_job, _last_error
    ok = False
    tag = f"job={msg_id[-8:]}"
    t0 = time.monotonic()
    has_gemini = bool(os.environ.get("GEMINI_API_KEY", "").strip())
    _last_job = f"RUNNING {tag}"
    _log(f"START pid={os.getpid()} {tag} is_image={is_image} gemini={has_gemini}")
    try:
        with tempfile.TemporaryDirectory() as tmp:
            meta = api("GET", f"{GRAPH}/{media_id}").json()
            max_bytes = MAX_MB * 1024 * 1024
            declared_size = int(meta.get("file_size") or 0)
            if declared_size > max_bytes:
                raise ConversionError(f"This file is larger than {MAX_MB} MB.")
            source, target = os.path.join(tmp, "input"), os.path.join(tmp, "output.xlsx")
            _download_limited(meta["url"], source, max_bytes)
            dl_bytes = os.path.getsize(source)
            page_count = count_pages(source, is_image)
            if page_count < 1:
                raise ConversionError("This file has no readable pages.")
            if page_count > MAX_PAGES:
                raise ConversionError(
                    f"This PDF has {page_count} pages. The limit is {MAX_PAGES} pages per file."
                )
            if sender not in OWNERS:
                if not store.reserve_pages(msg_id, sender, page_count):
                    u = store.user(sender)
                    avail = u["trial_left"] + u["credits"]
                    raise ConversionError(
                        f"This file has {page_count} page(s), but you only have {avail} page(s) left.\n\n{price_text()}"
                    )
            _log(
                f"DOWNLOADED {tag} bytes={dl_bytes} pages={page_count} "
                f"elapsed={time.monotonic() - t0:.1f}s -> converting"
            )
            with _get_convert_lock():
                info = convert(source, target, is_image, MAX_PAGES)
            _log(
                f"CONVERTED {tag} engine={info.get('engine')} pages={info['pages']} "
                f"lines={info['lines']} status={info['status']} elapsed={time.monotonic() - t0:.1f}s"
            )
            with open(target, "rb") as f:
                uploaded = api(
                    "POST",
                    f"{GRAPH}/{PHONE_ID}/media",
                    data={"messaging_product": "whatsapp"},
                    files={"file": ("data.xlsx", f, XLSX)},
                ).json()["id"]
            _log(f"UPLOADED {tag} media_id={uploaded} elapsed={time.monotonic() - t0:.1f}s")
            caption = (
                f"Done! {info['pages']} page(s) ({info['lines']} lines).\n"
                f"Total check: {info['status']}"
            )
            if info["status"] == "MISMATCH":
                caption += " - see the Check sheet."
            if info.get("handwritten"):
                caption += "\nHandwriting detected: please double-check figures."
            elif info["ocr"]:
                caption += "\nRead by OCR: please verify the figures."
            if sender not in OWNERS:
                u = store.user(sender)
                caption += f"\nRemaining: {u['trial_left']} free, {u['credits']} paid page(s)."
                if u["trial_left"] == 0 and u["credits"] == 0:
                    caption += "\nType PLAN to buy more pages."
            out = _safe_xlsx_name(name)
            send(sender, "document", {"id": uploaded, "filename": out, "caption": caption[:1024]})
            ok = True
            _last_job = f"SENT {tag} {info.get('engine')} {time.monotonic() - t0:.1f}s"
            _last_error = ""
            _log(f"SENT {tag} file={out} total={time.monotonic() - t0:.1f}s")
    except ConversionError as exc:
        _last_job = f"ERR {tag}"
        _last_error = str(exc)[:200]
        _log(f"CONVERSION_ERROR {tag}: {exc}")
        say(sender, f"{exc}\nThis file was not counted.")
    except BaseException as exc:
        _last_job = f"FAIL {tag}"
        _last_error = f"{type(exc).__name__}: {exc}"[:200]
        _log(f"FAILED {tag}: {_last_error}")
        if isinstance(exc, Exception):
            log.exception("Conversion failed")
            say(sender, "Sorry, the conversion failed. This file was not counted. Please try again.")
        else:
            raise
    finally:
        try:
            store.finish(msg_id, ok)
        except Exception as exc:
            _log(f"FINISH_WARN {tag}: {exc}")
        gc.collect()


def handle(msg):
    sender, msg_id, kind = msg["from"], msg["id"], msg.get("type")
    if not store.claim(msg_id, sender):
        return
    try:
        if store.user(sender)["blocked"]:
            return
        allowed, warn = _allow_rate(sender)
        if not allowed:
            if warn:
                say(sender, "Too many messages. Please wait a minute and try again.")
            return
        if kind == "text":
            handle_text(sender, msg["text"].get("body", ""))
        elif kind in ("document", "image"):
            enqueue(msg_id, sender, msg[kind], kind == "image")
        else:
            say(sender, help_text(sender))
    except Exception:
        # Release 'seen' claim so Meta's webhook retry can process this message cleanly.
        try:
            store.unclaim(msg_id)
        except Exception:
            log.warning("Could not unclaim message %s", msg_id)
        raise


@app.get("/")
def health():
    return f"{BRAND} is running."


@app.get("/health")
def health_json():
    return {
        "ok": True,
        "brand": BRAND,
        "pid": os.getpid(),
        "active_jobs": jobs.qsize(),
        "worker_alive": True,
        "ai_vision": bool(os.environ.get("GEMINI_API_KEY", "").strip()),
        "gemini_model": os.environ.get("GEMINI_MODEL", "gemini-flash-latest"),
        "last_job": _last_job,
        "last_error": _last_error,
    }


@app.get("/webhook")
def verify():
    if request.args.get("hub.mode") == "subscribe" and hmac.compare_digest(
        request.args.get("hub.verify_token", "").encode(), VERIFY_TOKEN.encode()
    ):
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


if __name__ == "__main__":
    app.run(host="0.0.0.0", port=int(os.environ.get("PORT", 5000)))
