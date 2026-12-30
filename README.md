# SheetWala - WhatsApp PDF / Photo / Scan / Handwriting to Excel Bot

Converts WhatsApp PDFs and images into clean Excel (`.xlsx`) files:
- **Digital PDFs:** Direct text & table extraction (`pdfplumber`)
- **Scanned PDFs & mobile camera photos:** Auto-rotation, EXIF orientation fix, contrast/sharpen preprocessing, tall-receipt tiling, and column-gap table reconstruction
- **Handwritten bills, registers & Urdu/English mixed invoices:** Supported via optional **Google Gemini Vision API** (`GEMINI_API_KEY`), with automatic fallback to local offline `RapidOCR` if not configured or on API error
- **Excel Output:** `Tables` (structured rows), `All_Text` (every line preserved with dynamic headers), `Check` (total verification, engine used, handwriting warnings & AI notes)
- **Safety & Billing:** Signed webhooks (`X-Hub-Signature-256`), duplicate & retry-safe message handling, per-user rate limit, streaming file-size limit, formula-injection protection, atomic trial/paid credits, manual payment approval & rejection, automatic refunds on failures/restarts, and PostgreSQL thread-local connection reuse

## Run
```bash
pip install -r requirements.txt
cp .env.example .env    # fill in required values
gunicorn --workers 1 --threads 4 --timeout 180 bot:app
```
Keep **one worker**: the job queue and rate limiter live in the process.

## Docker
```bash
docker build -t sheetwala-bot .
docker run --env-file .env -p 5000:5000 sheetwala-bot
```

## Tests
```bash
pip install pytest reportlab
pytest -q
```

## Admin commands (from an `OWNER_NUMBERS` phone)
- `/add <number> <count> [txid]` — Add credits and approve that TXID (or oldest pending claim)
- `/reject <txid> [reason]` — Reject a pending payment claim so the user is not blocked
- `/balance <number>` — Check user balance and block status
- `/pending` — List pending payment claims
- `/stats` — Users, converted files, pending payments
- `/block <number>` / `/unblock <number>` — Block or unblock a user
- `/help` — Show command list

## Limits & Notes
- **Without `GEMINI_API_KEY`:** Local `RapidOCR` reads **printed English/numbers only** (no handwriting, no Urdu script).
- **With `GEMINI_API_KEY`:** Reads **handwriting, skewed mobile photos, scans, and Urdu/English mixed invoices** much more accurately.
- Hosting with local OCR needs enough RAM (1 GB+ recommended). Free tiers that sleep after inactivity can cause WhatsApp webhook timeouts.
- Total check supports common invoice formats (including integer prices, `kg`/`pcs` units, `Rs.`/`PKR`/`/-`, shipping, tax, discount, and `Balance Due` / `Net Payable`).
