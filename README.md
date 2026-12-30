# SheetWala - WhatsApp PDF to Excel bot

- PDF (text or scanned) and photo to Excel, printed text only (no handwriting)
- 5 free conversions per number (photos count too); failed files are not counted
- Paid credits, approved by the owner after checking payment
- Excel output: `Tables`, `All_Text` (every line), `Check` (total verification)
- Signed webhooks, duplicate protection, refunds after restarts

## Run
    pip install -r requirements.txt
    cp .env.example .env    # fill it in
    gunicorn --workers 1 --threads 4 --timeout 120 bot:app
Keep **one worker**: the job queue lives in the process.

## Tests
    pip install pytest reportlab
    pytest -q

## Admin commands (from an OWNER_NUMBERS phone)
`/add <number> <count>`, `/balance <number>`, `/pending`, `/stats`, `/block <number>`, `/unblock <number>`

## Limits
Scanned pages do not keep table columns exactly. A page with a text layer is not OCRed, even if it also holds a scanned image.
Total check works for invoice lines of the form `description qty price amount`; otherwise it says NOT CHECKED.
