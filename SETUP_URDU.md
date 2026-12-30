# Setup Guide (Roman Urdu)

1. `developers.facebook.com` par app banayein aur WhatsApp product add karein.
2. `PHONE_NUMBER_ID` (WhatsApp > API Setup se) aur `APP_SECRET` (App Settings > Basic se) lein.
3. Business settings mein **System User** bana kar permanent `WHATSAPP_TOKEN` banayein (test token 24 ghante mein expire ho jata hai).
4. **Handwriting + Mobile Photos + Urdu Bills ke liye (Bohat Zaroori!):**
   - `aistudio.google.com/apikey` se free/paid **`GEMINI_API_KEY`** banayein aur Environment mein daalein.
   - `GEMINI_MODEL=gemini-flash-latest` aur `GEMINI_MODE=auto` rakhein.
   - Is key ke bina bot offline local OCR (`RapidOCR`) use karega jo **sirf saaf printed English text** parh sakta hai (handwriting ya Urdu nahi).
5. Free Postgres database (maslan **Neon** ya **Supabase**) bana kar us ka URL `DATABASE_URL` mein daalein.
   Cloud hosting par SQLite istemal na karein: restart par data ud sakta hai.
6. GitHub repo **private** rakhein, code upload karein, aur **Render (Starter plan ya VPS, 1 GB+ RAM recommended)** / **Railway** / **Docker** par deploy karein.
   - Render Free tier 15 min baad sleep ho jata hai aur 512 MB RAM par heavy scanned PDF crash ho sakta hai.
   - Command: `gunicorn --workers 1 --threads 4 --timeout 180 bot:app` (**1 worker** hi rakhein).
7. `.env.example` ki tamam values Environment Variables mein daalein.
   - `SEND_PROCESSING_MSG=false` rakhenge to Meta message cost aadhi rahegi (file ke sath sirf 1 reply jayega).
8. Meta > WhatsApp > Configuration mein:
   - Callback URL: `https://YOUR-DOMAIN/webhook`
   - Verify Token: wahi jo `.env` mein `VERIFY_TOKEN` hai
   - `messages` field subscribe karein.
9. App ko **Live mode** mein karein (Privacy Policy ka public URL chahiye — `PRIVACY.md` host karein), business verification karein, aur valid payment method add karein.
   - Meta har mahine **1,000 service messages free** deta hai, us ke baad per-delivered-message charge hota hai.
10. Apne owner number se bot ko din mein ek message bhejein, warna payment alerts 24-ghante window ki wajah se nahi aayenge. `/pending` se kabhi bhi pending payments dekh sakte hain.

## Owner Commands (WhatsApp se)
- `/add 923XXXXXXXXX 20 TX123456` — payment approve aur credits add karein
- `/reject TX123456 Fake TID` — galat/fake payment reject karein (taake customer limit mein na phanse)
- `/balance 923XXXXXXXXX` — customer ka balance dekhein
- `/pending` — pending payments ki list
- `/stats` — total users, converted files aur pending payments
- `/block 923XXXXXXXXX` / `/unblock 923XXXXXXXXX`

**Important:** Payment hamesha apni Easypaisa / JazzCash / bank app mein check karein, phir `/add` karein. Sirf screenshot par bharosa na karein. Agar `/add` ke baad bot warn kare ke *"24-hour window expired"*, to customer ko apne WhatsApp se manually inform karein.
