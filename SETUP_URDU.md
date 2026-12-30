# Setup (Roman Urdu)

1. developers.facebook.com par app banayein aur WhatsApp product add karein.
2. `PHONE_NUMBER_ID` WhatsApp > API Setup se, `APP_SECRET` App Settings > Basic se lein.
3. Business settings mein System User bana kar permanent `WHATSAPP_TOKEN` banayein (test token 24 ghante mein expire hota hai).
4. Free Postgres database (maslan Neon ya Supabase) bana kar us ka URL `DATABASE_URL` mein daalein.
   Render par SQLite istemal na karein: restart par data ud sakta hai.
5. GitHub repo **private** karein, code upload karein, Render par Web Service banayein.
   Build: `pip install -r requirements.txt` | Start: Procfile wali command.
6. `.env.example` ki tamam values Render > Environment mein daalein.
7. Meta > WhatsApp > Configuration: URL `https://YOUR-APP.onrender.com/webhook`, wahi `VERIFY_TOKEN`; `messages` field subscribe karein.
8. App ko Live mode mein karein (privacy policy ka public link chahiye), business verification karein aur payment method add karein.
   Meta har mahine 1,000 service messages free deta hai, us ke baad charge karta hai.
9. Apne owner number se bot ko din mein ek message bhejein, warna payment alerts 24-ghante window ki wajah se nahi aayenge.
   `/pending` se kabhi bhi dekh sakte hain.

Payment hamesha apni Easypaisa/JazzCash/bank app mein check karein, phir `/add` karein. Screenshot par bharosa na karein.
