# MALLEPU CRICKET NETS (Vengalaipalle) — setup

## Folders
- `backend/Code.gs`: paste into Google Apps Script (Sheet → Extensions → Apps Script).
- `app/`: upload all files (including the `admin` folder) to a GitHub repo and turn on GitHub Pages. This is the phone app people install.

## Steps
1. New Google Sheet → Extensions → Apps Script → paste `backend/Code.gs`. Project Settings → Time zone: Asia/Kolkata.
2. Run `setup` once and allow permissions (Sheets, Gmail, Drive, triggers, external requests).
3. Sheet → Settings tab: set ADMIN_PIN, UPI_ID, CONTACT_PHONE, VILLAGE, EXEMPT_EMAILS (your email). Timings are in the Seasons tab, holidays in the Holidays tab.
4. Deploy → New deployment → Web app → Execute as: Me, Who has access: Anyone. Copy the /exec URL.
5. GitHub → new public repo `cricket-net` → Add file → Upload files → upload everything inside `app/`.
   Edit `config.js` and paste the /exec URL into API_URL. Settings → Pages → Branch: main / root → Save.
   Player app: https://<github-user>.github.io/<repo>/
   Admin app:  https://<github-user>.github.io/<repo>/admin/   (open on your phone → Install → separate "Nets Admin" icon)
6. Paste the player app link into Settings → APP_URL in the Sheet.
7. When you reach the ground: open Google Maps → drop a pin → Share → Copy link → paste into Settings → LOCATION_URL
   (and a landmark into LOCATION_TEXT). A "Get directions" button appears in the app, the booking screen and the reminders.

## Marketing (Admin app → 🎉 Marketing)
- Offers: create / edit / stop offers with dates and prices. Setup creates the launch offer automatically: book 2 players together, Mon–Fri ₹100 for 2 (₹50 each), Sat/Sun/holidays ₹200 for 2 (₹100 each), first 50 players, 1 use each, 10 days. Edit dates/limits in Marketing → Offers. Normal prices (₹100 / ₹200 per person) apply to everyone else and after the offer ends.
  "Push + WhatsApp" sends the offer to every phone and gives you a ready WhatsApp message.
- Notify: send any message to everyone.
- Reviews: players rate their practice after a slot. Only reviews you approve appear on the home screen.

## Notifications (optional, ~10 min, free)
1. console.firebase.google.com → Add project → Add app → Web. Copy the config values into `config.js` → firebase.
2. Project settings → Cloud Messaging → Web Push certificates → Generate key pair → copy into `config.js` → VAPID_KEY.
3. Project settings → Service accounts → Generate new private key (JSON file).
   In Apps Script: Project Settings → Script properties → Add: name `FCM_SA`, value = the whole JSON text.
4. Players open the app → tap "Turn on notifications". Motivation messages go out at the MOTIVATION_HOURS setting (default 5 AM and 4 PM); slot reminders go out 1 hour before.

## Group size & cancellation (Settings tab)
- STANDARD_PLAYERS = 4 (normal price), EXTRA_PERCENT = 50 (each player beyond 4 pays +50% on any price), MAX_PLAYERS = 20.
- Players add friends (registered, by mobile) or guests (by name) while booking or later ("+ Add players"); the cost is shown before confirming; one person can pay for all.
- CANCEL_HOURS = 3: cancel/postpone allowed until 3 hours before (players are asked to tell 4–5 hours before). A paid amount becomes a make-up slot valid CREDIT_DAYS (30) days. A confirmed slot not cancelled and not played expires.
- FAQs (English + Telugu) are on the Rules tab and linked from the home screen.
