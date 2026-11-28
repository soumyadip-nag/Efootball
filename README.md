# Fight Club — eFootball Tournaments

Website for Fight Club, a weekly 8-player eFootball tournament (every Saturday, 4:00 PM IST, ₹50 entry, lobby format).

## Phase 1 setup

- **`site/`** — static website (no build step): home, rules, terms, refund, privacy and contact pages. These pages are also what Razorpay reviews before activating the account.
- **Registration & payment** — a Razorpay Payment Page (form + payment in one, fixed ₹50). When it exists, paste its URL into `registrationUrl` in [`site/assets/main.js`](site/assets/main.js) and every Register button goes live.
- **Coming next** — a Google Apps Script that picks up successful payments, records players in a Google Sheet, assigns lobbies and sends the confirmation and fixture emails from fc.Fight.Club.eFootball@gmail.com.

## Preview locally

Open `site/index.html` in a browser, or serve the folder:

```
npx serve site
```

## Hosting

Not decided yet. Any static host works (Vercel, Netlify, GitHub Pages) with `site/` as the root folder.

## Notes

- Theme: "matchday poster" — pitch green, white chalk lines, scoreboard yellow. Colours and fonts are variables at the top of [`site/assets/styles.css`](site/assets/styles.css).
- `site/assets/logo.svg` is a placeholder logo until the real one is designed.
