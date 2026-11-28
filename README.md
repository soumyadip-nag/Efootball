# Fight Club — eFootball Tournaments

Website for Fight Club, a weekly 8-player eFootball tournament (every Saturday, 4:00 PM IST, ₹50 entry, lobby format).

## Phase 1 setup

- **`site/`**: static website with no build step. It has the home, rules, terms, refund, privacy and contact pages.
- **`apps-script/`**: registration. A Google Form with a ₹50 UPI QR code, linked to a Google Sheet. An entry counts only after an organiser marks the payment **Verified**. The script then assigns the lobby and sends the confirmation and all-teams emails. See [`apps-script/README.md`](apps-script/README.md).
- Once the form exists, paste its link into `registrationUrl` in [`site/assets/main.js`](site/assets/main.js) and every Register button goes live.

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
