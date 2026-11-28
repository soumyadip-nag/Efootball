# Registration: Google Form + UPI QR

`Code.gs` builds and runs the registration form. It needs the organisers' Google account and a UPI ID that receives the ₹50.

## How it works

1. A player opens the form, scans the UPI QR code (₹50 is already filled in), pays, and submits their name, email, phone, eFootball ID and **UPI transaction ID (UTR)**.
2. The response appears in the Google Sheet with **Status = Pending**. Repeats of the same UTR, phone number or eFootball ID are marked **Duplicate - check**. No email is sent yet.
3. An organiser opens the UPI app, finds a ₹50 payment with that UTR, and sets the row's Status to **Verified**.
4. The script gives the player the next place (1–8), a lobby and a match time, and emails the confirmation with the tournament structure and rules.
5. When place 8 is verified, the form closes automatically and all 8 players get the **all-teams email** (Bcc, showing only names and eFootball IDs).

**An entry counts only when it is Verified.** Setting a row to **Rejected** emails the player that the payment couldn't be found. Verifying a 9th player marks them **Full - refund needed** and tells them a refund is coming; you send the refund yourself from the UPI app.

## One-time setup (about 10 minutes)

1. Sign in to Google as **fc.Fight.Club.eFootball@gmail.com**. Emails are sent from whichever account runs the script.
2. Go to <https://script.google.com>, click **New project** and name it "Fight Club registration".
3. Delete the starter code, paste in all of `Code.gs` and save.
4. At the top, set `UPI_ID` (and `PAYEE_NAME` if needed). Optionally set `WEBSITE_URL` once the site is live.
5. In the function dropdown pick **`setup`** and click **Run**. Google asks for permissions: choose the account, then **Advanced → Go to Fight Club registration (unsafe) → Allow**. The "unsafe" warning appears because this is your own unpublished script.
6. Open **View → Logs** (Execution log). It shows:
   - the **form link** and a **short link**: share these and paste one into `registrationUrl` in `site/assets/main.js`
   - the **form editor link**
   - the **Google Sheet link**: bookmark it; this is where you verify payments
7. Open the Sheet once and reload it. A **Fight Club** menu appears.
8. **Test it:** submit the form yourself with a real ₹50 payment, set the row to Verified, and check the email arrives. Then use **Fight Club → Start new week** to clear the test.

If the QR image is missing from the form, the QR service couldn't be reached. Run `upiLink_` from the editor, make a QR code of that link, and add it to the form with **Add image**.

## Every week

| When | What to do |
|---|---|
| During the week | As registrations come in, check each UTR in the UPI app and set **Verified** or **Rejected**. |
| When full | Automatic: the form closes and the all-teams email is sent. |
| Not full by Friday night | **Fight Club → Close registrations**. If you go ahead with fewer players, use **Send all-teams email now**. |
| After Saturday | **Fight Club → Start new week**. Last week is copied to an "Archive …" tab, the list is cleared and the form reopens. |

## Checking payments

In the UPI app, open the payment history for the receiving UPI ID. For each Pending row check that:
- a payment with **the same 12-digit UTR** exists,
- the amount is **exactly ₹50**,
- the payer name roughly matches "Name or UPI ID you paid from".

A **business UPI account** (PhonePe Business, Paytm for Business or Google Pay for Business, all free) is recommended over a personal UPI ID:
- it sends a notification for every payment, which makes checking faster;
- the QR shows as a verified merchant;
- some UPI apps block or warn on fixed-amount QR codes for personal accounts.

## Limits

- Gmail on a free account can send about 100 emails a day. A full week uses roughly 10.
- Only an organiser can mark payments Verified. The script never reads your bank or UPI account.
