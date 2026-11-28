# Registration: Google Form + UPI QR

`Code.gs` builds and runs the registration form. It needs the organisers' Google account and a UPI ID that receives the ₹50.

## How it works

1. A player opens the form, scans the UPI QR code (₹50 is already filled in), pays, and submits their name, email, phone, eFootball ID and **UPI transaction ID (UTR)**.
2. The response appears in the Google Sheet with **Status = Pending**. Repeats of the same UTR, phone number or eFootball ID are marked **Duplicate - check**. No email is sent yet.
3. An organiser opens the UPI app, finds a ₹50 payment with that UTR, and sets the row's Status to **Verified**.
4. The script gives the player the next place (1–8), a lobby and a match time, and emails the confirmation with the tournament structure and rules.
5. When place 8 is verified, the form closes automatically and all 8 players get the **all-teams email** (Bcc, showing only names and eFootball IDs).

**An entry counts only when it is Verified.** Setting a row to **Rejected** emails the player that the payment couldn't be found. Verifying a 9th player marks them **Full - refund needed** and tells them a refund is coming; you send the refund yourself from the UPI app.

## One-time setup

The script must be **attached to the registrations Google Sheet**. Google only lets a script attached to a Sheet add the Fight Club menu.

**Option A: automatic (clasp).** Claude creates the Sheet and uploads the script. You only:
1. Turn on the Apps Script API at <https://script.google.com/home/usersettings> while signed in as **fc.Fight.Club.eFootball@gmail.com**.
2. Sign in when `clasp login` opens the browser.
3. Open the new "Fight Club — Registrations" Sheet and choose **Fight Club → Set up registration form**. Then click **Continue → choose the account → Advanced → Go to … (unsafe) → Allow**, and run the menu item again if it asks.

**Option B: by hand**
1. Sign in to Google as **fc.Fight.Club.eFootball@gmail.com** and create a new Google Sheet named "Fight Club — Registrations".
2. Choose **Extensions → Apps Script**, delete the starter code, paste all of `Code.gs` and save.
3. Optional: in **Project Settings**, tick "Show appsscript.json" and paste in `appsscript.json`.
4. Reload the Sheet and choose **Fight Club → Set up registration form**, then allow the permissions.

Either way, a pop-up then shows:
- the **form link** to share: paste it into `registrationUrl` in `site/assets/main.js`
- the **form editor link**

Reload the Sheet to see the full Fight Club menu.

Then **test it:** submit the form yourself with a real ₹50 payment, set the row to Verified, and check the email arrives. Clear the test with **Fight Club → Start new week**.

The QR code is built into the script (`apps-script/upi-qr.png`, scan-tested). If the form ever shows a broken QR, use **Fight Club → Refresh QR code in form**. If the UPI ID or fee changes, the QR must be regenerated.

The "unsafe" warning appears because this is your own unpublished script.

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
