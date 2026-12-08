# Choeng Doi Till

Mobile web point of sale for the Choeng Doi visitor centre. Runs on iPhone (Safari) and Android (Chrome), installed to the home screen.

## Files
- `index.html`, `sw.js`, `manifest.webmanifest`, `icon.png`: the till itself (served by GitHub Pages).
- `backend/Code.gs`: the Google Apps Script that lives in the sales Google Sheet. It saves each sale, emails receipts, saves QR transfer photos to Drive and posts every sale to the Pumble accounting channel.

## Settings that are not in this repository
Set these in Apps Script > Project Settings > Script Properties: `PASSCODE` and `PUMBLE_WEBHOOK`. The web app URL and passcode are typed into the till under Setup on each phone.

## Install on a phone
iPhone: Safari > Share > Add to Home Screen. Android: Chrome menu > Install app.

## Limits
- Staff confirm that QR, transfer and card payments have arrived.
- The till receipt is not a Thai tax invoice.
- Saved table bills stay on the phone that created them.
- Email receipts are subject to Google's daily sending limit.
