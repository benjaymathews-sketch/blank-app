# KESPA Swimming Meet App

The static `index.html` provides the Public, Admin, Starting Referee, Finishing Referee, Display, and Official panels. Google Apps Script stores entries and meet settings in Google Sheets, entry documents in Google Drive, and sends confirmation emails. Firebase Firestore synchronizes the timers and finish results.

## Configure and deploy

1. In `apps-script/Code.gs`, set `CONFIG.spreadsheetId` to the ID in the Google Sheets URL (`/spreadsheets/d/{ID}/edit`). Do not use the Apps Script deployment ID.
2. In Apps Script **Project Settings → Script Properties**, add `bulkAdminKey` with a long, private random value. Do not put the value in `Code.gs` or the source HTML. On first successful Admin sign-in, the app migrates it to a salted hash and removes the plaintext property.
   After deployment and Admin sign-in, the **Change Admin Password** card can set a replacement (minimum 16 characters). The replacement is stored as a salted hash in Apps Script Script Properties and is used for both Admin access and bulk imports; it is not written to the Sheet or HTML.
3. Admin password recovery sends a one-time code to `CONFIG.adminResetEmail` in `apps-script/Code.gs` (currently `benjaymathews@gmail.com`). The code expires after 30 minutes, and reset requests are limited to one email every 15 minutes. The current password is never sent.
4. In Apps Script, deploy the project as a Web App that executes as the owner. The Web App must be reachable by the public entry form; Admin actions are separately protected by the private key.
5. Approve the requested Google Sheets, Drive, and email permissions. Check that the account used to deploy can edit the target Sheet and create files in Drive.
6. Copy the deployed `/exec` URL into `ENTRY_SUBMIT_URL` in `index.html`, then redeploy the Apps Script Web App after every `Code.gs` change.
7. Publish the static site over HTTPS (or use localhost for development). The participant ID-card background is loaded from `templates/Participant-ID-Card-Background.png`.

The Apps Script creates the `Entries` and `Meet Operations` sheets and appends any new columns it needs. Admin meet settings (including the competition mode), uploaded meet-asset links, fees, event eligibility, schedule, heat assignments, age-proof decisions, relay results, championship reports, certificate-template layout, and voice preferences are saved in those sheets. Uploaded logos and certificate guides are stored in Drive and shared as link-view images; upload only artwork intended to be public.

## Entry privacy and age-proof review

- Participants can look up an entry with its Entry ID and original mobile number, edit the entry, and optionally replace uploaded images. The Entry ID remains unchanged.
- Age-proof OCR is attempted in the participant's browser. Extracted OCR text is not saved or sent to Apps Script. An OCR match is only a suggestion; Admin must approve the proof. Missing, unreadable, or mismatched proofs remain in the Admin review queue.
- Entry ID plus mobile number is the current participant login mechanism. Treat both as private; use HTTPS and restrict access to the Sheet and Drive folder.
- The Admin key is a shared secret for the Web App, not a substitute for Google account authentication or a full user-management system. Rotate it if it is exposed.
- If the Admin password is lost, use **Forgot password?** on the Admin panel to receive a one-time reset code at the configured Admin email. The Apps Script owner can also reset it manually by removing `adminCredential` and setting a new `bulkAdminKey` Script Property.

## Panels and operations

- Choose either a School/College competition or a Club-only competition in Admin meet details. The public form, bulk import, and Apps Script backend enforce the selected mode; Club entries cannot be mixed into School/College meets.
- When starting a later competition period, withdraw the previous meet's active entries before changing its competition mode, name, or dates. Each saved meet gets a separate result ID so past Firebase times do not affect the new meet's points.
- The Admin event schedule includes event number, event name, group, gender, Day 1/Day 2, date, Morning/Evening session, heat/final, and start time. Admin can download an Excel template or CSV, upload the completed `.xlsx` / `.csv`, review it, and save it.
- Closing entries generates heats from the saved event order and active roster. Track assignments are randomized and saved with the heats, so reprints stay consistent until heats are regenerated. Admin and Official can print all heats or filter by day, date, and session. Six-track meets print up to three heats per page; eight-track meets print up to two. Heat sheets use A4 portrait with the uploaded logo, separate venue/address lines, day/date/session, event details, a left-aligned heat number, and wider Name/School columns. Empty scheduled events are included, separate events start on new pages, and heat sheets include Chief Referee / Referee signature spaces.
- Starting and finishing panels use Firebase timers. The Display can show every recorded lane in an active heat sorted by time, then show a selected event's complete result after every participant has a valid time. Relay finals show the saved placing, all four swimmer names, organization, and time.
- After events are complete, Admin can close events to calculate championship points. Individual event places award 5, 3, 2, 1 points; relay places award 20, 12, 8, 4. Event ties share place points and the following place is skipped.
- Admin can upload a pre-printed certificate scan as an alignment guide, drag the dynamic result values into place, and save the shared layout for Admin and Official. `CERT PRINT` uses A4 portrait and prints only the dynamic values (not the uploaded guide), ready for pre-printed paper. Individual certificates use the top three places (including ties). Relay results have four swimmer-name fields and a timing field for each placing organization; the top three relay teams receive four certificates each.
- The Admin `Print Models` area shows sample heat-list and champions layouts. Final prints use the saved meet data, heat assignments, and results.
- Individual champions are calculated separately for each of the eight age groups and College, for Boys and Girls (18 categories); ties list every champion. Overall points combine individual and relay points. School/College meets report School and College standings separately; Club-only meets report Club standings only. A Club champion and runner-up are never combined with School/College results.
