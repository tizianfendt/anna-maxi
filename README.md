# Anna & Maxi — Einladung & RSVP

Mobile-first invitation for the Standesamt-Afterparty on 02.07.2027 (LIKKA, Landsberg am Lech).
Answers go into a Google Sheet that Anna & Maxi can open any time.

```
index.html                    the invite (text, styles, logic in one file)
media/                        photos (kiss, walk, ring, dog, hands)
google-apps-script/Code.gs    writes answers into the Sheet
```

## Flow

3D envelope with an "A&M" wax seal (tilts with the pointer / Android phone tilt) → tap: seal breaks,
flap flips open, card slides out (a second tap skips) → invite: names + photo strip, invitation text,
date with Beginn/Ende and "add to calendar" (.ics + Google), countdown, location (Maps), polaroids,
dresscode, hotel, RSVP (name, yes/no, per person Alles / Vegetarisch / Vegan, allergies, message),
closing. A floating "Zu- oder absagen" button appears while scrolling. `…/#rsvp` skips the envelope.

## Edit

`CONFIG` at the top of the `<script>` in `index.html`: names, date, end time, venue, hotel,
RSVP deadline, max people per answer, `endpoint`. Texts are in the HTML. Swap photos in `media/`
(keep the file names).

## Connect the Google Sheet (≈5 min)

1. Create a Google Sheet, ideally from Maxi's or Anna's account (else share it with them as Editor).
2. **Extensions → Apps Script**, paste `google-apps-script/Code.gs`.
3. Run **`setup`** once and approve (*Advanced → Go to … (unsafe)*, it's your own script).
   Creates **RSVPs** (one row per person) and **Summary** (live counts + guest list).
4. **Deploy → New deployment → Web app**: Execute as *Me*, access *Anyone*. Copy the URL into
   `CONFIG.endpoint`.
5. Optional: `NOTIFY_EMAILS` in the script → email per RSVP (then deploy a new version).

Until `endpoint` is set the page runs in demo mode and says so under the form.
If someone answers twice, the older answer is marked *Replaced*.

## Put it online

Upload the folder (index.html + media/) to Netlify Drop (<https://app.netlify.com/drop>) or GitHub
Pages. Then set `og:image` in the `<head>` to the absolute photo URL
(e.g. `https://…/media/kiss.jpg`) so WhatsApp shows a preview image.

## Test before sending

One "yes" with two people, one "no", check the Sheet, delete the test rows.
