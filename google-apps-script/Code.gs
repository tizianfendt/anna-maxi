/**
 * Wedding RSVP → Google Sheet
 *
 * 1. Open your Google Sheet → Extensions → Apps Script, paste this file.
 * 2. Run `setup` once (approve the permissions prompt). It creates the
 *    "RSVPs" and "Summary" tabs.
 * 3. Deploy → New deployment → Web app
 *      Execute as: Me
 *      Who has access: Anyone
 *    Copy the web-app URL into CONFIG.endpoint in index.html.
 *
 * Each guest becomes one row, so counting meals is easy.
 * If the same person answers again, their older rows are marked "Ersetzt"
 * and only the newest ("Aktuell") answer counts in the Summary.
 * After changing this file: run `setup` again (updates headers + Summary), then
 * Deploy → Manage deployments → Edit → Version: New version → Deploy.
 */

const RSVP_SHEET = 'RSVPs';
const SUMMARY_SHEET = 'Summary';
const HEADERS = [
  'Eingegangen am', 'Status', 'Antwort von', 'Gast', 'Kommt',
  'Essen', 'Allergien', 'E-Mail', 'Nachricht', 'Sprache', 'Antwort-ID'
];
const CURRENT = 'Aktuell', REPLACED = 'Ersetzt', YES = 'Ja', NO = 'Nein';

// Optional: get an email for every new RSVP. Leave empty to turn off.
const NOTIFY_EMAILS = ''; // e.g. 'maxi@example.com, anna@example.com'

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const sheet = getRsvpSheet_();
    const party = clean_(data.partyName, 120);
    if (!party) return json_({ ok: false, error: 'missing name' });

    const attending = data.attending === 'Yes' ? YES : NO;
    const guests = (Array.isArray(data.guests) ? data.guests : []).slice(0, 8);
    const now = new Date();

    // Mark earlier answers from the same person as replaced.
    const last = sheet.getLastRow();
    if (last > 1) {
      const range = sheet.getRange(2, 2, last - 1, 2); // Status + Party columns
      const values = range.getValues();
      let changed = false;
      values.forEach(row => {
        if ((row[0] === CURRENT || row[0] === 'Current') && String(row[1]).trim().toLowerCase() === party.toLowerCase()) {
          row[0] = REPLACED; changed = true;
        }
      });
      if (changed) range.setValues(values);
    }

    const rows = (guests.length ? guests : [{ name: party, meal: '' }]).map((g, i) => [
      now, CURRENT, party, clean_(g.name, 120) || party, attending,
      attending === YES ? clean_(g.meal, 40) : '',
      i === 0 ? clean_(data.allergies, 500) : '',
      i === 0 ? clean_(data.email, 200) : '',
      i === 0 ? clean_(data.message, 2000) : '',
      clean_(data.language, 5),
      clean_(data.submissionId, 80)
    ]);
    sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, HEADERS.length).setValues(rows);

    if (NOTIFY_EMAILS) {
      const lines = rows.map(r => `• ${r[3]}${r[5] ? ' — ' + r[5] : ''}`).join('\n');
      MailApp.sendEmail(NOTIFY_EMAILS, `Antwort: ${party} — ${attending === YES ? 'kommt 🎉' : 'sagt ab'}`,
        `${party} hat geantwortet: ${attending}\n\n${lines}` +
        (data.allergies ? `\n\nAllergien: ${data.allergies}` : '') +
        (data.message ? `\n\nNachricht:\n${data.message}` : ''));
    }
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json_({ ok: true, service: 'wedding-rsvp' });
}

/** Run once from the editor to create both tabs. Safe to run again. */
function setup() {
  const ss = SpreadsheetApp.getActive();
  getRsvpSheet_();

  const s = ss.getSheetByName(SUMMARY_SHEET) || ss.insertSheet(SUMMARY_SHEET, 0);
  s.clear();
  const R = `${RSVP_SHEET}!`;
  const cur = `${R}B:B,"${CURRENT}"`;
  s.getRange('A1:B1').setValues([['Hochzeit – Antworten', 'live']]).setFontWeight('bold');
  s.getRange('A3:B10').setValues([
    ['Gäste, die kommen', `=COUNTIFS(${cur},${R}E:E,"${YES}")`],
    ['  Vegetarisch', `=COUNTIFS(${cur},${R}E:E,"${YES}",${R}F:F,"Vegetarisch")`],
    ['  Vegan', `=COUNTIFS(${cur},${R}E:E,"${YES}",${R}F:F,"Vegan")`],
    ['  Alles', `=COUNTIFS(${cur},${R}E:E,"${YES}",${R}F:F,"Alles")`],
    ['Absagen', `=COUNTIFS(${cur},${R}E:E,"${NO}")`],
    ['Antworten erhalten', `=IFERROR(COUNTUNIQUE(FILTER(${R}C2:C,${R}B2:B="${CURRENT}")),0)`],
    ['Mit Allergie-Hinweis', `=COUNTIFS(${cur},${R}G:G,"<>")`],
    ['Letzte Antwort', `=IFERROR(MAX(${R}A2:A),"")`]
  ]);
  s.getRange('B10').setNumberFormat('dd.mm.yyyy hh:mm');
  s.getRange('A3:A10').setFontWeight('bold');
  s.getRange('A12').setValue('Aktuelle Gästeliste').setFontWeight('bold');
  s.getRange('A13').setFormula(
    `=IFERROR(QUERY(${R}A1:K,"select D, E, F, G, C where B = '${CURRENT}' order by E asc, D",1),"Noch keine Antworten")`);
  s.setColumnWidth(1, 220);
  s.setColumnWidth(2, 140);
  s.setFrozenRows(1);
}

function getRsvpSheet_() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(RSVP_SHEET);
  if (!sh) sh = ss.insertSheet(RSVP_SHEET);
  // (re)write the header row every time, so running setup again updates existing sheets
  sh.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold').setBackground('#f3ece2');
  sh.setFrozenRows(1);
  sh.getRange('A:A').setNumberFormat('dd.mm.yyyy hh:mm');
  return sh;
}

// Strips leading = + - @ so guest input can never become a spreadsheet formula.
function clean_(v, max) {
  return String(v == null ? '' : v).trim().slice(0, max).replace(/^[=+\-@]+/, '');
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
