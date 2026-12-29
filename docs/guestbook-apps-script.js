/**
 * Kenosha Streetcar Society — Free Live QR Guestbook Backend (Google Apps Script)
 * Cost: $0/month forever | Moderation: Just delete a row or set Approved = NO
 *
 * SETUP (takes ~2 minutes):
 * 1. Create a new Google Sheet (e.g. "Kenosha Streetcar Society - Global Guestbook").
 * 2. In the menu bar, click: Extensions → Apps Script.
 * 3. Delete any starter code and paste this entire file in. Click Save (disk icon).
 * 4. Click: Deploy → New deployment → Type: Web app.
 *      - Description: "KSS Global Guestbook v1"
 *      - Execute as: Me
 *      - Who has access: Anyone
 * 5. Click Deploy → Authorize access → copy the Web App URL (ends in /exec).
 * 6. Paste that URL into GUESTBOOK_API_URL in experience.html and push to GitHub!
 */

const SHEET_NAME = 'Pins';
const HEADERS = [
  'Timestamp',
  'Name',
  'Location',
  'City',
  'Region',
  'Country',
  'Lat',
  'Lng',
  'Car',
  'Approved'
];

function getPinsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.getSheets()[0];
    sheet.setName(SHEET_NAME);
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(HEADERS);
    sheet.setFrozenRows(1);
    sheet.getRange(1, 1, 1, HEADERS.length).setFontWeight('bold');
  }
  return sheet;
}

function jsonOutput_(payload) {
  return ContentService
    .createTextOutput(JSON.stringify(payload))
    .setMimeType(ContentService.MimeType.JSON);
}

function cleanText_(val, maxLen) {
  return String(val || '')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/[<>]/g, '')
    .trim()
    .slice(0, maxLen);
}

function doGet() {
  try {
    const sheet = getPinsSheet_();
    const values = sheet.getDataRange().getValues();
    if (values.length <= 1) {
      return jsonOutput_({ ok: true, pins: [] });
    }

    const pins = [];
    // Return up to the latest 1,000 approved pins
    for (let i = 1; i < values.length; i++) {
      const row = values[i];
      const approved = String(row[9] || 'YES').trim().toUpperCase();
      if (approved !== 'YES') continue;

      const lat = Number(row[6]);
      const lng = Number(row[7]);
      if (!isFinite(lat) || !isFinite(lng)) continue;

      pins.push({
        timestamp: row[0],
        name: String(row[1] || 'Guest'),
        location: String(row[2] || ''),
        city: String(row[3] || ''),
        region: String(row[4] || ''),
        country: String(row[5] || ''),
        lat: lat,
        lng: lng,
        car: String(row[8] || '')
      });
    }

    return jsonOutput_({ ok: true, count: pins.length, pins: pins.slice(-1000) });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  }
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const data = JSON.parse(raw);

    const name = cleanText_(data.name, 60);
    const location = cleanText_(data.location, 100);
    const city = cleanText_(data.city, 60);
    const region = cleanText_(data.region, 60);
    const country = cleanText_(data.country, 60);
    const car = cleanText_(data.car, 10).replace(/[^0-9]/g, '');
    const lat = Number(data.lat);
    const lng = Number(data.lng);

    if (!name || !location || !isFinite(lat) || !isFinite(lng) || Math.abs(lat) > 90 || Math.abs(lng) > 180) {
      return jsonOutput_({ ok: false, error: 'Invalid guestbook entry' });
    }

    const sheet = getPinsSheet_();
    sheet.appendRow([
      new Date().toISOString(),
      name,
      location,
      city,
      region,
      country,
      lat,
      lng,
      car,
      'YES'
    ]);

    return jsonOutput_({ ok: true });
  } catch (err) {
    return jsonOutput_({ ok: false, error: String(err) });
  } finally {
    try { lock.releaseLock(); } catch (_) {}
  }
}
