/**
 * Mbale Media Uganda — Google Sheets intake API
 *
 * Install: paste this file into https://script.google.com as Code.gs.
 * Deploy: Deploy > New deployment > Web app
 * Execute as: Me
 * Who has access: Anyone
 *
 * Website POST requests must use Content-Type: text/plain;charset=utf-8
 * and a JSON body. This endpoint only accepts public submissions; it does
 * not expose spreadsheet reads or admin actions.
 */

const SPREADSHEET_ID = '18FApamYFcRXL1mecDJG_8tGF4zRv4OhjZnmlrVMDHQA';

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');

    // Basic honeypot: silently accept bot submissions without storing them.
    if (payload.website) {
      return json_({ ok: true, message: 'Received' });
    }

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const action = String(payload.action || '').trim();

    if (action === 'artist') {
      const sheet = ss.getSheetByName('Artists');
      if (!sheet) throw new Error('Artists sheet is missing.');
      const artist = required_(payload.artistName, 'Artist name');
      const fullName = required_(payload.fullName, 'Full name');
      const phone = required_(payload.phone, 'Phone');
      const email = required_(payload.email, 'Email');
      const district = required_(payload.district, 'District');

      sheet.appendRow([new Date(), artist, fullName, phone, email, district, 'Pending']);
      return json_({ ok: true, message: 'Artist registration received.' });
    }

    if (action === 'song') {
      const sheet = ss.getSheetByName('Song Submissions');
      if (!sheet) throw new Error('Song Submissions sheet is missing.');
      const artist = required_(payload.artistName, 'Artist name');
      const fullName = required_(payload.fullName, 'Full name');
      const phone = required_(payload.phone, 'Phone');
      const email = required_(payload.email, 'Email');
      const district = required_(payload.district, 'District');
      const song = required_(payload.songTitle, 'Song title');
      const genre = required_(payload.genre, 'Genre');
      const language = required_(payload.language, 'Language');
      const releaseDate = required_(payload.releaseDate, 'Release date');

      // Keep the established nine-column sheet layout. Artist contact details
      // and district are included in the description for reviewer reference.
      const description = [
        payload.description || '',
        'Artist full name: ' + fullName,
        'Phone: ' + phone,
        'Email: ' + email,
        'District: ' + district
      ].filter(Boolean).join('\n');

      sheet.appendRow([
        new Date(), artist, song, genre, language, releaseDate,
        payload.songLink || '', description, 'Pending'
      ]);
      return json_({ ok: true, message: 'Song submission received.' });
    }

    throw new Error('Unknown submission type.');
  } catch (err) {
    return json_({ ok: false, message: String(err.message || err) });
  }
}

function required_(value, label) {
  const text = String(value == null ? '' : value).trim();
  if (!text) throw new Error(label + ' is required.');
  return text;
}

function json_(data) {
  return ContentService
    .createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
