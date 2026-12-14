/**
 * Mbale Media Uganda — Google Sheets + private Google Drive song intake.
 *
 * After updating this file in Apps Script:
 * Deploy > Manage deployments > Edit (pencil) > New version > Deploy.
 * Execute as: Me | Who has access: Anyone
 *
 * The first successful song upload creates a private Drive folder named
 * "Mbale Media Uganda - Song Submissions" in the script owner's Drive.
 */
const SPREADSHEET_ID = '18FApamYFcRXL1mecDJG_8tGF4zRv4OhjZnmlrVMDHQA';
const DRIVE_FOLDER_NAME = 'Mbale Media Uganda - Song Submissions';
const MAX_AUDIO_BYTES = 8 * 1024 * 1024;
const MAX_COVER_BYTES = 3 * 1024 * 1024;

function doPost(e) {
  try {
    const payload = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (payload.website) return json_({ ok: true, message: 'Received' });

    const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
    const action = String(payload.action || '').trim();

    if (action === 'artist') {
      const sheet = ss.getSheetByName('Artists');
      if (!sheet) throw new Error('Artists sheet is missing.');
      sheet.appendRow([
        new Date(),
        required_(payload.artistName, 'Artist name'),
        required_(payload.fullName, 'Full name'),
        required_(payload.phone, 'Phone'),
        required_(payload.email, 'Email'),
        required_(payload.district, 'District'),
        'Pending'
      ]);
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

      // Both files are saved in a private folder owned by the site administrator.
      const audioFile = saveUpload_(payload.audio, 'audio', MAX_AUDIO_BYTES);
      const coverFile = saveUpload_(payload.cover, 'cover', MAX_COVER_BYTES);
      const details = [
        payload.description || '',
        'Artist full name: ' + fullName,
        'Phone: ' + phone,
        'Email: ' + email,
        'District: ' + district,
        'MP3 file: ' + audioFile.getUrl(),
        'Cover artwork: ' + coverFile.getUrl()
      ].filter(Boolean).join('\n');

      sheet.appendRow([
        new Date(), artist, song, genre, language, releaseDate,
        payload.songLink || '', details, 'Pending'
      ]);
      return json_({ ok: true, message: 'Song and files received.' });
    }

    throw new Error('Unknown submission type.');
  } catch (err) {
    return json_({ ok: false, message: String(err.message || err) });
  }
}

function saveUpload_(fileData, kind, maxBytes) {
  if (!fileData || !fileData.data || !fileData.name || !fileData.mimeType) {
    throw new Error('Please attach both the MP3 track and cover artwork.');
  }
  const allowed = kind === 'audio'
    ? ['audio/mpeg', 'audio/mp3']
    : ['image/jpeg', 'image/png', 'image/webp'];
  if (allowed.indexOf(String(fileData.mimeType).toLowerCase()) === -1) {
    throw new Error(kind === 'audio'
      ? 'The track must be an MP3 file.'
      : 'Cover artwork must be JPG, PNG or WEBP.');
  }

  const encoded = String(fileData.data).replace(/^data:[^,]*;base64,/, '');
  if (!encoded || encoded.length > Math.ceil(maxBytes * 4 / 3) + 8) {
    throw new Error(kind === 'audio'
      ? 'MP3 is too large. Maximum size is 8 MB.'
      : 'Cover image is too large. Maximum size is 3 MB.');
  }
  const bytes = Utilities.base64Decode(encoded);
  if (bytes.length > maxBytes) throw new Error('File is larger than the allowed size.');

  const folder = getUploadFolder_();
  const safeName = String(fileData.name).replace(/[^a-zA-Z0-9._-]/g, '_').slice(0, 100);
  const blob = Utilities.newBlob(bytes, fileData.mimeType, Date.now() + '_' + safeName);
  return folder.createFile(blob);
}

function getUploadFolder_() {
  const props = PropertiesService.getScriptProperties();
  const savedId = props.getProperty('UPLOAD_FOLDER_ID');
  if (savedId) {
    try { return DriveApp.getFolderById(savedId); } catch (ignored) {}
  }
  const folder = DriveApp.createFolder(DRIVE_FOLDER_NAME);
  props.setProperty('UPLOAD_FOLDER_ID', folder.getId());
  return folder;
}

function required_(value, label) {
  const text = String(value == null ? '' : value).trim();
  if (!text) throw new Error(label + ' is required.');
  return text;
}

function json_(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}
