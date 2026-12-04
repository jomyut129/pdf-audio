// ตั้งค่าใน Project Settings > Script properties: APP_KEY (รหัสผ่านที่คุณตั้งเอง), BOTNOI_KEY (API key จาก voice.botnoi.ai/developer/api) — ไม่ต้องใช้ถ้าใช้เสียงในเครื่องอย่างเดียว
const P = PropertiesService.getScriptProperties();

function doGet() { return out({ ok: 1 }); }

function doPost(e) {
  try {
    const r = JSON.parse(e.postData.contents);
    if (!P.getProperty('APP_KEY') || r.key !== P.getProperty('APP_KEY')) return out({ error: 'รหัสผ่านไม่ถูกต้อง' });
    return out(H[r.a](r));
  } catch (err) { return out({ error: String(err.message || err) }); }
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function sheet() {
  let id = P.getProperty('SHEET');
  if (!id) {
    const s = SpreadsheetApp.create('PDF Audio DB');
    s.getSheets()[0].appendRow(['id', 'title', 'created', 'n', 'pos']);
    id = s.getId(); P.setProperty('SHEET', id);
  }
  return SpreadsheetApp.openById(id).getSheets()[0];
}

function folder() {
  let id = P.getProperty('FOLDER');
  if (!id) { id = DriveApp.createFolder('PDF Audio').getId(); P.setProperty('FOLDER', id); }
  return DriveApp.getFolderById(id);
}

const H = {
  list: () => ({
    docs: sheet().getDataRange().getValues().slice(1)
      .map(r => ({ id: r[0], title: r[1], created: r[2], n: r[3], pos: r[4] }))
  }),
  save: r => {
    const id = Utilities.getUuid().slice(0, 8);
    folder().createFile(id + '.json', JSON.stringify(r.chunks), 'application/json');
    sheet().appendRow([id, r.title, new Date(), r.chunks.length, 0]);
    return { id };
  },
  get: r => ({ chunks: JSON.parse(folder().getFilesByName(r.id + '.json').next().getBlob().getDataAsString()) }),
  pos: r => {
    const s = sheet(), i = s.getRange(1, 1, s.getLastRow(), 1).getValues().flat().indexOf(r.id);
    if (i > 0) s.getRange(i + 1, 5).setValue(r.pos);
    return { ok: 1 };
  },
  tts: r => {
    const name = r.id + '_' + r.i + '_' + r.h + '.mp3', f = folder().getFilesByName(name);
    if (f.hasNext()) return { audio: Utilities.base64Encode(f.next().getBlob().getBytes()) };
    const [ver, spk] = String(r.voice).split(':');
    const res = UrlFetchApp.fetch('https://api-voice.botnoi.ai/openapi/v1/' + (ver === 'b2' ? 'generate_audio_v2' : 'generate_audio'), {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true,
      headers: { 'botnoi-token': P.getProperty('BOTNOI_KEY') },
      payload: JSON.stringify({ text: r.text, speaker: spk, volume: 1, speed: 1, type_media: 'mp3', save_file: 'True', language: 'th' })
    });
    const j = JSON.parse(res.getContentText());
    if (!j.audio_url) throw new Error(String(j.detail || j.message || 'สร้างเสียงไม่สำเร็จ (' + res.getResponseCode() + ')'));
    const blob = UrlFetchApp.fetch(j.audio_url).getBlob().setName(name);
    folder().createFile(blob);
    return { audio: Utilities.base64Encode(blob.getBytes()) };
  }
};

// รันครั้งเดียวใน editor เพื่ออนุญาตสิทธิ์ (Sheets, Drive, เรียกบริการภายนอก)
function auth() { sheet(); folder(); UrlFetchApp.fetch('https://www.google.com'); }
