const SHEET_NAME = 'İhtiyaçlar';

function doGet() {
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const data = sheet.getDataRange().getValues();
    if (data.length <= 1) return jsonResponse({ ok: true, items: [] });
    const items = [];
    for (let i = data.length - 1; i >= 1; i--) {
      const r = data[i];
      if (!r[1]) continue;
      items.push({
        tarih: String(r[0] || ''),
        ihtiyac: String(r[1] || ''),
        ekip: String(r[2] || ''),
        onem: String(r[3] || ''),
        aciklama: String(r[4] || ''),
        link: String(r[5] || ''),
        kisi: String(r[6] || ''),
        durum: String(r[7] || 'Bekliyor')
      });
    }
    return jsonResponse({ ok: true, items });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function doPost(e) {
  try {
    const b = JSON.parse(e.postData.contents);
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(SHEET_NAME) || ss.getSheets()[0];
    const today = Utilities.formatDate(new Date(), 'Europe/Istanbul', 'dd.MM.yyyy');
    sheet.appendRow([
      today,
      (b.ihtiyac || '').trim(),
      (b.ekip || 'Genel Atölye').trim(),
      (b.onem || 'Orta').trim(),
      (b.aciklama || '').trim(),
      (b.link || '').trim(),
      (b.kisi || '').trim(),
      'Bekliyor'
    ]);
    return jsonResponse({ ok: true, message: 'İhtiyaç kaydedildi!' });
  } catch (err) {
    return jsonResponse({ ok: false, error: err.message });
  }
}

function jsonResponse(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
