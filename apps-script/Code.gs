/**
 * İÜ Bilişim Kulübü - Siber Yılbaşı Ağacı (Gün 4 & 5 Bilet/Kupon Sunucusu)
 *
 * Kurulum:
 * 1. Google Drive'da yeni bir Google E-Tablo (Google Sheets) oluşturun.
 * 2. Menüden: Uzantılar -> Apps Script yolunu izleyin.
 * 3. Açılan editördeki varsayılan kodu silip bu dosyanın tamamını yapıştırın ve kaydedin.
 * 4. Sağ üstten: Dağıt -> Yeni dağıtım -> Tür: Web uygulaması seçin.
 *    - Açıklama: "Siber Yılbaşı Bilet API"
 *    - Yürütme biçimi: "Ben" (Me)
 *    - Erişimi olanlar: "Herkes" (Anyone)
 * 5. Dağıt deyip izinleri onaylayın ve verilen Web Uygulaması URL'sini kopyalayın.
 * 6. index.html dosyasının en üstündeki GAS_URL değişkenine bu URL'yi yapıştırın.
 */

const SHEET_NAME = 'Biletler';
const TZ = 'Europe/Istanbul';

// Sunucu saatiyle her günün açılış tarihi (YYYY-AA-GG)
const UNLOCK_DATES = {
  4: '2026-12-30', // Gün 4: Film Gecesi Ek Mısır Hakkı
  5: '2026-12-31'  // Gün 5: Python 101 Atölyesi Giriş Bileti
};

// Sadece kurulum testi yaparken true yapabilirsiniz; yayına almadan önce MUTLAKA false yapın!
const TEST_BYPASS_DATE = false;

function doGet() {
  return jsonOut({
    ok: true,
    service: 'İÜ Bilişim Kulübü - Siber Yılbaşı Bilet API',
    serverDate: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss')
  });
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) {
    return jsonOut({ ok: false, message: 'Sunucu şu an yoğun, lütfen birkaç saniye sonra tekrar dene.' });
  }

  try {
    const raw = (e && e.postData && e.postData.contents) ? e.postData.contents : '{}';
    const body = JSON.parse(raw);

    const day = Number(body.day);
    const name = String(body.name || '').trim().replace(/\s+/g, ' ');
    const studentId = String(body.studentId || '').replace(/\s+/g, '');

    if (!UNLOCK_DATES[day]) {
      return jsonOut({ ok: false, message: 'Geçersiz hediye günü.' });
    }
    if (name.length < 3 || !/\s/.test(name) || name.length > 50) {
      return jsonOut({ ok: false, message: 'Lütfen geçerli bir Ad ve Soyad gir.' });
    }
    if (!/^\d{6,15}$/.test(studentId)) {
      return jsonOut({ ok: false, message: 'Lütfen sadece rakamlardan oluşan geçerli bir Öğrenci No gir.' });
    }

    // Sunucu tarafında tarih kilidi kontrolü (kullanıcı saatiyle oynasa bile aşılamaz)
    const todayStr = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
    if (!TEST_BYPASS_DATE && todayStr < UNLOCK_DATES[day]) {
      const trDate = day === 4 ? '30 Aralık 2026' : '31 Aralık 2026';
      return jsonOut({
        ok: false,
        message: `Sunucu kilidi: ${day}. gün hediyesi ${trDate} tarihinde açılır.`
      });
    }

    const sheet = getOrCreateSheet_();
    const rows = sheet.getDataRange().getValues();
    const usedCodes = new Set();

    // Başlık satırını atla (i = 1'den başla)
    for (let i = 1; i < rows.length; i++) {
      const rowDay = Number(rows[i][1]);
      const rowName = String(rows[i][2] || '').trim();
      const rowSid = String(rows[i][3] || '').trim();
      const rowCode = String(rows[i][4] || '').trim();

      if (rowCode) usedCodes.add(rowCode);

      if (rowDay === day && rowSid === studentId) {
        return jsonOut({
          ok: true,
          alreadyIssued: true,
          day: day,
          name: rowName || name,
          studentId: studentId,
          code: rowCode
        });
      }
    }

    const prefix = day === 4 ? 'MSR-' : 'PY-';
    let code = '';
    do {
      code = prefix + randomCode_(6);
    } while (usedCodes.has(code));

    const timestamp = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm:ss');
    const nextRow = sheet.getLastRow() + 1;

    // Öğrenci No başında sıfır varsa kaybolmaması için metin formatı uygula
    sheet.getRange(nextRow, 4).setNumberFormat('@');
    sheet.getRange(nextRow, 1, 1, 6).setValues([[
      timestamp,
      day,
      name,
      studentId,
      code,
      'Aktif'
    ]]);

    return jsonOut({
      ok: true,
      alreadyIssued: false,
      day: day,
      name: name,
      studentId: studentId,
      code: code
    });
  } catch (err) {
    return jsonOut({
      ok: false,
      message: 'İstek işlenirken hata oluştu: ' + (err && err.message ? err.message : String(err))
    });
  } finally {
    lock.releaseLock();
  }
}

function getOrCreateSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(SHEET_NAME);
    sheet.appendRow(['Tarih', 'Gün', 'Ad Soyad', 'Öğrenci No', 'Bilet Kodu', 'Durum']);
    sheet.getRange(1, 1, 1, 6).setFontWeight('bold');
    sheet.setFrozenRows(1);
  }
  return sheet;
}

function randomCode_(len) {
  const alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';
  const bytes = Utilities.getUuid().replace(/-/g, '');
  let out = '';
  for (let i = 0; i < len; i++) {
    const idx = parseInt(bytes.substr(i * 2, 2), 16) % alphabet.length;
    out += alphabet.charAt(idx);
  }
  return out;
}

function jsonOut(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
