/**
 * uz-alifbo-office — Google Docs & Google Sheets Apps Script
 * O'RQ-1184 (21.10.2026) — 2027-yil 22-apreldan kuchga kiradi
 *
 * O'rnatish:
 * 1. Google Docs yoki Sheets -> Extensions (Kengaytmalar) -> Apps Script
 * 2. Ushbu kodni to'liq joylab, Save bosing
 * 3. Sahifani yangilang — tepada "O‘zbek alifbosi" menyusi chiqadi
 */

function onOpen() {
  const ui = getHostUi_();
  if (!ui) return;
  ui.createMenu('O‘zbek alifbosi')
    .addItem('Eski → Yangi (Ö, Ğ, Ş, Ç)', 'convertToNewAlphabet')
    .addItem('Yangi → Eski (Oʻ, Gʻ, Sh, Ch)', 'convertToOldAlphabet')
    .addToUi();
}

function convertToNewAlphabet() {
  runHostConversion_(true);
}

function convertToOldAlphabet() {
  runHostConversion_(false);
}

function runHostConversion_(toNew) {
  const ui = getHostUi_();
  if (isSheets_()) {
    const count = convertActiveSheet_(toNew);
    ui.alert('uz-alifbo-office', `${count} ta matn katagi o‘zgartirildi (formulalarga tegilmadi).`, ui.ButtonSet.OK);
  } else if (isDocs_()) {
    convertActiveDoc_(toNew);
    ui.alert('uz-alifbo-office', 'Hujjat muvaffaqiyatli o‘zgartirildi.', ui.ButtonSet.OK);
  }
}

/** Asosiy konvertor: Eski -> Yangi (URL va email manzillarini himoyalaydi) */
function eskiToYangi_(text) {
  if (!text) return text;
  const protectedTokens = [];
  let res = String(text).replace(/(https?:\/\/[^\s]+|www\.[^\s]+|[\w.+-]+@[\w-]+\.[\w.-]+)/gi, (m) => {
    const key = `\u0000${protectedTokens.length}\u0000`;
    protectedTokens.push(m);
    return key;
  });

  // Hamma apostrof turlari: ', ‘, ’, ʻ, ʼ, `, ′
  const ap = "['‘’ʻʼ`′]";
  res = res
    .replace(new RegExp(`O${ap}`, 'g'), 'Ö')
    .replace(new RegExp(`o${ap}`, 'g'), 'ö')
    .replace(new RegExp(`G${ap}`, 'g'), 'Ğ')
    .replace(new RegExp(`g${ap}`, 'g'), 'ğ')
    .replace(/SH/g, 'Ş')
    .replace(/Sh/g, 'Ş')
    .replace(/sh/g, 'ş')
    .replace(/CH/g, 'Ç')
    .replace(/Ch/g, 'Ç')
    .replace(/ch/g, 'ç');

  return res.replace(/\u0000(\d+)\u0000/g, (_, idx) => protectedTokens[Number(idx)]);
}

/** Asosiy konvertor: Yangi -> Eski (registrni aqlli saqlaydi) */
function yangiToEski_(text) {
  if (!text) return text;
  const isUpper = (ch) => ch && ch === ch.toUpperCase() && ch !== ch.toLowerCase();

  let res = String(text)
    .replace(/Ö/g, 'Oʻ')
    .replace(/ö/g, 'oʻ')
    .replace(/Ğ/g, 'Gʻ')
    .replace(/ğ/g, 'gʻ')
    .replace(/ş/g, 'sh')
    .replace(/ç/g, 'ch');

  let out = '';
  for (let i = 0; i < res.length; i++) {
    const ch = res[i];
    if (ch === 'Ş' || ch === 'Ç') {
      const prev = i > 0 ? res[i - 1] : '';
      const next = i < res.length - 1 ? res[i + 1] : '';
      const allCaps = isUpper(next) || isUpper(prev);
      out += ch === 'Ş' ? (allCaps ? 'SH' : 'Sh') : (allCaps ? 'CH' : 'Ch');
    } else {
      out += ch;
    }
  }
  return out;
}

/** Google Sheets — formulalarni saqlagan holda faqat belgilangan kataklarni o'giradi */
function convertActiveSheet_(toNew) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();
  const range = sheet.getActiveRange() || sheet.getDataRange();
  const values = range.getValues();
  const formulas = range.getFormulas();
  let changed = 0;

  for (let r = 0; r < values.length; r++) {
    for (let c = 0; c < values[r].length; c++) {
      if (formulas[r][c]) continue; // Formulaga tegmaymiz
      if (typeof values[r][c] === 'string' && values[r][c].length > 0) {
        const updated = toNew ? eskiToYangi_(values[r][c]) : yangiToEski_(values[r][c]);
        if (updated !== values[r][c]) {
          values[r][c] = updated;
          changed++;
        }
      }
    }
  }
  if (changed > 0) range.setValues(values);
  return changed;
}

/** Google Docs — butun hujjatdagi (sarlavha, jadval, pastki qism) matnlarni o'giradi */
function convertActiveDoc_(toNew) {
  const doc = DocumentApp.getActiveDocument();
  const containers = [doc.getBody()];
  if (doc.getHeader()) containers.push(doc.getHeader());
  if (doc.getFooter()) containers.push(doc.getFooter());

  containers.forEach((container) => walkDocElement_(container, toNew));
}

function walkDocElement_(el, toNew) {
  if (!el) return;
  const type = el.getType();
  if (type === DocumentApp.ElementType.TEXT) {
    const textEl = el.asText();
    const raw = textEl.getText();
    const updated = toNew ? eskiToYangi_(raw) : yangiToEski_(raw);
    if (updated !== raw) {
      // Har bir o'zgarishni formatlashni buzmasdan almashtirish uchun regex replace
      applyDocTextReplacements_(textEl, toNew);
    }
    return;
  }
  if (typeof el.getNumChildren === 'function') {
    for (let i = 0; i < el.getNumChildren(); i++) {
      walkDocElement_(el.getChild(i), toNew);
    }
  }
}

function applyDocTextReplacements_(textEl, toNew) {
  if (toNew) {
    textEl.replaceText("O['‘’ʻʼ`′]", 'Ö');
    textEl.replaceText("o['‘’ʻʼ`′]", 'ö');
    textEl.replaceText("G['‘’ʻʼ`′]", 'Ğ');
    textEl.replaceText("g['‘’ʻʼ`′]", 'ğ');
    textEl.replaceText('SH|Sh', 'Ş');
    textEl.replaceText('sh', 'ş');
    textEl.replaceText('CH|Ch', 'Ç');
    textEl.replaceText('ch', 'ç');
  } else {
    textEl.replaceText('Ö', 'Oʻ');
    textEl.replaceText('ö', 'oʻ');
    textEl.replaceText('Ğ', 'Gʻ');
    textEl.replaceText('ğ', 'gʻ');
    textEl.replaceText('Ş', 'Sh');
    textEl.replaceText('ş', 'sh');
    textEl.replaceText('Ç', 'Ch');
    textEl.replaceText('ç', 'ch');
  }
}

function isSheets_() {
  try { return !!SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { return false; }
}

function isDocs_() {
  try { return !!DocumentApp.getActiveDocument(); } catch (e) { return false; }
}

function getHostUi_() {
  try { if (isSheets_()) return SpreadsheetApp.getUi(); } catch (e) {}
  try { if (isDocs_()) return DocumentApp.getUi(); } catch (e) {}
  return null;
}
