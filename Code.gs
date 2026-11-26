/**
 * Amigo Secreto — backend en Google Sheets
 *
 * 1. Crea una hoja nueva en https://sheets.new y pon su ID en SHEET_ID.
 * 2. Crea un proyecto en https://script.new, borra lo que haya y pega TODO este archivo.
 * 3. Guarda (icono de disquete).
 * 4. Botón azul "Implementar" → "Nueva implementación" → engranaje → "Aplicación web".
 *      Ejecutar como: Yo
 *      Quién tiene acceso: Cualquier persona
 *    → Implementar → Autorizar acceso (elige tu cuenta → Configuración avanzada → Ir a ... → Permitir).
 * 5. Copia la "URL de la aplicación web" (termina en /exec) y pégala en index.html (SCRIPT_URL).
 */

const SHEET_ID = '1vPdfvceMr4G5j28COwMUdWagRq8cAKUS51cT1nA8aQs';
const SHEET_NAME = 'wishlist';
const HEADERS = ['id', 'nombre', 'opciones', 'img1', 'img2', 'img3', 'actualizado'];
const MAX_CELL = 49000; // límite de Google Sheets: 50.000 caracteres por celda

function getSheet_() {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  let sh = ss.getSheetByName(SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(SHEET_NAME);
    sh.appendRow(HEADERS);
    sh.setFrozenRows(1);
  }
  return sh;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

function readAll_() {
  const sh = getSheet_();
  const values = sh.getDataRange().getValues();
  const out = [];
  for (let i = 1; i < values.length; i++) {
    const r = values[i];
    if (!r[0]) continue;
    let opciones = [];
    try { opciones = JSON.parse(r[2] || '[]'); } catch (e) {}
    opciones = opciones.map((o, k) => Object.assign({}, o, { img: r[3 + k] || o.imgUrl || '' }));
    out.push({ id: String(r[0]), nombre: String(r[1]), opciones: opciones, actualizado: r[6] });
  }
  out.sort((a, b) => a.nombre.localeCompare(b.nombre, 'es'));
  return out;
}

function doGet() {
  return json_({ ok: true, personas: readAll_() });
}

function clean_(s, max) {
  return String(s || '').trim().slice(0, max);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const body = JSON.parse(e.postData.contents);
    const id = clean_(body.id, 64);
    const nombre = clean_(body.nombre, 60);
    if (!id || !nombre) return json_({ ok: false, error: 'Falta el nombre.' });

    const items = (body.opciones || []).slice(0, 3);
    const opciones = [];
    const imgs = ['', '', ''];
    items.forEach((o, k) => {
      const titulo = clean_(o.titulo, 120);
      if (!titulo) return;
      let img = String(o.img || '');
      let imgUrl = '';
      if (img.indexOf('data:image/') === 0) {
        if (img.length > MAX_CELL) img = '';
      } else if (/^https?:\/\//i.test(img)) {
        imgUrl = clean_(img, 1000);
        img = '';
      } else {
        img = '';
      }
      const idx = opciones.length;
      opciones.push({ titulo: titulo, link: clean_(o.link, 1000), nota: clean_(o.nota, 300), imgUrl: imgUrl });
      imgs[idx] = img;
    });
    if (!opciones.length) return json_({ ok: false, error: 'Agrega al menos una opción.' });

    const sh = getSheet_();
    const ids = sh.getRange(1, 1, sh.getLastRow(), 1).getValues().map(r => String(r[0]));
    const row = [id, nombre, JSON.stringify(opciones), imgs[0], imgs[1], imgs[2], new Date()];
    const found = ids.indexOf(id);
    if (found > 0) {
      sh.getRange(found + 1, 1, 1, row.length).setValues([row]);
    } else {
      sh.appendRow(row);
    }
    return json_({ ok: true, personas: readAll_() });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}
