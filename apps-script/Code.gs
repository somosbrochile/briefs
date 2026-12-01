/**
 * Somos Bro · Receptor de briefs
 * Guarda cada respuesta en una pestaña por cliente y avisa por correo.
 * Sirve para todos los briefs: cada HTML manda su propio "cliente".
 */
const AVISO_A = 'contacto@somosbro.cl';
const SHEET_ID = '1CEUkgfc24RrIF5KK9g6bEoYxZuqv49QoZfhwFczKhQ8'; // Planilla "Briefs Somos Bro"

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const data = JSON.parse(e.postData.contents);
    const cliente = String(data.cliente || 'Sin cliente').slice(0, 60);
    const r = data.respuestas || {};
    const campos = Object.keys(r);

    const ss = SpreadsheetApp.openById(SHEET_ID);
    let hoja = ss.getSheetByName(cliente);
    if (!hoja) {
      hoja = ss.insertSheet(cliente);
      hoja.appendRow(['Fecha'].concat(campos));
      hoja.getRange(1, 1, 1, campos.length + 1).setFontWeight('bold');
      hoja.setFrozenRows(1);
    }
    const encabezados = hoja.getRange(1, 1, 1, hoja.getLastColumn()).getValues()[0];
    campos.forEach(c => {
      if (encabezados.indexOf(c) === -1) {
        hoja.getRange(1, encabezados.length + 1).setValue(c).setFontWeight('bold');
        encabezados.push(c);
      }
    });
    const fila = encabezados.map(h => h === 'Fecha' ? new Date() : (r[h] || ''));
    hoja.appendRow(fila);

    const quien = r['Quién responde'] || 'Alguien';
    const cuerpo = campos.map(c => c + ':\n' + (r[c] || '(sin respuesta)')).join('\n\n');
    MailApp.sendEmail({
      to: AVISO_A,
      subject: 'Nuevo brief ' + cliente + ' · ' + quien,
      body: 'Llegó una respuesta al brief de ' + cliente + '.\n\n' + cuerpo + '\n\nPlanilla: ' + ss.getUrl()
    });

    return json({ ok: true });
  } catch (err) {
    return json({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function doGet() {
  return json({ ok: true, servicio: 'Somos Bro briefs' });
}

function json(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
