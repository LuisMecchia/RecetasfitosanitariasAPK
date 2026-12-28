/**
 * Maestro Agro — conexión en línea (Google Apps Script)
 *
 * Qué hace: la app Maestro Agro (GitHub Pages) le pide los datos a este script.
 *  - accion=maestro  → devuelve el MAESTRO_APLICACIONES.xlsx tal como está en Drive
 *                      (la app lo lee con los valores que calculó Excel).
 *  - accion=registro → devuelve las hojas Registro, Movimientos de rollos y
 *                      Stand de plantas de la planilla "Registro de campo".
 *  - accion=ping     → prueba de conexión.
 *
 * El script SOLO LEE. No modifica ni mueve ningún archivo.
 *
 * Cómo publicarlo (una sola vez):
 *  1. Entrar a https://script.google.com con la cuenta que puede abrir el
 *     MAESTRO_APLICACIONES.xlsx y la planilla Registro de campo.
 *  2. Nuevo proyecto → pegar este archivo completo → en CLAVE escribir una clave propia
 *     (no la compartas: es lo que impide que otro lea los datos) → guardar como "Maestro Agro".
 *  3. Implementar → Nueva implementación → tipo "Aplicación web".
 *     Ejecutar como: Yo.   Quién tiene acceso: Cualquier persona.
 *  4. Autorizar los permisos que pide (leer Drive y Hojas de cálculo).
 *  5. Copiar la URL que termina en /exec y pasarla para ponerla en config.js (MAESTRO_API).
 *
 * Si después se cambia este código: Implementar → Administrar implementaciones →
 * editar (lápiz) → Versión: nueva versión → Implementar. Así la URL no cambia.
 */

const CLAVE = 'ELEGIR-UNA-CLAVE';  // cambiala por una clave tuya; la app te la pide una vez y la guarda en el celular
const MAESTRO_XLSX_ID = '14nlDstSDKBy2X5VmJXjg0MgbbAM7cZpc'; // MAESTRO_APLICACIONES.xlsx (Monitoreo y control de plagas)
const REGISTRO_ID = '149F_DpES6fHazGFucA8TuK7mwej1BJTz2mEnZ6aJ7-o'; // planilla Registro de campo

function doGet(e) {
  const p = (e && e.parameter) || {};
  let out;
  try {
    if (p.clave !== CLAVE) throw new Error('Clave incorrecta');
    if (p.accion === 'maestro') out = maestro_(p);
    else if (p.accion === 'registro') out = registro_();
    else if (p.accion === 'ping') out = { ok: true, at: new Date().toISOString() };
    else throw new Error('Acción desconocida');
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function maestro_(p) {
  const f = DriveApp.getFileById(MAESTRO_XLSX_ID);
  const modificado = f.getLastUpdated().toISOString();
  // Si la app ya tiene esta misma versión, no se vuelve a mandar el archivo.
  if (p.desde && p.desde === modificado) return { ok: true, sinCambios: true, modificado: modificado };
  return {
    ok: true,
    nombre: f.getName(),
    modificado: modificado,
    xlsx: Utilities.base64Encode(f.getBlob().getBytes())
  };
}

function registro_() {
  const ss = SpreadsheetApp.openById(REGISTRO_ID);
  const leer = function (nombre) {
    const sh = ss.getSheetByName(nombre);
    return sh ? sh.getDataRange().getDisplayValues() : [];
  };
  return {
    ok: true,
    at: new Date().toISOString(),
    registro: leer('Registro'),
    rollos: leer('Movimientos de rollos'),
    stand: leer('Stand de plantas')
  };
}
