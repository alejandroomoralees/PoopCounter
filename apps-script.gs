/**
 * Código para la hoja de cálculo (Extensiones > Apps Script).
 *
 * 1. Sustituye todo el código del editor por este.
 * 2. Escribe una clave inventada por ti entre las comillas de CLAVE, aquí debajo.
 *    Es el único sitio que hay que tocar. No la subas a GitHub.
 * 3. Implementar > Gestionar implementaciones > lápiz > Versión: Nueva versión > Implementar.
 *    Así se mantiene la misma dirección; una implementación nueva tendría otra.
 * 4. En la app, abajo del todo: «Conectar con la hoja» y escribe la misma clave.
 */
const CLAVE = '';

const VERSION = 3; // la app avisa si la hoja tiene una versión anterior
const IDS = '_ids'; // pestaña oculta con lo ya recibido, para no duplicar filas

const TIPOS = {
  // El váter sigue en la primera pestaña, con las columnas de siempre y el tipo de heces al final
  vater: {
    fila: d => [d.fecha, d.hora, d.duracion, d.sitio, d.papel, d.perfect, d.lactosa, d.masturbacion, d.bristol]
  },
  ducha: {
    pestana: 'Duchas',
    cabecera: ['Fecha', 'Hora', 'Duración (min)', 'Sitio', 'Lavado de pelo', 'Afeitado'],
    fila: d => [d.fecha, d.hora, d.duracion, d.sitio, d.pelo, d.afeitado]
  },
  cuidado: {
    pestana: 'Cuidados',
    cabecera: ['Fecha', 'Cuidado'],
    fila: d => [d.fecha, { afeitado: 'Afeitado', unas: 'Uñas', peluqueria: 'Peluquería' }[d.cuidado]]
  }
};

function doPost(e) {
  try {
    return responder(recibir(e.postData.contents));
  } catch (error) {
    return responder({ status: 'error', error: String(error) });
  }
}

function recibir(texto) {
  if (texto.slice(0, 3) !== 'v2:') return { status: 'error', error: 'version' };
  const { clave, accion, tipo, registro } = JSON.parse(texto.slice(3));
  // Con la clave vacía no se acepta nada
  if (!CLAVE || clave !== String(CLAVE)) return { status: 'error', error: 'clave' };
  if (accion === 'probar') return { status: 'ok', version: VERSION };
  if (!Object.keys(TIPOS).includes(tipo) || !registro || !registro.id) return { status: 'error', error: 'datos' };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const { pestana, cabecera, fila } = TIPOS[tipo];
    const hoja = pestana ? obtenerPestana(libro, pestana, cabecera) : libro.getSheets()[0];
    const ids = obtenerPestana(libro, IDS, ['id']);
    const repetido = ids.createTextFinder(registro.id).matchEntireCell(true).findNext();
    if (!repetido) {
      hoja.appendRow(fila(registro));
      ids.appendRow([registro.id]);
      SpreadsheetApp.flush();
    }
    return { status: 'ok', version: VERSION };
  } finally {
    lock.releaseLock();
  }
}

// Las pestañas nuevas se crean al final, para que la del váter siga siendo la primera.
function obtenerPestana(libro, nombre, cabecera) {
  let hoja = libro.getSheetByName(nombre);
  if (!hoja) {
    hoja = libro.insertSheet(nombre, libro.getSheets().length);
    hoja.appendRow(cabecera);
    if (nombre === IDS) hoja.hideSheet();
  }
  return hoja;
}

function responder(datos) {
  return ContentService
    .createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}
