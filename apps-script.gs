/**
 * Código para la hoja de cálculo (Extensiones > Apps Script).
 *
 * 1. Sustituye todo el código del editor por este.
 * 2. Escribe una clave inventada por ti entre las comillas de CLAVE, aquí debajo.
 *    Es el único sitio que hay que tocar. No la subas a GitHub.
 *    Con ella se pueden leer tus datos: usa 10 caracteres o más, difíciles de adivinar.
 * 3. Implementar > Gestionar implementaciones > lápiz > Versión: Nueva versión > Implementar.
 *    Así se mantiene la misma dirección; una implementación nueva tendría otra.
 * 4. En la app, abajo del todo: «Conectar con la hoja» y escribe la misma clave.
 */
const CLAVE = '';

const VERSION = 4; // la app avisa si la hoja tiene una versión anterior
const CLAVE_MINIMA = 10;
const IDS = '_ids'; // pestaña oculta con lo ya recibido, para no duplicar filas

// Las columnas van en este orden, empezando por la A.
const TIPOS = {
  // El váter sigue en la primera pestaña, con las columnas de siempre y las nuevas al final
  vater: {
    columnas: ['fecha', 'hora', 'duracion', 'sitio', 'papel', 'perfect', 'lactosa', 'masturbacion', 'bristol', 'nota']
  },
  ducha: {
    pestana: 'Duchas',
    cabecera: ['Fecha', 'Hora', 'Duración (min)', 'Sitio', 'Lavado de pelo', 'Afeitado', 'Nota'],
    columnas: ['fecha', 'hora', 'duracion', 'sitio', 'pelo', 'afeitado', 'nota']
  },
  cuidado: {
    pestana: 'Cuidados',
    cabecera: ['Fecha', 'Cuidado'],
    columnas: ['fecha', 'cuidado']
  }
};
const NUMEROS = ['duracion', 'papel', 'bristol'];
const TEXTOS = ['sitio', 'nota', 'cuidado'];
const CUIDADOS = { afeitado: 'Afeitado', unas: 'Uñas', peluqueria: 'Peluquería' };

function doPost(e) {
  try {
    return responder(recibir(e.postData.contents));
  } catch (error) {
    return responder({ status: 'error', error: String(error) });
  }
}

function recibir(texto) {
  if (texto.slice(0, 3) !== 'v2:') return { status: 'error', error: 'version' };
  const { clave, accion, tipo, registro, original, nuevo } = JSON.parse(texto.slice(3));
  // Con la clave vacía no se acepta nada
  if (!CLAVE || clave !== String(CLAVE)) {
    Utilities.sleep(1000); // para que no se pueda adivinar probando muchas
    return { status: 'error', error: 'clave' };
  }
  if (String(CLAVE).length < CLAVE_MINIMA) return { status: 'error', error: 'corta' };
  if (accion === 'probar') return { status: 'ok', version: VERSION };

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const libro = SpreadsheetApp.getActiveSpreadsheet();
    if (accion === 'leer') return { status: 'ok', version: VERSION, registros: leerTodo(libro) };
    if (!Object.keys(TIPOS).includes(tipo)) return { status: 'error', error: 'datos', version: VERSION };
    if (accion === 'corregir' && original && nuevo) return corregir(libro, tipo, original, nuevo);
    if (accion === 'borrar' && original) return borrar(libro, tipo, original);
    if (!accion && registro && registro.id) return anadir(libro, tipo, registro);
    return { status: 'error', error: 'datos', version: VERSION };
  } finally {
    lock.releaseLock();
  }
}

/* ---------- Acciones ---------- */

function anadir(libro, tipo, registro) {
  const ids = obtenerPestana(libro, IDS, ['id']);
  const repetido = !!ids.createTextFinder(registro.id).matchEntireCell(true).findNext();
  if (!repetido) {
    hojaDe(libro, tipo).appendRow(TIPOS[tipo].columnas.map(c => celda(c, registro[c])));
    ids.appendRow([registro.id]);
    SpreadsheetApp.flush();
  }
  return { status: 'ok', version: VERSION, repetido };
}

// Solo escribe las celdas que cambian; el resto de la fila no se toca.
function corregir(libro, tipo, original, nuevo) {
  const hoja = hojaDe(libro, tipo);
  const fila = buscarFila(libro, hoja, tipo, original);
  if (fila) {
    TIPOS[tipo].columnas.forEach((c, i) => {
      if (comparable(c, original[c]) !== comparable(c, nuevo[c])) hoja.getRange(fila, i + 1).setValue(celda(c, nuevo[c]));
    });
    SpreadsheetApp.flush();
  }
  return { status: 'ok', version: VERSION, encontrado: !!fila };
}

function borrar(libro, tipo, original) {
  const hoja = hojaDe(libro, tipo);
  const fila = buscarFila(libro, hoja, tipo, original);
  if (fila) {
    try {
      hoja.deleteRow(fila);
    } catch (error) { // Sheets no deja borrar la única fila que queda bajo las inmovilizadas
      hoja.getRange(fila, 1, 1, TIPOS[tipo].columnas.length).clearContent();
    }
    SpreadsheetApp.flush();
  }
  return { status: 'ok', version: VERSION, encontrado: !!fila };
}

function leerTodo(libro) {
  const registros = {};
  Object.keys(TIPOS).forEach(tipo => {
    const { pestana } = TIPOS[tipo];
    const hoja = pestana ? libro.getSheetByName(pestana) : libro.getSheets()[0];
    registros[tipo] = hoja ? leerHoja(libro, hoja, tipo).map(f => f.registro) : [];
  });
  return registros;
}

/* ---------- Filas ---------- */

// Los títulos y las filas sin una fecha válida se ignoran.
function leerHoja(libro, hoja, tipo) {
  const { columnas } = TIPOS[tipo];
  const ultima = hoja.getLastRow();
  if (!ultima) return [];
  const zona = libro.getSpreadsheetTimeZone();
  const rango = hoja.getRange(1, 1, ultima, Math.min(columnas.length, hoja.getMaxColumns()));
  const visibles = rango.getDisplayValues();
  return rango.getValues().map((valores, i) => {
    const registro = {};
    columnas.forEach((c, j) => { registro[c] = valor(c, valores[j], visibles[i][j], zona); });
    return { fila: i + 1, registro };
  }).filter(f => f.registro.fecha);
}

// La fila de un registro: mismo día y hora (o mismo cuidado) y, si hay varias, la más parecida.
function buscarFila(libro, hoja, tipo, original) {
  const igual = (r, c) => comparable(c, r[c]) === comparable(c, original[c]);
  const claves = tipo === 'cuidado' ? ['fecha', 'cuidado'] : ['fecha', 'hora'];
  let mejor = 0, puntos = -1;
  leerHoja(libro, hoja, tipo).forEach(({ fila, registro }) => {
    if (!claves.every(c => igual(registro, c))) return;
    const p = TIPOS[tipo].columnas.filter(c => igual(registro, c)).length;
    if (p >= puntos) { mejor = fila; puntos = p; }
  });
  return mejor;
}

/* ---------- Celdas ---------- */

// Lo que se escribe. El apóstrofo evita que un texto acabe como fórmula, fecha o número.
function celda(campo, v) {
  if (v === null || v === undefined) return '';
  if (campo === 'cuidado') v = CUIDADOS[v] || v;
  const texto = campo === 'nota' ? v !== '' : TEXTOS.includes(campo) && /^[=+\-@'\d]/.test(v);
  return texto ? "'" + v : v;
}

// Lo que se lee. Sheets convierte las fechas y las horas, y su formato depende del idioma.
function valor(campo, v, visible, zona) {
  visible = String(visible === undefined ? '' : visible).trim();
  if (campo === 'fecha') {
    if (Object.prototype.toString.call(v) === '[object Date]') return Utilities.formatDate(v, zona, 'yyyy-MM-dd');
    const iso = visible.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/);
    const local = visible.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})/);
    return iso ? `${iso[1]}-${dos(iso[2])}-${dos(iso[3])}` : local ? `${local[3]}-${dos(local[2])}-${dos(local[1])}` : '';
  }
  if (campo === 'hora') {
    const h = visible.match(/(\d{1,2})[:.](\d{2})(?:[:.]\d{2})?\s*([ap])?/i);
    if (!h) return '';
    const tarde = (h[3] || '').toLowerCase();
    const n = tarde ? Number(h[1]) % 12 + (tarde === 'p' ? 12 : 0) : Number(h[1]);
    return `${dos(n)}:${h[2]}`;
  }
  if (NUMEROS.includes(campo)) return visible === '' || isNaN(Number(v)) ? null : Number(v);
  if (TEXTOS.includes(campo)) return visible;
  return v === true || Number(v) === 1 || /^(s[ií]|x|verdadero|true)$/i.test(visible) ? 1 : 0;
}
function dos(n) {
  return String(n).padStart(2, '0');
}

function comparable(campo, v) {
  if (campo === 'cuidado') v = CUIDADOS[v] || v;
  if (campo === 'fecha' || campo === 'hora' || TEXTOS.includes(campo)) return String(v || '').trim();
  if (NUMEROS.includes(campo)) return v === null || v === undefined || v === '' ? '' : String(Number(v));
  return v ? '1' : '0';
}

/* ---------- Pestañas ---------- */

function hojaDe(libro, tipo) {
  const { pestana, cabecera, columnas } = TIPOS[tipo];
  const hoja = pestana ? obtenerPestana(libro, pestana, cabecera) : libro.getSheets()[0];
  const hay = hoja.getMaxColumns();
  if (hay < columnas.length) hoja.insertColumnsAfter(hay, columnas.length - hay);
  return hoja;
}

// Las pestañas nuevas se crean al final, para que la del váter siga siendo la primera.
function obtenerPestana(libro, nombre, cabecera) {
  let hoja = libro.getSheetByName(nombre);
  if (!hoja) {
    hoja = libro.insertSheet(nombre, libro.getSheets().length);
    hoja.appendRow(cabecera);
    if (nombre === IDS) hoja.hideSheet();
  } else if (nombre !== IDS) {
    // Título de las columnas añadidas después de crear la pestaña
    const titulo = hoja.getRange(1, cabecera.length);
    if (titulo.getDisplayValue() === '' && hoja.getRange(1, 1).getDisplayValue() === cabecera[0]) {
      titulo.setValue(cabecera[cabecera.length - 1]);
    }
  }
  return hoja;
}

function responder(datos) {
  return ContentService
    .createTextOutput(JSON.stringify(datos))
    .setMimeType(ContentService.MimeType.JSON);
}
