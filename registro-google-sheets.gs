/**
 * Registro de la invitación de Metroconcierto.
 * Guarda cada persona en la pestaña "Metroconcierto" con un código consecutivo.
 *
 * La primera vez: Implementar → Nueva implementación → Aplicación web
 * (Ejecutar como: Yo. Quién tiene acceso: Cualquier usuario).
 * Si cambias el código: Implementar → Gestionar implementaciones → lápiz →
 * Versión: Nueva versión → Implementar. Así la dirección no cambia.
 */
// Hoja donde se guardan los registros (es lo que va entre /d/ y /edit en su dirección).
const ID_HOJA = '1nOdz1SuPKDVjYw3i9_PuVPNunhZZBAFisEzfaWHd0i4';
const NOMBRE_HOJA = 'Metroconcierto';
const PREFIJO = 'MC-';

// Al abrir la dirección /exec en el navegador, comprueba la hoja y crea la pestaña.
function doGet() {
  try {
    const hoja = abrirHoja();
    return ContentService.createTextOutput('Activo y conectado a la hoja: ' + hoja.getParent().getName());
  } catch (error) {
    return ContentService.createTextOutput('NO puede escribir en la hoja: ' + error.message);
  }
}

function abrirHoja() {
  const libro = SpreadsheetApp.openById(ID_HOJA);
  const hoja = libro.getSheetByName(NOMBRE_HOJA) || libro.insertSheet(NOMBRE_HOJA);
  if (hoja.getLastRow() === 0) {
    hoja.appendRow(['Código', 'Fecha de registro', 'Nombre', 'Apellido', 'Celular']);
    hoja.setFrozenRows(1);
  }
  return hoja;
}

function doPost(e) {
  const candado = LockService.getScriptLock();
  candado.waitLock(20000);
  try {
    const datos = JSON.parse(e.postData.contents);
    const nombre = limpiar(datos.nombre);
    const apellido = limpiar(datos.apellido);
    const celular = String(datos.celular || '').replace(/\D/g, '');
    if (!nombre || !apellido || !/^3\d{9}$/.test(celular)) return responder({ ok: false });

    const hoja = abrirHoja();

    // Si la misma persona se registra dos veces, recibe el mismo código y no se duplica la fila.
    const filas = hoja.getDataRange().getValues().slice(1);
    const clave = (n, a, c) => [n, a, c].join('|').toLowerCase();
    const anterior = filas.find(f => clave(f[2], f[3], f[4]) === clave(nombre, apellido, celular));
    if (anterior) return responder({ ok: true, codigo: anterior[0] });

    const codigo = siguienteCodigo(filas);
    hoja.appendRow([codigo, new Date(), nombre, apellido, celular]);
    return responder({ ok: true, codigo: codigo });
  } catch (error) {
    console.error(error);
    return responder({ ok: false, error: error.message });
  } finally {
    candado.releaseLock();
  }
}

// El consecutivo no se repite, aunque se borren filas de la hoja.
function siguienteCodigo(filas) {
  const memoria = PropertiesService.getScriptProperties();
  const mayorEnHoja = filas.reduce((mayor, f) => Math.max(mayor, Number(String(f[0]).replace(/\D/g, '')) || 0), 0);
  const numero = Math.max(Number(memoria.getProperty('consecutivo')) || 0, mayorEnHoja) + 1;
  memoria.setProperty('consecutivo', String(numero));
  return PREFIJO + String(numero).padStart(3, '0');
}

// Recorta el texto y evita que se interprete como fórmula.
function limpiar(valor) {
  const texto = String(valor || '').trim().slice(0, 60);
  return texto.replace(/^[=+\-@\s]+/, '');
}

function responder(objeto) {
  return ContentService.createTextOutput(JSON.stringify(objeto))
    .setMimeType(ContentService.MimeType.JSON);
}
