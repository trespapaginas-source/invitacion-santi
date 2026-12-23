/**
 * Guarda los registros de la invitación en una hoja de cálculo de Google
 * y le asigna a cada persona un código consecutivo (MC-001, MC-002, …).
 *
 * CÓMO ACTIVARLO (una sola vez, con la cuenta de Google que lo va a manejar):
 * 1. Crea una hoja de cálculo nueva.
 * 2. Menú Extensiones → Apps Script.
 * 3. Borra lo que aparezca, pega TODO este archivo y guarda.
 * 4. Botón Implementar → Nueva implementación → engranaje → Aplicación web.
 *    Ejecutar como: Yo.  Quién tiene acceso: Cualquier usuario.
 * 5. Autoriza. Si Google avisa que no ha verificado la app, entra en
 *    "Configuración avanzada" y continúa: es tu propio código.
 * 6. Copia la URL que termina en /exec y pégala en GAS_URL (index.html).
 *    Si la abres en el navegador debe decir
 *    "El registro de Metroconcierto está activo".
 *
 * Los registros quedan en una pestaña llamada "Metroconcierto".
 */
const NOMBRE_HOJA = 'Metroconcierto';
const PREFIJO = 'MC-';

function doGet() {
  return ContentService.createTextOutput('El registro de Metroconcierto está activo');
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

    const libro = SpreadsheetApp.getActiveSpreadsheet();
    const hoja = libro.getSheetByName(NOMBRE_HOJA) || libro.insertSheet(NOMBRE_HOJA);
    if (hoja.getLastRow() === 0) {
      hoja.appendRow(['Código', 'Fecha de registro', 'Nombre', 'Apellido', 'Celular']);
      hoja.setFrozenRows(1);
    }

    // Si la misma persona se registra dos veces, recibe el mismo código y no se duplica la fila.
    const filas = hoja.getDataRange().getValues().slice(1);
    const clave = (n, a, c) => [n, a, c].join('|').toLowerCase();
    const anterior = filas.find(f => clave(f[2], f[3], f[4]) === clave(nombre, apellido, celular));
    if (anterior) return responder({ ok: true, codigo: anterior[0] });

    const codigo = siguienteCodigo(filas);
    hoja.appendRow([codigo, new Date(), nombre, apellido, celular]);
    return responder({ ok: true, codigo: codigo });
  } catch (error) {
    return responder({ ok: false });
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
