/**
 * Acrobaliapp 2026-2027 · servidor de turnos (Google Apps Script)
 * ----------------------------------------------------------------
 * Este archivo es una copia de seguridad. El que funciona es el pegado en
 * la hoja «Acrobaliapp turnos» → Extensiones → Apps Script.
 *
 * Puesta en marcha (una sola vez):
 *   1. Crea una hoja de cálculo nueva y llámala «Acrobaliapp turnos».
 *   2. Extensiones → Apps Script. Borra lo que haya y pega este archivo entero.
 *   3. Elige la función «preparar» arriba y pulsa ▶ Ejecutar. Acepta los permisos.
 *      Se crean las pestañas Turnos, Personas e Historial con los turnos que
 *      ya estaban asignados y los días sin actividad.
 *   4. Implementar → Nueva implementación → Tipo: Aplicación web.
 *        · Ejecutar como: Yo
 *        · Quién tiene acceso: Cualquier usuario
 *      Copia la URL que termina en /exec y pásasela a Claude.
 *
 * Para actualizarlo más adelante:
 *   Pega el archivo nuevo → Implementar → Gestionar implementaciones →
 *   ✏️ (editar) → Versión: «Nueva versión» → Implementar. (Así la URL no cambia.)
 */

const HOJA_TURNOS = 'Turnos';
const HOJA_PERSONAS = 'Personas';
const HOJA_HISTORIAL = 'Historial';

const CAMPOS_TURNOS = ['fecha', 'persona', 'estado', 'nota', 'actualizado', 'por'];
const CAMPOS_HISTORIAL = ['cuando', 'quien', 'fecha', 'antes', 'despues'];

// Horario de cada día (se usa en el calendario .ics).
const HORARIO = {
  3: { inicio: '18:30', fin: '19:30' }, // miércoles
  5: { inicio: '19:15', fin: '20:15' }  // viernes
};

// Colores para las personas nuevas (se elige el primero que no use nadie activo).
const PALETA = ['#2F80C9', '#8E4FD1', '#2E9B5F', '#E07A2E', '#D64571', '#0F9AA8', '#B8860B', '#5B6BD6', '#C0392B', '#6D8B2F'];

const PERSONAS_INICIALES = [
  ['Daniela', '#2F80C9'],
  ['Lourdes', '#8E4FD1'],
  ['Marta', '#2E9B5F'],
  ['Cata', '#E07A2E']
];

// Turnos que ya estaban asignados en la versión anterior (lunes de cada semana → persona).
const TURNOS_ANTERIORES = {
  '2026-09-07': 'Lourdes', '2026-09-14': 'Daniela', '2026-09-21': 'Cata',
  '2026-09-28': 'Lourdes', '2026-10-12': 'Marta', '2026-10-19': 'Daniela',
  '2026-10-26': 'Cata', '2026-11-02': 'Marta', '2026-11-09': 'Lourdes',
  '2026-11-16': 'Daniela', '2026-11-23': 'Marta', '2026-11-30': 'Cata',
  '2026-12-07': 'Marta', '2026-12-14': 'Lourdes', '2026-12-21': 'Daniela',
  '2027-01-11': 'Cata', '2027-01-18': 'Marta'
};

// Miércoles y viernes sin actividad según el calendario escolar 2026-2027 de Jaén capital.
const SIN_ACTIVIDAD = {
  '2026-09-09': 'Inicio de clases el 10 de septiembre',
  '2026-11-25': 'Santa Catalina (festivo local)',
  '2026-12-23': 'Vacaciones de Navidad',
  '2026-12-25': 'Navidad',
  '2027-01-06': 'Reyes (vacaciones de Navidad)',
  '2027-02-26': 'Día de la Comunidad Educativa',
  '2027-06-11': 'Virgen de la Capilla (festivo local)',
  '2027-06-23': 'Fin de curso (22 de junio)',
  '2027-06-25': 'Fin de curso (22 de junio)'
};


/* ============ Puesta en marcha ============ */

/** Ejecútala una vez desde el editor. No borra nada si ya hay datos. */
function preparar() {
  asegurarHojas_();
  Logger.log('Listo. Ya puedes implementar la aplicación web.');
}

function asegurarHojas_() {
  const libro = SpreadsheetApp.getActive();

  let personas = libro.getSheetByName(HOJA_PERSONAS);
  if (!personas) {
    personas = libro.insertSheet(HOJA_PERSONAS);
    personas.getRange(1, 1, 1, 3).setValues([['nombre', 'color', 'estado']]).setFontWeight('bold');
    personas.getRange(2, 1, PERSONAS_INICIALES.length, 2).setValues(PERSONAS_INICIALES);
    personas.setFrozenRows(1);
  } else if (!personas.getRange(1, 3).getValue()) {
    personas.getRange(1, 3).setValue('estado').setFontWeight('bold'); // hojas creadas con la versión anterior
  }

  let historial = libro.getSheetByName(HOJA_HISTORIAL);
  if (!historial) {
    historial = libro.insertSheet(HOJA_HISTORIAL);
    historial.getRange(1, 1, 1, CAMPOS_HISTORIAL.length).setValues([CAMPOS_HISTORIAL]).setFontWeight('bold');
    historial.setFrozenRows(1);
    historial.getRange('C:C').setNumberFormat('@');
  }

  let turnos = libro.getSheetByName(HOJA_TURNOS);
  if (!turnos) {
    turnos = libro.insertSheet(HOJA_TURNOS, 0);
    turnos.getRange(1, 1, 1, CAMPOS_TURNOS.length).setValues([CAMPOS_TURNOS]).setFontWeight('bold');
    turnos.setFrozenRows(1);
    turnos.getRange('A:A').setNumberFormat('@'); // fechas como texto AAAA-MM-DD
    sembrar_(turnos);
  }

  // La pestaña vacía que trae toda hoja nueva sobra.
  const sobrante = libro.getSheetByName('Hoja 1') || libro.getSheetByName('Sheet1');
  if (sobrante && libro.getSheets().length > 3) libro.deleteSheet(sobrante);
}

function sembrar_(turnos) {
  const ahora = new Date().toISOString();
  const filas = {};
  Object.keys(TURNOS_ANTERIORES).forEach(function (lunes) {
    [2, 4].forEach(function (desfase) {
      const fecha = sumarDias_(lunes, desfase);
      filas[fecha] = [fecha, TURNOS_ANTERIORES[lunes], '', '', ahora, 'Versión anterior'];
    });
  });
  Object.keys(SIN_ACTIVIDAD).forEach(function (fecha) {
    const previa = filas[fecha];
    filas[fecha] = [fecha, previa ? previa[1] : '', 'sin', SIN_ACTIVIDAD[fecha], ahora, 'Calendario escolar'];
  });
  const valores = Object.keys(filas).sort().map(function (f) { return filas[f]; });
  if (valores.length) turnos.getRange(2, 1, valores.length, CAMPOS_TURNOS.length).setValues(valores);
}


/* ============ Lectura (GET) ============ */

function doGet(e) {
  const p = (e && e.parameter) || {};
  const accion = p.accion || 'listar';
  try {
    if (accion === 'version') return json_({ ok: true, version: version_() });
    asegurarHojas_();
    if (accion === 'listar') return json_(estado_());
    if (accion === 'ics') return ics_(p.persona || '');
    return json_({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  }
}


/* ============ Escritura (POST) ============ */

function doPost(e) {
  let datos;
  try {
    datos = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'Datos no válidos' });
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    asegurarHojas_();
    if (datos.accion === 'guardar') {
      guardar_(datos.cambios || [], limpiar_(datos.quien, 40) || 'Alguien');
      return json_(estado_());
    }
    if (datos.accion === 'persona') {
      persona_(datos.op, limpiar_(datos.nombre, 30), limpiar_(datos.quien, 40) || 'Alguien');
      return json_(estado_());
    }
    return json_({ ok: false, error: 'Acción desconocida' });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function guardar_(cambios, quien) {
  if (!Array.isArray(cambios) || !cambios.length) return;
  if (cambios.length > 120) throw new Error('Demasiados cambios a la vez');

  const nombres = leerPersonas_().filter(function (x) { return !x.baja; }).map(function (x) { return x.nombre; });
  const turnos = SpreadsheetApp.getActive().getSheetByName(HOJA_TURNOS);
  const datos = turnos.getDataRange().getValues();
  const filaDe = {};
  for (let i = 1; i < datos.length; i++) filaDe[isoDe_(datos[i][0])] = i + 1;

  const ahora = new Date().toISOString();
  const registro = [];

  cambios.forEach(function (c) {
    const fecha = String(c.fecha || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(fecha)) throw new Error('Fecha no válida: ' + fecha);
    const dia = new Date(fecha + 'T12:00:00Z').getUTCDay();
    if (!HORARIO[dia]) throw new Error('Solo hay turnos los miércoles y los viernes');
    const persona = limpiar_(c.persona, 40);
    if (persona && nombres.indexOf(persona) < 0) throw new Error('Persona desconocida: ' + persona);
    const estado = c.estado === 'sin' ? 'sin' : '';
    const nota = limpiar_(c.nota, 120);

    const fila = filaDe[fecha];
    const antes = fila ? datos[fila - 1] : [fecha, '', '', ''];
    if (String(antes[1]) === persona && String(antes[2]) === estado && String(antes[3]) === nota) return;

    const nueva = [fecha, persona, estado, nota, ahora, quien];
    const destino = fila || turnos.getLastRow() + 1;
    turnos.getRange(destino, 1).setNumberFormat('@');
    turnos.getRange(destino, 1, 1, nueva.length).setValues([nueva]);
    filaDe[fecha] = destino;
    registro.push([ahora, quien, fecha, describir_(antes[1], antes[2], antes[3]), describir_(persona, estado, nota)]);
  });

  if (registro.length) {
    const h = SpreadsheetApp.getActive().getSheetByName(HOJA_HISTORIAL);
    const desde = h.getLastRow() + 1;
    h.getRange(desde, 3, registro.length, 1).setNumberFormat('@');
    h.getRange(desde, 1, registro.length, CAMPOS_HISTORIAL.length).setValues(registro);
    subirVersion_();
  }
}

/** Texto legible para el historial: «Marta», «sin asignar», «sin actividad (Navidad)». */
function describir_(persona, estado, nota) {
  const base = estado === 'sin' ? 'sin actividad' : (persona || 'sin asignar');
  return nota ? base + ' · ' + nota : base;
}


/* ============ Estado completo ============ */

function estado_() {
  const libro = SpreadsheetApp.getActive();
  const filas = libro.getSheetByName(HOJA_TURNOS).getDataRange().getValues().slice(1);
  const dias = {};
  filas.forEach(function (f) {
    if (!f[0]) return;
    dias[isoDe_(f[0])] = {
      persona: String(f[1] || ''),
      estado: String(f[2] || ''),
      nota: String(f[3] || ''),
      actualizado: f[4] instanceof Date ? f[4].toISOString() : String(f[4] || ''),
      por: String(f[5] || '')
    };
  });

  const h = libro.getSheetByName(HOJA_HISTORIAL);
  const total = h.getLastRow() - 1;
  const cuantos = Math.min(total, 60);
  const historial = cuantos > 0
    ? h.getRange(h.getLastRow() - cuantos + 1, 1, cuantos, CAMPOS_HISTORIAL.length).getValues().reverse().map(function (f) {
        return {
          cuando: f[0] instanceof Date ? f[0].toISOString() : String(f[0]),
          quien: String(f[1]), fecha: isoDe_(f[2]), antes: String(f[3]), despues: String(f[4])
        };
      })
    : [];

  return { ok: true, version: version_(), personas: leerPersonas_(), dias: dias, historial: historial };
}

function leerPersonas_() {
  const h = SpreadsheetApp.getActive().getSheetByName(HOJA_PERSONAS);
  return h.getRange(1, 1, Math.max(h.getLastRow(), 1), 3).getValues().slice(1)
    .filter(function (f) { return String(f[0]).trim(); })
    .map(function (f) {
      return { nombre: String(f[0]).trim(), color: String(f[1] || '#64748B').trim(), baja: String(f[2]).trim().toLowerCase() === 'baja' };
    });
}


/* ============ Altas y bajas de personas ============ */

function persona_(op, nombre, quien) {
  if (!nombre) throw new Error('Falta el nombre');
  const hoja = SpreadsheetApp.getActive().getSheetByName(HOJA_PERSONAS);
  const filas = hoja.getRange(1, 1, Math.max(hoja.getLastRow(), 1), 3).getValues();
  const clave = function (t) { return String(t).trim().toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, ''); };
  let fila = 0;
  for (let i = 1; i < filas.length; i++) if (clave(filas[i][0]) === clave(nombre)) { fila = i + 1; break; }
  const ahora = new Date().toISOString();
  const registro = [];

  if (op === 'alta') {
    if (fila && String(filas[fila - 1][2]).toLowerCase() !== 'baja') throw new Error('Ya existe una persona llamada ' + filas[fila - 1][0]);
    if (fila) {
      hoja.getRange(fila, 3).setValue('');
      registro.push([ahora, quien, 'Personas', 'de baja', 'Vuelve ' + filas[fila - 1][0]]);
    } else {
      const usados = leerPersonas_().filter(function (x) { return !x.baja; }).map(function (x) { return x.color.toUpperCase(); });
      const libre = PALETA.filter(function (c) { return usados.indexOf(c.toUpperCase()) < 0; })[0] || PALETA[filas.length % PALETA.length];
      hoja.getRange(hoja.getLastRow() + 1, 1, 1, 3).setValues([[nombre, libre, '']]);
      registro.push([ahora, quien, 'Personas', '—', 'Alta de ' + nombre]);
    }
  } else if (op === 'baja') {
    if (!fila) throw new Error('Persona desconocida: ' + nombre);
    const real = String(filas[fila - 1][0]).trim();
    hoja.getRange(fila, 3).setValue('baja');
    registro.push([ahora, quien, 'Personas', real, 'Baja de ' + real]);
    // Sus turnos de hoy en adelante vuelven a quedar sin asignar.
    const hoy = Utilities.formatDate(new Date(), 'Europe/Madrid', 'yyyy-MM-dd');
    const turnos = SpreadsheetApp.getActive().getSheetByName(HOJA_TURNOS);
    const datos = turnos.getDataRange().getValues();
    for (let i = 1; i < datos.length; i++) {
      const fecha = isoDe_(datos[i][0]);
      if (String(datos[i][1]) !== real || fecha < hoy) continue;
      turnos.getRange(i + 1, 1).setNumberFormat('@');
      turnos.getRange(i + 1, 1, 1, 6).setValues([[fecha, '', datos[i][2], datos[i][3], ahora, quien]]);
      registro.push([ahora, quien, fecha, describir_(real, datos[i][2], datos[i][3]), describir_('', datos[i][2], datos[i][3])]);
    }
  } else {
    throw new Error('Operación desconocida');
  }

  const h = SpreadsheetApp.getActive().getSheetByName(HOJA_HISTORIAL);
  const desde = h.getLastRow() + 1;
  h.getRange(desde, 3, registro.length, 1).setNumberFormat('@');
  h.getRange(desde, 1, registro.length, CAMPOS_HISTORIAL.length).setValues(registro);
  subirVersion_();
}


/* ============ Calendario .ics (suscripción) ============ */

function ics_(persona) {
  const dias = estado_().dias;
  const lineas = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Acrobaliapp//Turnos//ES', 'CALSCALE:GREGORIAN',
    'METHOD:PUBLISH', 'X-WR-CALNAME:Acrobaliapp' + (persona ? ' · ' + persona : ''),
    'X-WR-TIMEZONE:Europe/Madrid', 'REFRESH-INTERVAL;VALUE=DURATION:PT6H', 'X-PUBLISHED-TTL:PT6H'
  ];
  const sello = Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'");
  Object.keys(dias).sort().forEach(function (fecha) {
    const d = dias[fecha];
    if (d.estado === 'sin' || !d.persona) return;
    if (persona && d.persona !== persona) return;
    const h = HORARIO[new Date(fecha + 'T12:00:00Z').getUTCDay()];
    if (!h) return;
    const f = fecha.replace(/-/g, '');
    lineas.push(
      'BEGIN:VEVENT',
      'UID:acrobaliapp-' + fecha + '@egarluq292.github.io',
      'DTSTAMP:' + sello,
      'DTSTART;TZID=Europe/Madrid:' + f + 'T' + h.inicio.replace(':', '') + '00',
      'DTEND;TZID=Europe/Madrid:' + f + 'T' + h.fin.replace(':', '') + '00',
      'SUMMARY:' + escaparIcs_('Turno Acrobalia · ' + d.persona),
      d.nota ? 'DESCRIPTION:' + escaparIcs_(d.nota) : '',
      'END:VEVENT'
    );
  });
  lineas.push('END:VCALENDAR');
  return ContentService.createTextOutput(lineas.filter(String).join('\r\n'))
    .setMimeType(ContentService.MimeType.ICAL);
}

function escaparIcs_(t) {
  return String(t).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\n/g, '\\n');
}


/* ============ Utilidades ============ */

function version_() {
  return Number(PropertiesService.getScriptProperties().getProperty('version') || 1);
}

function subirVersion_() {
  PropertiesService.getScriptProperties().setProperty('version', String(version_() + 1));
}

/** La hoja a veces convierte «2027-01-06» en una fecha de Sheets: se devuelve siempre como AAAA-MM-DD. */
function isoDe_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, SpreadsheetApp.getActive().getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  return String(v || '').trim();
}

function sumarDias_(iso, n) {
  const d = new Date(iso + 'T12:00:00Z');
  d.setUTCDate(d.getUTCDate() + n);
  return d.toISOString().slice(0, 10);
}

function limpiar_(t, max) {
  return String(t == null ? '' : t).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, max);
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}
