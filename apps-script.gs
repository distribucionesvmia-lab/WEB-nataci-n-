// Cien por Cien Solidarios: guarda las inscripciones en una hoja de Google.
// Hoja con esta primera fila (A1:J1):
// fecha | nombre | apellidos | email | club | equipo | equipoNombre | estado | telefono | imagen

const MAX_PARTICIPANTES = 100;
const MAX_EQUIPO = 10;
const ESPERA = 'Lista de espera';
// Desde las 00:00 del día del evento (hora de España) no se admiten inscripciones, cambios ni bajas.
const CIERRE = new Date('2026-12-20T00:00:00+01:00');

// ¿Esta fila está en lista de espera?
function esEspera_(f) {
  return String(f[7] || '').trim().toLowerCase() === ESPERA.toLowerCase();
}

// Pega aquí el ID de tu hoja: está en su dirección, entre /d/ y /edit
const SHEET_ID = 'PEGA_AQUI_EL_ID_DE_TU_HOJA';

function hoja_() {
  return SpreadsheetApp.openById(SHEET_ID).getSheets()[0];
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// Lista pública: nombre de pila, inicial del primer apellido y equipo. Nunca apellidos completos, email ni teléfono.
function doGet(e) {
  // ?carrera=1 devuelve el estado de la carrera (sin datos personales)
  if (e && e.parameter && e.parameter.carrera) return json_(publicoCarrera_());
  const filas = hoja_().getDataRange().getValues().slice(1);
  const lista = filas
    .filter(f => f[1])
    .map(f => ({
      nombre: String(f[1]).trim().split(/\s+/)[0],
      inicial: String(f[2] || '').trim().charAt(0).toUpperCase(),
      equipo: f[5] ? Number(f[5]) : null,
      equipoNombre: f[6] ? String(f[6]) : '',
      espera: esEspera_(f)
    }));
  return json_(lista);
}

// Comprueba un equipo. Devuelve el texto del error o '' si todo está bien.
function validarEquipo_(filas, equipo, equipoNombre, telefono) {
  const delEquipo = filas.filter(f => Number(f[5]) === equipo);
  if (!delEquipo.length) {
    // Equipo nuevo: el nombre y el teléfono son obligatorios y el nombre no puede repetirse.
    if (!equipoNombre) return 'Ponle un nombre a tu equipo para crearlo.';
    if (filas.some(f => String(f[6]).trim().toLowerCase() === equipoNombre.toLowerCase())) {
      return 'Ya existe un equipo con ese nombre. Elige otro.';
    }
    if (!/^\+?\d{9,15}$/.test(telefono)) return 'Pon un teléfono de contacto válido para el equipo.';
  }
  if (delEquipo.length >= MAX_EQUIPO) return 'Ese equipo ya está completo. Elige otro.';
  return '';
}

// Alguien que se apuntó sin equipo se une a uno (o crea el suyo) desde la lista.
// Se identifica con el email con el que se inscribió.
function cambiarEquipo_(d) {
  const email = String(d.email || '').trim().toLowerCase();
  const equipo = Number(d.equipo) || 0;
  const equipoNombre = String(d.equipoNombre || '').trim().slice(0, 30);
  let telefono = String(d.telefono || '').replace(/[\s.\-()]/g, '').slice(0, 16);
  if (!email || !equipo) return { ok: false, error: 'Faltan datos.' };

  const hoja = hoja_();
  const datos = hoja.getDataRange().getValues();
  const i = datos.findIndex((f, n) => n > 0 && String(f[3]).trim().toLowerCase() === email);
  if (i < 1) return { ok: false, error: 'No encontramos ninguna inscripción con ese email.' };
  if (esEspera_(datos[i])) return { ok: false, error: 'Estás en la lista de espera: cuando tengas plaza podrás unirte a un equipo.' };
  if (datos[i][5]) return { ok: false, error: 'Ya estás en un equipo.' };

  if (!telefono) telefono = String(datos[i][8] || '').replace(/\D/g, '');   // usa el teléfono de su inscripción
  const otras = datos.slice(1).filter((f, n) => f[1] && n + 1 !== i);
  const error = validarEquipo_(otras, equipo, equipoNombre, telefono);
  if (error) return { ok: false, error: error };

  const nuevo = !otras.some(f => Number(f[5]) === equipo);
  hoja.getRange(i + 1, 6, 1, 2).setValues([[equipo, nuevo ? equipoNombre : '']]);
  return { ok: true, nombre: String(datos[i][1]).split(' ')[0] };
}

// Busca la fila de una persona por su email. Devuelve { hoja, datos, i } o { error }.
function buscarPersona_(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return { error: 'Escribe tu email.' };
  const hoja = hoja_();
  const datos = hoja.getDataRange().getValues();
  const i = datos.findIndex((f, n) => n > 0 && String(f[3]).trim().toLowerCase() === email);
  if (i < 1) return { error: 'No encontramos ninguna inscripción con ese email.' };
  return { hoja: hoja, datos: datos, i: i };
}

// El nombre del equipo y su teléfono viven en la fila de quien lo creó.
// Si esa persona se va, se los pasamos a otro miembro para que el equipo no pierda su nombre.
function liberarEquipo_(hoja, datos, i) {
  const equipo = Number(datos[i][5]);
  const nombre = datos[i][6];
  if (!equipo || !nombre) return;
  const heredero = datos.findIndex((f, n) => n > 0 && n !== i && Number(f[5]) === equipo);
  if (heredero > 0) {
    hoja.getRange(heredero + 1, 7).setValue(nombre);
  }
}

// Salirse del equipo: vuelve a "Buscan equipo".
function salirEquipo_(d) {
  const r = buscarPersona_(d.email);
  if (r.error) return { ok: false, error: r.error };
  if (!r.datos[r.i][5]) return { ok: false, error: 'No estás en ningún equipo.' };
  liberarEquipo_(r.hoja, r.datos, r.i);
  r.hoja.getRange(r.i + 1, 6, 1, 2).setValues([['', '']]);
  return { ok: true, nombre: String(r.datos[r.i][1]).split(' ')[0] };
}

// Darse de baja: se borra la inscripción y se libera la plaza.
// Si ya está confirmada o pagada, hay que pedirlo a la organización.
function baja_(d) {
  const r = buscarPersona_(d.email);
  if (r.error) return { ok: false, error: r.error };
  const estado = String(r.datos[r.i][7] || '').trim().toLowerCase();
  const enEspera = esEspera_(r.datos[r.i]);
  if (estado && estado !== 'pendiente de pago' && !enEspera) {
    return { ok: false, error: 'Tu inscripción ya está confirmada. Escríbenos a Olmedorebeca@hotmail.com para darte de baja.' };
  }
  liberarEquipo_(r.hoja, r.datos, r.i);
  r.hoja.deleteRow(r.i + 1);
  // Si quien se va tenía plaza, la primera persona de la lista de espera pasa a tenerla.
  if (!enEspera) {
    const datos = r.hoja.getDataRange().getValues();
    const k = datos.findIndex((f, n) => n > 0 && f[1] && esEspera_(f));
    if (k > 0) r.hoja.getRange(k + 1, 8).setValue('Pendiente de pago');
  }
  return { ok: true, nombre: String(r.datos[r.i][1]).split(' ')[0] };
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const d = JSON.parse(e.postData.contents);
    // La carrera del día del evento: la maneja el juez con su código, aunque las inscripciones ya estén cerradas.
    if (String(d.accion || '').indexOf('carrera') === 0) return json_(carrera_(d));
    if (new Date() >= CIERRE) {
      return json_({ ok: false, error: 'Las inscripciones y los cambios se cerraron a las 00:00 del domingo 20 de diciembre.' });
    }
    if (d.accion === 'cambiarEquipo') return json_(cambiarEquipo_(d));
    if (d.accion === 'salirEquipo') return json_(salirEquipo_(d));
    if (d.accion === 'baja') return json_(baja_(d));
    const nombre = String(d.nombre || '').trim().slice(0, 60);
    const apellidos = String(d.apellidos || '').trim().slice(0, 100);
    const email = String(d.email || '').trim().toLowerCase().slice(0, 120);
    if (!nombre || !apellidos || !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) {
      return json_({ ok: false, error: 'Revisa nombre, apellidos y email.' });
    }

    const hoja = hoja_();
    const filas = hoja.getDataRange().getValues().slice(1).filter(f => f[1]);

    if (filas.some(f => String(f[3]).toLowerCase() === email)) {
      return json_({ ok: false, error: 'Ya existe una inscripción con ese email.' });
    }
    const imagen = d.imagen === 'Sí' ? 'Sí' : 'No';
    const telefono = String(d.telefono || '').replace(/[\s.\-()]/g, '').slice(0, 16);
    if (!/^\+?\d{9,15}$/.test(telefono)) {
      return json_({ ok: false, error: 'Escribe un teléfono válido (9 cifras).' });
    }

    // Plazas cubiertas: se apunta a la lista de espera, sin equipo.
    const conPlaza = filas.filter(f => !esEspera_(f)).length;
    if (conPlaza >= MAX_PARTICIPANTES) {
      hoja.appendRow([
        new Date(), nombre, apellidos, email,
        String(d.club || '').slice(0, 80),
        '', '', ESPERA, "'" + telefono, imagen
      ]);
      const puesto = filas.filter(f => esEspera_(f)).length + 1;
      return json_({ ok: true, espera: true, puesto: puesto });
    }

    const equipo = d.equipo ? Number(d.equipo) : '';
    const equipoNombre = String(d.equipoNombre || '').trim().slice(0, 30);
    if (equipo) {
      const error = validarEquipo_(filas, equipo, equipoNombre, telefono);
      if (error) return json_({ ok: false, error: error });
    }

    hoja.appendRow([
      new Date(), nombre, apellidos, email,
      String(d.club || '').slice(0, 80),
      equipo,
      equipoNombre,
      'Pendiente de pago',
      "'" + telefono,
      imagen
    ]);
    return json_({ ok: true });
  } catch (err) {
    return json_({ ok: false, error: 'No se pudo guardar. Inténtalo de nuevo.' });
  } finally {
    lock.releaseLock();
  }
}


// ===== Carrera virtual en directo (la maneja el juez con un código) =====
// El código se queda aquí, en el servidor: no aparece en la web. Cámbialo cuando quieras.
const CODIGO_JUEZ = '123987';
const META_M = 10000;        // metros de la carrera
const RITMO_M = 100;         // cada equipo avanza 100 m...
const RITMO_MS = 120000;     // ...cada 2 minutos

function estadoCarrera_() {
  const s = PropertiesService.getScriptProperties().getProperty('carrera');
  return s ? JSON.parse(s) : { estado: 'esperando', inicio: null, act: null, fin: null, base: {}, llegada: {} };
}
function guardarCarrera_(c) {
  PropertiesService.getScriptProperties().setProperty('carrera', JSON.stringify(c));
}
function publicoCarrera_() {
  const c = estadoCarrera_();
  c.ok = true; c.ahora = Date.now(); c.meta = META_M; c.ritmoM = RITMO_M; c.ritmoMs = RITMO_MS;
  return c;
}
// Lee los metros que manda el juez: un número por equipo, entre 0 y la meta.
function leerMetros_(d, ids) {
  const out = {};
  for (const id of ids) {
    const v = Number(String((d.metros || {})[id]).replace(',', '.'));
    if (!isFinite(v) || v < 0 || v > META_M) return null;
    out[id] = Math.round(v);
  }
  return out;
}
function carrera_(d) {
  const props = PropertiesService.getScriptProperties();
  const ahora = Date.now();
  const f = JSON.parse(props.getProperty('fallos') || '{"n":0,"hasta":0}');
  if (f.hasta > ahora) return { ok: false, error: 'Demasiados intentos. Espera unos minutos.' };
  if (String(d.codigo || '') !== CODIGO_JUEZ) {
    f.n++; if (f.n >= 8) { f.hasta = ahora + 10 * 60000; f.n = 0; }
    props.setProperty('fallos', JSON.stringify(f));
    return { ok: false, error: 'Código incorrecto.' };
  }
  props.setProperty('fallos', '{"n":0,"hasta":0}');
  const c = estadoCarrera_();
  const ids = (Array.isArray(d.ids) ? d.ids : []).map(Number).filter(n => n > 0).slice(0, 20);

  if (d.accion === 'carreraLogin') return publicoCarrera_();
  if (d.accion === 'carreraEmpezar') {
    if (c.estado !== 'esperando') return { ok: false, error: 'La carrera ya ha empezado.' };
    if (!ids.length) return { ok: false, error: 'No hay equipos en la carrera.' };
    c.base = {}; ids.forEach(id => { c.base[id] = { m: 0, t: ahora }; });
    c.estado = 'en_curso'; c.inicio = ahora; c.act = ahora; c.llegada = {};
  } else if (d.accion === 'carreraActualizar' || d.accion === 'carreraCerrar') {
    if (c.estado !== 'en_curso') return { ok: false, error: 'La carrera no está en curso.' };
    const m = leerMetros_(d, Object.keys(c.base).map(Number));
    if (!m) return { ok: false, error: 'Revisa los metros: un número entre 0 y ' + META_M + ' para cada equipo.' };
    const previo = c.base;
    c.base = {};
    for (const id in m) c.base[id] = { m: m[id], t: ahora };
    c.act = ahora;
    if (d.accion === 'carreraCerrar') {
      // Desempate entre equipos que llegan a la meta: el que antes habría llegado con el ritmo anterior.
      c.llegada = {};
      for (const id in m) if (m[id] >= META_M) {
        const b = previo[id]; c.llegada[id] = b ? b.t + (META_M - b.m) / RITMO_M * RITMO_MS : ahora;
      }
      c.estado = 'cerrada'; c.fin = ahora;
    }
  } else if (d.accion === 'carreraReiniciar') {
    props.deleteProperty('carrera');
    return publicoCarrera_();
  } else {
    return { ok: false, error: 'Acción desconocida.' };
  }
  guardarCarrera_(c);
  return publicoCarrera_();
}
