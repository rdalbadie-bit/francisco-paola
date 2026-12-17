/** @OnlyCurrentDoc */
/**
 * Invitación de Francisco y Paola: lista de invitados y confirmaciones.
 *
 * Hojas:
 *  - Invitados: una fila por invitación (persona sola o con acompañante). Si las columnas de
 *    acompañante están vacías, la persona fue invitada sola. Si no se sabe el nombre del
 *    acompañante, escribir "Acompañante". El código, el link y el botón "Enviar" se crean solos.
 *    Para enviar de a un clic: menú Invitación → Enviar invitaciones (barra lateral).
 *  - Confirmaciones: una fila por persona que responde.
 *  - Mensaje: textos de WhatsApp (se pueden editar).
 *  - Resumen: totales, alimentación y canciones.
 *  - Mesas: una fila por mesa (nombre, capacidad, si "Sugerir mesas" puede llenarla), con su ocupación, nombres y
 *    alimentación; los confirmados sin mesa y la lista de grupos. En Invitados, "Grupo" y "Mesa" van en N y O.
 *
 * La invitación usa esta planilla como "aplicación web":
 *  - doGet(?id=código)  -> quién invita, nombre del invitado y del acompañante, y su respuesta si ya respondió.
 *                          Desde el 5 de marzo de 2027 también su mesa.
 *  - doPost(respuesta)  -> guarda la confirmación de cada persona.
 *  - doPost({accion:'enviada', codigo, toque:1}) -> anota en Invitados (columna P) que se tocó "Enviar por
 *    WhatsApp" en enviar.html.
 *  - doPost({accion:'abierta', codigo, toque:1}) -> anota en Invitados (columna Q) la primera vez que se tocó el
 *    sello de la invitación desde ese link personal.
 */

const LINK_BASE = 'https://rdalbadie-bit.github.io/francisco-paola/?i=';
const ENVIAR_BASE = 'https://rdalbadie-bit.github.io/francisco-paola/enviar.html';   // anota "Enviada" y abre WhatsApp
const VERDE = ['#DDE8CF', '#3B4A1F'];
// El plazo para confirmar es el 6 de febrero de 2027. Desde el 7 la respuesta se acepta igual, pero se marca en amarillo
// (fecha en Invitados y Confirmaciones) y se cuenta en el Resumen.
const PLAZO = 'DATE(2027,2,7)';
const AMARILLO = ['#FFE8A3', '#6B4A00'];
// Desde el día antes del matrimonio (viernes 5 de marzo de 2027, hora de Chile), cada link muestra la mesa de esa
// invitación (Invitados, columna O) arriba del sobre. Antes de esa fecha la mesa no viaja por el link.
const MESA_DESDE = new Date('2027-03-05T00:00:00-03:00');

const H_INV = ['Código', 'Invitado de', 'Nombre', 'Apellido', 'Nombre acompañante', 'Apellido acompañante',
  'Teléfono', 'Link personal', 'Enviar por WhatsApp', 'Respondió', 'Asiste invitado', 'Asiste acompañante',
  'Personas confirmadas', 'Grupo', 'Mesa'];
const GRUPOS = ['Familia Francisco', 'Familia Paola', 'Amigos Francisco', 'Amigos Paola', 'Trabajo', 'Otros'];
const MESAS_INICIALES = 20;          // mesas que se crean la primera vez (se pueden agregar o quitar en la hoja Mesas)
const CAPACIDAD_MESA = 10;
const H_CONF = ['Fecha', 'Código', 'Invitado de', 'Tipo', 'Nombre', 'Apellido', 'Asiste', 'Alimentación',
  'Canción infaltable'];

const FIN = ' a celebrar con nosotros el sábado 6 de marzo de 2027 en el Fundo Las Pataguas, El Tabo. ';
const MSJ_SOLO = '¡Hola, {nombre}! ¡Nos casamos! {novio} y yo queremos invitarte' + FIN +
  'Abre tu invitación y confírmanos aquí: {link}';
const MSJ_PAREJA = '¡Hola, {nombre} y {acompañante}! ¡Nos casamos! {novio} y yo queremos invitarlos' + FIN +
  'Abran su invitación y confírmennos aquí: {link}';
const MSJ_SIN_NOMBRE = '¡Hola, {nombre} y acompañante! ¡Nos casamos! {novio} y yo queremos invitarlos' + FIN +
  'Abran su invitación y confírmennos aquí: {link}';

/* ---------- Menú ---------- */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('Invitación')
    .addItem('Enviar invitaciones', 'panelEnvio')
    .addSeparator()
    .addItem('Crear códigos que falten', 'codigosFaltantes')
    .addSeparator()
    .addItem('Sugerir mesas', 'sugerirMesas')
    .addSeparator()
    .addItem('Borrar respuestas de invitaciones borradas', 'borrarRespuestasHuerfanas')
    .addToUi();
}

// Borra de Confirmaciones las respuestas cuyo código ya no está en Invitados (las que dicen "Invitación borrada").
// Primero muestra cuáles son y pide confirmar. Las respuestas del link general no se tocan.
function borrarRespuestasHuerfanas() {
  const ui = SpreadsheetApp.getUi();
  const antes = respuestasHuerfanas_();
  if (!antes.length) { ui.alert('No hay respuestas de invitaciones borradas.'); return; }
  const nombres = antes.map(h => '• ' + h.nombre + ' (' + h.codigo + ')');
  const lista = nombres.slice(0, 15).join('\n') + (nombres.length > 15 ? '\n… y ' + (nombres.length - 15) + ' más' : '');
  const resp = ui.alert('Borrar respuestas de invitaciones borradas',
    (antes.length === 1 ? 'Esta respuesta es de una invitación que' : 'Estas ' + antes.length + ' respuestas son de invitaciones que') +
    ' ya no está' + (antes.length === 1 ? '' : 'n') + ' en Invitados:\n\n' + lista +
    '\n\n' + (antes.length === 1 ? '¿Borrarla? Si fue un error, se recupera' : '¿Borrarlas? Si fue un error, se recuperan') +
    ' en Archivo → Historial de versiones.', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();             // el mismo candado que usa doPost al guardar
  if (!lock.tryLock(15000)) { ui.alert('Se está guardando una confirmación. Intenta de nuevo en un momento.'); return; }
  let n = 0;
  try {
    // Se vuelve a revisar con el candado puesto: solo se borra lo que se mostró y sigue sin invitación.
    const mostrados = new Set(antes.map(h => h.codigo));
    const filas = respuestasHuerfanas_().filter(h => mostrados.has(h.codigo)).map(h => h.fila);
    const conf = SpreadsheetApp.getActive().getSheetByName('Confirmaciones');
    if (filas.length && conf.getMaxRows() - 1 <= filas.length) conf.insertRowsAfter(conf.getMaxRows(), 10);
    for (let k = filas.length - 1; k >= 0;) {            // de abajo hacia arriba, juntando filas seguidas
      let j = k;
      while (j > 0 && filas[j - 1] === filas[j] - 1) j--;
      conf.deleteRows(filas[j], k - j + 1);
      n += k - j + 1;
      k = j - 1;
    }
  } finally {
    lock.releaseLock();
  }
  ui.alert(n === 1 ? 'Listo: se borró 1 respuesta.' : 'Listo: se borraron ' + n + ' respuestas.');
}

// Respuestas de Confirmaciones cuyo código no está en Invitados (la misma regla de la columna "Estado").
function respuestasHuerfanas_() {
  const ss = SpreadsheetApp.getActive();
  const inv = ss.getSheetByName('Invitados'), conf = ss.getSheetByName('Confirmaciones');
  const ni = inv.getLastRow() - 1, nc = conf.getLastRow() - 1;
  if (nc < 1) return [];
  const codigos = new Set(ni > 0 ? inv.getRange(2, 1, ni, 1).getValues().map(r => normaliza_(r[0])).filter(String) : []);
  const out = [];
  conf.getRange(2, 1, nc, 6).getValues().forEach((r, i) => {
    const c = normaliza_(r[1]);
    if (String(r[0]).trim() === '' || !c || c.indexOf('general-') === 0 || codigos.has(c)) return;
    out.push({ fila: i + 2, codigo: c, nombre: (String(r[4]).trim() + ' ' + String(r[5]).trim()).trim() || '(sin nombre)' });
  });
  return out;
}

/* ---------- Mesas ---------- */
// Sienta a las invitaciones confirmadas que todavía no tienen mesa, en las mesas marcadas con ✓ en la hoja Mesas.
// Junta a cada grupo cuando cabe, nunca pasa la capacidad y nunca cambia una mesa ya puesta (a mano o antes).
function sugerirMesas() {
  const ui = SpreadsheetApp.getUi();
  const plan = planMesas_();
  if (!plan.pendientes) { ui.alert('Todas las invitaciones confirmadas ya tienen mesa.'); return; }
  if (!plan.asignar.length) {
    ui.alert('No quedan lugares libres en las mesas marcadas con ✓ en la hoja Mesas. Agrega mesas o aumenta su capacidad.');
    return;
  }
  const personas = plan.asignar.reduce((s, a) => s + a.personas, 0);
  const faltan = plan.sinLugar.length
    ? '\n\nNo alcanzan los lugares para: ' + nombres_(plan.sinLugar.map(c => c.nombre)) + '. Agrega mesas o aumenta su capacidad.' : '';
  const resp = ui.alert('Sugerir mesas',
    'Se sentará a ' + cuenta_(plan.asignar.length, 'invitación', 'invitaciones') + ' (' + cuenta_(personas, 'persona', 'personas') +
    ') en las mesas marcadas con ✓, juntando a cada grupo. Las invitaciones que ya tienen mesa no cambian.' + faltan +
    '\n\n¿Continuar? Después puedes cambiar cualquier mesa a mano en Invitados, columna Mesa.', ui.ButtonSet.YES_NO);
  if (resp !== ui.Button.YES) return;
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) { ui.alert('Se está guardando una confirmación. Intenta de nuevo en un momento.'); return; }
  let hechas = 0, gente = 0;
  try {
    const inv = SpreadsheetApp.getActive().getSheetByName('Invitados');
    planMesas_().asignar.forEach(a => { inv.getRange(a.fila, 15).setValue(a.mesa); hechas++; gente += a.personas; });
  } finally {
    lock.releaseLock();
  }
  ui.alert('Listo: se sentó a ' + cuenta_(hechas, 'invitación', 'invitaciones') + ' (' + cuenta_(gente, 'persona', 'personas') +
    '). Revisa la hoja Mesas.');
}

// Calcula, sin escribir nada, en qué mesa iría cada invitación confirmada que no tiene mesa.
// Una invitación ocupa lo que confirmó; si aún no responde, ocupa sus lugares invitados (quedan reservados).
function planMesas_() {
  const ss = SpreadsheetApp.getActive();
  const inv = ss.getSheetByName('Invitados'), mes = ss.getSheetByName('Mesas');
  const ni = inv.getLastRow() - 1, nm = mes ? mes.getLastRow() - 1 : 0;
  const mesas = [], porClave = {};
  if (nm > 0) mes.getRange(2, 1, nm, 3).getValues().forEach(r => {
    const clave = String(r[0]).trim();
    if (!clave || porClave[clave]) return;
    porClave[clave] = { nombre: r[0], libres: Number(r[1]) || 0, sugerir: r[2] === true, grupos: {} };
    mesas.push(porClave[clave]);
  });
  const candidatas = [];
  if (ni > 0) inv.getRange(2, 1, ni, 15).getValues().forEach((r, i) => {
    const d = r.map(x => (x instanceof Date ? 'fecha' : String(x).trim()));
    if (!d[2]) return;
    const grupo = d[13], respondio = d[9] !== '', confirmadas = Number(r[12]) || 0;
    if (d[14]) {
      const m = porClave[d[14]];
      const ocupa = respondio ? confirmadas : 1 + (d[4] ? 1 : 0);
      if (m && ocupa) { m.libres -= ocupa; m.grupos[grupo] = (m.grupos[grupo] || 0) + ocupa; }
    } else if (respondio && confirmadas > 0) {
      candidatas.push({ fila: i + 2, grupo, personas: confirmadas, nombre: (d[2] + ' ' + d[3]).trim() + (d[4] ? ' y ' + (d[4] + ' ' + d[5]).trim() : '') });
    }
  });

  // Grupos más grandes primero; dentro de cada grupo, las invitaciones más grandes primero.
  const grupos = {};
  candidatas.forEach(c => (grupos[c.grupo] = grupos[c.grupo] || []).push(c));
  const orden = Object.keys(grupos).map(g => ({
    g, lista: grupos[g].sort((a, b) => b.personas - a.personas || a.fila - b.fila),
    total: grupos[g].reduce((s, c) => s + c.personas, 0)
  })).sort((a, b) => b.total - a.total || (a.g < b.g ? -1 : a.g > b.g ? 1 : 0));
  const usables = mesas.filter(m => m.sugerir);
  const asignar = [], sinLugar = [];
  const pon = (c, m) => {
    m.libres -= c.personas;
    m.grupos[c.grupo] = (m.grupos[c.grupo] || 0) + c.personas;
    asignar.push({ fila: c.fila, mesa: m.nombre, personas: c.personas, nombre: c.nombre });
  };
  // La mesa con espacio donde ya hay más gente de ese grupo ("" = sin grupo, no cuenta como grupo).
  const conSuGrupo = (g, caben) => (g ? caben.filter(m => m.grupos[g]).sort((a, b) => b.grupos[g] - a.grupos[g])[0] : null);
  // 1) Primero, quien ya tiene a su grupo sentado en una mesa con espacio va con ellos (antes de que otro grupo la ocupe).
  const faltan = [];
  orden.forEach(({ g, lista }) => lista.forEach(c => {
    const m = conSuGrupo(g, usables.filter(x => x.libres >= c.personas));
    if (m) pon(c, m); else faltan.push(c);
  }));
  // 2) El resto, grupo por grupo: con su grupo si ya hay; si no, una mesa vacía donde quepa todo lo que falta del grupo
  //    (así cada grupo tiene su mesa mientras haya mesas libres); si no hay, la mesa más justa donde quepa todo;
  //    y si el grupo no cabe entero en ninguna, la mesa con más lugares libres.
  const vacia = m => !Object.keys(m.grupos).length;
  orden.forEach(({ g }) => {
    const lista = faltan.filter(c => c.grupo === g);
    let resto = lista.reduce((s, c) => s + c.personas, 0);
    lista.forEach(c => {
      const caben = usables.filter(m => m.libres >= c.personas);
      const cabeTodo = caben.filter(m => m.libres >= resto);
      const elegida = conSuGrupo(g, caben) ||
        cabeTodo.filter(vacia)[0] ||
        cabeTodo.sort((a, b) => a.libres - b.libres)[0] ||
        caben.slice().sort((a, b) => b.libres - a.libres)[0];
      resto -= c.personas;
      if (elegida) pon(c, elegida); else sinLugar.push(c);
    });
  });
  return { asignar, sinLugar, pendientes: candidatas.length };
}

function cuenta_(n, uno, varios) { return n + ' ' + (n === 1 ? uno : varios); }
function nombres_(lista) {
  return lista.slice(0, 10).join(', ') + (lista.length > 10 ? ' y ' + (lista.length - 10) + ' más' : '');
}

/* ---------- Armar la planilla ---------- */
function configurar() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone('America/Santiago');
  ss.setSpreadsheetLocale('en_US');   // las fórmulas de abajo usan comas como separador

  // Si las hojas tienen el formato anterior y están vacías, se limpian. Con el formato nuevo no se borra nada.
  // Si el encabezado no calza pero hay invitados o respuestas, se detiene sin tocar nada.
  const unica = ss.getSheets();
  if (unica.length === 1 && unica[0].getLastRow() === 0 && unica[0].getName() !== 'Invitados') unica[0].setName('Invitados');
  const previa = ss.getSheetByName('Invitados');
  const nuevoFormato = previa && previa.getRange('B1').getValue() === 'Invitado de';
  if (!nuevoFormato) {
    const conDatos = ['Invitados', 'Confirmaciones'].filter(n => { const s = ss.getSheetByName(n); return s && s.getLastRow() > 1; });
    if (conDatos.length) {
      throw new Error('configurar(): ' + conDatos.join(' y ') + ' tiene(n) datos y el encabezado de Invitados!B1 no es ' +
        '"Invitado de". No se borró nada. Revisa los encabezados antes de volver a ejecutar.');
    }
    ['Invitados', 'Confirmaciones', 'Mensaje'].forEach(n => {
      const s = ss.getSheetByName(n);
      if (s) { s.clear(); s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).clearDataValidations().clearNote(); }
    });
  }

  const inv = hoja_(ss, 'Invitados', H_INV);
  const conf = hoja_(ss, 'Confirmaciones', H_CONF);
  const men = ss.getSheetByName('Mensaje') || ss.insertSheet('Mensaje');
  const res = ss.getSheetByName('Resumen') || ss.insertSheet('Resumen');

  // Textos de WhatsApp (editables)
  if (!nuevoFormato) {
    men.getRange('A1:B4').setValues([
      ['Invitado solo', MSJ_SOLO],
      ['Con acompañante (con nombre)', MSJ_PAREJA],
      ['Con acompañante (sin nombre)', MSJ_SIN_NOMBRE],
      ['Cómo funciona', '{nombre} y {acompañante} salen de la hoja Invitados. {novio} es "Paola" si la persona ' +
        'es invitada de Francisco, y "Francisco" si es invitada de Paola. {link} es el link personal. ' +
        'Para un acompañante sin nombre, escribe "Acompañante" en "Nombre acompañante".']
    ]);
    men.getRange('A1:A4').setFontWeight('bold');
    men.setColumnWidth(1, 220); men.setColumnWidth(2, 640);
    men.getRange('B1:B4').setWrap(true);
  }

  // Invitados: link personal y botón de WhatsApp
  formulasInvitados_(inv);
  inv.getRange('B2:B').setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInList(['Francisco', 'Paola'], true).setAllowInvalid(false).build());
  inv.getRange('G2:G').setNumberFormat('@');
  inv.getRange('J2:J').setNumberFormat('dd-mm-yyyy hh:mm');
  [80, 100, 130, 130, 140, 140, 120, 300, 130, 120, 100, 120, 100].forEach((w, i) => inv.setColumnWidth(i + 1, w));
  inv.getRange('A1:M1').setBackground('#3A5799').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  inv.getRange('B1').setNote('Elige Francisco o Paola: cambia quién firma el mensaje.');
  inv.getRange('E1').setNote('Vacío = invitado solo. Si no sabes el nombre, escribe "Acompañante".');

  if (inv.getLastRow() < 2) {
    inv.getRange('B2:G4').setValues([
      ['Francisco', 'Juan (ejemplo)', 'Pérez', 'María', 'Soto', ''],
      ['Paola', 'Carmen (ejemplo)', 'Rojas', 'Acompañante', '', ''],
      ['Paola', 'Pedro (ejemplo)', 'Díaz', '', '', '']
    ]);
    codigosFaltantes();
  }

  formulasConfirmaciones_(conf);
  armaMesas_(ss);        // antes que el Resumen: su tabla por grupo apunta a la hoja Mesas
  armaResumen_(res);
  avisosAutomaticas_(ss);

  colorearCampos();
  ss.setActiveSheet(inv);
  return 'Planilla lista';
}

// Aplica las fórmulas, formatos y el Resumen actuales SIN tocar los datos. Se ejecuta una vez desde el editor
// cuando cambia el programa (configurar() hace lo mismo al armar la planilla).
function actualizarPlanilla() {
  const ss = SpreadsheetApp.getActive();
  formulasInvitados_(ss.getSheetByName('Invitados'));
  formulasConfirmaciones_(ss.getSheetByName('Confirmaciones'));
  armaMesas_(ss);
  armaResumen_(ss.getSheetByName('Resumen'));
  avisosAutomaticas_(ss);
  return 'Planilla actualizada';
}

// Columnas que se llenan solas: si alguien escribe ahí a mano, Google avisa antes (se puede seguir igual).
// Un dato escrito a mano en esas columnas bloquea la fórmula del título y aparece #REF!.
// Solo es un aviso: no bloquea a nadie ni al programa, así que las respuestas se siguen guardando.
function avisosAutomaticas_(ss) {
  const MARCA = 'Se llena sola';
  const quita = (sh, tipo) => sh.getProtections(tipo).forEach(p => {
    if (String(p.getDescription()).indexOf(MARCA) === 0) p.remove();
  });
  const rangos = [
    ['Invitados', 'H1:M', 'link personal, botón Enviar y respuestas'],
    ['Confirmaciones', 'J1:K', 'estado y mesa de cada respuesta'],
    ['Mesas', 'D1:I', 'ocupación, nombres y alimentación de cada mesa'],
    ['Mesas', 'K1:M', 'confirmados que aún no tienen mesa']];
  [...new Set(rangos.map(r => r[0]))].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh) quita(sh, SpreadsheetApp.ProtectionType.RANGE);
  });
  rangos.forEach(([nombre, rango, que]) => {
    const sh = ss.getSheetByName(nombre);
    if (sh) sh.getRange(rango).protect().setDescription(MARCA + ': ' + que + '. No escribir aquí.').setWarningOnly(true);
  });
  const res = ss.getSheetByName('Resumen');
  quita(res, SpreadsheetApp.ProtectionType.SHEET);
  res.protect().setDescription(MARCA + ': todo el Resumen se calcula solo.').setWarningOnly(true);
}

// Regla de formato condicional que reemplaza a la anterior con la misma marca (para no duplicarla).
function reglaFormato_(sh, marca, formula, rango, fondo, letra) {
  const reglas = sh.getConditionalFormatRules().filter(r => {
    const c = r.getBooleanCondition();
    return !(c && String(c.getCriteriaValues()[0] || '').indexOf(marca) >= 0);
  });
  let b = SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(formula).setBackground(fondo).setRanges([rango]);
  if (letra) b = b.setFontColor(letra);
  reglas.push(b.build());
  sh.setConditionalFormatRules(reglas);
}

// Invitados: link personal (H) y botón "Enviar" (I). "Enviar" aparece solo con código y un teléfono que calce:
// celular chileno (9 dígitos que empiezan con 9, o 56 9 + 8 dígitos) o un número extranjero con su código de país
// (10 a 15 dígitos que no empiezan con 56). Si no calza, dice "Revisar teléfono" y la celda G se pinta.
function formulasInvitados_(inv) {
  inv.getRange('H1').setFormula('={"Link personal"; ARRAYFORMULA(IF((C2:C="")+(A2:A=""),, "' + LINK_BASE + '"&A2:A))}');
  // Solo dígitos, y sin el "00" de marcación internacional (0056 9… = +56 9…)
  const t = 'REGEXREPLACE(REGEXREPLACE(TO_TEXT(G2:G),"[^0-9]",""),"^00","")', L = 'LEN(' + t + ')';
  const calza = '((' + L + '=9)*(LEFT(' + t + ',1)="9")+(' + L + '=11)*(LEFT(' + t + ',3)="569")' +
    '+(LEFT(' + t + ',2)<>"56")*(' + L + '>=10)*(' + L + '<=15)*(1-(' + L + '=10)*(LEFT(' + t + ',1)="9")))';
  const texto = 'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(' +
    // Con acompañante si E o F tienen algo (igual que la invitación y el panel); sin nombre si E está vacío o dice "Acompañante"
    'IF((E2:E="")*(F2:F=""),Mensaje!$B$1,IF((E2:E="")+REGEXMATCH(LOWER(E2:E),"^acompa"),Mensaje!$B$3,Mensaje!$B$2)),' +
    '"{nombre}",C2:C),"{acompañante}",E2:E),"{novio}",IF(B2:B="Francisco","Paola","Francisco")),"{link}",H2:H)';
  // "Enviar" abre enviar.html; su botón "Enviar por WhatsApp" anota la fecha en P y abre WhatsApp.
  // Los datos van después del # (no viajan a ningún servidor): i = código, n = celular, t = mensaje.
  inv.getRange('I1').setFormula('={"Enviar por WhatsApp"; ARRAYFORMULA(IF((C2:C="")+(G2:G=""),, IF(B2:B="", "Falta: Invitado de", ' +
    'IF(A2:A="", "Falta el código", IF(' + calza + '=0, "Revisar teléfono", ' +
    'HYPERLINK("' + ENVIAR_BASE + '#i="&A2:A&"&n="&IF(' + L + '=9,"56","")&' + t + '&"&t="&ENCODEURL(' + texto + '),"Enviar"))))))}');
  inv.getRange('G1').setNote('Celular chileno: 9 1234 5678 o +56 9 1234 5678. Extranjero: con su código de país ' +
    '(ej.: +54 9 11 1234 5678). Si el número no calza, en vez de "Enviar" aparece "Revisar teléfono" y la celda se pinta.');
  const t1 = 'REGEXREPLACE(REGEXREPLACE(TO_TEXT($G2),"[^0-9]",""),"^00","")', L1 = 'LEN(' + t1 + ')';
  reglaFormato_(inv, 'TO_TEXT($G2)',
    '=AND($G2<>"",NOT(OR(AND(' + L1 + '=9,LEFT(' + t1 + ',1)="9"),AND(' + L1 + '=11,LEFT(' + t1 + ',3)="569"),' +
    'AND(LEFT(' + t1 + ',2)<>"56",' + L1 + '>=10,' + L1 + '<=15,NOT(AND(' + L1 + '=10,LEFT(' + t1 + ',1)="9"))))))',
    inv.getRange('G2:G'), '#F8D7DA', '#8A1C2B');
  // Respuestas tardías (después del 6 de febrero): fecha y respuesta en amarillo
  reglaFormato_(inv, '$J2>=', '=AND($J2<>"",$J2>=' + PLAZO + ')', inv.getRange('J2:M'), AMARILLO[0], AMARILLO[1]);
  inv.getRange('J1').setNote('Fecha de la última respuesta. En amarillo: respondió o cambió su respuesta después del ' +
    '6 de febrero (el plazo para confirmar).');

  // P "Enviada": fecha en que se tocó "Enviar por WhatsApp" en enviar.html. Con fecha, "Enviar" se pinta verde.
  // Se puede borrar a mano (por ejemplo, si al final no se mandó el mensaje).
  if (inv.getMaxColumns() < 16) inv.insertColumnsAfter(inv.getMaxColumns(), 16 - inv.getMaxColumns());
  inv.getRange('P1').setValue('Enviada').setBackground('#3A5799').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  inv.getRange('P2:P').setNumberFormat('dd-mm-yyyy hh:mm');
  inv.setColumnWidth(16, 120);
  inv.getRange('P1').setNote('Se llena sola: tocas "Enviar", y en la página que se abre, "Enviar por WhatsApp". Ahí queda ' +
    'la fecha y la celda "Enviar" se pinta verde. Si al final no mandaste el mensaje, borra la fecha.');
  reglaFormato_(inv, '$P2<>""', '=$P2<>""', inv.getRange('I2:I'), VERDE[0], VERDE[1]);

  // Q "Abrió": primera vez que se abrió el sobre desde el link personal (lo anota la invitación).
  if (inv.getMaxColumns() < 17) inv.insertColumnsAfter(inv.getMaxColumns(), 17 - inv.getMaxColumns());
  inv.getRange('Q1').setValue('Abrió').setBackground('#3A5799').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  inv.getRange('Q2:Q').setNumberFormat('dd-mm-yyyy hh:mm');
  inv.setColumnWidth(17, 120);
  inv.getRange('Q1').setNote('Se llena sola: primera vez que alguien abrió el sobre desde el link personal de esta fila. ' +
    'Si ustedes mismos abren el link de un invitado y tocan el sello, también queda anotado (se puede borrar).');

  // A "Código": rojo si se repite (una fila copiada entera). Con un código repetido la invitación no carga hasta corregirlo.
  reglaFormato_(inv, 'COUNTIF($A$2:$A', '=AND($A2<>"",COUNTIF($A$2:$A,$A2)>1)', inv.getRange('A2:A'), '#F8D7DA', '#8A1C2B');
  inv.getRange('A1').setNote('Se crea solo. Si se repite, se pinta de rojo y esas invitaciones no cargan hasta corregirlo ' +
    '(borra el código de la fila copiada: se crea uno nuevo). Para reemplazar a un invitado por otra persona, borra su ' +
    'código: se crea uno nuevo y se limpian sus respuestas y marcas. Si solo corriges un nombre, deja el código.');

  filtrosInvitados_(inv);
}

// Filtros en los títulos de Invitados, de A a Q (por ejemplo, "Invitado de" para ver solo los de cada novio).
// Si ya hay un filtro que llega hasta Q, se deja como está, con lo que cada uno haya filtrado.
function filtrosInvitados_(inv) {
  const previo = inv.getFilter();
  if (previo && previo.getRange().getLastColumn() >= 17) return;
  if (previo) previo.remove();
  inv.getRange(1, 1, inv.getMaxRows(), 17).createFilter();
}

// Confirmaciones: columna J "Estado". Si el código ya no está en Invitados (se borró o se cambió esa fila),
// dice "Invitación borrada", la fila se pinta y el Resumen no la cuenta.
function formulasConfirmaciones_(conf) {
  conf.getRange('J1').setFormula('={"Estado"; ARRAYFORMULA(IF(A2:A="",, IF((B2:B="")+(LEFT(B2:B,8)="general-"), "Vigente", ' +
    'IF(COUNTIF(Invitados!A2:A, B2:B), "Vigente", "Invitación borrada"))))}');
  conf.getRange('J1').setNote('"Invitación borrada" = el código ya no está en Invitados (se borró o se cambió esa fila). ' +
    'Esa respuesta no se cuenta en Resumen. Para borrarlas todas: menú Invitación → Borrar respuestas de invitaciones borradas.');
  // K "Mesa": la mesa de su invitación (columna O de Invitados), como texto.
  conf.getRange('K1').setFormula('={"Mesa"; ARRAYFORMULA(IF(A2:A="",, IFERROR(VLOOKUP(B2:B, {Invitados!A2:A, Invitados!O2:O}, 2, FALSE)&"", "")))}');
  conf.getRange('A2:A').setNumberFormat('dd-mm-yyyy hh:mm');
  [130, 70, 100, 100, 130, 130, 60, 160, 240, 130, 60].forEach((w, i) => conf.setColumnWidth(i + 1, w));
  conf.getRange('A1:K1').setBackground('#9E7D3D').setFontColor('#ffffff').setFontWeight('bold');
  reglaFormato_(conf, '$J2="Invitación borrada"', '=$J2="Invitación borrada"', conf.getRange('A2:K'), '#F8D7DA', '#8A1C2B');
  reglaFormato_(conf, '$A2>=', '=AND($A2<>"",$A2>=' + PLAZO + ')', conf.getRange('A2:A'), AMARILLO[0], AMARILLO[1]);
  conf.getRange('A1').setNote('Fecha de la respuesta. En amarillo: llegó después del 6 de febrero (el plazo para confirmar).');
}

// Resumen: totales que cuentan solo las respuestas vigentes (de invitaciones que siguen en la lista).
function armaResumen_(res) {
  res.clear();
  const vig = ',Confirmaciones!J2:J,"Vigente"';
  const asisten = extra => '=COUNTIFS(Confirmaciones!G2:G,"Sí"' + vig + extra + ')';
  const dieta = t => asisten(',Confirmaciones!H2:H,"' + t + '"');
  res.getRange('A1:B18').setValues([
    ['Invitaciones', '=COUNTA(Invitados!C2:C)'],
    ['Invitaciones de Francisco', '=COUNTIF(Invitados!B2:B,"Francisco")'],
    ['Invitaciones de Paola', '=COUNTIF(Invitados!B2:B,"Paola")'],
    ['Personas invitadas', '=B1+COUNTIF(Invitados!E2:E,"?*")'],
    ['Invitaciones con respuesta', '=COUNTA(Invitados!J2:J)'],
    ['Invitaciones sin respuesta', '=B1-B5'],
    ['Personas que asisten', asisten('')],
    ['… invitadas de Francisco', asisten(',Confirmaciones!C2:C,"Francisco"')],
    ['… invitadas de Paola', asisten(',Confirmaciones!C2:C,"Paola"')],
    ['Personas que no asisten', '=COUNTIFS(Confirmaciones!G2:G,"No"' + vig + ')'],
    ['Respuestas de invitaciones borradas (no se cuentan)', '=COUNTIF(Confirmaciones!J2:J,"Invitación borrada")'],
    ['Invitaciones que respondieron después del 6 de febrero', '=COUNTIF(Invitados!J2:J,">="&' + PLAZO + ')'],
    ['Alimentación de quienes asisten', 'Personas'],
    ['Ninguna', dieta('Ninguna')],
    ['Vegetariano', dieta('Vegetariano')],
    ['Vegano', dieta('Vegano')],
    ['Celíaco', dieta('Celíaco')],
    ['Otro', dieta('Otro*')]
  ]);
  res.getRange('D1:F1').setValues([['Alergias y restricciones (detalle)', '', 'Canciones pedidas']]);
  res.getRange('D2').setFormula('=IFERROR(ARRAYFORMULA(FILTER({Confirmaciones!E2:E&" "&Confirmaciones!F2:F, Confirmaciones!H2:H}, ' +
    'Confirmaciones!G2:G="Sí", Confirmaciones!H2:H<>"Ninguna", Confirmaciones!H2:H<>"", Confirmaciones!J2:J="Vigente")), "")');
  res.getRange('F2').setFormula('=IFERROR(FILTER(Confirmaciones!I2:I, Confirmaciones!I2:I<>"", Confirmaciones!J2:J="Vigente"), "")');

  // H:M "Personas por grupo": una fila por grupo de la lista (hoja Mesas, columna O), "Sin grupo" y "Total".
  // Cuenta las invitaciones de Invitados con su columna Grupo (N). "Sin grupo" = sin grupo o con uno que ya no está en la lista.
  res.getRange('H1:M1').setValues([['Personas por grupo', 'Invitaciones', 'Personas invitadas', 'Asisten', 'No asisten', 'Sin responder']]);
  res.getRange('H2').setFormula('=LET(nombre, Invitados!C2:C, acomp, Invitados!E2:E, grupo, Invitados!N2:N, ' +
    'respondio, Invitados!J2:J, asisteInv, Invitados!K2:K, asisteAco, Invitados!L2:L, confirmadas, Invitados!M2:M, ' +
    'grupos, UNIQUE(FILTER(Mesas!O2:O, Mesas!O2:O<>"")), ' +
    // Con MAP, un grupo a la vez: SUMIFS no se expande dentro de ARRAYFORMULA.
    'gInv, MAP(grupos, LAMBDA(x, COUNTIFS(grupo, x, nombre, "<>"))), ' +
    'gPer, MAP(grupos, LAMBDA(x, COUNTIFS(grupo, x, nombre, "<>") + COUNTIFS(grupo, x, nombre, "<>", acomp, "<>"))), ' +
    'gAsi, MAP(grupos, LAMBDA(x, SUMIFS(confirmadas, grupo, x, nombre, "<>"))), ' +
    'gNoAsi, MAP(grupos, LAMBDA(x, COUNTIFS(grupo, x, nombre, "<>", asisteInv, "No") + ' +
    'COUNTIFS(grupo, x, nombre, "<>", asisteAco, "No"))), ' +
    'gSinResp, MAP(grupos, LAMBDA(x, COUNTIFS(grupo, x, nombre, "<>", respondio, "") + ' +
    'COUNTIFS(grupo, x, nombre, "<>", acomp, "<>", respondio, ""))), ' +
    'tInv, COUNTIF(nombre, "<>"), tPer, tInv + COUNTIFS(nombre, "<>", acomp, "<>"), ' +
    'tAsi, SUMIFS(confirmadas, nombre, "<>"), ' +
    'tNoAsi, COUNTIFS(nombre, "<>", asisteInv, "No") + COUNTIFS(nombre, "<>", asisteAco, "No"), ' +
    'tSinResp, COUNTIFS(nombre, "<>", respondio, "") + COUNTIFS(nombre, "<>", acomp, "<>", respondio, ""), ' +
    'VSTACK(HSTACK(grupos, gInv, gPer, gAsi, gNoAsi, gSinResp), ' +
    '{"Sin grupo", tInv - SUM(gInv), tPer - SUM(gPer), tAsi - SUM(gAsi), tNoAsi - SUM(gNoAsi), tSinResp - SUM(gSinResp)}, ' +
    '{"Total", tInv, tPer, tAsi, tNoAsi, tSinResp}))');
  res.getRange('H1').setNote('Personas de las invitaciones de la hoja Invitados, según su columna Grupo. ' +
    '"Sin grupo" = invitaciones sin grupo (o con un grupo que ya no está en la lista de la hoja Mesas). ' +
    'Las respuestas del link general no tienen grupo y no aparecen aquí.');

  res.getRange('A1:A18').setFontWeight('bold');
  res.getRange('A13:B13').setBackground('#F2EADF');
  res.getRange('D1:F1').setFontWeight('bold').setBackground('#F2EADF');
  res.getRange('H1:M1').setFontWeight('bold').setBackground('#F2EADF').setWrap(true).setVerticalAlignment('top');
  res.setColumnWidth(1, 400); res.setColumnWidth(2, 90); res.setColumnWidth(3, 40);
  res.setColumnWidth(4, 200); res.setColumnWidth(5, 220); res.setColumnWidth(6, 260); res.setColumnWidth(7, 30);
  res.setColumnWidth(8, 190); [9, 10, 11, 12, 13].forEach(col => res.setColumnWidth(col, 85));
  reglaFormato_(res, '$B$11>0', '=$B$11>0', res.getRange('A11:B11'), '#F8D7DA', '#8A1C2B');
  reglaFormato_(res, '$B$12>0', '=$B$12>0', res.getRange('A12:B12'), AMARILLO[0], AMARILLO[1]);
  reglaFormato_(res, '$H2="Total"', '=$H2="Total"', res.getRange('H2:M'), '#F2EADF');
  reglaFormato_(res, '$H2="Sin grupo"', '=AND($H2="Sin grupo",$I2>0)', res.getRange('H2:M'), '#F8D7DA', '#8A1C2B');
}

// Mesas: A nombre de la mesa, B capacidad, C ✓ si "Sugerir mesas" puede sentar gente ahí (se escriben a mano).
// D a I se calculan solos. K:M = invitaciones confirmadas que aún no tienen mesa. O = lista de grupos (editable).
// En Invitados agrega N "Grupo" y O "Mesa" con listas desplegables. Nunca borra lo que ya está escrito.
function armaMesas_(ss) {
  const inv = ss.getSheetByName('Invitados');
  const resumen = ss.getSheetByName('Resumen');
  const mes = ss.getSheetByName('Mesas') || ss.insertSheet('Mesas', resumen ? resumen.getIndex() : ss.getNumSheets());
  const celeste = (rg, encabezado) => (encabezado
    ? rg.setBackground('#A9D8F5').setFontColor('#0B3A5B').setFontWeight('bold').setWrap(true)
    : rg.setBackground('#E3F3FD').setBorder(true, true, true, true, true, true, '#B5D9F0', SpreadsheetApp.BorderStyle.SOLID));

  // La primera vez: mesas 1 a 20 de 10 personas, todas disponibles para "Sugerir mesas", y los grupos de ejemplo.
  if (mes.getRange('A1').getValue() !== 'Mesa') {
    const filas = [];
    for (let i = 1; i <= MESAS_INICIALES; i++) filas.push([i, CAPACIDAD_MESA, true]);
    mes.getRange('A1:C1').setValues([['Mesa', 'Capacidad', 'Sugerir']]);
    mes.getRange(2, 1, filas.length, 3).setValues(filas);
  }
  if (mes.getRange('O1').getValue() !== 'Grupos') {
    mes.getRange('O1').setValue('Grupos');
    mes.getRange(2, 15, GRUPOS.length, 1).setValues(GRUPOS.map(g => [g]));
  }
  mes.getRange('C2:C101').setDataValidation(SpreadsheetApp.newDataValidation().requireCheckbox().build());

  // Columnas que se calculan solas
  const asisten = 'Confirmaciones!G2:G="Sí", Confirmaciones!J2:J="Vigente", Confirmaciones!K2:K=m&""';
  const porMesa = (titulo, lista, condiciones, sep) => '={"' + titulo + '"; MAP(A2:A, LAMBDA(m, IF(m="", "", ' +
    'IFERROR(TEXTJOIN("' + sep + '", TRUE, FILTER(ARRAYFORMULA(' + lista + '), ' + condiciones + ')), ""))))}';
  const invitacion = 'TRIM(Invitados!C2:C&" "&Invitados!D2:D&IF(Invitados!E2:E="", "", " y "&Invitados!E2:E&" "&Invitados!F2:F))';
  mes.getRange('D1').setFormula('={"Asisten"; ARRAYFORMULA(IF(A2:A="",, SUMIF(Invitados!O2:O, A2:A, Invitados!M2:M)))}');
  mes.getRange('E1').setFormula('={"Por confirmar"; ARRAYFORMULA(IF(A2:A="",, ' +
    'COUNTIFS(Invitados!O2:O, A2:A, Invitados!J2:J, "", Invitados!C2:C, "<>") + ' +
    'COUNTIFS(Invitados!O2:O, A2:A, Invitados!J2:J, "", Invitados!E2:E, "<>")))}');
  mes.getRange('F1').setFormula('={"Libres"; ARRAYFORMULA(IF(A2:A="",, B2:B-D2:D-E2:E))}');
  mes.getRange('G1').setFormula(porMesa('Asisten (nombres)', 'Confirmaciones!E2:E&" "&Confirmaciones!F2:F', asisten, ', '));
  mes.getRange('H1').setFormula(porMesa('Por confirmar (nombres)', invitacion,
    'Invitados!O2:O=m, Invitados!J2:J="", Invitados!C2:C<>""', ', '));
  mes.getRange('I1').setFormula(porMesa('Alimentación especial', 'Confirmaciones!E2:E&" "&Confirmaciones!F2:F&": "&Confirmaciones!H2:H',
    asisten + ', Confirmaciones!H2:H<>"Ninguna", Confirmaciones!H2:H<>""', '; '));
  mes.getRange('K1').setFormula('={"Confirmados sin mesa", "Grupo", "Personas"; IFERROR(FILTER({ARRAYFORMULA(' + invitacion + '), ' +
    'Invitados!N2:N, Invitados!M2:M}, Invitados!M2:M>0, Invitados!O2:O=""), {"", "", ""})}');

  // Formato y notas
  mes.setFrozenRows(1);
  celeste(mes.getRange('A1:C1'), true); celeste(mes.getRange('A2:C101'));
  celeste(mes.getRange('O1'), true); celeste(mes.getRange('O2:O40'));
  mes.getRange('D1:I1').setBackground('#3A5799').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  mes.getRange('K1:M1').setBackground('#9E7D3D').setFontColor('#ffffff').setFontWeight('bold').setWrap(true);
  mes.getRange('G2:I').setWrap(true).setVerticalAlignment('top');
  mes.getRange('K2:K').setWrap(true);
  [70, 80, 70, 70, 95, 60, 320, 260, 260, 20, 260, 140, 80, 20, 160].forEach((w, i) => mes.setColumnWidth(i + 1, w));
  mes.getRange('A1').setNote('Nombre o número de la mesa (ej.: 1, 2… o "Novios"). Para agregar una mesa, escríbela en la ' +
    'primera fila libre; para quitarla, borra su nombre y capacidad.');
  mes.getRange('B1').setNote('Cuántas personas caben en la mesa.');
  mes.getRange('C1').setNote('✓ = el menú Invitación → Sugerir mesas puede sentar gente aquí. Desmarca la mesa de los ' +
    'novios u otras que quieras llenar solo a mano.');
  mes.getRange('E1').setNote('Personas de invitaciones con esta mesa que todavía no responden: ya tienen su lugar reservado.');
  mes.getRange('K1').setNote('Invitaciones donde al menos una persona confirmó que va y que todavía no tienen mesa. ' +
    'Las respuestas del link general no aparecen: para darles mesa, agrega a esa persona en Invitados.');
  mes.getRange('O1').setNote('Agrega, cambia o quita grupos aquí: son las opciones de la columna Grupo en Invitados.');
  reglaFormato_(mes, '$F2<0', '=AND($A2<>"",$F2<0)', mes.getRange('A2:I'), '#F8D7DA', '#8A1C2B');
  reglaFormato_(mes, '$F2=0', '=AND($A2<>"",$F2=0)', mes.getRange('A2:I'), '#DDE8CF', '#3B4A1F');

  // Invitados: N "Grupo" y O "Mesa", con listas que salen de la hoja Mesas
  inv.getRange('N1:O1').setValues([['Grupo', 'Mesa']]);
  celeste(inv.getRange('N1:O1'), true);
  celeste(inv.getRange(2, 14, inv.getMaxRows() - 1, 2));
  inv.setColumnWidth(14, 140); inv.setColumnWidth(15, 70);
  inv.getRange('N2:N').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(mes.getRange('O2:O'), true)
    .setAllowInvalid(false).setHelpText('Elige un grupo. La lista se cambia en la hoja Mesas, columna O.').build());
  inv.getRange('O2:O').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInRange(mes.getRange('A2:A'), true)
    .setAllowInvalid(false).setHelpText('Elige la mesa. Las mesas se definen en la hoja Mesas.').build());
  inv.getRange('N1').setNote('Con quién conviene sentarlos (familia, amigos, trabajo…). "Sugerir mesas" junta a cada grupo.');
  inv.getRange('O1').setNote('Mesa de esta invitación (las dos personas van juntas). Se puede elegir a mano o con ' +
    'el menú Invitación → Sugerir mesas, que solo llena las que están vacías.');
}

function hoja_(ss, nombre, encabezados) {
  const sh = ss.getSheetByName(nombre) || ss.insertSheet(nombre);
  sh.getRange(1, 1, 1, encabezados.length).setValues([encabezados]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

/* ---------- Códigos y teléfonos ---------- */
function onEdit(e) {
  const sh = e.range.getSheet();
  if (sh.getName() !== 'Invitados' || e.range.getRow() < 2) return;
  const c1 = e.range.getColumn(), c2 = e.range.getLastColumn();
  if (c1 <= 7 && c2 >= 7) arreglaTelefonos_(sh.getRange(e.range.getRow(), 7, e.range.getNumRows(), 1));
  avisaCambioDePersona_(e, sh);
  // Cualquier cambio en las columnas celestes (B a G) completa los códigos que falten. Si se escribe muy
  // rápido, Google junta varias ediciones y puede no avisar la del nombre; la siguiente edición lo arregla.
  if (c1 <= 7 && c2 >= 2) codigosFaltantes();
}

// El código identifica a la invitación, no a la persona: si se cambia el nombre en una fila que ya se envió o ya
// respondió, la persona nueva heredaría el link, la respuesta y las marcas. Se avisa cómo evitarlo.
function avisaCambioDePersona_(e, sh) {
  try {
    if (e.range.getColumn() !== 3 || e.range.getNumRows() !== 1 || e.range.getNumColumns() !== 1) return;
    if (e.oldValue === undefined || String(e.oldValue).trim() === '' || String(e.value == null ? '' : e.value).trim() === String(e.oldValue).trim()) return;
    const f = sh.getRange(e.range.getRow(), 1, 1, 17).getValues()[0];
    if (!String(f[0]).trim() || (f[9] === '' && f[15] === '')) return;
    e.source.toast('Cambiaste el nombre de una invitación que ya se envió o ya respondió. Si es otra persona, borra su ' +
      'código (columna A): se crea uno nuevo y se limpian sus respuestas y marcas.', 'Invitación ya usada', 15);
  } catch (err) { /* el aviso es solo una ayuda */ }
}

// Un teléfono escrito como "+56 9 ..." se lee como fórmula: lo dejamos como texto.
function arreglaTelefonos_(rg) {
  const f = rg.getFormulas();
  if (!f.some(r => r[0])) return;
  const v = rg.getDisplayValues();
  rg.setNumberFormat('@').setValues(f.map((r, i) => [r[0] ? r[0].replace(/^=/, '') : v[i][0]]));
}

// Pone un código a cada fila con nombre y sin código. Solo escribe celdas vacías de la columna A, así que
// nunca cambia un código ya creado (aunque dos ediciones rápidas la ejecuten al mismo tiempo).
function codigosFaltantes() {
  let lock = null;
  try { lock = LockService.getDocumentLock(); if (!lock.tryLock(10000)) lock = null; } catch (e) { lock = null; }
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
    const n = sh.getLastRow() - 1;
    if (n < 1) return;
    const vals = sh.getRange(2, 1, n, 3).getValues();
    const usados = new Set(vals.map(v => normaliza_(v[0])).filter(String));
    vals.forEach((v, i) => {
      if (String(v[0]).trim() || !String(v[2]).trim()) return;
      const celda = sh.getRange(i + 2, 1);
      if (String(celda.getValue()).trim()) return;      // otra ejecución ya le puso código mientras tanto
      let c;
      do { c = nuevoCodigo_(); } while (usados.has(c));
      usados.add(c);
      celda.setValue(c);
      // Un código nuevo parte de cero: sin respuesta, sin "Enviada" ni "Abrió" (por ejemplo, si se borró el código
      // para reemplazar a un invitado). Las respuestas anteriores quedan en Confirmaciones como "Invitación borrada".
      sh.getRange(i + 2, 10, 1, 4).clearContent();
      sh.getRange(i + 2, 16, 1, 2).clearContent();
    });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// 8 caracteres al azar (azar criptográfico de Utilities.getUuid). Los códigos de 6 ya enviados siguen valiendo.
function nuevoCodigo_() {
  const a = 'abcdefghjkmnpqrstuvwxyz23456789';
  const hex = Utilities.getUuid().replace(/-/g, '');
  let s = '';
  for (let i = 0; i < 8; i++) s += a.charAt(parseInt(hex.substr(i * 2, 2), 16) % a.length);
  return s;
}

/* ---------- Panel de envío (barra lateral de la planilla, en el computador) ---------- */
// Un clic en "Enviar" abre el chat de WhatsApp del invitado con el mensaje escrito y marca su fila. Las celdas de una
// planilla no pueden abrir un link con un solo clic; los botones de esta barra sí. La primera vez Google pide permiso.
function panelEnvio() {
  SpreadsheetApp.getUi().showSidebar(HtmlService.createHtmlOutput(PANEL_HTML).setTitle('Enviar invitaciones'));
}

// El número con código de país, o '' si no calza. Misma regla que la fórmula de la columna "Enviar".
function telefono_(s) {
  const t = String(s == null ? '' : s).replace(/[^0-9]/g, '').replace(/^00/, '');
  if (t.length === 9 && t[0] === '9') return '56' + t;
  if (t.length === 11 && t.indexOf('569') === 0) return t;
  if (t.indexOf('56') !== 0 && t.length >= 10 && t.length <= 15 && !(t.length === 10 && t[0] === '9')) return t;
  return '';
}

// La lista para el panel: una fila por invitación, con su mensaje ya armado (textos de la hoja Mensaje).
function panelInvitados() {
  const ss = SpreadsheetApp.getActive();
  const inv = ss.getSheetByName('Invitados');
  const n = inv.getLastRow() - 1;
  if (n < 1) return [];
  const msj = ss.getSheetByName('Mensaje').getRange('B1:B3').getDisplayValues().map(r => r[0]);
  const zona = ss.getSpreadsheetTimeZone();
  const fecha = v => (v instanceof Date ? Utilities.formatDate(v, zona, 'dd-MM HH:mm') : String(v || '').trim());
  const filas = inv.getRange(2, 1, n, 17).getValues();
  const repetidos = {};
  filas.forEach(r => { const c = String(r[0]).trim().toLowerCase(); if (c) repetidos[c] = (repetidos[c] || 0) + 1; });
  return filas.map(r => {
    const [codigo, de, nombre, apellido, acomp, apeAcomp, tel] = r.slice(0, 7).map(x => String(x).trim());
    if (!nombre) return null;
    const numero = telefono_(tel);
    const problema = !de ? 'Falta "Invitado de"' : !codigo ? 'Falta el código'
      : repetidos[codigo.toLowerCase()] > 1 ? 'Código repetido (columna A)' : !tel ? 'Falta el teléfono'
      : !numero ? 'Revisar teléfono' : '';
    let url = '';
    if (!problema) {
      const plantilla = !acomp && !apeAcomp ? msj[0] : (!acomp || /^acompa/i.test(acomp)) ? msj[2] : msj[1];
      const texto = plantilla.split('{nombre}').join(nombre).split('{acompañante}').join(acomp)
        .split('{novio}').join(de === 'Francisco' ? 'Paola' : 'Francisco').split('{link}').join(LINK_BASE + codigo);
      url = 'https://web.whatsapp.com/send?phone=' + numero + '&text=' + encodeURIComponent(texto);
    }
    const otro = acomp || apeAcomp ? ' y ' + ((/^acompa/i.test(acomp) ? 'acompañante' : acomp) + ' ' + apeAcomp).trim() : '';
    return { codigo, de, quien: (nombre + ' ' + apellido).trim() + otro, problema, url,
      enviada: fecha(r[15]), abrio: fecha(r[16]) };
  }).filter(Boolean);
}

// El panel avisa que se tocó "Enviar": la fecha queda en la columna P, igual que con enviar.html.
function panelMarcar(codigo) {
  const inv = buscaInvitado_(normaliza_(codigo));
  if (!inv) return false;
  SpreadsheetApp.getActive().getSheetByName('Invitados').getRange(inv.fila, 16).setValue(new Date());
  return true;
}

const PANEL_HTML = `<!doctype html>
<meta charset="utf-8">
<style>
  body { font: 13px Arial, sans-serif; color: #2f3126; margin: 0; padding: 0 2px 12px; }
  .barra { position: sticky; top: 0; background: #fff; padding: 6px 0 8px; border-bottom: 1px solid #ddd; }
  select { font: inherit; padding: 4px; width: 100%; margin-bottom: 6px; }
  label { display: inline-block; margin-bottom: 4px; }
  #cuenta { color: #636452; }
  .fila { display: flex; align-items: center; gap: 8px; padding: 8px 4px; border-bottom: 1px solid #eee; }
  .fila.lista { background: #DDE8CF; }
  .datos { flex: 1; min-width: 0; }
  .quien { font-weight: bold; }
  .estado { color: #636452; font-size: 12px; }
  .mal { color: #8A1C2B; }
  .boton { background: #66684F; color: #fff; text-decoration: none; padding: 7px 14px; border-radius: 999px; white-space: nowrap; }
  .otra { background: #fff; color: #525440; border: 1px solid #66684F; }
  #actualizar { color: #1a5fb4; cursor: pointer; text-decoration: underline; float: right; }
</style>
<div class="barra">
  <select id="de" aria-label="Invitados de">
    <option value="">Invitados de los dos</option>
    <option value="Francisco">Invitados de Francisco</option>
    <option value="Paola">Invitados de Paola</option>
  </select>
  <label><input type="checkbox" id="faltan" checked> Solo las que faltan por enviar</label><br>
  <span id="cuenta">Cargando…</span> <span id="actualizar">Actualizar</span>
</div>
<div id="lista"></div>
<script>
  var todos = [], recien = {};
  var $ = function (id) { return document.getElementById(id); };
  function crea(tag, clase, texto) {
    var el = document.createElement(tag);
    if (clase) el.className = clase;
    if (texto) el.textContent = texto;
    return el;
  }
  function pinta() {
    var de = $('de').value, solo = $('faltan').checked;
    var deEllos = todos.filter(function (i) { return !de || i.de === de; });
    var enviadas = deEllos.filter(function (i) { return i.enviada; }).length;
    var abiertas = deEllos.filter(function (i) { return i.abrio; }).length;
    $('cuenta').textContent = (deEllos.length - enviadas) + ' por enviar · ' + enviadas + (enviadas === 1 ? ' enviada' : ' enviadas') +
      ' · ' + abiertas + (abiertas === 1 ? ' abierta' : ' abiertas');
    var lista = $('lista');
    lista.textContent = '';
    // Las que se acaban de enviar siguen a la vista (en verde) hasta tocar "Actualizar"
    deEllos.filter(function (i) { return !solo || !i.enviada || recien[i.codigo]; }).forEach(function (i) {
      var fila = crea('div', i.enviada ? 'fila lista' : 'fila');
      var datos = crea('div', 'datos');
      datos.appendChild(crea('div', 'quien', i.quien));
      var partes = [];
      if (i.enviada) partes.push('Enviada ' + i.enviada);
      if (i.abrio) partes.push('Abrió ' + i.abrio);
      if (i.problema) datos.appendChild(crea('div', 'estado mal', i.problema));
      else datos.appendChild(crea('div', 'estado', partes.join(' · ') || 'Sin enviar'));
      fila.appendChild(datos);
      if (i.url) {
        var a = crea('a', i.enviada ? 'boton otra' : 'boton', i.enviada ? 'Reenviar' : 'Enviar');
        a.href = i.url;
        a.target = 'whatsapp';
        a.addEventListener('click', function () { setTimeout(function () { marca(i); }, 0); });
        fila.appendChild(a);
      }
      lista.appendChild(fila);
    });
    if (!lista.firstChild) lista.appendChild(crea('p', 'estado', todos.length ? 'No queda ninguna por enviar aquí.' : 'No hay invitados en la lista.'));
  }
  function falla(e) { $('cuenta').textContent = 'No se pudo: ' + (e && e.message || e); }
  function marca(i) {
    google.script.run.withFailureHandler(falla).withSuccessHandler(function (ok) {
      if (!ok) return falla('no se encontró esa invitación; toca Actualizar');
      i.enviada = 'ahora';
      recien[i.codigo] = true;
      pinta();
    }).panelMarcar(i.codigo);
  }
  function carga() {
    $('cuenta').textContent = 'Cargando…';
    recien = {};
    google.script.run.withFailureHandler(falla).withSuccessHandler(function (r) { todos = r; pinta(); }).panelInvitados();
  }
  $('de').addEventListener('change', pinta);
  $('faltan').addEventListener('change', pinta);
  $('actualizar').addEventListener('click', carga);
  carga();
</script>`;

/* ---------- Aplicación web (la usa la invitación) ---------- */
const DIETAS = ['Ninguna', 'Vegetariano', 'Vegano', 'Celíaco'];
const MAX_CUERPO = 4000;             // tamaño máximo de una respuesta, en caracteres

function doGet(e) {
  const id = normaliza_(e && e.parameter && e.parameter.id);
  if (!/^[a-z0-9]{4,20}$/.test(id)) return json_({ ok: false });
  // No se pausa la consulta cuando fallan muchos códigos: un contador global dejaría sin su invitación a los
  // invitados verdaderos si alguien manda códigos al azar, y adivinar uno de 8 caracteres no es práctico.
  const inv = buscaInvitado_(id);
  if (!inv) return json_({ ok: false });
  const d = inv.datos.map(x => String(x).trim());
  const conAcompanante = d[4] !== '' || d[5] !== '';
  const sinNombre = conAcompanante && (d[4] === '' || /^acompa/i.test(d[4]));
  const out = {
    ok: true,
    de: d[1],
    nombre: d[2],
    apellido: d[3],
    acompanante: conAcompanante ? { nombre: sinNombre ? '' : d[4], apellido: sinNombre ? '' : d[5] } : null,
    respuesta: respuestaPrevia_(id)
  };
  const mesa = mesaInvitacion_(inv.fila);
  if (mesa) out.mesa = mesa;
  return json_(out);
}

// Mesa de la invitación (Invitados, columna O), solo desde MESA_DESDE. Si dice "Mesa 7" se deja en "7".
function mesaInvitacion_(fila) {
  if (Date.now() < MESA_DESDE.getTime()) return '';
  const celda = SpreadsheetApp.getActive().getSheetByName('Invitados').getRange(fila, 15);
  return String(celda.getDisplayValue() || '').trim().replace(/^mesa\s+/i, '').slice(0, 20);
}

// Alimentación guardada de la respuesta anterior de este código, por tipo ('Invitado' / 'Acompañante'), solo de quien
// asiste. Se usa dentro del servidor: nunca se devuelve por el link.
function dietasPrevias_(codigo) {
  const conf = SpreadsheetApp.getActive().getSheetByName('Confirmaciones');
  const m = conf.getLastRow() - 1;
  const out = {};
  if (m < 1) return out;
  conf.getRange(2, 1, m, H_CONF.length).getValues().forEach(r => {
    if (String(r[1]).trim().toLowerCase() === codigo && String(r[6]) === 'Sí') out[String(r[3])] = String(r[7] || '').trim();
  });
  return out;
}

// Respuesta ya guardada para este código, sin alimentación ni alergias (datos de salud: no viajan por el link).
function respuestaPrevia_(codigo) {
  const conf = SpreadsheetApp.getActive().getSheetByName('Confirmaciones');
  const m = conf.getLastRow() - 1;
  if (m < 1) return null;
  const filas = conf.getRange(2, 1, m, H_CONF.length).getValues()
    .filter(r => String(r[1]).trim().toLowerCase() === codigo);
  if (!filas.length) return null;
  filas.sort((a, b) => (a[3] === 'Invitado' ? 0 : 1) - (b[3] === 'Invitado' ? 0 : 1));
  return {
    fecha: filas[0][0] instanceof Date ? filas[0][0].toISOString() : '',
    cancion: String(filas[0][8] || ''),
    personas: filas.map(r => ({
      tipo: String(r[3]), nombre: String(r[4]), apellido: String(r[5]),
      asiste: String(r[6]) === 'No' ? 'no' : 'si'
    }))
  };
}

// Guarda una confirmación. Errores que ve la invitación: datos, plazas, nombre, invitacion, ocupado, interno.
function doPost(e) {
  let lock = null;
  try {
    // 1) Revisar el envío antes de tocar la planilla
    const cuerpo = String((e && e.postData && e.postData.contents) || '');
    if (!cuerpo || cuerpo.length > MAX_CUERPO) return json_({ ok: false, error: 'datos' });
    let d;
    try { d = JSON.parse(cuerpo); } catch (x) { return json_({ ok: false, error: 'datos' }); }
    if (!d || typeof d !== 'object') return json_({ ok: false, error: 'datos' });
    if (d.accion === 'enviada') return marcaEnviada_(d.codigo, d.toque);   // tiene su propio límite: no gasta el de respuestas
    if (d.accion === 'abierta') return marcaAbierta_(d.codigo, d.toque);   // ídem
    const codigo = normaliza_(d.codigo);
    const clave = normaliza_(d.clave);
    if (codigo && !/^[a-z0-9]{4,20}$/.test(codigo)) return json_({ ok: false, error: 'invitacion' });
    if (!codigo && !/^[a-z0-9]{12,40}$/.test(clave)) return json_({ ok: false, error: 'datos' });
    if (!codigo && suma_('post-general') > 30) return json_({ ok: false, error: 'ocupado' });
    const lista = Array.isArray(d.personas) ? d.personas : [];
    if (lista.length < 1 || lista.length > 2) return json_({ ok: false, error: 'plazas' });
    const personas = lista.map(leePersona_);
    if (personas.some(p => !p)) return json_({ ok: false, error: 'datos' });
    if (!codigo && personas.some(p => p.dieta === 'mantener')) return json_({ ok: false, error: 'datos' });   // solo con link personal
    const cancion = limpia_(d.cancion, 150);
    if (suma_('post') > 150) return json_({ ok: false, error: 'ocupado' });   // después de revisar el envío: los datos malos no gastan el límite

    // 2) Escribir con el candado puesto (una respuesta a la vez)
    lock = LockService.getScriptLock();
    if (!lock.tryLock(15000)) { lock = null; return json_({ ok: false, error: 'ocupado' }); }
    const ss = SpreadsheetApp.getActive();
    const ahora = new Date();
    let filas, inv = null;
    if (codigo) {
      inv = buscaInvitado_(codigo);
      if (!inv) return json_({ ok: false, error: 'invitacion' });
      // "Mantener la alimentación que indiqué antes": se toma de la respuesta guardada (no viaja por el link)
      if (personas.some(p => p.dieta === 'mantener')) {
        const previas = dietasPrevias_(codigo);
        let falta = false;
        personas.forEach((p, k) => {
          if (p.dieta !== 'mantener') return;
          p.dieta = previas[k === 0 ? 'Invitado' : 'Acompañante'] || '';
          if (!p.dieta) falta = true;
        });
        if (falta) return json_({ ok: false, error: 'datos' });
      }
      const r = filasInvitacion_(inv, codigo, personas, cancion, ahora);
      if (r.error) return json_({ ok: false, error: r.error });
      filas = r.filas;
    } else {
      // Link general: una persona, identificada por la clave al azar que guarda su celular
      const p = personas[0];
      if (lista.length !== 1) return json_({ ok: false, error: 'plazas' });
      if (!p.nombre || !p.apellido) return json_({ ok: false, error: 'nombre' });
      filas = [[ahora, 'general-' + clave, '', 'Invitado', limpia_(p.nombre, 80), limpia_(p.apellido, 80), p.asiste, p.dieta, cancion]];
    }
    guardaFilas_(ss.getSheetByName('Confirmaciones'), filas[0][1], filas);

    // 3) Resumen en Invitados. Si falla, la respuesta ya quedó guardada: se anota el error y se responde que sí.
    if (inv) {
      try {
        const hoja = ss.getSheetByName('Invitados');
        // Se busca de nuevo: si alguien borró u ordenó filas mientras tanto, no se escribe en la fila de otra persona.
        const actual = buscaInvitado_(codigo);
        if (actual) {
          hoja.getRange(actual.fila, 10, 1, 4).setValues([[ahora, filas[0][6], filas[1] ? filas[1][6] : '',
            filas.filter(f => f[6] === 'Sí').length]]);
          completaNombres_(hoja, actual, filas);
        }
      } catch (err) {
        console.error('No se pudo actualizar Invitados para ' + codigo + ': ' + err);
      }
    }
    return json_({ ok: true });
  } catch (err) {
    console.error('doPost: ' + err);
    return json_({ ok: false, error: 'interno' });
  } finally {
    if (lock) lock.releaseLock();
  }
}

// Francisco o Paola tocaron el botón "Enviar por WhatsApp" de enviar.html: se anota la fecha en la columna P.
// Solo vale con toque:1, que la página manda únicamente al tocar el botón. La primera versión marcaba al abrir
// la página, y los celulares la abrían solos (cargan los links por adelantado): 9 marcas falsas el 6-12-2026.
function marcaEnviada_(c, toque) {
  const responde = o => json_(Object.assign({ accion: 'enviada' }, o));
  if (toque !== 1) return responde({ ok: false, error: 'datos' });
  const codigo = normaliza_(c);
  if (!/^[a-z0-9]{4,20}$/.test(codigo)) return responde({ ok: false, error: 'invitacion' });
  if (suma_('enviada') > 300 || contador_('enviada-falla') > 60) return responde({ ok: false, error: 'ocupado' });
  const inv = buscaInvitado_(codigo);
  if (!inv) { suma_('enviada-falla'); return responde({ ok: false, error: 'invitacion' }); }
  SpreadsheetApp.getActive().getSheetByName('Invitados').getRange(inv.fila, 16).setValue(new Date());
  return responde({ ok: true });
}

// La invitación avisa que alguien tocó el sello desde su link personal: se anota la primera vez en la columna Q.
function marcaAbierta_(c, toque) {
  const responde = o => json_(Object.assign({ accion: 'abierta' }, o));
  if (toque !== 1) return responde({ ok: false, error: 'datos' });
  const codigo = normaliza_(c);
  if (!/^[a-z0-9]{4,20}$/.test(codigo)) return responde({ ok: false, error: 'invitacion' });
  if (suma_('abierta') > 600 || contador_('abierta-falla') > 60) return responde({ ok: false, error: 'ocupado' });
  const inv = buscaInvitado_(codigo);
  if (!inv) { suma_('abierta-falla'); return responde({ ok: false, error: 'invitacion' }); }
  const celda = SpreadsheetApp.getActive().getSheetByName('Invitados').getRange(inv.fila, 17);
  if (!celda.getValue()) celda.setValue(new Date());
  return responde({ ok: true });
}

// Una ficha del formulario: asistencia "si"/"no" y alimentación de la lista (u "Otro: …" con detalle).
function leePersona_(p) {
  if (!p || typeof p !== 'object') return null;
  const asiste = p.asiste === 'si' ? 'Sí' : p.asiste === 'no' ? 'No' : null;
  if (!asiste) return null;
  let dieta = '';
  if (asiste === 'Sí') {
    dieta = String(p.dieta || '').trim();
    const otro = /^Otro:\s*(\S.*)$/.exec(dieta);
    if (otro) dieta = limpia_('Otro: ' + otro[1].trim(), 130);
    else if (dieta === 'mantener') { /* se reemplaza por la alimentación de su respuesta anterior (ver doPost) */ }
    else if (DIETAS.indexOf(dieta) < 0) return null;
  }
  return { asiste, dieta, nombre: String(p.nombre || '').trim().slice(0, 80), apellido: String(p.apellido || '').trim().slice(0, 80) };
}

// Filas de Confirmaciones para una invitación con código. Los nombres que ya están en Invitados mandan;
// del formulario solo se toma lo que falta (apellido, o nombre y apellido de un acompañante sin nombre).
function filasInvitacion_(inv, codigo, personas, cancion, ahora) {
  const d = inv.datos.map(x => String(x).trim());
  const conAcomp = d[4] !== '' || d[5] !== '';
  if (personas.length !== (conAcomp ? 2 : 1)) return { error: 'plazas' };
  const de = limpia_(d[1], 20);
  const t = personas[0];
  const tApe = d[3] || t.apellido;
  if (!tApe) return { error: 'nombre' };
  const filas = [[ahora, codigo, de, 'Invitado', limpia_(d[2], 80), limpia_(tApe, 80), t.asiste, t.dieta, cancion]];
  if (conAcomp) {
    const a = personas[1];
    let nom = !d[4] || /^acompa/i.test(d[4]) ? a.nombre : d[4];
    if (/^acompa/i.test(nom)) nom = '';
    const ape = nom ? (d[5] || a.apellido) : '';
    if (a.asiste === 'Sí' && (!nom || !ape)) return { error: 'nombre' };
    filas.push([ahora, codigo, de, 'Acompañante', nom ? limpia_(nom, 80) : 'Acompañante', limpia_(ape, 80), a.asiste, a.dieta, '']);
  }
  return { filas };
}

// Reemplaza, en su mismo lugar, las filas de Confirmaciones de esta invitación; agrega o quita las que sobren.
// No borra ni reescribe el resto de la tabla.
function guardaFilas_(conf, clave, filas) {
  const ultima = conf.getLastRow();
  const claves = ultima > 1 ? conf.getRange(2, 2, ultima - 1, 1).getValues().map(r => normaliza_(r[0])) : [];
  const previas = [];
  claves.forEach((c, i) => { if (c === clave) previas.push(i + 2); });
  let fin = Math.max(ultima, 1);
  filas.forEach((fila, k) => {
    let r = previas[k];
    if (!r) {
      r = ++fin;
      if (r > conf.getMaxRows()) conf.insertRowsAfter(conf.getMaxRows(), 50);
    }
    conf.getRange(r, 1, 1, fila.length).setValues([fila]);
  });
  for (let k = previas.length - 1; k >= filas.length; k--) conf.deleteRow(previas[k]);
}

// Copia a Invitados el nombre y apellido que el invitado completó en la invitación, solo donde faltaban:
// el apellido del invitado (D) y el nombre y apellido del acompañante (E, F) si decía "Acompañante" o estaba vacío.
// Nunca reemplaza un nombre o apellido que ya estaba escrito.
function completaNombres_(sh, inv, nuevas) {
  const d = inv.datos.map(x => String(x).trim());       // A Código … F Apellido acompañante
  const t = nuevas[0], a = nuevas[1];                     // filas de Confirmaciones: [4] nombre, [5] apellido
  const sinNombre = s => !s || /^acompa/i.test(s);
  if (!d[3] && t && t[5]) sh.getRange(inv.fila, 4).setValue(t[5]);
  if (a && (d[4] !== '' || d[5] !== '')) {               // la invitación es con acompañante
    const nom = a[4] && !/^acompa/i.test(a[4]) ? a[4] : '';
    const ponNombre = sinNombre(d[4]) && nom;
    if (ponNombre) sh.getRange(inv.fila, 5).setValue(nom);
    if (!d[5] && a[5] && (ponNombre || !sinNombre(d[4]))) sh.getRange(inv.fila, 6).setValue(a[5]);
  }
}

// La fila de una invitación según su código. Si el código está repetido (por ejemplo, se copió una fila entera),
// no se sabe de quién es: devuelve null, para no mostrar ni cambiar la invitación de otra persona.
function buscaInvitado_(codigo) {
  const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
  const n = sh.getLastRow() - 1;
  if (n < 1) return null;
  const vals = sh.getRange(2, 1, n, 6).getValues();
  const coinciden = [];
  vals.forEach((v, i) => { if (String(v[0]).trim().toLowerCase() === codigo) coinciden.push(i); });
  return coinciden.length === 1 ? { fila: coinciden[0] + 2, datos: vals[coinciden[0]] } : null;
}

function normaliza_(s) {
  return String(s == null ? '' : s).trim().toLowerCase().slice(0, 40);
}

// Contadores aproximados por ventana de 10 minutos (caché del script), para frenar abusos.
function ventana_(tipo) { return 'cnt-' + tipo + '-' + Math.floor(Date.now() / 600000); }
function contador_(tipo) {
  try { return Number(CacheService.getScriptCache().get(ventana_(tipo)) || 0); } catch (e) { return 0; }
}
function suma_(tipo) {
  try {
    const cache = CacheService.getScriptCache(), k = ventana_(tipo);
    const n = Number(cache.get(k) || 0) + 1;
    cache.put(k, String(n), 900);
    return n;
  } catch (e) { return 0; }
}

function limpia_(s, max) {
  s = String(s == null ? '' : s).trim().slice(0, max);
  return /^[=+\-@]/.test(s) ? "'" + s : s;   // evita que un texto se lea como fórmula
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- Columnas que se escriben a mano, en celeste ---------- */
function colorearCampos() {
  const sh = SpreadsheetApp.getActive().getSheetByName('Invitados');
  const n = sh.getMaxRows() - 1;
  sh.getRange('B1:G1').setBackground('#A9D8F5').setFontColor('#0B3A5B');
  sh.getRange(2, 2, n, 6).setBackground('#E3F3FD')
    .setBorder(true, true, true, true, true, true, '#B5D9F0', SpreadsheetApp.BorderStyle.SOLID);
}
