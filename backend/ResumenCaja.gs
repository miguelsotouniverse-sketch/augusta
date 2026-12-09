/**
 * AUGUSTA · RESUMEN NOCTURNO DE CAJA CHICA ZORVIX
 * ------------------------------------------------
 * Todos los días ~22:30 revisa, pago por pago, los movimientos de la caja chica
 * de Zorvix registrados desde el resumen anterior, y manda UN solo correo al
 * Dr. Soto con lo validado y lo que hay que revisar.
 *
 * Solo lectura: no aprueba, no anula y no modifica nada en CajaZorvixDB.
 * Archivo independiente: sólo usa CFG.CAJA_DB, CFG.CAJA_URL y CFG.TZ de Code.gs.
 *
 * Instalar una vez: correr instalarResumenCaja().
 * Probar a mano:    correr resumenCajaNoche()  (manda el correo de verdad).
 */

var RCAJA = {
  PARA: 'miguelitosotomd@gmail.com',
  PROP_ULTIMO: 'RCAJA_ULTIMO_RESUMEN',
  CONFIANZA_MIN: 0.8,      // lectura de ticket por debajo de esto → revisar
  DIAS_ATRASO: 7,          // ticket con fecha muy anterior a su registro → revisar
  TOLERANCIA: 1            // pesos de diferencia tolerados al cuadrar
};

function instalarResumenCaja() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'resumenCajaNoche') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('resumenCajaNoche').timeBased().everyDays(1).atHour(22).nearMinute(30)
    .inTimezone('America/Mexico_City').create();
  return 'Disparador diario de resumenCajaNoche creado (~22:30 CDMX).';
}

function resumenCajaNoche() {
  var tz = (typeof CFG !== 'undefined' && CFG.TZ) || 'America/Mexico_City';
  var ahora = new Date();
  var props = PropertiesService.getScriptProperties();
  var ultimo = Number(props.getProperty(RCAJA.PROP_ULTIMO)) || (ahora.getTime() - 24 * 3600 * 1000);
  var desde = new Date(ultimo);

  var ss = SpreadsheetApp.openById(CFG.CAJA_DB);
  var movs = rcLeer_(ss, 'Movimientos');
  var partidas = rcLeer_(ss, 'Partidas');
  var fondos = rcLeer_(ss, 'Fondos');
  var arqueos = rcLeer_(ss, 'Arqueos');

  var fondo = fondos[0] || {};
  var tope = rcNum_(fondo.Tope_Por_Gasto) || 3000;
  var montoFijo = rcNum_(fondo.Monto_Fijo);

  // Partidas por folio
  var porFolio = {};
  partidas.forEach(function (p) {
    var f = String(p.Folio || '').trim();
    if (!f) return;
    (porFolio[f] = porFolio[f] || []).push(p);
  });

  // Hashes de foto de movimientos vivos, para detectar tickets repetidos
  var hashes = {};
  movs.forEach(function (m) {
    if (rcAnulado_(m)) return;
    var h = String(m.Foto_Hash || '').trim();
    if (h) (hashes[h] = hashes[h] || []).push(String(m.Folio));
  });

  // Saldo según el sistema
  var saldo = 0;
  movs.forEach(function (m) { if (!rcAnulado_(m)) saldo += rcNum_(m.Efecto); });

  // Movimientos del periodo
  var delPeriodo = movs.filter(function (m) {
    var d = rcFecha_(m.Registrado_En);
    return d && d.getTime() > desde.getTime() && d.getTime() <= ahora.getTime();
  });

  var revisados = delPeriodo.map(function (m) { return rcValidar_(m, porFolio, hashes, tope); });
  var gastos = revisados.filter(function (r) { return r.tipo === 'GASTO' && !r.anulado; });
  var otros = revisados.filter(function (r) { return r.tipo !== 'GASTO' || r.anulado; });
  var aRevisar = gastos.filter(function (r) { return r.motivos.length; });
  var validados = gastos.filter(function (r) { return !r.motivos.length; });
  var totalGastado = gastos.reduce(function (s, r) { return s + r.total; }, 0);

  // Pendientes de firma (de cualquier día)
  var pendientes = movs.filter(function (m) {
    return String(m.Tipo).toUpperCase() === 'GASTO' && /REVISI|PENDIENT/i.test(String(m.Estado));
  });

  // Último arqueo
  var ultArq = arqueos.length ? arqueos[arqueos.length - 1] : null;

  var html = rcHtml_({
    tz: tz, desde: desde, ahora: ahora, gastos: gastos, aRevisar: aRevisar, validados: validados,
    otros: otros, totalGastado: totalGastado, saldo: saldo, montoFijo: montoFijo,
    pendientes: pendientes, ultArq: ultArq
  });

  var dia = Utilities.formatDate(ahora, tz, 'd MMM');
  var asunto = 'Caja chica Zorvix · ' + dia + ' · ' +
    (gastos.length ? gastos.length + ' gasto' + (gastos.length === 1 ? '' : 's') + ', ' +
      (aRevisar.length ? aRevisar.length + ' por revisar' : 'todo validado') : 'sin gastos registrados');

  MailApp.sendEmail({ to: RCAJA.PARA, subject: asunto, htmlBody: html, name: 'Augusta' });
  props.setProperty(RCAJA.PROP_ULTIMO, String(ahora.getTime()));
  return asunto;
}

/* ---------------- Validación de un movimiento ---------------- */
function rcValidar_(m, porFolio, hashes, tope) {
  var folio = String(m.Folio || '').trim();
  var tipo = String(m.Tipo || '').toUpperCase();
  var total = Math.abs(rcNum_(m.Total) || rcNum_(m.Efecto));
  var motivos = [];
  var ps = porFolio[folio] || [];
  var lectura = rcJson_(m.Lectura_JSON);

  if (tipo === 'GASTO' && !rcAnulado_(m)) {
    var comp = String(m.Comprobante || '').toUpperCase();
    if (!comp || comp === 'SIN_COMPROBANTE') motivos.push('Sin comprobante');
    else if (!String(m.Foto_ID || '').trim()) motivos.push('Dice ' + comp.toLowerCase() + ' pero no hay foto');

    var fp = String(m.Forma_Pago || (lectura && lectura.forma_pago) || '').toLowerCase();
    if (fp && fp.indexOf('efectivo') < 0) motivos.push('El ticket dice que se pagó con «' + fp + '», no en efectivo');

    if (total > tope + RCAJA.TOLERANCIA) motivos.push('Rebasa el tope por gasto (' + rcMxn_(tope) + ')');

    var totalTicket = rcNum_(m.Total_Ticket);
    var personal = rcNum_(m.Personal);
    if (ps.length) {
      var sumaCaja = ps.reduce(function (s, p) { return s + rcNum_(p.Importe_Caja !== '' ? p.Importe_Caja : p.Importe); }, 0);
      if (Math.abs(sumaCaja - total) >= RCAJA.TOLERANCIA)
        motivos.push('Los artículos suman ' + rcMxn_(sumaCaja) + ' y el gasto registrado es ' + rcMxn_(total));
    } else if (String(m.Comprobante || '').toUpperCase() === 'TICKET') {
      motivos.push('No tiene desglose de artículos');
    }

    if (lectura && rcNum_(lectura.total) && !totalTicket) {
      if (Math.abs(rcNum_(lectura.total) - total) >= RCAJA.TOLERANCIA)
        motivos.push('El ticket leído dice ' + rcMxn_(rcNum_(lectura.total)) + ', se registró ' + rcMxn_(total));
    }
    if (totalTicket && personal) {
      if (Math.abs(totalTicket - personal - total) >= RCAJA.TOLERANCIA)
        motivos.push('Ticket ' + rcMxn_(totalTicket) + ' − personal ' + rcMxn_(personal) + ' no da ' + rcMxn_(total));
    }

    var conf = rcNum_(m.Lectura_Confianza);
    if (String(m.Lectura_Confianza) !== '' && conf < RCAJA.CONFIANZA_MIN)
      motivos.push('Lectura del ticket poco confiable (' + Math.round(conf * 100) + '%)');

    var h = String(m.Foto_Hash || '').trim();
    if (h && hashes[h] && hashes[h].length > 1) {
      var otrosF = hashes[h].filter(function (f) { return f !== folio; });
      motivos.push('La misma foto de ticket ya está en ' + otrosF.join(', '));
    }

    var fG = rcFecha_(m.Fecha_Gasto), fR = rcFecha_(m.Registrado_En);
    if (fG && fR && (fR - fG) > RCAJA.DIAS_ATRASO * 86400000)
      motivos.push('Ticket del ' + rcCorta_(fG) + ', registrado hasta el ' + rcCorta_(fR));
    if (lectura && lectura.fecha && fG) {
      var fL = rcFecha_(lectura.fecha);
      if (fL && Math.abs(fL - fG) > 86400000) motivos.push('Fecha cambiada a mano (el ticket dice ' + rcCorta_(fL) + ')');
    }

    var al = String(m.Alertas || '').trim();
    if (al) motivos.push('Alerta de la app: ' + al.replace(/_/g, ' ').toLowerCase());
  }

  return {
    folio: folio, tipo: tipo, estado: String(m.Estado || ''), anulado: rcAnulado_(m),
    proveedor: rcLimpio_(m.Proveedor) || rcLimpio_(m.Concepto) || '—',
    concepto: rcLimpio_(m.Concepto), categoria: rcLimpio_(m.Categoria), total: total,
    efecto: rcNum_(m.Efecto), quien: rcLimpio_(m.Registrado_Nombre), fecha: rcFecha_(m.Fecha_Gasto),
    fotoId: String(m.Foto_ID || '').trim(), personal: rcNum_(m.Personal), totalTicket: rcNum_(m.Total_Ticket),
    reintegro: String(m.Reintegro_Folio || '').trim(), notas: rcLimpio_(m.Notas),
    partidas: ps.map(function (p) {
      return { d: rcLimpio_(p.Descripcion), c: rcNum_(p.Cantidad), i: rcNum_(p.Importe),
        ic: p.Importe_Caja === '' ? rcNum_(p.Importe) : rcNum_(p.Importe_Caja), cat: rcLimpio_(p.Categoria), paga: rcLimpio_(p.Paga) };
    }),
    motivos: motivos
  };
}

/* ---------------- Correo ---------------- */
function rcHtml_(o) {
  var ac = '#8c6b3f', good = '#2f6b4f', warn = '#9a4a2a';
  var h = [];
  h.push('<div style="font-family:Helvetica,Arial,sans-serif;color:#1f1f1f;max-width:680px">');
  h.push('<p style="font-size:13px;color:#666;margin:0 0 12px">Del ' + rcLarga_(o.desde, o.tz) + ' al ' + rcLarga_(o.ahora, o.tz) + '</p>');

  if (!o.gastos.length) {
    h.push('<p style="font-size:15px">Hoy no se registró ningún gasto en la caja chica.</p>');
  } else {
    h.push('<p style="font-size:15px;margin:0 0 4px"><b>' + o.gastos.length + '</b> gasto' + (o.gastos.length === 1 ? '' : 's') +
      ' por <b>' + rcMxn_(o.totalGastado) + '</b> · <span style="color:' + good + '">' + o.validados.length + ' validado' +
      (o.validados.length === 1 ? '' : 's') + '</span> · <span style="color:' + (o.aRevisar.length ? warn : good) + '">' +
      o.aRevisar.length + ' por revisar</span></p>');
  }
  h.push('<p style="font-size:13px;color:#555;margin:0 0 18px">Saldo según el sistema: <b>' + rcMxn_(o.saldo) + '</b>' +
    (o.montoFijo ? ' de ' + rcMxn_(o.montoFijo) : '') + ' · ' +
    (o.ultArq ? 'último arqueo: ' + rcCorta_(rcFecha_(o.ultArq.Fecha)) : '<span style="color:' + warn + '">la caja nunca se ha contado</span>') +
    (o.pendientes.length ? ' · ' + o.pendientes.length + ' gasto(s) esperando firma' : '') + '</p>');

  if (o.aRevisar.length) {
    h.push('<h3 style="color:' + warn + ';font-size:15px;margin:18px 0 8px">Por revisar</h3>');
    o.aRevisar.forEach(function (r) { h.push(rcTarjeta_(r, warn)); });
  }
  if (o.validados.length) {
    h.push('<h3 style="color:' + good + ';font-size:15px;margin:18px 0 8px">Validados</h3>');
    o.validados.forEach(function (r) { h.push(rcTarjeta_(r, good)); });
  }
  if (o.otros.length) {
    h.push('<h3 style="color:' + ac + ';font-size:15px;margin:18px 0 8px">Otros movimientos</h3><ul style="font-size:13px;padding-left:18px">');
    o.otros.forEach(function (r) {
      h.push('<li>' + r.folio + ' · ' + r.tipo.toLowerCase() + (r.anulado ? ' (anulado)' : '') + ' · ' + rcEsc_(r.proveedor) +
        ' · ' + rcMxn_(r.efecto) + (r.notas ? ' — ' + rcEsc_(r.notas) : '') + '</li>');
    });
    h.push('</ul>');
  }
  h.push('<p style="font-size:12px;color:#888;margin-top:22px">Augusta sólo revisa: no aprobó ni anuló nada. Lo que no cuadre se corrige en la ' +
    '<a href="' + CFG.CAJA_URL + '" style="color:' + ac + '">app de caja chica</a>.</p></div>');
  return h.join('');
}

function rcTarjeta_(r, color) {
  var h = '<div style="border-left:3px solid ' + color + ';padding:6px 0 6px 12px;margin:0 0 14px">';
  h += '<div style="font-size:14px"><b>' + rcEsc_(r.proveedor) + '</b> · ' + rcMxn_(r.total) + ' · ' + r.folio +
    (r.fecha ? ' · ' + rcCorta_(r.fecha) : '') + (r.quien ? ' · ' + rcEsc_(r.quien) : '') +
    (r.estado ? ' · <span style="color:#777">' + r.estado.toLowerCase() + '</span>' : '') + '</div>';
  if (r.motivos.length) {
    h += '<ul style="margin:4px 0;padding-left:18px;font-size:13px;color:' + color + '">' +
      r.motivos.map(function (x) { return '<li>' + rcEsc_(x) + '</li>'; }).join('') + '</ul>';
  }
  if (r.personal) {
    h += '<div style="font-size:12px;color:#555">Ticket ' + rcMxn_(r.totalTicket) + ', parte personal ' + rcMxn_(r.personal) +
      (r.reintegro ? ' (reintegrada en ' + r.reintegro + ')' : ' — <b>sin reintegro registrado</b>') + '</div>';
  }
  if (r.partidas.length) {
    h += '<table style="border-collapse:collapse;font-size:12px;margin-top:4px;width:100%">';
    r.partidas.forEach(function (p) {
      var personal = p.ic < p.i - 0.5;
      h += '<tr style="color:' + (personal ? '#999' : '#333') + '"><td style="padding:1px 8px 1px 0">' + rcEsc_(p.d) +
        (p.c && p.c !== 1 ? ' ×' + p.c : '') + '</td><td style="padding:1px 8px;color:#888">' + rcEsc_(p.cat) +
        '</td><td style="padding:1px 0;text-align:right;white-space:nowrap">' + rcMxn_(p.ic) +
        (personal ? ' <span style="font-size:11px">(de ' + rcMxn_(p.i) + ', personal)</span>' : '') + '</td></tr>';
    });
    h += '</table>';
  } else if (r.concepto) {
    h += '<div style="font-size:12px;color:#555">' + rcEsc_(r.concepto) + (r.categoria ? ' · ' + rcEsc_(r.categoria) : '') + '</div>';
  }
  if (r.fotoId) h += '<div style="font-size:12px;margin-top:3px"><a href="https://drive.google.com/file/d/' + r.fotoId + '/view" style="color:#8c6b3f">Ver ticket</a></div>';
  return h + '</div>';
}

/* ---------------- Utilidades propias (prefijo rc) ---------------- */
function rcLeer_(ss, nombre) {
  var sh = ss.getSheetByName(nombre);
  if (!sh || sh.getLastRow() < 2) return [];
  var v = sh.getDataRange().getValues();
  var enc = v[0].map(function (x) { return String(x).trim(); });
  return v.slice(1).filter(function (f) { return f.join('') !== ''; }).map(function (f) {
    var o = {}; enc.forEach(function (k, i) { o[k] = f[i]; }); return o;
  });
}
function rcNum_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (typeof v === 'number') return v;
  var n = Number(String(v).replace(/[$,\s]/g, ''));
  return isNaN(n) ? 0 : n;
}
function rcFecha_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v.getTime()) ? null : v;
  var s = String(v).trim();
  var m = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?/);
  if (!m) return null;
  // Las fechas de la hoja están en hora de CDMX (UTC−6, sin horario de verano)
  return new Date(Date.UTC(+m[1], +m[2] - 1, +m[3], (+m[4] || 0) + 6, +m[5] || 0, +m[6] || 0));
}
function rcJson_(v) { try { return v ? JSON.parse(String(v)) : null; } catch (e) { return null; } }
function rcAnulado_(m) { return /ANULAD|RECHAZ|CANCEL/i.test(String(m.Estado || '')); }
function rcLimpio_(v) { var s = String(v == null ? '' : v).trim(); return s === '—' ? '' : s; }
function rcEsc_(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }
function rcMxn_(n) {
  var neg = n < 0; n = Math.abs(Math.round(n * 100) / 100);
  var p = n.toFixed(2).split('.');
  return (neg ? '−' : '') + '$' + p[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',') + (p[1] === '00' ? '' : '.' + p[1]);
}
var RC_MESES = ['ene', 'feb', 'mar', 'abr', 'may', 'jun', 'jul', 'ago', 'sep', 'oct', 'nov', 'dic'];
function rcCorta_(d) {
  if (!d) return '';
  var s = Utilities.formatDate(d, 'America/Mexico_City', 'd-M');
  var p = s.split('-'); return p[0] + ' ' + RC_MESES[+p[1] - 1];
}
function rcLarga_(d, tz) { return rcCorta_(d) + ' ' + Utilities.formatDate(d, tz, 'HH:mm'); }
