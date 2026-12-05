// Presenze Bela Burdela — backend Apps Script (file unico). Generato da Code.gs + Webauthn.gs + Riepilogo.gs
/**
 * Presenze — backend Google Apps Script collegato al Google Sheet.
 * File: Code.gs (API + Sheet), Webauthn.gs (passkey), Riepilogo.gs (ore, chiusure, PDF)
 */

var TZ = 'Europe/Rome';
var SH = {
  CONFIG: 'Config',
  DIP: 'Dipendenti',
  DEV: 'Dispositivi',
  TIM: 'Timbrature',
  RIEP: 'Riepilogo mese',
  CHIUS: 'Chiusure'
};
// colonne (1-based)
var DIP_COL = { ID: 1, NOME: 2, COGNOME: 3, ATTIVO: 4, RESP: 5, CODICE: 6, LINK: 7, ATTIVATO: 8, STATO: 9, ULTIMA: 10, NOTE: 11 };
var DEV_COL = { CRED: 1, DIP: 2, NOME: 3, PUB: 4, REG: 5, ATTIVO: 6, USO: 7 };
var TIM_HEAD = ['ID', 'Timestamp', 'Data', 'Ora', 'DipendenteID', 'Dipendente', 'Tipo', 'Fonte', 'Note'];

// ======================================================================
//  API web (chiamata dalle pagine su GitHub Pages)
// ======================================================================

function doGet() {
  return ContentService.createTextOutput('Presenze: servizio attivo');
}

function doPost(e) {
  var out;
  try {
    var req = JSON.parse(e.postData.contents);
    out = handleRequest(req);
    out.ok = true;
  } catch (err) {
    out = { ok: false, error: err && err.message ? err.message : String(err), serverTime: new Date().getTime() };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

function handleRequest(req) {
  var cfg = getConfig();
  switch (req.action) {
    case 'regInfo': return apiRegInfo(req, cfg);
    case 'register': return apiRegister(req, cfg);
    case 'punch': return apiPunch(req, cfg);
    case 'flip': return apiFlip(req, cfg);
    case 'authStart': return apiAuthStart(req, cfg);
    case 'authInfo': return apiAuthInfo(req, cfg);
    case 'authApprove': return apiAuthApprove(req, cfg);
    case 'authPoll': return apiAuthPoll(req, cfg);
    case 'login': return apiLogin(req, cfg);
    case 'kioskStatus': return apiKioskStatus(req, cfg);
    case 'admin': return apiAdmin(req, cfg);
    default: throw new Error('Azione sconosciuta');
  }
}

// ---------- registrazione telefono ----------

function apiRegInfo(req, cfg) {
  var emp = findEmployee(function (r) { return r.code && r.code === String(req.code || '').trim().toUpperCase(); });
  if (!emp || !emp.attivo) throw new Error('Invito non valido o già usato. Chiedi un nuovo invito.');
  return { nome: emp.nome, cognome: emp.cognome, userId: emp.id, rpId: cfg.rpId, rpName: cfg.NOME_LOCALE };
}

function apiRegister(req, cfg) {
  var code = String(req.code || '').trim().toUpperCase();
  var v = verifyRegistration(req.att, req.clientData, cfg.rpId, cfg.origin);
  if (v.challenge.indexOf('r|' + code + '|') !== 0) throw new Error('Registrazione non valida');
  return withLock(function () {
    var emp = findEmployee(function (r) { return r.code && r.code === code; });
    if (!emp || !emp.attivo) throw new Error('Invito non valido o già usato. Chiedi un nuovo invito.');
    var dev = sheet(SH.DEV);
    // un telefono per persona: disattiva i precedenti
    var data = dev.getDataRange().getValues();
    for (var i = 1; i < data.length; i++) {
      if (data[i][DEV_COL.DIP - 1] === emp.id && data[i][DEV_COL.ATTIVO - 1] === true) {
        dev.getRange(i + 1, DEV_COL.ATTIVO).setValue(false);
      }
    }
    dev.appendRow([v.credId, emp.id, fullName(emp), v.pubKey, new Date(), true, '']);
    dev.getRange(dev.getLastRow(), DEV_COL.ATTIVO).insertCheckboxes().setValue(true);
    var dip = sheet(SH.DIP);
    dip.getRange(emp.row, DIP_COL.CODICE, 1, 3).setValues([['', '', new Date()]]);
    return { nome: emp.nome };
  });
}

// ---------- timbratura ----------

function verifyDeviceAssertion(req, cfg, prefix) {
  var devInfo = findDevice(req.credId);
  if (!devInfo) throw new Error('Questo telefono non è registrato o è stato disattivato. Chiedi un nuovo invito.');
  var challenge = verifyAssertion(devInfo.pub, req.authData, req.clientData, req.sig, cfg.rpId, cfg.origin);
  var parts = challenge.split('|');
  if (parts[0] !== prefix || parts.length !== 3) throw new Error('Richiesta non valida');
  var cache = CacheService.getScriptCache();
  var key = 'nonce:' + parts[2];
  if (cache.get(key)) throw new Error('Richiesta già usata');
  cache.put(key, '1', 900);
  var emp = findEmployee(function (r) { return r.id === devInfo.empId; });
  if (!emp || !emp.attivo) throw new Error('Dipendente non attivo');
  return { dev: devInfo, emp: emp, payload: parts[1] };
}

function apiPunch(req, cfg) {
  var a = verifyDeviceAssertion(req, cfg, 'p');
  if (!checkKioskToken(a.payload, cfg.SEGRETO_KIOSK, cfg.window)) {
    throw new Error('QR scaduto: inquadra di nuovo il codice sull\'iPad');
  }
  return withLock(function () {
    var emp = findEmployee(function (r) { return r.id === a.emp.id; }); // stato fresco
    var res = recordPunch(emp, null, 'Telefono', '', cfg);
    sheet(SH.DEV).getRange(a.dev.row, DEV_COL.USO).setValue(new Date());
    res.nome = emp.nome;
    return res;
  });
}

function apiFlip(req, cfg) {
  var a = verifyDeviceAssertion(req, cfg, 'f');
  return withLock(function () {
    var tim = sheet(SH.TIM), last = tim.getLastRow();
    var from = Math.max(2, last - 300);
    var vals = tim.getRange(from, 1, last - from + 1, TIM_HEAD.length).getValues();
    var rowIdx = -1, lastOfEmp = -1;
    for (var i = vals.length - 1; i >= 0; i--) {
      if (vals[i][4] === a.emp.id && lastOfEmp < 0) lastOfEmp = i;
      if (vals[i][0] === a.payload) rowIdx = i;
    }
    if (rowIdx < 0) throw new Error('Timbratura non trovata');
    if (vals[rowIdx][4] !== a.emp.id) throw new Error('Timbratura di un altro dipendente');
    if (rowIdx !== lastOfEmp) throw new Error('Si può correggere solo l\'ultima timbratura');
    if (new Date() - vals[rowIdx][1] > 15 * 60000) throw new Error('Troppo tardi per correggere: avvisa il responsabile');
    var nuovo = vals[rowIdx][6] === 'Entrata' ? 'Uscita' : 'Entrata';
    var r = from + rowIdx;
    tim.getRange(r, 7).setValue(nuovo);
    tim.getRange(r, 9).setValue('Corretta dal dipendente');
    var emp = findEmployee(function (x) { return x.id === a.emp.id; });
    sheet(SH.DIP).getRange(emp.row, DIP_COL.STATO).setValue(nuovo === 'Entrata' ? 'Dentro' : 'Fuori');
    return { tipo: nuovo, nome: emp.nome };
  });
}

/** Registra una timbratura. tipo: 'Entrata' | 'Uscita' | null (automatico). Da chiamare dentro withLock. */
function recordPunch(emp, tipo, fonte, nota, cfg) {
  var now = new Date();
  var last = emp.ultima instanceof Date ? emp.ultima : null;
  var dentro = emp.stato === 'Dentro' && last && (now - last) < cfg.maxTurnoOre * 3600000;
  if (!tipo && last && (now - last) < 90000) {
    // doppia scansione: non registrare due volte
    return { tipo: emp.stato === 'Dentro' ? 'Entrata' : 'Uscita', ora: fmt(last, 'HH:mm'), duplicato: true, id: '' };
  }
  if (!tipo) tipo = dentro ? 'Uscita' : 'Entrata';
  var id = 'T' + fmt(now, 'yyMMddHHmmss') + Utilities.getUuid().substr(0, 4);
  var tim = sheet(SH.TIM);
  tim.appendRow([id, now, fmt(now, 'dd/MM/yyyy'), fmt(now, 'HH:mm'), emp.id, fullName(emp), tipo, fonte, nota || '']);
  sheet(SH.DIP).getRange(emp.row, DIP_COL.STATO, 1, 2).setValues([[tipo === 'Entrata' ? 'Dentro' : 'Fuori', now]]);
  return { tipo: tipo, ora: fmt(now, 'HH:mm'), id: id };
}

// ---------- iPad (kiosk) ----------

// ---------- accesso responsabile col telefono (niente PIN) ----------
// L'iPad chiede una richiesta (QR), il responsabile la inquadra e conferma con la passkey,
// l'iPad ritira il risultato con una chiave che conosce solo lui (pollKey).

function apiAuthStart(req, cfg) {
  var kind = req.kind === 'pair' ? 'pair' : req.kind === 'dash' ? 'dash' : 'admin';
  if (kind === 'admin' && !checkKioskToken(req.token, cfg.SEGRETO_KIOSK, cfg.window)) throw new Error('kiosk-non-associato');
  if (!/^[A-Za-z0-9_-]{20,}$/.test(String(req.pollHash || ''))) throw new Error('Richiesta non valida');
  var rid = randomToken(18);
  CacheService.getScriptCache().put('auth:' + rid, JSON.stringify({ kind: kind, pollHash: req.pollHash, status: 'pending' }), 300);
  return { rid: rid, link: cfg.APP_URL + '#a=' + rid, ttl: 300 };
}

function readAuth(rid) {
  var raw = rid && CacheService.getScriptCache().get('auth:' + rid);
  return raw ? JSON.parse(raw) : null;
}

function apiAuthInfo(req, cfg) {
  var a = readAuth(req.rid);
  if (!a || a.status !== 'pending') throw new Error('Codice scaduto: aggiorna il QR sull\'iPad');
  return { kind: a.kind, nome: cfg.NOME_LOCALE };
}

function apiAuthApprove(req, cfg) {
  var v = verifyDeviceAssertion(req, cfg, 'a');
  if (!v.emp.resp) throw new Error('Solo i responsabili possono sbloccare l\'iPad');
  var a = readAuth(v.payload);
  if (!a || a.status !== 'pending') throw new Error('Codice scaduto: aggiorna il QR sull\'iPad');
  a.status = 'approved'; a.empId = v.emp.id; a.nome = fullName(v.emp);
  CacheService.getScriptCache().put('auth:' + v.payload, JSON.stringify(a), 300);
  return { kind: a.kind, nome: v.emp.nome };
}

function apiAuthPoll(req, cfg) {
  var a = readAuth(req.rid);
  if (!a) return { status: 'expired' };
  if (b64urlEncode(sha256(utf8Encode(String(req.pollKey || '')))) !== a.pollHash) throw new Error('Richiesta non valida');
  if (a.status !== 'approved') return { status: 'pending' };
  var cache = CacheService.getScriptCache();
  cache.remove('auth:' + req.rid);
  var session = randomToken(24);
  cache.put('sess:' + session, a.empId, 1800);
  var out = { status: 'approved', session: session, nome: a.nome, serverTime: new Date().getTime() };
  if (a.kind === 'pair') {
    out.secret = cfg.SEGRETO_KIOSK; out.locale = cfg.NOME_LOCALE; out.appUrl = cfg.APP_URL; out.window = cfg.window;
  }
  return out;
}

/** Accesso diretto alla dashboard con la passkey (stesso dispositivo o portachiavi iCloud/Google). */
function apiLogin(req, cfg) {
  var v = verifyDeviceAssertion(req, cfg, 'l');
  if (!v.emp.resp) throw new Error('Solo i responsabili possono accedere alla gestione');
  var session = randomToken(24);
  CacheService.getScriptCache().put('sess:' + session, v.emp.id, 1800);
  return { session: session, nome: fullName(v.emp) };
}

function apiDashboard(req, cfg) {
  var me = checkSession(req.session);
  var ym = /^\d{4}-\d{2}$/.test(String(req.ym || '')) ? req.ym : fmt(new Date(), 'yyyy-MM');
  var res = calcolaMese(ym);
  var now = new Date(), emps = readEmployees().filter(function (e) { return e.id; });
  var presenti = [];
  emps.forEach(function (e) {
    if (e.attivo && e.stato === 'Dentro' && e.ultima instanceof Date && now - e.ultima < cfg.maxTurnoOre * 3600000) {
      presenti.push({ id: e.id, nome: fullName(e), da: fmt(e.ultima, 'HH:mm'), min: Math.round((now - e.ultima) / 60000) });
    }
  });
  var tim = sheet(SH.TIM), last = tim.getLastRow(), recenti = [];
  if (last > 1) {
    var from = Math.max(2, last - 39);
    var vals = tim.getRange(from, 1, last - from + 1, TIM_HEAD.length).getValues();
    for (var i = vals.length - 1; i >= 0; i--) {
      var v = vals[i];
      var ts = v[1] instanceof Date ? v[1] : null;
      recenti.push({ t: ts ? ts.getTime() : 0, quando: ts ? fmt(ts, 'dd/MM HH:mm') : (v[2] + ' ' + v[3]), nome: v[5], tipo: v[6], fonte: v[7], nota: v[8] });
    }
    recenti.sort(function (a, b) { return b.t - a.t; });
  }
  var chiusura = null, chVals = sheet(SH.CHIUS).getDataRange().getValues();
  for (var j = 1; j < chVals.length; j++) {
    var m = chVals[j][0] instanceof Date ? fmt(chVals[j][0], 'yyyy-MM') : String(chVals[j][0]).trim();
    if (m === ym) chiusura = { stato: chVals[j][1], approvato: chVals[j][5] instanceof Date ? fmt(chVals[j][5], 'dd/MM/yyyy HH:mm') : '', pdf: chVals[j][6], nota: chVals[j][7] };
  }
  return {
    me: fullName(me), ym: ym, oggi: fmt(now, 'yyyy-MM-dd'), aggiornato: fmt(now, 'HH:mm'),
    nDays: res.nDays, weekdays: res.weekdays, totMin: res.totMin,
    righe: res.rows.map(function (r) { return { id: r.id, nome: r.nome, dayMin: r.dayMin, totMin: r.totMin, giorni: r.giorni, anomalie: r.anomalie.length, inCorso: r.inCorso }; }),
    anomalie: res.anomalie, presenti: presenti, recenti: recenti, chiusura: chiusura,
    dipendenti: emps.map(function (e) {
      return { id: e.id, nome: e.nome, cognome: e.cognome, attivo: e.attivo, resp: e.resp, stato: e.stato, telefono: !!e.attivato, invito: e.code ? inviteLink(e.code, cfg) : '' };
    }),
    sheetUrl: ss().getUrl()
  };
}

function checkSession(session) {
  var empId = session && CacheService.getScriptCache().get('sess:' + session);
  if (!empId) throw new Error('sessione-scaduta');
  var emp = findEmployee(function (r) { return r.id === empId; });
  if (!emp || !emp.attivo || !emp.resp) throw new Error('sessione-scaduta');
  return emp;
}

function apiKioskStatus(req, cfg) {
  if (!checkKioskToken(req.token, cfg.SEGRETO_KIOSK, cfg.window)) throw new Error('kiosk-non-associato');
  var now = new Date(), presenti = [], recenti = [];
  readEmployees().forEach(function (e) {
    if (!e.attivo || !(e.ultima instanceof Date)) return;
    if (e.stato === 'Dentro' && now - e.ultima < cfg.maxTurnoOre * 3600000) {
      presenti.push({ nome: fullName(e), da: fmt(e.ultima, 'HH:mm'), ts: e.ultima.getTime() });
    }
    if (now - e.ultima < 90000) {
      recenti.push({ key: e.id + ':' + e.ultima.getTime(), nome: fullName(e), tipo: e.stato === 'Dentro' ? 'Entrata' : 'Uscita', ora: fmt(e.ultima, 'HH:mm') });
    }
  });
  presenti.sort(function (a, b) { return a.ts - b.ts; });
  return { presenti: presenti, recenti: recenti, nome: cfg.NOME_LOCALE, serverTime: now.getTime() };
}

function apiAdmin(req, cfg) {
  checkSession(req.session);
  switch (req.op) {
    case 'list':
      return {
        dipendenti: readEmployees().filter(function (e) { return e.id; }).map(function (e) {
          return { id: e.id, nome: e.nome, cognome: e.cognome, attivo: e.attivo, stato: e.stato, resp: e.resp,
                   telefono: !!e.attivato, invito: e.code ? inviteLink(e.code, cfg) : '' };
        })
      };
    case 'add': {
      var nome = String(req.nome || '').trim(), cognome = String(req.cognome || '').trim();
      if (!nome) throw new Error('Inserisci il nome');
      return withLock(function () {
        var id = nextEmployeeId(), code = newInviteCode();
        var dip = sheet(SH.DIP);
        dip.appendRow([id, nome, cognome, true, false, code, inviteLink(code, cfg), '', 'Fuori', '', '']);
        dip.getRange(dip.getLastRow(), DIP_COL.ATTIVO, 1, 2).insertCheckboxes().setValues([[true, false]]);
        return { id: id, link: inviteLink(code, cfg) };
      });
    }
    case 'invite': {
      return withLock(function () {
        var emp = findEmployee(function (r) { return r.id === req.id; });
        if (!emp) throw new Error('Dipendente non trovato');
        var code = newInviteCode();
        sheet(SH.DIP).getRange(emp.row, DIP_COL.CODICE, 1, 2).setValues([[code, inviteLink(code, cfg)]]);
        return { link: inviteLink(code, cfg), nome: fullName(emp) };
      });
    }
    case 'dashboard': return apiDashboard(req, cfg);
    case 'approve': {
      var ym = String(req.ym || '');
      if (!/^\d{4}-\d{2}$/.test(ym)) throw new Error('Mese non valido');
      if (ym >= fmt(new Date(), 'yyyy-MM')) throw new Error('Si può approvare solo un mese concluso');
      var row = rigaChiusura(ym);
      approvaMese(ym, row);
      var ch = sheet(SH.CHIUS);
      return { stato: ch.getRange(row, 2).getValue(), pdf: ch.getRange(row, 7).getValue(), nota: ch.getRange(row, 8).getValue() };
    }
    case 'setFlag': {
      return withLock(function () {
        var emp = findEmployee(function (r) { return r.id === req.id; });
        if (!emp) throw new Error('Dipendente non trovato');
        var col = req.flag === 'resp' ? DIP_COL.RESP : req.flag === 'attivo' ? DIP_COL.ATTIVO : 0;
        if (!col) throw new Error('Campo non valido');
        var me = checkSession(req.session);
        if (me.id === emp.id && req.value === false) throw new Error('Non puoi togliere i permessi a te stesso');
        sheet(SH.DIP).getRange(emp.row, col).setValue(req.value === true);
        return {};
      });
    }
    case 'punch': {
      return withLock(function () {
        var emp = findEmployee(function (r) { return r.id === req.id; });
        if (!emp || !emp.attivo) throw new Error('Dipendente non trovato');
        var tipo = req.tipo === 'Entrata' || req.tipo === 'Uscita' ? req.tipo : null;
        var r = recordPunch(emp, tipo, 'Manuale (iPad)', req.nota || '', cfg);
        r.nome = fullName(emp);
        return r;
      });
    }
    default: throw new Error('Operazione sconosciuta');
  }
}

// ======================================================================
//  Sheet: lettura/scrittura
// ======================================================================

function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet(name) {
  var s = ss().getSheetByName(name);
  if (!s) throw new Error('Foglio "' + name + '" mancante: esegui Presenze → Prima configurazione');
  return s;
}

function getConfig() {
  var vals = sheet(SH.CONFIG).getDataRange().getValues(), cfg = {};
  for (var i = 1; i < vals.length; i++) if (vals[i][0]) cfg[String(vals[i][0]).trim()] = vals[i][1];
  cfg.APP_URL = String(cfg.APP_URL || '').trim();
  if (cfg.APP_URL && !/\/$/.test(cfg.APP_URL)) cfg.APP_URL += '/';
  var m = cfg.APP_URL.match(/^(https?):\/\/([^\/:]+)(:\d+)?/);
  var okProto = m && (m[1] === 'https' || m[2] === 'localhost'); // http solo per test in locale
  cfg.origin = okProto ? m[0] : '';
  cfg.rpId = okProto ? m[2] : '';
  cfg.window = parseInt(cfg.FINESTRA_QR_SEC, 10) || 20;
  cfg.maxTurnoOre = parseFloat(cfg.MAX_TURNO_ORE) || 16;
  cfg.cambioGiorno = cfg.ORA_CAMBIO_GIORNO === '' || cfg.ORA_CAMBIO_GIORNO === undefined ? 5 : parseInt(cfg.ORA_CAMBIO_GIORNO, 10) || 0;
  cfg.NOME_LOCALE = cfg.NOME_LOCALE || 'Presenze';
  return cfg;
}

function readEmployees() {
  var vals = sheet(SH.DIP).getDataRange().getValues(), out = [];
  for (var i = 1; i < vals.length; i++) {
    var v = vals[i];
    out.push({
      row: i + 1,
      id: String(v[DIP_COL.ID - 1] || '').trim(),
      nome: String(v[DIP_COL.NOME - 1] || '').trim(),
      cognome: String(v[DIP_COL.COGNOME - 1] || '').trim(),
      attivo: v[DIP_COL.ATTIVO - 1] === true,
      resp: v[DIP_COL.RESP - 1] === true,
      code: String(v[DIP_COL.CODICE - 1] || '').trim().toUpperCase(),
      attivato: v[DIP_COL.ATTIVATO - 1],
      stato: String(v[DIP_COL.STATO - 1] || ''),
      ultima: v[DIP_COL.ULTIMA - 1]
    });
  }
  return out;
}

function findEmployee(pred) {
  var all = readEmployees();
  for (var i = 0; i < all.length; i++) if (all[i].id && pred(all[i])) return all[i];
  return null;
}

function findDevice(credId) {
  if (!credId) return null;
  var vals = sheet(SH.DEV).getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) {
    if (vals[i][DEV_COL.CRED - 1] === credId && vals[i][DEV_COL.ATTIVO - 1] === true) {
      return { row: i + 1, empId: vals[i][DEV_COL.DIP - 1], pub: vals[i][DEV_COL.PUB - 1] };
    }
  }
  return null;
}

function fullName(e) { return (e.nome + ' ' + (e.cognome || '')).trim(); }

function nextEmployeeId() {
  var max = 0;
  readEmployees().forEach(function (e) {
    var m = /^D(\d+)$/.exec(e.id);
    if (m) max = Math.max(max, parseInt(m[1], 10));
  });
  return 'D' + ('00' + (max + 1)).slice(-3);
}

function newInviteCode() {
  var alphabet = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', out = '';
  var hex = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  for (var i = 0; out.length < 10; i += 2) out += alphabet[parseInt(hex.substr(i, 2), 16) % alphabet.length];
  return out;
}

function inviteLink(code, cfg) { return (cfg || getConfig()).APP_URL + '#i=' + code; }

function withLock(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function fmt(d, pattern) { return Utilities.formatDate(d, TZ, pattern); }

// ======================================================================
//  Menu, trigger e configurazione
// ======================================================================

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Presenze')
    .addItem('Aggiorna riepilogo del mese', 'aggiornaRiepilogo')
    .addItem('Prepara chiusura di un mese…', 'menuChiusuraMese')
    .addItem('Nuovo invito per il dipendente selezionato', 'menuNuovoInvito')
    .addSeparator()
    .addItem('Prima configurazione', 'setup')
    .addItem('Verifica sistema', 'verificaSistema')
    .addToUi();
}

/** Trigger semplice: nuovo dipendente scritto a mano nel foglio Dipendenti → ID + invito automatici */
function onEdit(e) {
  try {
    var s = e.range.getSheet();
    if (s.getName() !== SH.DIP) return;
    var r0 = Math.max(2, e.range.getRow()), r1 = e.range.getLastRow();
    if (r1 < 2) return;
    var cfg = getConfig();
    var existing = readEmployees(), max = 0;
    existing.forEach(function (x) { var m = /^D(\d+)$/.exec(x.id); if (m) max = Math.max(max, parseInt(m[1], 10)); });
    for (var r = r0; r <= r1; r++) {
      var row = s.getRange(r, 1, 1, DIP_COL.STATO).getValues()[0];
      var nome = String(row[DIP_COL.NOME - 1] || '').trim();
      if (nome && !row[DIP_COL.ID - 1]) {
        max++;
        var code = newInviteCode();
        s.getRange(r, DIP_COL.ID).setValue('D' + ('00' + max).slice(-3));
        s.getRange(r, DIP_COL.ATTIVO, 1, 2).insertCheckboxes();
        s.getRange(r, DIP_COL.ATTIVO).setValue(true);
        if (s.getRange(r, DIP_COL.RESP).getValue() !== true) s.getRange(r, DIP_COL.RESP).setValue(false);
        s.getRange(r, DIP_COL.CODICE, 1, 2).setValues([[code, inviteLink(code, cfg)]]);
        s.getRange(r, DIP_COL.STATO).setValue('Fuori');
      }
    }
  } catch (err) { /* mai bloccare la modifica dell'utente */ }
}

function menuNuovoInvito() {
  var s = ss().getActiveSheet(), ui = SpreadsheetApp.getUi();
  if (s.getName() !== SH.DIP) { ui.alert('Seleziona una riga nel foglio Dipendenti'); return; }
  var r = s.getActiveRange().getRow();
  var id = s.getRange(r, DIP_COL.ID).getValue();
  if (r < 2 || !id) { ui.alert('Seleziona la riga di un dipendente'); return; }
  var code = newInviteCode(), link = inviteLink(code);
  s.getRange(r, DIP_COL.CODICE, 1, 2).setValues([[code, link]]);
  ui.alert('Nuovo invito per ' + s.getRange(r, DIP_COL.NOME).getValue() + ':\n\n' + link +
    '\n\nMandalo al dipendente (es. WhatsApp). Quando lo usa, il telefono precedente viene disattivato.');
}

function setup() {
  var book = ss();
  book.setSpreadsheetTimeZone(TZ);
  try { book.setSpreadsheetLocale('it_IT'); } catch (e) {}

  // Config
  var cfgSheet = ensureSheet(SH.CONFIG, ['Chiave', 'Valore', 'Descrizione']);
  var defaults = [
    ['NOME_LOCALE', 'Bela Burdela', 'Nome mostrato su iPad, telefono e PDF'],
    ['APP_URL', 'https://TUO-USERNAME.github.io/presenze/', 'Indirizzo delle pagine su GitHub Pages (con / finale)'],
    ['SEGRETO_KIOSK', randomToken(24), 'Segreto del QR. Se cambi questo valore, l\'iPad va ri-associato'],
    ['EMAIL_ADMIN', Session.getActiveUser().getEmail(), 'Chi riceve l\'avviso di fine mese'],
    ['EMAIL_CONSULENTE', '', 'Se compilato, il PDF approvato viene inviato qui'],
    ['ORA_CAMBIO_GIORNO', 5, 'Fino a quest\'ora di notte si conta ancora il giorno prima (turni serali)'],
    ['MAX_TURNO_ORE', 16, 'Oltre queste ore senza uscita → anomalia "uscita mancante"'],
    ['FINESTRA_QR_SEC', 20, 'Ogni quanti secondi cambia il QR sull\'iPad'],
    ['CARTELLA_PDF_ID', '', 'Cartella Drive dei PDF (creata automaticamente)']
  ];
  var have = cfgSheet.getDataRange().getValues().map(function (r) { return r[0]; });
  defaults.forEach(function (d) { if (have.indexOf(d[0]) < 0) cfgSheet.appendRow(d); });
  cfgSheet.setColumnWidth(1, 170); cfgSheet.setColumnWidth(2, 330); cfgSheet.setColumnWidth(3, 420);

  var dip = ensureSheet(SH.DIP, ['ID', 'Nome', 'Cognome', 'Attivo', 'Responsabile', 'Codice invito', 'Link invito', 'Telefono attivato il', 'Stato', 'Ultima timbratura', 'Note']);
  dip.setColumnWidth(7, 330);
  dip.getRange('H:H').setNumberFormat('dd/mm/yyyy HH:mm');
  dip.getRange('J:J').setNumberFormat('dd/mm/yyyy HH:mm');

  var dev = ensureSheet(SH.DEV, ['CredentialID', 'DipendenteID', 'Dipendente', 'Chiave pubblica', 'Registrato il', 'Attivo', 'Ultimo uso']);
  dev.getRange('E:E').setNumberFormat('dd/mm/yyyy HH:mm');
  dev.getRange('G:G').setNumberFormat('dd/mm/yyyy HH:mm');

  var tim = ensureSheet(SH.TIM, TIM_HEAD);
  tim.getRange('B:B').setNumberFormat('dd/mm/yyyy HH:mm:ss');
  tim.getRange('C:D').setNumberFormat('@');
  var tipoRule = SpreadsheetApp.newDataValidation().requireValueInList(['Entrata', 'Uscita'], true).build();
  tim.getRange('G2:G').setDataValidation(tipoRule);

  ensureSheet(SH.RIEP, ['Dipendente']);
  var ch = ensureSheet(SH.CHIUS, ['Mese', 'Stato', 'Ore totali', 'Anomalie', 'Approva ✓', 'Approvato il', 'PDF', 'Note']);
  ch.getRange('A:A').setNumberFormat('@');
  ch.getRange('F:F').setNumberFormat('dd/mm/yyyy HH:mm');
  ch.setColumnWidth(7, 300); ch.setColumnWidth(8, 300);

  // cartella PDF
  var cfg = getConfig();
  if (!cfg.CARTELLA_PDF_ID) {
    var folder = DriveApp.createFolder('Presenze ' + cfg.NOME_LOCALE + ' – PDF mensili');
    setConfigValue('CARTELLA_PDF_ID', folder.getId());
  }

  // trigger
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('aggiornaRiepilogo').timeBased().everyHours(1).inTimezone(TZ).create();
  ScriptApp.newTrigger('chiusuraAutomatica').timeBased().onMonthDay(1).atHour(5).inTimezone(TZ).create();
  ScriptApp.newTrigger('onEditApprovazione').forSpreadsheet(book).onEdit().create();

  var s1 = book.getSheetByName('Foglio1') || book.getSheetByName('Sheet1');
  if (s1 && s1.getLastRow() === 0 && book.getSheets().length > 1) book.deleteSheet(s1);

  aggiornaRiepilogo();
  try {
    SpreadsheetApp.getUi().alert('Configurazione completata.\n\n1) Controlla APP_URL nel foglio Config e aggiungi te stesso nel foglio Dipendenti con "Responsabile" spuntato.\n2) Pubblica lo script: Esegui il deployment → Nuovo deployment → App web.');
  } catch (e) {}
}

function ensureSheet(name, headers) {
  var s = ss().getSheetByName(name);
  if (!s) s = ss().insertSheet(name);
  if (s.getLastRow() === 0) {
    s.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#f1efe8');
    s.setFrozenRows(1);
  }
  return s;
}

function setConfigValue(key, value) {
  var s = sheet(SH.CONFIG), vals = s.getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) if (vals[i][0] === key) { s.getRange(i + 1, 2).setValue(value); return; }
  s.appendRow([key, value, '']);
}

function verificaSistema() {
  var cfg = getConfig(), msgs = [];
  try {
    var t = new Date().getTime();
    for (var i = 0; i < 3; i++) p256test_();
    msgs.push('✓ Crittografia passkey ok (' + Math.round((new Date().getTime() - t) / 3) + ' ms)');
  } catch (e) { msgs.push('✗ Crittografia: ' + e.message); }
  msgs.push(cfg.rpId && cfg.rpId.indexOf('TUO-USERNAME') < 0 ? '✓ APP_URL: ' + cfg.APP_URL : '✗ Imposta APP_URL nel foglio Config');
  var resp = readEmployees().filter(function (e) { return e.attivo && e.resp; });
  msgs.push(resp.length ? '✓ Responsabili: ' + resp.map(fullName).join(', ') + (resp.some(function (e) { return e.attivato; }) ? '' : ' (nessun telefono ancora attivato)') : '✗ Nessun responsabile: spunta "Responsabile" nel foglio Dipendenti');
  msgs.push(ScriptApp.getProjectTriggers().length >= 3 ? '✓ Trigger installati' : '✗ Trigger mancanti: esegui Prima configurazione');
  msgs.push(ScriptApp.getService().getUrl() ? '✓ App web: ' + ScriptApp.getService().getUrl() : '✗ App web non ancora pubblicata');
  SpreadsheetApp.getUi().alert(msgs.join('\n'));
}

/** firma di test nota (vettore generato offline) per controllare BigInt nel runtime */
function p256test_() {
  var c = p256();
  var G = [c.gx, c.gy, BI1];
  var twoG = jDouble(G), z = binv(twoG[2], c.p);
  var x = bmod(twoG[0] * z * z, c.p);
  if (x.toString(16) !== '7cf27b188d034f7e8a52380304b51ac3c08969e277f21b35a60b48fc47669978') throw new Error('aritmetica P-256 errata');
}
/**
 * Webauthn.gs — verifica passkey (WebAuthn, ES256 / P-256) senza librerie esterne.
 * Tutte le funzioni lavorano su array di byte "unsigned" (0..255).
 */

// ---------- byte helpers ----------
var B64URL = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789-_';

function b64urlEncode(bytes) {
  var out = '', i;
  for (i = 0; i + 2 < bytes.length; i += 3) {
    var n = (bytes[i] << 16) | (bytes[i + 1] << 8) | bytes[i + 2];
    out += B64URL[(n >> 18) & 63] + B64URL[(n >> 12) & 63] + B64URL[(n >> 6) & 63] + B64URL[n & 63];
  }
  var rem = bytes.length - i;
  if (rem === 1) {
    var n1 = bytes[i] << 16;
    out += B64URL[(n1 >> 18) & 63] + B64URL[(n1 >> 12) & 63];
  } else if (rem === 2) {
    var n2 = (bytes[i] << 16) | (bytes[i + 1] << 8);
    out += B64URL[(n2 >> 18) & 63] + B64URL[(n2 >> 12) & 63] + B64URL[(n2 >> 6) & 63];
  }
  return out;
}

function b64urlDecode(str) {
  str = String(str).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  var out = [], buf = 0, bits = 0;
  for (var i = 0; i < str.length; i++) {
    var v = B64URL.indexOf(str[i]);
    if (v < 0) throw new Error('base64 non valido');
    buf = (buf << 6) | v; bits += 6;
    if (bits >= 8) { bits -= 8; out.push((buf >> bits) & 255); }
  }
  return out;
}

function utf8Encode(s) {
  var out = [], bytes = Utilities.newBlob(String(s)).getBytes();
  for (var i = 0; i < bytes.length; i++) out.push(bytes[i] & 255);
  return out;
}

function utf8Decode(bytes) {
  return Utilities.newBlob(toSigned(bytes)).getDataAsString('UTF-8');
}

function toSigned(bytes) {
  var out = new Array(bytes.length);
  for (var i = 0; i < bytes.length; i++) out[i] = bytes[i] > 127 ? bytes[i] - 256 : bytes[i];
  return out;
}

function toUnsigned(bytes) {
  var out = new Array(bytes.length);
  for (var i = 0; i < bytes.length; i++) out[i] = bytes[i] & 255;
  return out;
}

function sha256(bytes) {
  return toUnsigned(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, toSigned(bytes)));
}

function hmacSha256(msgBytes, keyBytes) {
  return toUnsigned(Utilities.computeHmacSha256Signature(toSigned(msgBytes), toSigned(keyBytes)));
}

function bytesEqual(a, b) {
  if (a.length !== b.length) return false;
  var d = 0;
  for (var i = 0; i < a.length; i++) d |= a[i] ^ b[i];
  return d === 0;
}

function randomToken(nBytes) {
  // Utilities.getUuid() è crittograficamente casuale (UUID v4)
  var out = [];
  while (out.length < nBytes) {
    var hex = Utilities.getUuid().replace(/-/g, '');
    for (var i = 0; i < hex.length && out.length < nBytes; i += 2) out.push(parseInt(hex.substr(i, 2), 16));
  }
  return b64urlEncode(out);
}

// ---------- CBOR (minimo, per attestationObject e chiave COSE) ----------
function cborDecode(bytes, pos) {
  pos = pos || 0;
  var ib = bytes[pos++], major = ib >> 5, info = ib & 31, len;
  function readLen() {
    if (info < 24) return info;
    var n = info === 24 ? 1 : info === 25 ? 2 : info === 26 ? 4 : info === 27 ? 8 : -1;
    if (n < 0) throw new Error('CBOR: lunghezza non supportata');
    var v = 0;
    for (var i = 0; i < n; i++) v = v * 256 + bytes[pos++];
    return v;
  }
  if (major === 7) {
    if (info === 20) return { value: false, pos: pos };
    if (info === 21) return { value: true, pos: pos };
    if (info === 22 || info === 23) return { value: null, pos: pos };
    throw new Error('CBOR: tipo semplice non supportato');
  }
  len = readLen();
  switch (major) {
    case 0: return { value: len, pos: pos };
    case 1: return { value: -1 - len, pos: pos };
    case 2: return { value: bytes.slice(pos, pos + len), pos: pos + len };
    case 3: return { value: utf8Decode(bytes.slice(pos, pos + len)), pos: pos + len };
    case 4: {
      var arr = [];
      for (var i = 0; i < len; i++) { var r = cborDecode(bytes, pos); arr.push(r.value); pos = r.pos; }
      return { value: arr, pos: pos };
    }
    case 5: {
      var map = {};
      for (var j = 0; j < len; j++) {
        var k = cborDecode(bytes, pos); pos = k.pos;
        var v = cborDecode(bytes, pos); pos = v.pos;
        map[String(k.value)] = v.value;
      }
      return { value: map, pos: pos };
    }
  }
  throw new Error('CBOR: tipo non supportato ' + major);
}

// ---------- authenticatorData ----------
function parseAuthData(ad) {
  if (ad.length < 37) throw new Error('authData troppo corto');
  var res = {
    rpIdHash: ad.slice(0, 32),
    flags: ad[32],
    signCount: ((ad[33] << 24) >>> 0) + (ad[34] << 16) + (ad[35] << 8) + ad[36]
  };
  res.up = !!(res.flags & 0x01);
  res.uv = !!(res.flags & 0x04);
  if (res.flags & 0x40) {
    var p = 37 + 16; // salta aaguid
    var idLen = (ad[p] << 8) + ad[p + 1]; p += 2;
    res.credId = ad.slice(p, p + idLen); p += idLen;
    res.cose = cborDecode(ad, p).value;
  }
  return res;
}

// ---------- P-256 ECDSA (BigInt) ----------
var P256 = null;
function p256() {
  if (P256) return P256;
  P256 = {
    p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
    b: BigInt('0x5ac635d8aa3a93e7b3ebbd55769886bc651d06b0cc53b0f63bce3c3e27d2604b'),
    n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
    gx: BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'),
    gy: BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')
  };
  return P256;
}

var BI0 = BigInt(0), BI1 = BigInt(1), BI2 = BigInt(2), BI3 = BigInt(3), BI4 = BigInt(4), BI8 = BigInt(8);

function bmod(a, m) { var r = a % m; return r < BI0 ? r + m : r; }

function binv(a, m) {
  var lm = BI1, hm = BI0, low = bmod(a, m), high = m;
  while (low > BI1) {
    var r = high / low;
    var nm = hm - lm * r, nw = high - low * r;
    hm = lm; high = low; lm = nm; low = nw;
  }
  return bmod(lm, m);
}

function bytesToBig(bytes) {
  var hex = '0x';
  for (var i = 0; i < bytes.length; i++) hex += (bytes[i] < 16 ? '0' : '') + bytes[i].toString(16);
  return bytes.length ? BigInt(hex) : BI0;
}

// Punti in coordinate Jacobiane [X, Y, Z]; Z = 0 => punto all'infinito
function jDouble(P) {
  var c = p256(), p = c.p, X = P[0], Y = P[1], Z = P[2];
  if (Y === BI0 || Z === BI0) return [BI0, BI1, BI0];
  var YY = bmod(Y * Y, p);
  var S = bmod(BI4 * X * YY, p);
  var ZZ = bmod(Z * Z, p);
  var M = bmod(BI3 * (X - ZZ) * (X + ZZ), p); // a = -3
  var X3 = bmod(M * M - BI2 * S, p);
  var Y3 = bmod(M * (S - X3) - BI8 * YY * YY, p);
  var Z3 = bmod(BI2 * Y * Z, p);
  return [X3, Y3, Z3];
}

function jAdd(P, Q) {
  var p = p256().p;
  if (P[2] === BI0) return Q;
  if (Q[2] === BI0) return P;
  var Z1Z1 = bmod(P[2] * P[2], p), Z2Z2 = bmod(Q[2] * Q[2], p);
  var U1 = bmod(P[0] * Z2Z2, p), U2 = bmod(Q[0] * Z1Z1, p);
  var S1 = bmod(P[1] * Q[2] * Z2Z2, p), S2 = bmod(Q[1] * P[2] * Z1Z1, p);
  if (U1 === U2) {
    if (S1 !== S2) return [BI0, BI1, BI0];
    return jDouble(P);
  }
  var H = bmod(U2 - U1, p), R = bmod(S2 - S1, p);
  var HH = bmod(H * H, p), HHH = bmod(H * HH, p), V = bmod(U1 * HH, p);
  var X3 = bmod(R * R - HHH - BI2 * V, p);
  var Y3 = bmod(R * (V - X3) - S1 * HHH, p);
  var Z3 = bmod(P[2] * Q[2] * H, p);
  return [X3, Y3, Z3];
}

// u1*G + u2*Q (trucco di Shamir)
function jMulAdd(u1, G, u2, Q) {
  var GQ = jAdd(G, Q), R = [BI0, BI1, BI0];
  var bits = Math.max(u1.toString(2).length, u2.toString(2).length);
  for (var i = bits - 1; i >= 0; i--) {
    R = jDouble(R);
    var b1 = (u1 >> BigInt(i)) & BI1, b2 = (u2 >> BigInt(i)) & BI1;
    if (b1 === BI1 && b2 === BI1) R = jAdd(R, GQ);
    else if (b1 === BI1) R = jAdd(R, G);
    else if (b2 === BI1) R = jAdd(R, Q);
  }
  return R;
}

function onCurve(x, y) {
  var c = p256();
  if (x < BI0 || x >= c.p || y < BI0 || y >= c.p) return false;
  return bmod(y * y - (x * x * x - BI3 * x + c.b), c.p) === BI0;
}

function parseDerSig(der) {
  var p = 0;
  if (der[p++] !== 0x30) throw new Error('firma DER non valida');
  if (der[p] & 0x80) p += 1 + (der[p] & 0x7f); else p++;
  if (der[p++] !== 0x02) throw new Error('firma DER non valida (r)');
  var rl = der[p++], r = der.slice(p, p + rl); p += rl;
  if (der[p++] !== 0x02) throw new Error('firma DER non valida (s)');
  var sl = der[p++], s = der.slice(p, p + sl);
  return { r: bytesToBig(r), s: bytesToBig(s) };
}

/** Verifica ECDSA P-256/SHA-256. pubX, pubY: byte[32]; msg: byte[]; derSig: byte[] */
function verifyP256(pubX, pubY, msg, derSig) {
  var c = p256();
  var x = bytesToBig(pubX), y = bytesToBig(pubY);
  if (!onCurve(x, y)) return false;
  var sig = parseDerSig(derSig);
  if (sig.r <= BI0 || sig.r >= c.n || sig.s <= BI0 || sig.s >= c.n) return false;
  var e = bmod(bytesToBig(sha256(msg)), c.n);
  var w = binv(sig.s, c.n);
  var u1 = bmod(e * w, c.n), u2 = bmod(sig.r * w, c.n);
  var R = jMulAdd(u1, [c.gx, c.gy, BI1], u2, [x, y, BI1]);
  if (R[2] === BI0) return false;
  var zinv = binv(R[2], c.p);
  var xr = bmod(R[0] * zinv * zinv, c.p);
  return bmod(xr, c.n) === sig.r;
}

// ---------- verifiche WebAuthn di alto livello ----------

/** Controlla clientDataJSON e restituisce la challenge decodificata come stringa. */
function checkClientData(clientDataBytes, expectedType, expectedOrigin) {
  var cd = JSON.parse(utf8Decode(clientDataBytes));
  if (cd.type !== expectedType) throw new Error('Tipo operazione non valido');
  if (String(cd.origin).replace(/\/$/, '') !== String(expectedOrigin).replace(/\/$/, '')) {
    throw new Error('Origine non valida: ' + cd.origin);
  }
  return utf8Decode(b64urlDecode(cd.challenge));
}

/**
 * Verifica una registrazione (navigator.credentials.create).
 * Restituisce { challenge, credId (b64url), pubKey "x.y" (b64url) }.
 */
function verifyRegistration(attObjB64, clientDataB64, rpId, origin) {
  var clientData = b64urlDecode(clientDataB64);
  var challenge = checkClientData(clientData, 'webauthn.create', origin);
  var att = cborDecode(b64urlDecode(attObjB64)).value;
  var ad = parseAuthData(att.authData);
  if (!bytesEqual(ad.rpIdHash, sha256(utf8Encode(rpId)))) throw new Error('rpId non valido');
  if (!ad.up) throw new Error('Presenza utente non confermata');
  if (!ad.uv) throw new Error('Serve lo sblocco del telefono (Face ID / impronta / codice)');
  if (!ad.credId || !ad.cose) throw new Error('Credenziale mancante');
  var k = ad.cose;
  if (k['1'] !== 2 || k['3'] !== -7 || k['-1'] !== 1) throw new Error('Tipo di chiave non supportato');
  var xb = k['-2'], yb = k['-3'];
  if (!onCurve(bytesToBig(xb), bytesToBig(yb))) throw new Error('Chiave non valida');
  return { challenge: challenge, credId: b64urlEncode(ad.credId), pubKey: b64urlEncode(xb) + '.' + b64urlEncode(yb) };
}

/**
 * Verifica un'asserzione (navigator.credentials.get).
 * pubKey: "x.y" come salvato in registrazione. Restituisce la challenge come stringa.
 */
function verifyAssertion(pubKey, authDataB64, clientDataB64, sigB64, rpId, origin) {
  var clientData = b64urlDecode(clientDataB64);
  var challenge = checkClientData(clientData, 'webauthn.get', origin);
  var ad = b64urlDecode(authDataB64);
  var parsed = parseAuthData(ad);
  if (!bytesEqual(parsed.rpIdHash, sha256(utf8Encode(rpId)))) throw new Error('rpId non valido');
  if (!parsed.up) throw new Error('Presenza utente non confermata');
  if (!parsed.uv) throw new Error('Serve lo sblocco del telefono (Face ID / impronta / codice)');
  var parts = String(pubKey).split('.');
  var msg = ad.concat(sha256(clientData));
  if (!verifyP256(b64urlDecode(parts[0]), b64urlDecode(parts[1]), msg, b64urlDecode(sigB64))) {
    throw new Error('Firma non valida');
  }
  return challenge;
}

// ---------- token del QR (kiosk) ----------
function kioskToken(secret, counter) {
  var mac = hmacSha256(utf8Encode('k' + counter), utf8Encode(secret));
  return counter + '.' + b64urlEncode(mac.slice(0, 16));
}

function checkKioskToken(token, secret, windowSec, nowMs) {
  var parts = String(token || '').split('.');
  if (parts.length !== 2) return false;
  var ctr = parseInt(parts[0], 10);
  if (!(ctr > 0)) return false;
  var now = Math.floor((nowMs || Date.now()) / 1000 / windowSec);
  if (Math.abs(now - ctr) > 1) return false;
  var expected = kioskToken(secret, ctr);
  return bytesEqual(utf8Encode(expected), utf8Encode(String(token)));
}
/**
 * Riepilogo.gs — calcolo ore, riepilogo live, chiusura mensile, approvazione e PDF.
 * I turni vengono abbinati Entrata→Uscita per dipendente in ordine di tempo,
 * quindi un turno che passa la mezzanotte conta nel giorno dell'entrata.
 */

var GIORNI_SETT = ['D', 'L', 'M', 'M', 'G', 'V', 'S'];
var GIORNI_ESTESI = ['Dom', 'Lun', 'Mar', 'Mer', 'Gio', 'Ven', 'Sab'];
var MESI = ['gennaio', 'febbraio', 'marzo', 'aprile', 'maggio', 'giugno', 'luglio', 'agosto', 'settembre', 'ottobre', 'novembre', 'dicembre'];

// ======================================================================
//  Calcolo (funzioni pure, testabili)
// ======================================================================

function pad2(n) { return (n < 10 ? '0' : '') + n; }

function hm(min) {
  if (!min) return '';
  return Math.floor(min / 60) + ':' + pad2(min % 60);
}

function meseLabel(ym) {
  var p = ym.split('-');
  return MESI[parseInt(p[1], 10) - 1] + ' ' + p[0];
}

/** Converte le righe del foglio Timbrature in timbrature ordinate. Le righe scritte a mano possono avere solo Data + Ora. */
function parsePunchRows(values, emps, tz) {
  var byName = {}, punches = [], errors = [];
  emps.forEach(function (e) { if (e.id) byName[(e.nome + ' ' + e.cognome).trim().toLowerCase()] = e.id; });
  for (var i = 0; i < values.length; i++) {
    var v = values[i], rowNum = i + 2;
    if (!v.join('')) continue;
    var ts = v[1] instanceof Date ? v[1] : null;
    if (!ts) {
      var d = v[2], o = v[3], dStr = null, oStr = null;
      if (d instanceof Date) dStr = Utilities.formatDate(d, tz, 'yyyy-MM-dd');
      else {
        var m = /^\s*(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{2,4})\s*$/.exec(String(d));
        if (m) dStr = (m[3].length === 2 ? '20' + m[3] : m[3]) + '-' + pad2(+m[2]) + '-' + pad2(+m[1]);
      }
      if (o instanceof Date) oStr = Utilities.formatDate(o, tz, 'HH:mm');
      else {
        var mo = /^\s*(\d{1,2})[:.](\d{2})/.exec(String(o));
        if (mo) oStr = pad2(+mo[1]) + ':' + mo[2];
      }
      if (dStr && oStr) ts = Utilities.parseDate(dStr + ' ' + oStr, tz, 'yyyy-MM-dd HH:mm');
    }
    var empId = String(v[4] || '').trim() || byName[String(v[5] || '').trim().toLowerCase()] || '';
    var t = String(v[6] || '').trim().toLowerCase();
    var tipo = t.indexOf('e') === 0 ? 'Entrata' : t.indexOf('u') === 0 ? 'Uscita' : '';
    if (!ts || !empId || !tipo) {
      errors.push({ row: rowNum, testo: 'Riga ' + rowNum + ' del foglio Timbrature non leggibile (servono data/ora, dipendente e tipo)' });
      continue;
    }
    punches.push({ id: v[0], ts: ts, empId: empId, tipo: tipo, fonte: v[7] || '', row: rowNum });
  }
  punches.sort(function (a, b) { return a.ts - b.ts; });
  return { punches: punches, errors: errors };
}

/**
 * Calcola il riepilogo di un mese "yyyy-MM".
 * opts: { tz, maxH, now: Date }
 */
function computeMonth(parsed, emps, ym, opts) {
  var tz = opts.tz, maxMs = opts.maxH * 3600000, now = opts.now || new Date();
  var y = parseInt(ym.substr(0, 4), 10), m = parseInt(ym.substr(5, 2), 10);
  var nDays = new Date(Date.UTC(y, m, 0)).getUTCDate();
  var weekdays = [];
  for (var d = 1; d <= nDays; d++) weekdays.push(new Date(Date.UTC(y, m - 1, d)).getUTCDay());
  // giorno di servizio: prima dell'ora di cambio (es. 05:00) conta ancora il giorno precedente
  var cut = opts.cutoffH || 0;
  var serviceDate = function (dt) {
    var h = parseInt(Utilities.formatDate(dt, tz, 'HH'), 10);
    var d = h < cut ? new Date(dt.getTime() - (cut + 1) * 3600000) : dt;
    return Utilities.formatDate(d, tz, 'yyyy-MM-dd');
  };
  var ymOf = function (dt) { return serviceDate(dt).substr(0, 7); };
  var dayOf = function (dt) { return parseInt(serviceDate(dt).substr(8, 2), 10); };
  var dmy = function (dt) { return Utilities.formatDate(dt, tz, 'dd/MM HH:mm'); };

  var rowsById = {}, order = [];
  function rowFor(id) {
    if (!rowsById[id]) {
      var e = null;
      emps.forEach(function (x) { if (x.id === id) e = x; });
      rowsById[id] = { id: id, nome: e ? (e.nome + ' ' + e.cognome).trim() : id, cognome: e ? e.cognome : '',
        attivo: e ? e.attivo : false, dayMin: new Array(nDays).fill(0), dayShifts: {}, totMin: 0, giorni: 0, anomalie: [], inCorso: false };
      order.push(id);
    }
    return rowsById[id];
  }
  emps.forEach(function (e) { if (e.id && e.attivo) rowFor(e.id); });

  var byEmp = {};
  parsed.punches.forEach(function (p) { (byEmp[p.empId] = byEmp[p.empId] || []).push(p); });

  Object.keys(byEmp).forEach(function (id) {
    var list = byEmp[id], open = null;
    function anomaly(p, testo) { if (ymOf(p.ts) === ym) rowFor(id).anomalie.push({ ts: p.ts, testo: testo + ' (' + dmy(p.ts) + ')' }); }
    list.forEach(function (p) {
      if (p.tipo === 'Entrata') {
        if (open) anomaly(open, 'Uscita mancante dopo l\'entrata');
        open = p;
      } else {
        if (open && p.ts - open.ts <= maxMs) {
          if (ymOf(open.ts) === ym) {
            var r = rowFor(id), di = dayOf(open.ts) - 1;
            var min = Math.round((p.ts - open.ts) / 60000);
            r.dayMin[di] += min;
            (r.dayShifts[di] = r.dayShifts[di] || []).push({ entrata: open.ts, uscita: p.ts, min: min });
          }
          open = null;
        } else {
          if (open) anomaly(open, 'Uscita mancante dopo l\'entrata');
          anomaly(p, 'Entrata mancante prima dell\'uscita');
          open = null;
        }
      }
    });
    if (open) {
      if (now - open.ts > maxMs) anomaly(open, 'Uscita mancante dopo l\'entrata');
      else if (ymOf(open.ts) === ym) rowFor(id).inCorso = true;
    }
  });

  var all = [], totMin = 0, anomalie = [];
  order.forEach(function (id) {
    var r = rowsById[id];
    r.totMin = r.dayMin.reduce(function (a, b) { return a + b; }, 0);
    r.giorni = r.dayMin.filter(function (x) { return x > 0; }).length;
    r.anomalie.sort(function (a, b) { return a.ts - b.ts; });
    totMin += r.totMin;
    r.anomalie.forEach(function (a) { anomalie.push({ nome: r.nome, testo: a.testo }); });
    if (r.attivo || r.totMin > 0 || r.anomalie.length) all.push(r);
  });
  all.sort(function (a, b) { return a.nome.localeCompare(b.nome, 'it'); });
  parsed.errors.forEach(function (e) { anomalie.push({ nome: '—', testo: e.testo }); });
  return { ym: ym, nDays: nDays, weekdays: weekdays, rows: all, totMin: totMin, anomalie: anomalie };
}

// ======================================================================
//  Lettura dati e scrittura fogli
// ======================================================================

function calcolaMese(ym) {
  var cfg = getConfig();
  var emps = readEmployees();
  var tim = sheet(SH.TIM), n = tim.getLastRow() - 1;
  var values = n > 0 ? tim.getRange(2, 1, n, TIM_HEAD.length).getValues() : [];
  var parsed = parsePunchRows(values, emps, TZ);
  return computeMonth(parsed, emps, ym, { tz: TZ, maxH: cfg.maxTurnoOre, cutoffH: cfg.cambioGiorno, now: new Date() });
}

/**
 * Scrive il riepilogo in un foglio.
 * opts: { titolo, sottotitolo, colonnaAnomalie, dettaglio, pdf }
 */
function scriviRiepilogo(s, res, opts) {
  s.clear();
  s.getRange(1, 1, s.getMaxRows(), s.getMaxColumns()).clearDataValidations();
  var fixed = opts.colonnaAnomalie ? ['Dipendente', 'Giorni', 'Ore', 'Ore (dec.)', 'Anomalie'] : ['Dipendente', 'Giorni', 'Ore', 'Ore (dec.)'];
  var nf = fixed.length, nCols = nf + res.nDays;
  if (s.getMaxColumns() < nCols) s.insertColumnsAfter(s.getMaxColumns(), nCols - s.getMaxColumns());

  var data = [];
  var head1 = fixed.slice(), head2 = fixed.map(function () { return ''; });
  for (var d = 1; d <= res.nDays; d++) { head1.push(String(d)); head2.push(GIORNI_SETT[res.weekdays[d - 1]]); }
  data.push(head1, head2);
  res.rows.forEach(function (r) {
    var row = [r.nome + (r.inCorso ? ' •' : ''), r.giorni || '', hm(r.totMin), r.totMin ? Math.round(r.totMin / 60 * 100) / 100 : ''];
    if (opts.colonnaAnomalie) row.push(r.anomalie.length || '');
    r.dayMin.forEach(function (x) { row.push(hm(x)); });
    data.push(row);
  });
  var tot = ['Totale', '', hm(res.totMin), Math.round(res.totMin / 60 * 100) / 100];
  if (opts.colonnaAnomalie) tot.push(res.anomalie.length || '');
  for (var k = 0; k < res.nDays; k++) {
    var dm = 0; res.rows.forEach(function (r) { dm += r.dayMin[k]; });
    tot.push(hm(dm));
  }
  data.push(tot);

  var top = 4;
  s.getRange(1, 1).setValue(opts.titolo).setFontSize(14).setFontWeight('bold');
  s.getRange(2, 1).setValue(opts.sottotitolo || '').setFontColor('#666666');
  var grid = s.getRange(top, 1, data.length, nCols);
  grid.setNumberFormat('@');
  s.getRange(top + 2, 4, data.length - 2, 1).setNumberFormat('0.00');
  grid.setValues(data).setFontSize(9).setVerticalAlignment('middle');
  grid.setBorder(true, true, true, true, true, true, '#d3d1c7', SpreadsheetApp.BorderStyle.SOLID);
  s.getRange(top, 1, 2, nCols).setFontWeight('bold').setBackground('#f1efe8').setHorizontalAlignment('center');
  s.getRange(top + data.length - 1, 1, 1, nCols).setFontWeight('bold').setBackground('#f1efe8');
  s.getRange(top + 2, 2, data.length - 2, nCols - 1).setHorizontalAlignment('center');
  for (var w = 0; w < res.nDays && res.rows.length; w++) {
    if (res.weekdays[w] === 0 || res.weekdays[w] === 6) {
      s.getRange(top + 2, nf + 1 + w, data.length - 3, 1).setBackground('#f7f6f2');
    }
  }
  s.setColumnWidth(1, 150);
  s.setColumnWidth(2, 44); s.setColumnWidth(3, 52); s.setColumnWidth(4, 56);
  if (opts.colonnaAnomalie) s.setColumnWidth(5, 62);
  s.setColumnWidths(nf + 1, res.nDays, opts.pdf ? 34 : 40);
  if (!opts.pdf) s.setFrozenRows(top + 1);
  if (!opts.pdf) s.setFrozenColumns(1);

  var r0 = top + data.length + 2;
  if (opts.colonnaAnomalie || res.anomalie.length) {
    s.getRange(r0, 1).setValue(res.anomalie.length ? 'Anomalie da sistemare (' + res.anomalie.length + ')' : 'Nessuna anomalia')
      .setFontWeight('bold').setFontColor(res.anomalie.length ? '#a32d2d' : '#3b6d11');
    r0++;
    if (res.anomalie.length) {
      s.getRange(r0, 1, res.anomalie.length, 2).setNumberFormat('@')
        .setValues(res.anomalie.map(function (a) { return [a.nome, a.testo]; })).setFontSize(9);
      r0 += res.anomalie.length;
      s.getRange(r0, 1).setValue('Per correggere: aggiungi o modifica righe nel foglio Timbrature (Data, Ora, Dipendente, Tipo; Fonte = "Correzione"), poi ricalcola.')
        .setFontSize(9).setFontColor('#666666');
      r0++;
    }
    r0++;
  }
  if (opts.colonnaAnomalie && !opts.pdf) {
    s.getRange(r0, 1).setValue('• = turno in corso (entrata senza uscita, non ancora conteggiato)').setFontSize(9).setFontColor('#666666');
    r0 += 2;
  }

  if (opts.dettaglio) {
    s.getRange(r0, 1).setValue('Dettaglio turni').setFontSize(12).setFontWeight('bold');
    r0 += 2;
    var y = parseInt(res.ym.substr(0, 4), 10), m = parseInt(res.ym.substr(5, 2), 10);
    res.rows.forEach(function (r) {
      if (!r.totMin) return;
      var block = [[r.nome, hm(r.totMin), 'Turni (entrata – uscita)']];
      for (var di = 0; di < res.nDays; di++) {
        var sh = r.dayShifts[di];
        if (!sh) continue;
        var txt = sh.map(function (t) {
          return Utilities.formatDate(t.entrata, TZ, 'HH:mm') + ' – ' + Utilities.formatDate(t.uscita, TZ, 'HH:mm') +
            (Utilities.formatDate(t.uscita, TZ, 'dd') !== Utilities.formatDate(t.entrata, TZ, 'dd') ? ' (+1)' : '');
        }).join(',   ');
        block.push([GIORNI_ESTESI[res.weekdays[di]] + ' ' + pad2(di + 1) + '/' + pad2(m), hm(r.dayMin[di]), txt]);
      }
      var rg = s.getRange(r0, 1, block.length, 3);
      rg.setNumberFormat('@').setValues(block).setFontSize(9);
      s.getRange(r0, 1, 1, nCols).setBackground('#f1efe8').setFontWeight('bold');
      s.getRange(r0 + 1, 2, block.length - 1, 1).setHorizontalAlignment('center');
      r0 += block.length + 1;
    });
  }
  return s;
}

function aggiornaRiepilogo() {
  var cfg = getConfig();
  var ym = Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
  var res = calcolaMese(ym);
  scriviRiepilogo(sheet(SH.RIEP), res, {
    titolo: 'Presenze ' + cfg.NOME_LOCALE + ' — ' + meseLabel(ym),
    sottotitolo: 'Aggiornato il ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') + ' (si aggiorna ogni ora, oppure dal menu Presenze)',
    colonnaAnomalie: true
  });
}

// ======================================================================
//  Chiusura mensile e approvazione
// ======================================================================

function mesePrecedente() {
  var now = new Date();
  var y = parseInt(Utilities.formatDate(now, TZ, 'yyyy'), 10), m = parseInt(Utilities.formatDate(now, TZ, 'MM'), 10) - 1;
  if (m === 0) { m = 12; y--; }
  return y + '-' + pad2(m);
}

function chiusuraAutomatica() { preparaChiusura(mesePrecedente(), true); }

function menuChiusuraMese() {
  var ui = SpreadsheetApp.getUi();
  var r = ui.prompt('Chiusura mese', 'Quale mese? (formato AAAA-MM)', ui.ButtonSet.OK_CANCEL);
  if (r.getSelectedButton() !== ui.Button.OK) return;
  var ym = (r.getResponseText() || mesePrecedente()).trim();
  if (!/^\d{4}-\d{2}$/.test(ym)) { ui.alert('Formato non valido, usa AAAA-MM (es. 2026-11)'); return; }
  preparaChiusura(ym, false);
  ss().setActiveSheet(sheet(SH.CHIUS));
}

function foglioMese(ym, res) {
  var cfg = getConfig(), name = 'Mese ' + ym;
  var s = ss().getSheetByName(name) || ss().insertSheet(name);
  scriviRiepilogo(s, res, {
    titolo: 'Presenze ' + cfg.NOME_LOCALE + ' — ' + meseLabel(ym),
    sottotitolo: 'Calcolato il ' + Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm') + ' — da approvare nel foglio Chiusure',
    colonnaAnomalie: true, dettaglio: true
  });
  return s;
}

function rigaChiusura(ym) {
  var ch = sheet(SH.CHIUS), vals = ch.getDataRange().getValues();
  for (var i = 1; i < vals.length; i++) {
    var v = vals[i][0] instanceof Date ? Utilities.formatDate(vals[i][0], TZ, 'yyyy-MM') : String(vals[i][0]).trim();
    if (v === ym) return i + 1;
  }
  ch.appendRow([ym]);
  var r = ch.getLastRow();
  ch.getRange(r, 1).setNumberFormat('@').setValue(ym);
  ch.getRange(r, 5).insertCheckboxes();
  return r;
}

function preparaChiusura(ym, notifica) {
  var cfg = getConfig(), res = calcolaMese(ym);
  var s = foglioMese(ym, res);
  var ch = sheet(SH.CHIUS), r = rigaChiusura(ym);
  var gia = ch.getRange(r, 2).getValue() === 'Approvato';
  ch.getRange(r, 3).setValue(hm(res.totMin));
  ch.getRange(r, 4).setValue(res.anomalie.length);
  if (gia) {
    ch.getRange(r, 8).setValue('Ricalcolato il ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm') + ' dopo l\'approvazione: rispunta Approva per un nuovo PDF');
    ch.getRange(r, 5).setValue(false);
    ch.getRange(r, 2).setValue('Da approvare');
  } else {
    ch.getRange(r, 2).setValue(res.anomalie.length ? 'Da correggere' : 'Da approvare');
    ch.getRange(r, 5).setValue(false);
  }
  if (notifica && cfg.EMAIL_ADMIN) {
    var url = ss().getUrl() + '#gid=' + s.getSheetId();
    MailApp.sendEmail(cfg.EMAIL_ADMIN, 'Presenze ' + cfg.NOME_LOCALE + ' – ' + meseLabel(ym) + ' da approvare',
      'Il riepilogo di ' + meseLabel(ym) + ' è pronto.\n\n' +
      'Ore totali: ' + hm(res.totMin) + '\n' +
      'Anomalie: ' + res.anomalie.length + (res.anomalie.length ? ' (vanno sistemate prima di approvare)' : '') + '\n\n' +
      'Controlla qui: ' + url + '\n\n' +
      'Per approvare spunta la casella "Approva" nel foglio Chiusure: viene generato il PDF' +
      (cfg.EMAIL_CONSULENTE ? ' e inviato a ' + cfg.EMAIL_CONSULENTE : '') + '.');
  }
  return res;
}

/** Trigger installabile: spunta "Approva" nel foglio Chiusure */
function onEditApprovazione(e) {
  var s = e.range.getSheet();
  if (s.getName() !== SH.CHIUS || e.range.getColumn() !== 5 || e.range.getRow() < 2) return;
  if (String(e.value).toUpperCase() !== 'TRUE') return;
  var r = e.range.getRow();
  var raw = s.getRange(r, 1).getValue();
  var ym = raw instanceof Date ? Utilities.formatDate(raw, TZ, 'yyyy-MM') : String(raw).trim();
  if (!/^\d{4}-\d{2}$/.test(ym)) { s.getRange(r, 5).setValue(false); return; }
  approvaMese(ym, r);
}

function approvaMese(ym, r) {
  var cfg = getConfig(), ch = sheet(SH.CHIUS);
  safeToast('Ricalcolo ' + meseLabel(ym) + '…', 'Presenze', 10);
  var res = calcolaMese(ym);
  foglioMese(ym, res);
  ch.getRange(r, 3).setValue(hm(res.totMin));
  ch.getRange(r, 4).setValue(res.anomalie.length);
  if (res.anomalie.length) {
    ch.getRange(r, 5).setValue(false);
    ch.getRange(r, 2).setValue('Da correggere');
    ch.getRange(r, 8).setValue('Non approvabile: ' + res.anomalie.length + ' anomalie (vedi foglio "Mese ' + ym + '")');
    safeToast('Ci sono ' + res.anomalie.length + ' anomalie da sistemare prima di approvare.', 'Presenze', 15);
    return;
  }
  var approvatoIl = new Date();
  var file = creaPdf(ym, res, cfg, approvatoIl);
  ch.getRange(r, 2).setValue('Approvato');
  ch.getRange(r, 6).setValue(approvatoIl);
  ch.getRange(r, 7).setValue(file.getUrl());
  var nota = 'PDF salvato in Drive';
  if (cfg.EMAIL_CONSULENTE) {
    MailApp.sendEmail({
      to: cfg.EMAIL_CONSULENTE,
      cc: cfg.EMAIL_ADMIN || '',
      subject: 'Presenze ' + cfg.NOME_LOCALE + ' – ' + meseLabel(ym),
      body: 'Buongiorno,\n\nin allegato il riepilogo presenze di ' + meseLabel(ym) + ' per ' + cfg.NOME_LOCALE + '.\n\nCordiali saluti',
      attachments: [file.getBlob()]
    });
    nota = 'Inviato a ' + cfg.EMAIL_CONSULENTE + ' il ' + Utilities.formatDate(approvatoIl, TZ, 'dd/MM/yyyy HH:mm');
  }
  ch.getRange(r, 8).setValue(nota);
  safeToast('PDF di ' + meseLabel(ym) + ' generato. ' + nota, 'Presenze', 10);
}

function safeToast(msg, title, sec) { try { ss().toast(msg, title, sec); } catch (e) {} }

function creaPdf(ym, res, cfg, approvatoIl) {
  var book = ss(), name = '_PDF_' + ym;
  var old = book.getSheetByName(name);
  if (old) book.deleteSheet(old);
  var s = book.insertSheet(name);
  var dettaglio = String(cfg.PDF_DETTAGLIO || 'SI').toUpperCase() !== 'NO';
  try {
    scriviRiepilogo(s, res, {
      titolo: 'Presenze ' + cfg.NOME_LOCALE + ' — ' + meseLabel(ym),
      sottotitolo: 'Ore lavorate per giorno (h:mm). Approvato il ' + Utilities.formatDate(approvatoIl, TZ, 'dd/MM/yyyy HH:mm') +
        '. Ogni turno conta nel giorno di entrata; fino alle ' + pad2(cfg.cambioGiorno) + ':00 di notte vale ancora il giorno precedente.',
      dettaglio: dettaglio, pdf: true
    });
    SpreadsheetApp.flush();
    var url = 'https://docs.google.com/spreadsheets/d/' + book.getId() + '/export?format=pdf&gid=' + s.getSheetId() +
      '&size=A4&portrait=false&fitw=true&sheetnames=false&printtitle=false&pagenum=CENTER&gridlines=false&fzr=false' +
      '&top_margin=0.5&bottom_margin=0.5&left_margin=0.4&right_margin=0.4';
    var resp = UrlFetchApp.fetch(url, { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
    if (resp.getResponseCode() !== 200) throw new Error('Esportazione PDF fallita (' + resp.getResponseCode() + ')');
    var blob = resp.getBlob().setName('Presenze ' + cfg.NOME_LOCALE + ' ' + ym + '.pdf');
    var folder = DriveApp.getFolderById(cfg.CARTELLA_PDF_ID);
    var prev = folder.getFilesByName(blob.getName());
    while (prev.hasNext()) prev.next().setTrashed(true);
    return folder.createFile(blob);
  } finally {
    book.deleteSheet(s);
  }
}
