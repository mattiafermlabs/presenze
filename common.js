// Funzioni condivise tra telefono e iPad
(function () {
  var C = window.PRESENZE;

  function b64u(buf) {
    var bytes = new Uint8Array(buf), s = '';
    for (var i = 0; i < bytes.length; i++) s += String.fromCharCode(bytes[i]);
    return btoa(s).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
  }
  function utf8(s) { return new TextEncoder().encode(s); }
  function nonce() { var a = new Uint8Array(16); crypto.getRandomValues(a); return b64u(a); }

  async function api(action, data) {
    if (!C.API_URL || C.API_URL.indexOf('http') !== 0) throw new Error('App non ancora configurata (manca API_URL in config.js)');
    var body = Object.assign({ action: action }, data || {});
    var res;
    try {
      res = await fetch(C.API_URL, { method: 'POST', body: JSON.stringify(body), redirect: 'follow' });
    } catch (e) {
      throw new Error('Nessuna connessione. Controlla internet e riprova.');
    }
    var json;
    try { json = await res.json(); } catch (e) { throw new Error('Risposta non valida dal server'); }
    if (!json.ok) { var err = new Error(json.error || 'Errore'); err.data = json; throw err; }
    return json;
  }

  function passkeyError(e) {
    if (!e) return 'Errore sconosciuto';
    if (e.name === 'NotAllowedError') return 'Operazione annullata o scaduta. Riprova.';
    if (e.name === 'InvalidStateError') return 'Questo telefono è già attivato.';
    if (e.name === 'SecurityError') return 'Pagina non sicura: apri il link originale.';
    if (e.name === 'NotSupportedError') return 'Questo telefono non supporta le passkey. Aggiorna il sistema o chiedi al responsabile.';
    return e.message || String(e);
  }

  /** Chiede la passkey (Face ID / impronta) e firma la challenge. */
  async function signWithPasskey(challengeStr) {
    var cred = await navigator.credentials.get({
      publicKey: {
        challenge: utf8(challengeStr),
        rpId: location.hostname,
        userVerification: 'required',
        timeout: 60000
      }
    });
    return {
      credId: b64u(cred.rawId),
      authData: b64u(cred.response.authenticatorData),
      clientData: b64u(cred.response.clientDataJSON),
      sig: b64u(cred.response.signature)
    };
  }

  async function createPasskey(challengeStr, info) {
    var cred = await navigator.credentials.create({
      publicKey: {
        challenge: utf8(challengeStr),
        rp: { id: location.hostname, name: info.rpName || C.NOME_LOCALE },
        user: { id: utf8(info.userId), name: (info.nome + ' ' + (info.cognome || '')).trim(), displayName: (info.nome + ' ' + (info.cognome || '')).trim() },
        pubKeyCredParams: [{ type: 'public-key', alg: -7 }],
        authenticatorSelection: { residentKey: 'required', requireResidentKey: true, userVerification: 'required' },
        attestation: 'none',
        timeout: 120000
      }
    });
    return { att: b64u(cred.response.attestationObject), clientData: b64u(cred.response.clientDataJSON) };
  }

  function hashParams() {
    var out = {}, h = location.hash.replace(/^#/, '');
    h.split('&').forEach(function (kv) { var p = kv.split('='); if (p[0]) out[p[0]] = decodeURIComponent(p[1] || ''); });
    return out;
  }

  function qrCanvas(canvas, text, sizePx, dark, light) {
    canvas.dataset.text = text;
    var qr = qrcode(0, 'M');
    qr.addData(text);
    qr.make();
    var n = qr.getModuleCount(), quiet = 2, cells = n + quiet * 2;
    var ratio = window.devicePixelRatio || 1;
    var cell = Math.floor((sizePx * ratio) / cells);
    canvas.width = canvas.height = cell * cells;
    canvas.style.width = canvas.style.height = (cell * cells / ratio) + 'px';
    var ctx = canvas.getContext('2d');
    ctx.fillStyle = light || '#fff';
    ctx.fillRect(0, 0, canvas.width, canvas.height);
    ctx.fillStyle = dark || '#000';
    for (var r = 0; r < n; r++) for (var c = 0; c < n; c++) {
      if (qr.isDark(r, c)) ctx.fillRect((c + quiet) * cell, (r + quiet) * cell, cell, cell);
    }
  }

  window.P = { api: api, b64u: b64u, utf8: utf8, nonce: nonce, signWithPasskey: signWithPasskey,
    createPasskey: createPasskey, passkeyError: passkeyError, hashParams: hashParams, qrCanvas: qrCanvas };
})();
