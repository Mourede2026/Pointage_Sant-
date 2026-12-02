/**
 * POINTAGE SANTÉ — Backend Google Apps Script
 * Déploiement : Web app, exécuter en tant que "Moi", accès "Tout le monde".
 * Propriétés du script requises : ADMIN_PHONE, ADMIN_PASSWORD (voir README).
 */
const SHEET_ID = '1g5oXpZdWv64DptDHBRdx6ZTrDlEZW5p9wTW7XqY0MPc';
const TZ = 'Africa/Porto-Novo';
const MAX_ACC = 60; // précision GPS maximale acceptée (mètres)
const SCHEMA = {
  Structures: ['id', 'type', 'name', 'start', 'end', 'owner'],
  Zones: ['id', 'structureId', 'name', 'lat', 'lng', 'rad', 'poly', 'tol', 'by', 'at'],
  Admins: ['phone', 'name', 'structureId', 'salt', 'hash', 'role'], // role : '' (admin de structure) ou 'gestionnaire'
  Agents: ['id', 'nom', 'pre', 'structureId', 'service', 'tel', 'salt', 'hash', 'sigUrl', 'fpUrl', 'created', 'qualif', 'npi', 'credId', 'pubKey', 'rpId', 'counter'],
  Declarations: ['id', 'agentId', 'name', 'structureId', 'type', 'start', 'end', 'motif', 'created'],
  Records: ['ref', 'ts', 'agentId', 'name', 'phone', 'structureId', 'structure', 'service', 'type', 'lat', 'lng', 'acc', 'place', 'inZone', 'late', 'fpUrl', 'status']
};
const TYPES = ['Centre de santé', 'Hôpital', 'Bureau de zone', 'Direction Départementale de la Santé'];

/* ============ INSTALLATION : exécuter setup() une seule fois ============ */
function setup() {
  const book = SpreadsheetApp.openById(SHEET_ID);
  Object.keys(SCHEMA).forEach(n => {
    const s = book.getSheetByName(n) || book.insertSheet(n), h = SCHEMA[n];
    s.getRange(1, 1, s.getMaxRows(), h.length).setNumberFormat('@'); // tout en texte
    s.getRange(1, 1, 1, h.length).setValues([h]).setFontWeight('bold');
    s.setFrozenRows(1);
  });
  const p = PropertiesService.getScriptProperties();
  if (!p.getProperty('SECRET')) p.setProperty('SECRET', Utilities.getUuid() + Utilities.getUuid());
  if (!p.getProperty('FOLDER_ID')) p.setProperty('FOLDER_ID', DriveApp.createFolder('PointageSante').getId());
  Logger.log('Installation terminée. Ajoutez ADMIN_PHONE et ADMIN_PASSWORD dans les propriétés du script.');
}

/* ============ Utilitaires ============ */
const localDay = ts => new Date(new Date(ts).getTime() + 3600e3).toISOString().slice(0, 10); // Bénin = UTC+1, sans changement d'heure
const prop = k => PropertiesService.getScriptProperties().getProperty(k);
const book = () => SpreadsheetApp.openById(SHEET_ID);
const digits = x => String(x || '').replace(/\D/g, '');
function rows(n) {
  const v = book().getSheetByName(n).getDataRange().getValues(), h = v.shift();
  return v.filter(r => r[0] !== '').map(r => Object.fromEntries(h.map((k, i) => [k, String(r[i])])));
}
function add(n, o) { const h = SCHEMA[n]; book().getSheetByName(n).appendRow(h.map(k => o[k] === undefined ? '' : String(o[k]))); }
function patch(n, key, val, o) {
  const s = book().getSheetByName(n), v = s.getDataRange().getValues(), h = v[0], c = h.indexOf(key);
  for (let i = 1; i < v.length; i++) if (String(v[i][c]) === String(val)) { Object.keys(o).forEach(k => s.getRange(i + 1, h.indexOf(k) + 1).setValue(String(o[k]))); return true; }
  return false;
}
function del(n, key, val) {
  const s = book().getSheetByName(n), v = s.getDataRange().getValues(), c = v[0].indexOf(key);
  for (let i = v.length - 1; i >= 1; i--) if (String(v[i][c]) === String(val)) s.deleteRow(i + 1);
}
const hashPw = (salt, pw) => Utilities.base64Encode(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + pw));
const newId = () => Utilities.getUuid().slice(0, 8).toUpperCase();
function sign(p) {
  const b = Utilities.base64EncodeWebSafe(JSON.stringify(p));
  return b + '.' + Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(b, prop('SECRET')));
}
function verify(t) {
  const [b, s] = String(t || '').split('.');
  if (!b || !s || s !== Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(b, prop('SECRET')))) throw new Error('Session invalide');
  const p = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(b)).getDataAsString());
  if (p.exp < Date.now()) throw new Error('Session expirée, reconnectez-vous');
  return p;
}
const tok = (role, id, extra) => sign(Object.assign({ role, id, exp: Date.now() + 12 * 3600e3 }, extra || {}));
function saveImg(dataUrl, name) {
  if (!dataUrl) return '';
  const m = /^data:(.+?);base64,(.+)$/.exec(dataUrl);
  if (!m) return '';
  const f = DriveApp.getFolderById(prop('FOLDER_ID')).createFile(Utilities.newBlob(Utilities.base64Decode(m[2]), m[1], name));
  f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return 'https://lh3.googleusercontent.com/d/' + f.getId();
}
function inPoly(lat, lng, poly) {
  let c = false;
  for (let i = 0, j = poly.length - 1; i < poly.length; j = i++) {
    const yi = poly[i][0], xi = poly[i][1], yj = poly[j][0], xj = poly[j][1];
    if (((yi > lat) !== (yj > lat)) && (lng < (xj - xi) * (lat - yi) / (yj - yi) + xi)) c = !c;
  }
  return c;
}
function distSeg(lat, lng, a, b) {
  const k = Math.cos(lat * Math.PI / 180), m = 111320;
  const px = (lng - a[1]) * k * m, py = (lat - a[0]) * m, bx = (b[1] - a[1]) * k * m, by = (b[0] - a[0]) * m, l = bx * bx + by * by;
  const t = l ? Math.max(0, Math.min(1, (px * bx + py * by) / l)) : 0;
  return Math.hypot(px - t * bx, py - t * by);
}
// Distance (m) entre le point et la zone : 0 si à l'intérieur
function zoneDist(z, lat, lng) {
  if (z.poly) {
    const poly = JSON.parse(z.poly);
    if (inPoly(lat, lng, poly)) return 0;
    let m = 1e12; for (let i = 0; i < poly.length; i++) m = Math.min(m, distSeg(lat, lng, poly[i], poly[(i + 1) % poly.length]));
    return m;
  }
  return Math.max(0, dist(lat, lng, +z.lat, +z.lng) - (+z.rad || 150));
}
function dist(a, b, c, d) {
  const r = x => x * Math.PI / 180, h = Math.sin(r(c - a) / 2) ** 2 + Math.cos(r(a)) * Math.cos(r(c)) * Math.sin(r(d - b) / 2) ** 2;
  return 12742000 * Math.asin(Math.sqrt(h));
}

/* ============ Biométrie (WebAuthn : empreinte du téléphone) ============
 * Le serveur ne reçoit JAMAIS l'image ni le gabarit de l'empreinte : le téléphone vérifie le doigt
 * et signe un défi ; le serveur contrôle la signature (ECDSA P-256) avec la clé publique enregistrée.
 * Propriétés facultatives du script : RP_ID (ex. moncompte.github.io), ALLOWED_ORIGIN (ex. https://moncompte.github.io). */
const NPI_LEN = 10; // longueur d'un NPI (chiffres)
const bytesU = a => Array.from(a, x => (x + 256) % 256);
const toSigned = a => a.map(x => x > 127 ? x - 256 : x);
const b64 = s => bytesU(Utilities.base64Decode(String(s || '')));
function b64u(s) { s = String(s || '').replace(/-/g, '+').replace(/_/g, '/'); while (s.length % 4) s += '='; return bytesU(Utilities.base64Decode(s)); }
const utf8 = a => Utilities.newBlob(toSigned(a)).getDataAsString();
const sha = a => bytesU(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, toSigned(a)));
const big = a => BigInt('0x' + (a.map(x => ('0' + x.toString(16)).slice(-2)).join('') || '0'));
const EC = {
  p: BigInt('0xffffffff00000001000000000000000000000000ffffffffffffffffffffffff'),
  b: BigInt('0x5ac635d8aa3a93e7b3ebbd55769886bc651d06b0cc53b0f63bce3c3e27d2604b'),
  n: BigInt('0xffffffff00000000ffffffffffffffffbce6faada7179e84f3b9cac2fc632551'),
  G: [BigInt('0x6b17d1f2e12c4247f8bce6e563a440f277037d812deb33a0f4a13945d898c296'), BigInt('0x4fe342e2fe1a7f9b8ee7eb4a7c0f9e162bce33576b315ececbb6406837bf51f5')]
};
const B0 = BigInt(0), B1 = BigInt(1), B2 = BigInt(2), B3 = BigInt(3);
const emod = (a, m) => ((a % m) + m) % m;
function einv(a, m) { let r0 = emod(a, m), r1 = m, s0 = B1, s1 = B0; while (r1) { const q = r0 / r1; [r0, r1] = [r1, r0 - q * r1]; [s0, s1] = [s1, s0 - q * s1]; } return emod(s0, m); }
function pAdd(P, Q) {
  if (!P) return Q; if (!Q) return P; const p = EC.p; let l;
  if (P[0] === Q[0]) { if (emod(P[1] + Q[1], p) === B0) return null; l = emod((B3 * P[0] * P[0] - B3) * einv(B2 * P[1], p), p); }
  else l = emod((Q[1] - P[1]) * einv(Q[0] - P[0], p), p);
  const x = emod(l * l - P[0] - Q[0], p); return [x, emod(l * (P[0] - x) - P[1], p)];
}
function pMul(k, P) { let R = null; while (k > B0) { if (k & B1) R = pAdd(R, P); P = pAdd(P, P); k >>= B1; } return R; }
const onCurve = Q => emod(Q[1] * Q[1] - Q[0] * Q[0] * Q[0] + B3 * Q[0] - EC.b, EC.p) === B0;
function derSig(a) {
  if (a[0] !== 0x30) throw new Error('Signature invalide');
  let i = (a[1] & 0x80) ? 2 + (a[1] & 0x7f) : 2;
  if (a[i] !== 2) throw new Error('Signature invalide'); const rl = a[i + 1], r = a.slice(i + 2, i + 2 + rl); i += 2 + rl;
  if (a[i] !== 2) throw new Error('Signature invalide'); const sl = a[i + 1], s = a.slice(i + 2, i + 2 + sl);
  return [big(r), big(s)];
}
function ecVerify(pub, msg, sigDer) {
  if (pub.length !== 65 || pub[0] !== 4) return false;
  const Q = [big(pub.slice(1, 33)), big(pub.slice(33))]; if (!onCurve(Q)) return false;
  const [r, s] = derSig(sigDer); if (r <= B0 || r >= EC.n || s <= B0 || s >= EC.n) return false;
  const z = big(sha(msg)), w = einv(s, EC.n), X = pAdd(pMul(emod(z * w, EC.n), EC.G), pMul(emod(r * w, EC.n), Q));
  return !!X && emod(X[0], EC.n) === r;
}
const chal = (purpose, id) => sign({ role: 'chal', purpose, id: String(id), n: newId() + newId(), exp: Date.now() + 120000 });
function checkClient(clientB64, kind, id, rpId) {
  let cd, t;
  try { cd = JSON.parse(utf8(b64(clientB64))); t = verify(utf8(b64u(cd.challenge))); } catch (e) { throw new Error('Vérification d’empreinte expirée ou invalide, réessayez.'); }
  if (cd.type !== (kind === 'create' ? 'webauthn.create' : 'webauthn.get') || t.role !== 'chal' || t.purpose !== kind || String(t.id) !== String(id)) throw new Error('Vérification d’empreinte invalide.');
  const ao = prop('ALLOWED_ORIGIN'); if ((ao && cd.origin !== ao) || cd.origin !== 'https://' + rpId) throw new Error('Origine non autorisée pour la vérification d’empreinte.');
  const cache = CacheService.getScriptCache(); if (cache.get('n' + t.n)) throw new Error('Vérification déjà utilisée, réessayez.'); cache.put('n' + t.n, '1', 600);
}
function checkAuth(authB64, rpId) {
  const a = b64(authB64); if (a.length < 37) throw new Error('Données d’empreinte invalides');
  if (sha(bytesU(Utilities.newBlob(rpId).getBytes())).join() !== a.slice(0, 32).join()) throw new Error('Site non autorisé pour l’empreinte');
  if (!(a[32] & 1) || !(a[32] & 4)) throw new Error('Empreinte non vérifiée par le téléphone. Pointage refusé.');
  return a;
}
function bioRegister(b, id) {
  const rpId = String(b.rpId || '').toLowerCase(); if (!rpId) throw new Error('Données d’empreinte manquantes');
  if (prop('RP_ID') && rpId !== prop('RP_ID')) throw new Error('Site non autorisé pour l’empreinte');
  checkClient(b.clientData, 'create', id, rpId);
  const a = checkAuth(b.authData, rpId);
  if (!(a[32] & 0x40) || a.length < 55) throw new Error('Données d’enrôlement invalides');
  const L = a[53] * 256 + a[54];
  if (a.slice(55, 55 + L).join() !== b64(b.credId).join()) throw new Error('Données d’enrôlement incohérentes');
  const spki = b64(b.pubKey), pt = spki.slice(-65);
  if (spki.length < 65 || pt[0] !== 4 || !onCurve([big(pt.slice(1, 33)), big(pt.slice(33))])) throw new Error('Clé d’empreinte non prise en charge (ES256 requis)');
  return { credId: String(b.credId), pubKey: Utilities.base64Encode(toSigned(pt)), rpId, counter: ((a[33] * 256 + a[34]) * 256 + a[35]) * 256 + a[36] };
}
function bioAssert(a, b, cid) { // le défi de pointage n'est lié à aucun compte : l'empreinte identifie l'agent (clé découvrable)
  if (!a.credId || !a.pubKey) throw new Error('Empreinte non activée : activez d’abord l’empreinte de ce téléphone.');
  if (String(b.credId) !== String(a.credId)) throw new Error('Empreinte non reconnue. Pointage refusé.');
  checkClient(b.clientData, 'get', cid || '*', a.rpId);
  const au = checkAuth(b.authData, a.rpId), cnt = ((au[33] * 256 + au[34]) * 256 + au[35]) * 256 + au[36], prev = +a.counter || 0;
  if ((cnt || prev) && cnt <= prev) throw new Error('Empreinte rejetée (compteur invalide).');
  if (!ecVerify(b64(a.pubKey), au.concat(sha(b64(b.clientData))), b64(b.sig))) throw new Error('Empreinte non reconnue. Pointage refusé.');
  if (cnt) patch('Agents', 'id', a.id, { counter: cnt });
}
const npiOk = n => new RegExp('^\\d{' + NPI_LEN + '}$').test(n);
// Périmètre d'un compte administrateur : retourne un prédicat sur l'id d'une structure
function scope(s) {
  if (s.role === 'platform') return () => true;
  if (s.role === 'manager') { const ids = rows('Structures').filter(x => digits(x.owner) === digits(s.id)).map(x => x.id); return id => ids.includes(String(id)); }
  if (s.role === 'structure') return id => String(id) === String(s.structureId);
  throw new Error('Accès refusé');
}

/* ============ Point d'entrée ============ */
function doGet() { return out({ ok: true, service: 'Pointage Santé' }); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    const b = JSON.parse(e.postData.contents), fn = ACTIONS[b.action];
    if (!fn) throw new Error('Action inconnue');
    return out({ ok: true, data: fn(b) });
  } catch (err) { return out({ ok: false, error: String(err.message || err) }); }
  finally { try { lock.releaseLock(); } catch (x) {} }
}

/* ============ Actions ============ */
const ACTIONS = {
  structures() {
    const z = rows('Zones');
    return rows('Structures').map(s => ({ id: s.id, type: s.type, name: s.name, zones: z.filter(x => x.structureId === s.id).length }));
  },
  regChallenge(b) {
    const npi = digits(b.npi);
    if (!npiOk(npi)) throw new Error('NPI invalide (' + NPI_LEN + ' chiffres)');
    if (rows('Agents').some(a => digits(a.npi) === npi)) throw new Error('Ce NPI est déjà enregistré');
    return { chal: chal('create', npi) };
  },
  register(b) {
    const tel = digits(b.tel), npi = digits(b.npi);
    if (!npiOk(npi)) throw new Error('NPI invalide (' + NPI_LEN + ' chiffres)');
    if (!b.nom || !b.pre || !String(b.qualif || '').trim() || !b.structureId) throw new Error('Champs incomplets');
    if (!b.sig) throw new Error('La signature est obligatoire');
    if (tel && rows('Agents').some(a => digits(a.tel) === tel)) throw new Error('Ce numéro est déjà enregistré');
    if (rows('Agents').some(a => digits(a.npi) === npi)) throw new Error('Ce NPI est déjà enregistré');
    const st = rows('Structures').find(s => s.id === b.structureId);
    if (!st) throw new Error('Structure inconnue');
    const bio = bioRegister(b, npi); // l'empreinte est obligatoire dès l'inscription
    const id = newId();
    add('Agents', { id, nom: b.nom.trim(), pre: b.pre.trim(), structureId: st.id, service: st.type === 'Hôpital' ? (b.service || '') : '', tel, salt: '', hash: '',
      sigUrl: saveImg(b.sig, 'sig-' + id + '.png'), fpUrl: '', created: new Date().toISOString(), qualif: String(b.qualif).trim().slice(0, 80), npi, credId: bio.credId, pubKey: bio.pubKey, rpId: bio.rpId, counter: bio.counter });
    return { token: tok('agent', id) };
  },
  // Pour les agents inscrits avant l'ajout de l'empreinte : défi puis activation
  bioChallenge(b) {
    const s = verify(b.token); if (s.role !== 'agent') throw new Error('Accès refusé');
    const a = rows('Agents').find(x => x.id === s.id); if (!a) throw new Error('Agent introuvable');
    if (b.purpose === 'create') { if (a.credId) throw new Error('Empreinte déjà activée. Demandez à votre administrateur de la réinitialiser.'); return { chal: chal('create', a.id), userId: a.id }; }
    throw new Error('Action non disponible');
  },
  // Connexion et pointage par empreinte seule (sans téléphone ni PIN)
  // Test d'empreinte : identifie l'agent sans rien enregistrer dans Records
  testBio(b) {
    const a = rows('Agents').find(x => x.credId && x.credId === String(b.credId));
    if (!a) throw new Error('Empreinte non reconnue : aucun agent enregistré avec cette empreinte.');
    bioAssert(a, b); return { name: a.pre + ' ' + a.nom, npi: a.npi || '' };
  },
  kioskChallenge() { return { chal: chal('get', '*') }; },
  loginBio(b) {
    const a = rows('Agents').find(x => x.credId && x.credId === String(b.credId));
    if (!a) throw new Error('Empreinte non reconnue : aucun agent enregistré avec cette empreinte.');
    bioAssert(a, b); return { token: tok('agent', a.id) };
  },
  enrollBio(b) {
    const s = verify(b.token); if (s.role !== 'agent') throw new Error('Accès refusé');
    const a = rows('Agents').find(x => x.id === s.id); if (!a) throw new Error('Agent introuvable');
    if (a.credId) throw new Error('Empreinte déjà activée.');
    const npi = digits(a.npi || b.npi);
    if (!npiOk(npi)) throw new Error('NPI invalide (' + NPI_LEN + ' chiffres)');
    if (rows('Agents').some(x => x.id !== a.id && digits(x.npi) === npi)) throw new Error('Ce NPI est déjà enregistré');
    const bio = bioRegister(b, a.id);
    patch('Agents', 'id', a.id, { npi, credId: bio.credId, pubKey: bio.pubKey, rpId: bio.rpId, counter: bio.counter }); return 1;
  },
  resetBio(b) {
    const s = verify(b.token), ok = scope(s), a = rows('Agents').find(x => x.id === b.agentId);
    if (!a || !ok(a.structureId)) throw new Error('Accès refusé');
    patch('Agents', 'id', a.id, { credId: '', pubKey: '', rpId: '', counter: '' }); return 1;
  },
  login(b) {
    const a = rows('Agents').find(x => digits(x.tel) === digits(b.tel));
    if (!a || !a.hash || a.hash !== hashPw(a.salt, b.pin || '')) throw new Error('Numéro ou code PIN incorrect');
    if (a.credId) throw new Error('Votre empreinte est activée : connectez-vous avec votre empreinte.');
    return { token: tok('agent', a.id) };
  },
  adminLogin(b) {
    const tel = digits(b.tel);
    const AP = String(prop('ADMIN_PASSWORD') || '').trim();
    if (tel && tel === digits(prop('ADMIN_PHONE')) && AP && String(b.password || '').trim() === AP) return { token: tok('platform', tel) };
    const a = rows('Admins').find(x => digits(x.phone) === tel);
    if (!a || a.hash !== hashPw(a.salt, b.password || '')) throw new Error('Identifiants incorrects');
    if (a.role === 'gestionnaire') return { token: tok('manager', tel) };
    return { token: tok('structure', tel, { structureId: a.structureId }) };
  },
  me(b) {
    const s = verify(b.token); if (s.role !== 'agent') throw new Error('Accès refusé');
    const a = rows('Agents').find(x => x.id === s.id); if (!a) throw new Error('Agent introuvable');
    const st = rows('Structures').find(x => x.id === a.structureId) || {};
    return { id: a.id, nom: a.nom, pre: a.pre, service: a.service, structure: st.type + ' — ' + st.name, npi: a.npi || '', bio: !!(a.credId && a.pubKey) };
  },
  myMonth(b) {
    const s = verify(b.token); if (s.role !== 'agent') throw new Error('Accès refusé');
    const m = /^\d{4}-\d{2}$/.test(b.month || '') ? b.month : Utilities.formatDate(new Date(), TZ, 'yyyy-MM');
    const a = rows('Agents').find(x => x.id === s.id), st = rows('Structures').find(x => x.id === a.structureId) || {};
    const recs = rows('Records').filter(r => r.agentId === a.id && r.status !== 'refusé').map(r => {
      const d = new Date(r.ts);
      return { day: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), time: Utilities.formatDate(d, TZ, 'HH:mm'), type: r.type, late: r.late, inZone: r.inZone, place: r.place };
    }).filter(r => r.day.slice(0, 7) === m).sort((x, y) => (x.day + x.time).localeCompare(y.day + y.time));
    const dec = rows('Declarations').filter(d => d.agentId === a.id && d.start <= m + '-31' && d.end >= m + '-01').sort((x, y) => y.created.localeCompare(x.created));
    return { decl: dec, month: m, today: Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd'), start: st.start || '08:00', end: st.end || '17:00', records: recs };
  },
  punch(b) {
    if (!b.credId) throw new Error('Posez votre doigt sur le capteur pour pointer.');
    const a = rows('Agents').find(x => x.credId && x.credId === String(b.credId));
    if (!a) throw new Error('Empreinte non reconnue : aucun agent enregistré avec cette empreinte.');
    if (b.token) { const s = verify(b.token); if (s.role !== 'agent' || s.id !== a.id) throw new Error('Cette empreinte n’est pas celle du compte connecté.'); }
    const st = rows('Structures').find(x => x.id === a.structureId);
    const lat = +b.lat, lng = +b.lng, acc = Math.round(+b.acc || 0);
    if (!isFinite(lat) || !isFinite(lng)) throw new Error('Position GPS obligatoire');
    if (b.type !== 'arrivee' && b.type !== 'depart') throw new Error('Type invalide');
    if (acc > MAX_ACC) throw new Error('Signal GPS trop imprécis (± ' + acc + ' m). Sortez à l’air libre, attendez quelques secondes et réessayez.');
    bioAssert(a, b); // empreinte vérifiée par le téléphone et contrôlée par le serveur avant tout enregistrement
    const zones = rows('Zones').filter(z => z.structureId === st.id);
    if (!zones.length) throw new Error('Aucune zone de travail n’est définie pour votre structure. Contactez l’administrateur.');
    let best = 1e12, hit = null;
    zones.forEach(z => { const d = zoneDist(z, lat, lng); best = Math.min(best, d); if (!hit && d <= (z.tol === '' ? 20 : +z.tol)) hit = z; });
    let addr = '';
    try { addr = Maps.newGeocoder().setLanguage('fr').reverseGeocode(lat, lng).results[0].formatted_address; } catch (e) { addr = lat.toFixed(5) + ', ' + lng.toFixed(5); }
    const now = new Date(), hm = Utilities.formatDate(now, TZ, 'HH:mm'), ref = Utilities.formatDate(now, TZ, 'yyyyMMdd') + '-' + newId().slice(0, 5);
    const rec = { ref, ts: now.toISOString(), agentId: a.id, name: a.pre + ' ' + a.nom, phone: a.tel, structureId: st.id, structure: st.type + ' — ' + st.name, service: a.service,
      type: b.type, lat, lng, acc, place: hit ? hit.name + ' (' + addr + ')' : 'HORS ZONE à ' + Math.round(best) + ' m — ' + addr, inZone: hit ? 'oui' : 'non',
      late: hit && b.type === 'arrivee' && hm > (st.start || '08:00') ? 'oui' : 'non', fpUrl: '', status: hit ? 'valide' : 'refusé' };
    add('Records', rec);
    if (!hit) throw new Error('Pointage refusé : vous êtes hors de la zone de travail (à environ ' + Math.round(best) + ' m). La tentative a été enregistrée.');
    return rec;
  },
  adminData(b) {
    const s = verify(b.token), ok0 = scope(s), ok = x => ok0(x.structureId), dt = /^\d{4}-\d{2}-\d{2}$/,
      from = dt.test(b.from || '') ? b.from : '', to = dt.test(b.to || '') ? b.to : '',
      safe = a => ({ id: a.id, nom: a.nom, pre: a.pre, qualif: a.qualif, structureId: a.structureId, service: a.service, tel: a.tel, npi: a.npi || '', bio: !!(a.credId && a.pubKey), sigUrl: a.sigUrl, created: a.created });
    let recs = rows('Records').filter(ok);
    if (from && to) recs = recs.filter(r => { const d = localDay(r.ts); return d >= from && d <= to; });
    recs.sort((x, y) => y.ts.localeCompare(x.ts));
    const admins = s.role === 'platform' ? rows('Admins') : s.role === 'manager' ? rows('Admins').filter(a => a.role !== 'gestionnaire' && ok0(a.structureId)) : [];
    return { role: s.role, structures: rows('Structures').filter(x => ok0(x.id)), zones: rows('Zones').filter(ok), agents: rows('Agents').filter(ok).map(safe),
      records: recs.slice(0, 5000), declarations: rows('Declarations').filter(ok).filter(d => !from || !to || (d.start <= to && d.end >= from)).sort((x, y) => y.created.localeCompare(x.created)),
      admins: admins.map(a => ({ phone: a.phone, name: a.name, structureId: a.structureId, role: a.role || '' })) };
  },
  declare(b) {
    const s = verify(b.token); if (s.role !== 'agent') throw new Error('Accès refusé');
    const a = rows('Agents').find(x => x.id === s.id), dt = /^\d{4}-\d{2}-\d{2}$/;
    if (!['mission', 'permission', 'absence', 'conge'].includes(b.type)) throw new Error('Type invalide');
    if (!dt.test(b.start || '') || !dt.test(b.end || '') || b.end < b.start) throw new Error('Dates invalides');
    if ((new Date(b.end) - new Date(b.start)) / 864e5 > 365) throw new Error('Période trop longue (365 jours maximum)');
    add('Declarations', { id: 'D' + newId(), agentId: a.id, name: a.pre + ' ' + a.nom, structureId: a.structureId, type: b.type, start: b.start, end: b.end, motif: String(b.motif || '').trim().slice(0, 200), created: new Date().toISOString() });
    return 1;
  },
  cancelDeclaration(b) {
    const s = verify(b.token), d = rows('Declarations').find(x => x.id === b.id);
    if (!d) throw new Error('Déclaration introuvable');
    if (!((s.role === 'agent' && d.agentId === s.id) || (s.role !== 'agent' && scope(s)(d.structureId)))) throw new Error('Accès refusé');
    del('Declarations', 'id', b.id); return 1;
  },
  setQualif(b) {
    const s = verify(b.token), ok = scope(s);
    const a = rows('Agents').find(x => x.id === b.agentId);
    if (!a || !ok(a.structureId)) throw new Error('Accès refusé');
    patch('Agents', 'id', a.id, { qualif: String(b.qualif || '').trim().slice(0, 80) }); return 1;
  },
  // Signatures (images) des agents, pour l'export du registre
  signatures(b) {
    const s = verify(b.token), ok = scope(s);
    const ids = (b.ids || []).slice(0, 300), out = {};
    rows('Agents').filter(a => ids.includes(a.id) && ok(a.structureId)).forEach(a => {
      const m = /\/d\/([\w-]+)/.exec(a.sigUrl || ''); if (!m) return;
      try { const bl = DriveApp.getFileById(m[1]).getBlob(); out[a.id] = 'data:' + bl.getContentType() + ';base64,' + Utilities.base64Encode(bl.getBytes()); } catch (x) {}
    });
    return out;
  },
  saveStructure(b) { // plateforme ou gestionnaire de compte (la structure lui appartient)
    const s = verify(b.token); if (s.role !== 'platform' && s.role !== 'manager') throw new Error('Réservé à l’administrateur de la plateforme ou à un gestionnaire de compte');
    if (!TYPES.includes(b.type) || !b.name) throw new Error('Type et nom requis');
    add('Structures', { id: 'S' + newId(), type: b.type, name: b.name.trim(), start: b.start || '08:00', end: b.end || '17:00', owner: s.role === 'manager' ? digits(s.id) : '' }); return 1;
  },
  deleteStructure(b) {
    const s = verify(b.token); if (s.role !== 'platform' && s.role !== 'manager') throw new Error('Accès refusé');
    if (!scope(s)(b.id)) throw new Error('Accès refusé');
    del('Structures', 'id', b.id); del('Zones', 'structureId', b.id); return 1;
  },
  addZone(b) {
    const who = zoneAuth(b, b.structureId); let lat = b.lat, lng = b.lng, poly = '';
    if (Array.isArray(b.poly) && b.poly.length) {
      if (b.poly.length < 3) throw new Error('Au moins 3 points sont nécessaires');
      const pts = b.poly.map(p => [+p[0], +p[1]]); poly = JSON.stringify(pts);
      lat = pts.reduce((t, p) => t + p[0], 0) / pts.length; lng = pts.reduce((t, p) => t + p[1], 0) / pts.length;
    }
    add('Zones', { id: 'Z' + newId(), structureId: b.structureId, name: b.name, lat, lng, rad: b.rad || '', poly, tol: b.tol === undefined || b.tol === '' ? 20 : b.tol, by: who, at: new Date().toISOString() });
    return 1;
  },
  deleteZone(b) { const z = rows('Zones').find(x => x.id === b.id); if (!z) throw new Error('Zone introuvable'); zoneAuth(b, z.structureId); del('Zones', 'id', b.id); return 1; },
  addAdmin(b) {
    const s = verify(b.token); if (s.role !== 'platform' && s.role !== 'manager') throw new Error('Accès refusé');
    const phone = digits(b.phone), gest = s.role === 'platform' && b.role === 'gestionnaire', ok = scope(s);
    if (!phone || !b.password || b.password.length < 6) throw new Error('Téléphone et mot de passe (6+ caractères) requis');
    if (!gest && (!ok(b.structureId) || !rows('Structures').some(x => x.id === b.structureId))) throw new Error('Structure non autorisée');
    const ex = rows('Admins').find(a => digits(a.phone) === phone);
    if (ex && s.role === 'manager' && (ex.role === 'gestionnaire' || !ok(ex.structureId))) throw new Error('Ce numéro appartient à un autre compte');
    const salt = Utilities.getUuid(), rec = { phone, name: b.name, structureId: gest ? '' : b.structureId, salt, hash: hashPw(salt, b.password), role: gest ? 'gestionnaire' : '' };
    if (ex) patch('Admins', 'phone', phone, rec); else add('Admins', rec); return 1;
  },
  deleteAdmin(b) {
    const s = verify(b.token); if (s.role !== 'platform' && s.role !== 'manager') throw new Error('Accès refusé');
    const phone = digits(b.phone), ex = rows('Admins').find(a => digits(a.phone) === phone);
    if (ex && s.role === 'manager' && (ex.role === 'gestionnaire' || !scope(s)(ex.structureId))) throw new Error('Accès refusé');
    del('Admins', 'phone', phone); return 1;
  }
};
// Autorise l'administrateur de la plateforme, le gestionnaire propriétaire de la structure, ou l'administrateur de cette structure. Retourne son nom (traçabilité).
function zoneAuth(b, structureId) {
  const s = verify(b.token);
  if (s.role === 'platform') return 'Administrateur plateforme';
  if ((s.role === 'structure' || s.role === 'manager') && scope(s)(structureId)) {
    const a = rows('Admins').find(x => digits(x.phone) === digits(s.id));
    return (s.role === 'manager' ? 'Gestionnaire : ' : 'Admin structure : ') + (a ? a.name : s.id);
  }
  throw new Error('Vous ne pouvez modifier que la zone de vos structures');
}
function platform(b) { if (verify(b.token).role !== 'platform') throw new Error('Réservé à l’administrateur de la plateforme'); }

/* Diagnostic : exécutez cette fonction dans l'éditeur puis ouvrez Affichage > Journaux d'exécution */
function diagnostic() {
  const p = PropertiesService.getScriptProperties().getProperties();
  Logger.log('Propriétés présentes : ' + Object.keys(p).join(', '));
  Logger.log('ADMIN_PHONE : ' + (p.ADMIN_PHONE ? 'chiffres retenus = ' + digits(p.ADMIN_PHONE) : 'ABSENTE'));
  Logger.log('ADMIN_PASSWORD : ' + (p.ADMIN_PASSWORD ? String(p.ADMIN_PASSWORD).trim().length + ' caractères' : 'ABSENTE'));
  Logger.log('SECRET : ' + (p.SECRET ? 'ok' : 'ABSENTE (lancez setup())'));
}
