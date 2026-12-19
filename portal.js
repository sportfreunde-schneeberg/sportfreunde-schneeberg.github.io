/* Vereinsausschuss-Portal der Sportfreunde Schneeberg 1928 e. V.
 *
 * Anmeldung mit dem Vereinskonto (MSAL), danach Lesen und Schreiben der Liegenschaften-Excel
 * über Microsoft Graph. Die Excel-Logik ist aus der iPhone-App übernommen
 * (SpfrLiegenschaften/Data/DataStore.swift und Model/*.swift):
 *   - alle Blätter: Kopfzeile in Zeile 4, Daten ab Zeile 5, Datumsangaben als Excel-Seriennummer
 *   - Ausleihliste: Spalte F (Listenpreis) ist eine VLOOKUP-Formel und wird nie geschrieben
 *   - Kabinenreinigung: Stunden × Satz, auf 5 € aufgerundet, plus Sonderzahlung; Zahlungsspalten I–K bleiben unberührt
 * Vor jedem Schreiben wird das Blatt frisch gelesen und geprüft, ob die Zielzeile noch passt.
 */
(function(){
"use strict";

var CFG = {
  clientId: "5c899010-742f-41cd-94a4-5135c670a30d",
  tenantId: "e5e88ea6-f980-4f32-ab46-41a7b04829be",
  host: "spfr1928.sharepoint.com",
  site: "/sites/TEAMLiegenschaften",
  /* Ordner der Verwaltungs-Excel. Genommen wird die höchste Fassung „Spfr_Liegenschaften_Verwaltung_vX.Y.xlsx“
     (Stand 23.11.2026: v1.4, laut Uebergabe/Export_Verwaltung_Projekt_Setup.md). */
  ordner: "General/Verwaltung",
  muster: /^Spfr_Liegenschaften_Verwaltung_v(\d+)\.(\d+)\.xlsx$/i
};
/* Hauptschalter fürs Schreiben (false = Portal nur lesend). Freigegeben nach Prüfung der Excel v1.4. */
var SCHREIBEN_FREI = true; /* freigegeben 23.11.2026 nach Test (Kabinenreinigung Zeile 35 geschrieben, geprüft, geleert) */
var SCOPES = ["User.Read", "Files.ReadWrite.All", "Sites.ReadWrite.All", "Calendars.ReadWrite", "Calendars.ReadWrite.Shared", "Tasks.ReadWrite", "Group.Read.All", "User.ReadBasic.All"];
var GR = "https://graph.microsoft.com/v1.0";
var ERSTE = 5; /* erste Datenzeile */
var MONATE = ["Januar","Februar","März","April","Mai","Juni","Juli","August","September","Oktober","November","Dezember"];
var BLATT = { inventar:"Übersicht", reinigung:"Kabinenreinigung", typen:"Schlüsseltypen", schluessel:"Schlüsselliste", schloesser:"Schlösser" };
function ausleihBlatt(j){ return "Ausleihliste " + j; }

/* ---------- Hilfen ---------- */
var $ = function(id){ return document.getElementById(id); };
function el(tag, cls, text){ var e = document.createElement(tag); if(cls) e.className = cls; if(text != null) e.textContent = text; return e; }
function add(p){ for(var i = 1; i < arguments.length; i++){ var c = arguments[i]; if(c) p.appendChild(typeof c === "string" ? document.createTextNode(c) : c); } return p; }
function btn(cls, text, fn){ var b = el("button", "btn " + (cls || ""), text); b.type = "button"; if(fn) b.addEventListener("click", fn); return b; }
function txt(v){ return v == null ? "" : String(v).trim(); }
function zahl(v){ if(v === "" || v == null) return null; if(typeof v === "number") return v; var n = parseFloat(String(v).replace(/\./g, "").replace(",", ".")); return isNaN(n) ? null : n; }
function eingabeZahl(s){ s = String(s || "").trim(); if(!s) return null; var n = parseFloat(s.replace(",", ".")); return isNaN(n) ? null : n; }
function euro(v){ return v == null ? "–" : v.toLocaleString("de-DE", {style:"currency", currency:"EUR"}); }
function zahlText(v){ return v == null ? "" : String(v).replace(".", ","); }
function rund(v){ return Math.round(v * 100) / 100; }
function serieZuDatum(n){ return new Date(Math.round((n - 25569) * 86400000)); }
function datumZuSerie(d){ return Math.round(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()) / 86400000 + 25569); }
function datumText(v){ if(typeof v === "number" && v > 20000) { var d = serieZuDatum(v); return pad(d.getUTCDate()) + "." + pad(d.getUTCMonth() + 1) + "." + d.getUTCFullYear(); } return txt(v); }
function pad(n){ return (n < 10 ? "0" : "") + n; }
function heuteISO(){ var d = new Date(); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
function isoZuDatum(s){ var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(s || ""); return m ? new Date(+m[1], +m[2] - 1, +m[3]) : null; }
function isoZuText(s){ var d = isoZuDatum(s); return d ? pad(d.getDate()) + "." + pad(d.getMonth() + 1) + "." + d.getFullYear() : ""; }
function spalte(i){ var s = ""; i++; while(i > 0){ var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }
function zelle(werte, zeile, sp){ var r = werte[zeile - 1]; return r && sp < r.length ? r[sp] : ""; }
function leer(v){ return v === "" || v == null; }
function naechsteFreieZeile(werte, bisSpalte){
  for(var z = werte.length; z >= ERSTE; z--){ for(var s = 0; s <= bisSpalte; s++){ if(!leer(zelle(werte, z, s))) return z + 1; } }
  return ERSTE;
}
function zeigeToast(t){ var e = $("toast"); e.textContent = t; e.classList.add("on"); clearTimeout(zeigeToast.t); zeigeToast.t = setTimeout(function(){ e.classList.remove("on"); }, 3200); }

/* ---------- Anmeldung ---------- */
var pca = null, konto = null;
var TEST = (location.hostname === "localhost" || location.hostname === "127.0.0.1") && /[?&]test\b/.test(location.search);
function msalBereit(){
  if(pca) return true;
  if(!window.msal || location.protocol === "file:") return false;
  pca = new msal.PublicClientApplication({
    auth: { clientId: CFG.clientId, authority: "https://login.microsoftonline.com/" + CFG.tenantId, redirectUri: location.origin + "/" },
    cache: { cacheLocation: "sessionStorage", storeAuthStateInCookie: true }
  });
  return true;
}
function token(){
  return pca.acquireTokenSilent({scopes: SCOPES, account: konto})
    .catch(function(e){ /* Weiterleitung statt Popup: Popups scheitern auf dem Handy (In-App-Browser, Safari). */
      if(e && /interaction_required|consent_required|login_required|no_tokens_found|monitor_window_timeout/i.test(e.errorCode || "")){ pca.acquireTokenRedirect({scopes: SCOPES, account: konto, state: location.hash}); return new Promise(function(){}); }
      throw e; })
    .then(function(r){ return r.accessToken; });
}
function anmelden(){
  if(!msalBereit()){ fehlerZeigen(location.protocol === "file:" ? "Die Anmeldung funktioniert nur über die Web-Adresse, nicht als lokale Datei." : "Die Microsoft-Anmeldung konnte nicht geladen werden."); return; }
  /* Anmeldung per Weiterleitung (funktioniert auch auf dem Handy); die Seite kommt danach mit derselben Ansicht zurück. */
  pca.loginRedirect({scopes: SCOPES, prompt: "select_account", state: location.hash || "#/"})
    .catch(function(e){ if(e && e.errorCode === "user_cancelled") return; fehlerZeigen("Die Anmeldung hat nicht geklappt." + (e && e.errorMessage ? " (" + e.errorMessage.split("\n")[0] + ")" : "")); });
}
function abmelden(){ var k = konto; konto = null; kontoHash = ""; ids = null; sess = null; DATEN = null; kalInfo = null; prDrive = null; if(pca && k){ pca.logoutRedirect({account: k, postLogoutRedirectUri: location.origin + "/"}).catch(function(){}); return; } kopfzeile(); location.hash = "#/"; route(); }
function angemeldet(){ return TEST || !!konto; }
function kopfzeile(){ $("wer").textContent = TEST ? "Testmodus" : (konto ? (konto.name || konto.username || "") : ""); $("abmelden").hidden = !konto; }

/* ---------- Graph ---------- */
var ids = null, sess = null;
function warte(ms){ return new Promise(function(r){ setTimeout(r, ms); }); }
function gf(pfad, o, versuch){
  o = o || {}; versuch = versuch || 0;
  return token().then(function(t){
    var hd = {Authorization: "Bearer " + t}; if(o.headers) Object.keys(o.headers).forEach(function(k){ hd[k] = o.headers[k]; });
    if(o.body) hd["Content-Type"] = "application/json";
    if(o.sitzung) hd["workbook-session-id"] = o.sitzung; else if(sess && o.wb) hd["workbook-session-id"] = sess;
    return fetch(pfad.indexOf("https://") === 0 ? pfad : GR + pfad, {method: o.method || "GET", headers: hd, body: o.body ? JSON.stringify(o.body) : undefined});
  }).then(function(r){
    if((r.status === 429 || r.status === 503) && versuch < 5){ var w = (parseInt(r.headers.get("Retry-After"), 10) || 2) * 1000; return warte(Math.min(w, 30000)).then(function(){ return gf(pfad, o, versuch + 1); }); }
    if(!r.ok) return r.text().then(function(tx){ var e = new Error("Graph " + r.status); e.status = r.status; try{ e.detail = JSON.parse(tx).error.message; }catch(_){} throw e; });
    return r.status === 204 ? null : r.text().then(function(tx){ return tx ? JSON.parse(tx) : null; });
  });
}
function pfadK(p){ return p.split("/").map(encodeURIComponent).join("/"); }
function blattPfad(n){ return "/worksheets('" + encodeURIComponent(n.replace(/'/g, "''")) + "')"; }
function finden(){
  if(ids) return Promise.resolve(ids);
  return gf("/sites/" + CFG.host + ":" + CFG.site + "?$select=id").then(function(s){
    return gf("/sites/" + s.id + "/drive?$select=id"); }).then(function(d){
    return gf("/drives/" + d.id + "/root:/" + pfadK(CFG.ordner) + ":/children?$select=id,name&$top=200").then(function(l){
      var beste = null, rang = -1;
      (l.value || []).forEach(function(it){ var m = CFG.muster.exec(it.name); if(m){ var r = +m[1] * 1000 + +m[2]; if(r > rang){ rang = r; beste = it; } } });
      if(!beste){ var e = new Error("Datei"); e.status = 404; e.detail = "Im Ordner „" + CFG.ordner + "“ wurde keine Datei „Spfr_Liegenschaften_Verwaltung_vX.Y.xlsx“ gefunden"; throw e; }
      DATEINAME = beste.name;
      return ids = {drive: d.id, wb: "/drives/" + d.id + "/items/" + beste.id + "/workbook"}; }); });
}
var DATEINAME = "";
/* Schreibrechte je Bereich. Alle anderen Angemeldeten dürfen nur lesen.
   Damit im öffentlichen Code keine Adressen stehen, sind die Vereinskonten nur als SHA-256 von
   "spfr1928:" + Adresse (klein geschrieben) hinterlegt. Liste und Zuordnung: Uebergabe/README.md (privates Repo).
   Hinweis: Das gilt im Portal. Wer in Teams Bearbeitungsrechte auf die Excel hat, kann dort weiterhin direkt ändern. */
var RECHTE = {
  verwaltung: ["d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75"],
  schluessel: ["d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75", "455bdf6f964ab3b74b48e2134d5b643d8a987537d691396adb6a06c5425b7477"],
  /* Ausleihliste: Buchungen ändern (Preis, Rabatt, Bezahlt). Neue Buchungen darf jedes angemeldete Konto anlegen („alle“). */
  ausleihe: ["d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75", "1a1d5a3a4adf1b902e439a4a23bdef540a078c8753c9d5e0bb3700a8df36deac", "e85805a99f776e186fdb53a2ef75f91c45025575db019ad4ff3b52ed4d33df06"],
  /* Kabinenreinigung: Monat als bezahlt markieren (Spalte K). Stunden und Beträge eintragen bleibt bei „verwaltung“. */
  reinigung: ["d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75", "455bdf6f964ab3b74b48e2134d5b643d8a987537d691396adb6a06c5425b7477", "6f74b2051a1533cfc877eca4c38bbff159da02db482e6c6f1ea6f544c4cbd865"],
  teamwear: ["b9653028cf8b498aa3747d9fa3f8e64e50073f7de9fa4b5b8d36f642ef9256bc", "d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75"]
};
/* Wer bei einer neuen Ausleihbuchung eine Mail bekommt (gleiche Hash-Form wie RECHTE).
   Die Adressen holt das Portal aus den Mitgliedern des Teams MAIL_TEAM, damit im Code keine Adresse steht. */
var MAIL_AUSLEIHE = ["d7b9f3a32c445ded96bf3bcb146aeb0827ee68db2ca7cc12e34dd180f6e8ac75", "e85805a99f776e186fdb53a2ef75f91c45025575db019ad4ff3b52ed4d33df06"];
var MAIL_TEAM = "TEAM Liegenschaften";
var kontoHash = "";
var fremdKonto = false, fehlerAnmeldung = "";
/* Nur Vereinskonten (…@1928schneeberg.de). Gäste aus Teams (z. B. #EXT#) werden abgewiesen und abgemeldet. */
function vereinskonto(acc){ return /@1928schneeberg\.de$/i.test(String(acc && acc.username || "")); }
function kontoSetzen(acc){
  if(acc && !vereinskonto(acc)){ fremdKonto = true; acc = null; }
  else if(acc) fremdKonto = false;
  konto = acc || null; kontoHash = "";
  if(!konto || !window.crypto || !crypto.subtle) return Promise.resolve();
  var daten = new TextEncoder().encode("spfr1928:" + String(konto.username || "").toLowerCase());
  return crypto.subtle.digest("SHA-256", daten).then(function(h){
    kontoHash = Array.prototype.map.call(new Uint8Array(h), function(b){ return ("0" + b.toString(16)).slice(-2); }).join(""); }).catch(function(){});
}
function darf(bereich){
  if(bereich === "alle") return TEST || !!konto;
  if(TEST){ var rolle = (/[?&]rolle=([a-z]+)/.exec(location.search) || [])[1] || "verwaltung"; return rolle === bereich || (rolle === "verwaltung" && (bereich === "schluessel" || bereich === "ausleihe" || bereich === "reinigung")); }
  return !!konto && !!kontoHash && (RECHTE[bereich] || []).indexOf(kontoHash) > -1;
}
function nurLesenHinweis(bereich){ return el("div", "hinweis", bereich === "teamwear" ? "Du kannst hier nur lesen. Abhaken kann nur der Teamwear-Verantwortliche." : bereich === "schluessel" ? "Du kannst hier nur lesen. Schlüssel eintragen können nur die Zuständigen – bitte Änderungen dort melden." : bereich === "ausleihe" ? "Neue Buchungen kannst du anlegen. Preis, Rabatt und Zahlung ändern können nur die Zuständigen." : "Du kannst hier nur lesen. Eintragen kann nur die Verwaltung – bitte Änderungen dort melden."); }
/* Gibt true zurück und zeigt einen Hinweis, wenn nicht geschrieben werden darf (Sperre oder fehlendes Recht). */
function gesperrt(f, bereich){
  bereich = bereich || "verwaltung";
  if(!darf(bereich)){ add(f, nurLesenHinweis(bereich)); return true; }
  if(TEST || SCHREIBEN_FREI) return false;
  add(f, el("div", "hinweis", "Eintragen ist im Portal noch gesperrt, bis es an die neue Excel-Fassung angepasst ist. Bitte vorerst wie bisher eintragen.")); return true; }
function ausrichten(adr, values){
  var m = /!?\$?([A-Z]+)\$?(\d+)/.exec((adr || "").split("!").pop() || ""); if(!m) return values;
  var c0 = 0; for(var i = 0; i < m[1].length; i++) c0 = c0 * 26 + (m[1].charCodeAt(i) - 64); c0--;
  var r0 = +m[2] - 1; if(!c0 && !r0) return values;
  var out = []; for(var r = 0; r < r0; r++) out.push([]);
  values.forEach(function(a){ var b = []; for(var c = 0; c < c0; c++) b.push(""); out.push(b.concat(a)); });
  return out;
}
function sitzung(I){ return sess ? Promise.resolve() : gf(I.wb + "/createSession", {method: "POST", body: {persistChanges: true}}).then(function(a){ sess = a.id; }); }

var Live = {
  namen: function(){ return finden().then(function(I){ return gf(I.wb + "/worksheets?$select=name", {wb: 1}); }).then(function(l){ return l.value.map(function(x){ return x.name; }); }); },
  blatt: function(n){ return finden().then(function(I){ return gf(I.wb + blattPfad(n) + "/usedRange(valuesOnly=true)?$select=address,values", {wb: 1}); }).then(function(b){ return ausrichten(b.address, b.values || []); }); },
  /* werte: 2D-Liste; null lässt eine Zelle unverändert, "" leert sie. */
  schreiben: function(n, adresse, werte, formate){
    var einmal = function(){ return finden().then(function(I){ return sitzung(I).then(function(){
      var body = {values: werte}; if(formate) body.numberFormat = formate;
      return gf(I.wb + blattPfad(n) + "/range(address='" + adresse + "')", {method: "PATCH", wb: 1, body: body}); }); }); };
    return einmal().catch(function(e){ if(sess && e.status && e.status !== 401 && e.status !== 403){ sess = null; return einmal(); } throw e; });
  }
};

/* Testquelle: nur auf localhost mit ?test. Lädt die Fixture der iPhone-App, schreibt in den Speicher
 * und protokolliert jeden Schreibaufruf in window.__schreib. Die Fixture wird nie veröffentlicht. */
var Test = {
  db: null,
  laden: function(){ if(Test.db) return Promise.resolve(Test.db);
    return fetch("/SpfrLiegenschaften/Resources/fixture.json").then(function(r){ return r.json(); }).then(function(j){ Test.db = {}; Object.keys(j.sheets).forEach(function(k){ Test.db[k] = ausrichten(j.sheets[k].address, j.sheets[k].values); }); return Test.db; }); },
  namen: function(){ return Test.laden().then(function(db){ return Object.keys(db); }); },
  blatt: function(n){ return Test.laden().then(function(db){ return JSON.parse(JSON.stringify(db[n] || [])); }); },
  schreiben: function(n, adresse, werte){ Test.db[n] = Test.db[n] || []; return Test.schreibenIn(Test.db[n], n, adresse, werte); },
  schreibenIn: function(b, n, adresse, werte){
    window.__schreib = window.__schreib || []; window.__schreib.push({blatt: n, adresse: adresse, werte: werte});
    var m = /^([A-Z]+)(\d+)/.exec(adresse), c0 = 0; for(var i = 0; i < m[1].length; i++) c0 = c0 * 26 + (m[1].charCodeAt(i) - 64); c0--; var r0 = +m[2];
    werte.forEach(function(zeile, dz){ var z = r0 + dz; while(b.length < z) b.push([]); var row = b[z - 1]; zeile.forEach(function(v, ds){ if(v === null) return; while(row.length <= c0 + ds) row.push(""); row[c0 + ds] = v; }); });
    return Promise.resolve();
  }
};
function Q(){ return TEST ? Test : Live; }

/* ---------- Daten der Verwaltung ---------- */
var DATEN = null; /* {namen:[...], blaetter:{name:werte}} */
var WICHTIG = [BLATT.inventar, BLATT.reinigung, BLATT.typen, BLATT.schluessel, BLATT.schloesser];
function laden(neu){
  if(DATEN && !neu) return Promise.resolve(DATEN);
  return Q().namen().then(function(namen){
    var holen = namen.filter(function(n){ return WICHTIG.indexOf(n) > -1 || /^Ausleihliste \d{4}$/.test(n); });
    var out = {namen: namen, blaetter: {}};
    return Promise.all(holen.map(function(n){ return Q().blatt(n).then(function(w){ out.blaetter[n] = w; }); })).then(function(){ DATEN = out; return out; });
  });
}
function frisch(n){ return Q().blatt(n).then(function(w){ if(DATEN) DATEN.blaetter[n] = w; return w; }); }

function inventar(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var b = txt(zelle(w, z, 1)); if(!b) continue;
  out.push({zeile: z, nr: zahl(zelle(w, z, 0)), bez: b, anzahl: zahl(zelle(w, z, 2)), anzahlRoh: zelle(w, z, 2), ort1: txt(zelle(w, z, 3)), ort2: txt(zelle(w, z, 4)), gebuehr: zahl(zelle(w, z, 5)), wer: txt(zelle(w, z, 6)), bem: txt(zelle(w, z, 7))}); }
  return out; }
function reinigung(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var m = txt(zelle(w, z, 1)); if(!m) continue;
  out.push({zeile: z, jahr: zahl(zelle(w, z, 0)), monat: m, stunden: zahl(zelle(w, z, 2)), satz: zahl(zelle(w, z, 3)), summe: zahl(zelle(w, z, 4)), gerundet: zahl(zelle(w, z, 5)), sonder: zahl(zelle(w, z, 6)), gesamt: zahl(zelle(w, z, 7)),
    z1: txt(zelle(w, z, 8)), z2: txt(zelle(w, z, 9)), z3: txt(zelle(w, z, 10)), bem: txt(zelle(w, z, 11))}); }
  return out; }
function positionen(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var wer = txt(zelle(w, z, 3)), g = txt(zelle(w, z, 4)); if(!wer && !g) continue;
  /* v1.3+: Spalte L = Anzahl (leer = 1). F ist der Einzel-Listenpreis, G der Gesamtpreis der Zeile. */
  var anz = zahl(zelle(w, z, 11)) || 1, liste = zahl(zelle(w, z, 5));
  out.push({zeile: z, nr: zahl(zelle(w, z, 0)), sub: zahl(zelle(w, z, 1)), datum: zelle(w, z, 2), wer: wer, gegenstand: g, anzahl: anz, liste: liste != null ? liste * anz : null, preis: zahl(zelle(w, z, 6)),
    bezahlt: txt(zelle(w, z, 7)), am: zelle(w, z, 8), bei: txt(zelle(w, z, 9)), bem: txt(zelle(w, z, 10)), bis: zelle(w, z, 14),
    abholung: zelle(w, z, 15), rueckgabe: zelle(w, z, 16), gibt: txt(zelle(w, z, 17)), sammelt: txt(zelle(w, z, 18))}); }
  return out; }
/* Übergabe (seit 27.11.2026, alles optional): P Abholung, Q Rückgabe (Datum als Seriennummer, Uhrzeit als Bruchteil),
   R „Gibt raus“, S „Sammelt ein“. Steht bei jeder Position der Buchung gleich. */
var UEBERGABE_KOPF = ["Abholung", "Rückgabe", "Gibt raus", "Sammelt ein"];
function zeitpunktSerie(iso, zeit){ var d = isoZuDatum(iso); if(!d) return null; var m = /^(\d{1,2}):(\d{2})/.exec(zeit || "");
  return datumZuSerie(d) + (m ? (+m[1] * 60 + +m[2]) / 1440 : 0); }
function zeitpunktTeile(v){ if(!istSerie(v)) return {iso: "", zeit: ""}; var t = Math.floor(v), d = serieZuDatum(t), m = Math.round((v - t) * 1440);
  return {iso: d.getUTCFullYear() + "-" + pad(d.getUTCMonth() + 1) + "-" + pad(d.getUTCDate()), zeit: m > 0 && m < 1440 ? pad(Math.floor(m / 60)) + ":" + pad(m % 60) : ""}; }
function zeitpunktText(v){ if(!istSerie(v)) return txt(v); var t = zeitpunktTeile(v); return datumText(Math.floor(v)) + (t.zeit ? ", " + t.zeit + " Uhr" : ""); }
function zeitpunktFormat(v){ return istSerie(v) ? (v % 1 ? "dd.mm.yyyy hh:mm" : "dd.mm.yyyy") : null; }
/* Eingabefelder für die Übergabe; vorher = {abholung, rueckgabe, gibt, sammelt} (leer bei neuer Buchung). */
function uebergabeFelder(vorher){
  vorher = vorher || {};
  function zp(titel, v){ var t = zeitpunktTeile(v), d = el("input"), z = el("input"); d.type = "date"; d.value = t.iso; z.type = "time"; z.value = t.zeit;
    var l = add(el("label", "fld w2", titel), add(el("div", "reihe"), d, z)); l.lastChild.style.gap = "6px"; d.style.flex = "1"; z.style.width = "110px";
    return {l: l, wert: function(){ return zeitpunktSerie(d.value, z.value); }, d: d}; }
  var ab = zp("Abholung (Datum, Uhrzeit)", vorher.abholung), rk = zp("Rückgabe (Datum, Uhrzeit)", vorher.rueckgabe);
  var gibt = el("input"), sam = el("input"); gibt.placeholder = "Name (optional)"; sam.placeholder = "Name (optional)"; gibt.value = vorher.gibt || ""; sam.value = vorher.sammelt || "";
  var box = el("div", "formular");
  add(box, ab.l, rk.l, add(el("label", "fld w2", "Wer gibt die Sachen raus?"), gibt), add(el("label", "fld w2", "Wer sammelt sie wieder ein?"), sam));
  return {box: box,
    werte: function(){ return {abholung: ab.wert(), rueckgabe: rk.wert(), gibt: gibt.value.trim(), sammelt: sam.value.trim()}; },
    fehler: function(){ var w = this.werte(); if(w.abholung != null && w.rueckgabe != null && w.rueckgabe < w.abholung){ rk.d.focus(); return "Die Rückgabe liegt vor der Abholung."; } return ""; }}; }
function uebergabeLeer(u){ return u.abholung == null && u.rueckgabe == null && !u.gibt && !u.sammelt; }
function uebergabeZeile(u){ return [[u.abholung != null ? u.abholung : "", u.rueckgabe != null ? u.rueckgabe : "", u.gibt, u.sammelt]]; }
function uebergabeFormate(u){ return [[zeitpunktFormat(u.abholung), zeitpunktFormat(u.rueckgabe), null, null]]; }
/* Höchstmenge je Gegenstand: nur wenn im Inventar eine reine Zahl steht (wie die GUI v1.4). */
function hoechstmenge(i){ return i && typeof i.anzahlRoh === "number" && i.anzahlRoh > 0 ? i.anzahlRoh : null; }
/* Zeitraum einer Buchung: Von = Spalte C, Bis = Spalte O (seit 26.11.2026, leer = nur ein Tag). */
function istSerie(v){ return typeof v === "number" && v > 20000; }
function zeitraumText(von, bis){
  if(!istSerie(von) || !istSerie(bis) || bis <= von) return datumText(von);
  var a = datumText(von), b = datumText(bis); return (a.slice(6) === b.slice(6) ? a.slice(0, 6) : a) + " – " + b; }
/* Wie viele je Gegenstand im Zeitraum [von, bis] (Seriennummern) schon verliehen sind: die größte Menge an einem Tag.
   Gezählt werden alle Blätter „Ausleihliste JJJJ“; abgesagte Positionen und Zeilen ohne echtes Datum zählen nicht. */
function belegung(blaetter, von, bis){
  var tage = {};
  Object.keys(blaetter).forEach(function(n){ if(!/^Ausleihliste \d{4}$/.test(n)) return;
    positionen(blaetter[n]).forEach(function(p){ var a = p.datum; if(!istSerie(a) || !p.gegenstand || /abgesagt/i.test(p.bem)) return;
      var e = istSerie(p.bis) && p.bis >= a ? p.bis : a; if(e < von || a > bis) return;
      var k = p.gegenstand.trim().toLowerCase(), t = tage[k] = tage[k] || {};
      for(var d = Math.max(a, von); d <= Math.min(e, bis); d++) t[d] = (t[d] || 0) + p.anzahl; }); });
  var out = {}; Object.keys(tage).forEach(function(k){ out[k] = Math.max.apply(null, Object.keys(tage[k]).map(function(d){ return tage[k][d]; })); });
  return out; }
function buchungen(w){ var g = {}; positionen(w).forEach(function(p){ if(p.nr == null) return; (g[p.nr] = g[p.nr] || []).push(p); });
  return Object.keys(g).map(function(k){ var ps = g[k].sort(function(a, b){ return (a.sub || 0) - (b.sub || 0); });
    var erst = function(f){ var p = ps.filter(function(x){ return !leer(x[f]); })[0]; return p ? p[f] : (f === "gibt" || f === "sammelt" ? "" : null); };
    return {nr: +k, datum: ps[0].datum, bis: ps[0].bis, wer: ps[0].wer, pos: ps,
      abholung: erst("abholung"), rueckgabe: erst("rueckgabe"), gibt: erst("gibt"), sammelt: erst("sammelt"),
      summe: ps.reduce(function(s, p){ return s + (p.preis || 0); }, 0),
      liste: ps.reduce(function(s, p){ return s + (p.liste != null ? p.liste : (p.preis || 0)); }, 0),
      bezahlt: ps.every(function(p){ return /^ja/i.test(p.bezahlt); }),
      abgesagt: ps.every(function(p){ return /abgesagt/i.test(p.bem); })}; })
    .sort(function(a, b){ return b.nr - a.nr; }); }
function schluessel(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var nn = txt(zelle(w, z, 1)), vn = txt(zelle(w, z, 2)); if(!nn && !vn) continue;
  out.push({zeile: z, nr: zahl(zelle(w, z, 0)), nn: nn, vn: vn, name: [nn, vn].filter(Boolean).join(", "), funktion: txt(zelle(w, z, 3)), status: txt(zelle(w, z, 4)), gen: zahl(zelle(w, z, 5)) || 0, t1: zahl(zelle(w, z, 6)) || 0, t2: zahl(zelle(w, z, 7)) || 0,
    sonst: txt(zelle(w, z, 8)), best: datumText(zelle(w, z, 9)), aus: datumText(zelle(w, z, 10)), bem: txt(zelle(w, z, 11))}); }
  return out; }
function schloesser(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var t = txt(zelle(w, z, 2)); if(!t) continue;
  out.push({standort: txt(zelle(w, z, 1)), tuer: t, typ: txt(zelle(w, z, 3)), ort: txt(zelle(w, z, 4)), lat: zahl(zelle(w, z, 5)), lng: zahl(zelle(w, z, 6)), farbe: txt(zelle(w, z, 7)), bem: txt(zelle(w, z, 8))}); }
  return out; }
function typen(w){ var out = {}; for(var z = ERSTE; z <= w.length; z++){ var n = txt(zelle(w, z, 1)); if(n) out[n] = txt(zelle(w, z, 2)); } return out; }
function kennzahlen(w, sB, sW, von, bis){ var out = []; for(var z = von; z <= Math.min(bis, w.length); z++){ var b = txt(zelle(w, z, sB)), v = zelle(w, z, sW); if(b && !leer(v)) out.push([b, v]); } return out; }

/* Reinigung rechnen wie DataStore.reinigungRechnen */
function reinigungRechnen(stunden, satz, sonder){ var summe = stunden * satz, gerundet = Math.ceil(summe / 5 - 1e-9) * 5; return {summe: summe, gerundet: gerundet, gesamt: gerundet + (sonder || 0)}; }
/* Rabatt anteilig am Listenpreis verteilen, Rest auf Position 1 (wie BuchungBearbeitenView.verteileRabatt) */
function rabattVerteilen(pos, rabatt){
  var basis = pos.reduce(function(s, p){ return s + (p.liste != null ? p.liste : (p.preis || 0)); }, 0);
  if(basis <= 0) return pos.map(function(p){ return p.preis; });
  var faktor = Math.max(0, (basis - rabatt) / basis), neu = pos.map(function(p){ return rund((p.liste != null ? p.liste : (p.preis || 0)) * faktor); });
  var rest = (basis - rabatt) - neu.reduce(function(s, v){ return s + v; }, 0);
  if(Math.abs(rest) >= 0.005 && neu.length) neu[0] = rund(neu[0] + rest);
  return neu;
}

/* ---------- Seiten ---------- */
var seite = function(){ return $("seite"); };
function fehlerZeigen(t){ var s = seite(); s.textContent = ""; add(s, el("div", "fehler", t)); }
function fehlerText(e){
  if(e && (e.status === 403 || e.status === 404)) return "Kein Zugriff auf die Liegenschaften-Excel. Du musst Mitglied im Team „TEAM - Liegenschaften“ sein – bitte bei der Verwaltung melden.";
  if(e && e.status === 401) return "Die Anmeldung ist abgelaufen. Bitte melde dich neu an.";
  if(e && e.status === 423) return "Die Excel ist gerade gesperrt. Bitte in einer Minute noch einmal versuchen.";
  return "Das hat nicht geklappt" + (e && e.detail ? ": " + e.detail : (e && e.message ? ": " + e.message : ".")) ;
}
function pfad(teile){ var p = $("pfad"); p.textContent = ""; var vorher = teile.length > 1 ? teile[teile.length - 2] : null;
  if(vorher && vorher[1]){ var z = el("a", "zurueck", "‹ Zurück"); z.href = vorher[1]; add(p, z); }
  teile.forEach(function(t, i){ if(i) add(p, el("span", null, "›")); if(t[1]){ var a = el("a", null, t[0]); a.href = t[1]; add(p, a); } else add(p, el("span", null, t[0])); }); }
function kachel(sym, titel, text, href, gross, extern){ var a = el("a", "kachel" + (gross ? " gross" : "")); a.href = href; if(extern) a.rel = "noopener"; add(a, el("span", "sym", sym), el("b", null, titel), el("span", null, text)); return a; }
function ladeHinweis(s){ s.textContent = ""; add(s, el("div", "laden", "Daten werden aus der Excel geladen …")); }

function seiteWillkommen(s){
  pfad([]);
  var w = el("section", "willkommen");
  var img = el("img"); img.src = "img/wappen.png"; img.alt = ""; img.width = 110; img.height = 110;
  add(w, img, el("h1", null, "Vereinsausschuss-Portal"),
    el("p", "lead", "Interner Bereich des Vereinsausschusses. Melde dich mit deinem Vereinskonto an (…@1928schneeberg.de)."),
    fremdKonto ? el("div", "fehler", "Dieses Konto ist kein Vereinskonto. Bitte mit einer Adresse …@1928schneeberg.de anmelden.") : null,
    fehlerAnmeldung ? el("div", "fehler", fehlerAnmeldung) : null,
    btn("primary", "Mit Vereinskonto anmelden", anmelden));
  add(s, w);
}
function seiteStart(s){
  pfad([["Start"]]);
  add(s, el("h1", null, "Hallo" + (konto && konto.name ? " " + konto.name.split(" ")[0] : "") + "!"), el("p", "lead", "Wähle einen Bereich."));
  var k = el("div", "kacheln");
  add(k, kachel("🏠", "Liegenschaften", "Kabinenreinigung, Ausleihliste, Schlüssel, Inventar, Aufgaben und Bewässerung", "#/verwaltung", true),
    kachel("🎉", "Festausschuss", "Festplaner 100 Jahre Sportfreunde (2.–5. Juni 2028)", "/festplaner/", true),
    kachel("👕", "Teamwear-Status", "Bestellungen und ihr Stand: bestellt, ausgehändigt, bezahlt", "#/teamwear", true),
    kachel("📄", "Protokolle", "Ausschusssitzungen, Klausurtagungen und Generalversammlung nach Jahr und Monat", "#/protokolle", true),
    kachel("📅", "Vereinskalender", "Termine wie Ausschusssitzungen ansehen, eintragen, ändern und löschen", "#/kalender", true),
    kachel("🎪", "Veranstaltungen", "Schlachtfest, Ortsmeisterschaft, Kerb, Weihnachtsfeier: Unterlagen und Dienstpläne je Jahr", "#/veranstaltungen", true),
    kachel("🧒", "Jugend", "Alle Jugendmannschaften mit Trainingszeiten und Links", "#/jugend", true),
    kachel("🥅", "Aktive", "1. und 2. Mannschaft mit Trainingszeiten und Links", "#/aktive", true));
  add(s, k);
}
function seiteVerwaltung(s){
  pfad([["Start", "#/"], ["Liegenschaften"]]);
  add(s, el("h1", null, "Liegenschaften"), el("p", "lead", "Die Daten stehen in der Liegenschaften-Excel im Team „TEAM - Liegenschaften“. Änderungen hier landen direkt dort."));
  var k = el("div", "kacheln");
  add(k, kachel("🧽", "Kabinenreinigung", "Monat eintragen, Stunden und Beträge", "#/verwaltung/reinigung"),
    kachel("📦", "Ausleihliste", "Buchungen anlegen, Preise, Rabatt und Zahlung", "#/verwaltung/ausleihe"),
    kachel("🔑", "Schlüssel", "Wer hat welchen Schlüssel, Schlösser", "#/verwaltung/schluessel"),
    kachel("🗺️", "Karte", "Lagerorte, Schlösser und Kameras auf dem Gelände", "#/verwaltung/karte"),
    kachel("🗂️", "Inventar", "Gegenstände, Lagerorte und Leihgebühren", "#/verwaltung/inventar"),
    kachel("✅", "Aufgaben", "Offene Aufgaben aus Planner und der iCloud-Liste für die monatliche Ausschusssitzung", "#/verwaltung/aufgaben"),
    kachel("💧", "Bewässerungssteuerung", "Alter und neuer Sportplatz: Kamera und Bewässerung", "#/verwaltung/bewaesserung"),
    kachel("🪧", "Bandenwerbung", "Werbepartner, Vertrag aus der Word-Vorlage, Rechnungen per Serienbrief", "#/verwaltung/bandenwerbung"));
  add(s, k);
  laden().then(function(D){
    if(DATEINAME) add(s, el("p", "lead", "Gelesen wird: " + DATEINAME + (SCHREIBEN_FREI ? "" : " · Eintragen ist im Portal noch gesperrt.")));
    var w = D.blaetter[BLATT.inventar]; if(!w) return;
    var kz = kennzahlen(w, 9, 10, 1, 12); if(!kz.length) return;
    var c = el("div", "karte"); add(c, el("b", null, "Kasse laut Übersicht"));
    var t = el("table", "tabelle"); kz.forEach(function(r){ var tr = el("tr"); add(tr, el("td", null, r[0]), el("td", "z", typeof r[1] === "number" ? euro(r[1]) : txt(r[1]))); add(t, tr); });
    add(c, t); add(s, c);
  }).catch(function(e){ add(s, el("div", "fehler", fehlerText(e))); });
}

/* --- Kabinenreinigung --- */
/* Matrix-Zeile antippbar machen (Maus, Finger, Tastatur) */
function matrixKlick(tr, fn){ tr.classList.add("klickbar"); tr.title = "Ändern"; tr.tabIndex = 0; tr.addEventListener("click", fn); tr.addEventListener("keydown", function(e){ if(e.key === "Enter") fn(); }); }
function seiteReinigung(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Kabinenreinigung"]]);
  ladeHinweis(s);
  laden().then(function(D){
    s.textContent = "";
    var w = D.blaetter[BLATT.reinigung]; if(!w){ add(s, el("div", "fehler", "Das Blatt „Kabinenreinigung“ fehlt in der Excel.")); return; }
    var liste = reinigung(w);
    add(s, el("h1", null, "Kabinenreinigung"), el("p", "lead", "Stunden × Satz, auf volle 5 € aufgerundet, plus Sonderzahlung. Bezahlt wird seit Mai 2026 in einem Schritt (Spalte K in der Excel)."));

    var heute = new Date(), letzter = liste[liste.length - 1];
    var f = el("form", "karte"); f.noValidate = true;
    var fJahr = el("input"); fJahr.type = "number"; fJahr.inputMode = "numeric"; fJahr.value = heute.getFullYear();
    var fMonat = el("select"); MONATE.forEach(function(m){ var o = el("option", null, m); o.value = m; add(fMonat, o); }); fMonat.value = MONATE[heute.getMonth()];
    var fStd = el("input"); fStd.inputMode = "decimal"; fStd.placeholder = "z. B. 7,5";
    var fSatz = el("input"); fSatz.inputMode = "decimal"; fSatz.value = zahlText(letzter && letzter.satz != null ? letzter.satz : 15);
    var fSonder = el("input"); fSonder.inputMode = "decimal"; fSonder.placeholder = "0";
    var fBem = el("input"); fBem.placeholder = "optional";
    function fld(t, i, cls){ var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); return l; }
    var gr = el("div", "formular"); add(gr, fld("Jahr", fJahr), fld("Monat", fMonat), fld("Stunden", fStd), fld("Satz (€/h)", fSatz), fld("Sonderzahlung (€)", fSonder), fld("Bemerkung", fBem, "w2"));
    var vorschau = el("div", "summe"), info = el("div", "hinweis"); info.hidden = true;
    var speichern = el("button", "btn primary", "Monat speichern"); speichern.type = "submit";
    add(f, el("b", null, "Monat eintragen oder ändern"), gr, vorschau, info, add(el("div", "reihe"), speichern));
    if(darf("verwaltung")) add(s, f); else if(darf("reinigung")) add(s, el("div", "hinweis", "Du kannst hier Monate als bezahlt markieren: in der Liste unten auf „offen“ tippen. Stunden und Beträge trägt die Verwaltung ein.")); else add(s, nurLesenHinweis("verwaltung"));

    function vorhanden(){ var j = parseInt(fJahr.value, 10); return liste.filter(function(r){ return r.jahr === j && r.monat === fMonat.value; })[0]; }
    var letzteWahl = "";
    function vorbelegen(){ var key = fJahr.value + "|" + fMonat.value; if(key === letzteWahl) return; letzteWahl = key; var v = vorhanden();
      if(v){ fStd.value = v.stunden != null ? zahlText(v.stunden) : ""; fSatz.value = v.satz != null ? zahlText(v.satz) : "15"; fSonder.value = v.sonder ? zahlText(v.sonder) : ""; fBem.value = v.bem || ""; }
      else { fStd.value = ""; fSonder.value = ""; fBem.value = ""; } }
    function neu(){ vorbelegen(); var st = eingabeZahl(fStd.value), sa = eingabeZahl(fSatz.value), so = eingabeZahl(fSonder.value) || 0;
      vorschau.textContent = "";
      if(st != null && sa != null){ var r = reinigungRechnen(st, sa, so); add(vorschau, add(el("span"), "Summe ", el("b", null, euro(r.summe))), add(el("span"), "Gerundet ", el("b", null, euro(r.gerundet))), add(el("span"), "Gesamt ", el("b", null, euro(r.gesamt)))); }
      var v = vorhanden(); info.hidden = !v; if(v){ info.textContent = v.monat + " " + v.jahr + " ist schon eingetragen (" + (v.stunden != null ? zahlText(v.stunden) + " h, " : "") + euro(v.gesamt) + "). Speichern überschreibt Stunden, Satz und Beträge; die Zahlungsspalten bleiben."; }
      speichern.textContent = v ? "Monat aktualisieren" : "Monat speichern"; }
    [fJahr, fMonat, fStd, fSatz, fSonder].forEach(function(i){ i.addEventListener("input", neu); i.addEventListener("change", neu); });
    neu();
    f.addEventListener("submit", function(ev){ ev.preventDefault(); if(gesperrt(f)) return;
      var j = parseInt(fJahr.value, 10), st = eingabeZahl(fStd.value), sa = eingabeZahl(fSatz.value), so = eingabeZahl(fSonder.value) || 0;
      if(!j || j < 2000 || j > 2100){ zeigeToast("Bitte ein gültiges Jahr eingeben."); return; }
      if(st == null || st < 0){ zeigeToast("Bitte die Stunden eintragen."); fStd.focus(); return; }
      if(sa == null || sa < 0){ zeigeToast("Bitte den Satz eintragen."); fSatz.focus(); return; }
      var r = reinigungRechnen(st, sa, so), monat = fMonat.value, bem = fBem.value.trim();
      speichern.disabled = true;
      frisch(BLATT.reinigung).then(function(w2){
        var aktuell = reinigung(w2).filter(function(x){ return x.jahr === j && x.monat === monat; })[0];
        var z = aktuell ? aktuell.zeile : naechsteFreieZeile(w2, 11);
        /* v1.4: E (Summe), F (Gerundet) und H (Gesamt) sind Formeln. Geschrieben werden A–D, G und L;
           E, F, H bekommen die Standardformel der Excel (repariert auch Zeilen mit festen Werten).
           I–K (Zahlungen) bleiben unverändert (null). */
        var zeile = [j, monat, st, sa,
          '=IF(C' + z + '="","",C' + z + '*IF(D' + z + '="",15,D' + z + '))',
          '=IF(C' + z + '="","",CEILING(E' + z + ',5))',
          so > 0 ? so : "",
          '=IF(AND(C' + z + '="",G' + z + '=""),"",N(F' + z + ')+N(G' + z + '))',
          null, null, null, bem ? bem : (aktuell && aktuell.bem ? "" : null)];
        return Q().schreiben(BLATT.reinigung, "A" + z + ":L" + z, [zeile]).then(function(){ return frisch(BLATT.reinigung); });
      }).then(function(){ zeigeToast(monat + " " + j + " gespeichert ✓"); route(); })
        .catch(function(e){ speichern.disabled = false; add(f, el("div", "fehler", fehlerText(e))); });
    });

    /* Darstellung „Gruppiert mit Matrix“ wie Schlüssel und Inventar: nach Jahr gruppiert, Antippen lädt den Monat ins Formular oben. */
    /* Bezahlt: Konten mit Recht „reinigung“ tippen auf „offen“ → K = „Ja“ (Zahlweg seit Mai 2026, ein Schritt).
       Ein „✓“, das nur aus K kommt, lässt sich wieder auf offen setzen (K leeren). Alte Monate mit I und J = Ja bleiben unberührt.
       Vor dem Schreiben wird frisch gelesen, ob in der Zeile noch derselbe Monat steht. */
    function bezahltChip(r, ok){
      var c = el("span", "chip " + (ok ? "ok" : "offen"), ok ? "✓" : "offen");
      var nurK = ja(r.z3) && !(ja(r.z1) && ja(r.z2));
      if(!darf("reinigung") || (ok && !nurK)) return c;
      var b = el("button", "chip-knopf"); b.type = "button"; b.title = ok ? "Wieder auf offen setzen" : "Als bezahlt markieren"; add(b, c);
      b.addEventListener("click", function(ev){ ev.stopPropagation();
        if(!TEST && !SCHREIBEN_FREI){ zeigeToast("Eintragen ist im Portal noch gesperrt."); return; }
        var text = r.monat + " " + r.jahr + " (" + euro(r.gesamt) + ")";
        if(!confirm(ok ? text + " wieder auf „offen“ setzen?" : text + " als bezahlt markieren?\n\nIn der Excel wird Spalte K (bezahlt, Zahlweg seit Mai 2026) auf „Ja“ gesetzt.")) return;
        b.disabled = true;
        frisch(BLATT.reinigung).then(function(w2){
          if(zahl(zelle(w2, r.zeile, 0)) !== r.jahr || txt(zelle(w2, r.zeile, 1)) !== r.monat) throw new Error("Die Excel wurde inzwischen geändert. Bitte die Seite neu laden.");
          return Q().schreiben(BLATT.reinigung, "K" + r.zeile, [[ok ? "" : "Ja"]]).then(function(){ return frisch(BLATT.reinigung); }); })
          .then(function(w3){ /* falls Excel den neuen Wert noch nicht liefert: im Zwischenspeicher setzen */
            if(w3 && w3[r.zeile - 1]){ while(w3[r.zeile - 1].length < 11) w3[r.zeile - 1].push(""); w3[r.zeile - 1][10] = ok ? "" : "Ja"; }
            zeigeToast(ok ? text + " wieder offen" : text + " bezahlt ✓"); route(); })
          .catch(function(e){ b.disabled = false; zeigeToast(e && e.status ? fehlerText(e) : (e.message || "Speichern hat nicht geklappt.")); }); });
      return b; }
    add(s, el("h2", null, "Bisherige Monate"));
    if(darf("reinigung")) add(s, el("p", "grau", "„offen“ antippen = Monat als bezahlt markieren (Spalte K). Ein ✓ aus Spalte K lässt sich durch Antippen wieder auf offen setzen."));
    var ja = function(v){ return /^(ja|n\/a)/i.test(v); };
    /* Zahlweg laut Excel (Zeile 2): bis April 2026 zwei Schritte (I und J), ab Mai 2026 ein Schritt (K).
       Bezahlt ist ein Monat, wenn K = Ja oder (I und J) = Ja. */
    var t = el("table", "matrix"), kopf = el("tr");
    add(kopf, el("th", null, "Monat"), el("th", "m", "Std."), el("th", "m geb breit", "Satz"), el("th", "m geb", "Gesamt"), el("th", "m bez", "Bezahlt"), el("th", "pf"));
    add(t, add(el("thead"), kopf)); var tb = el("tbody"), nachJahr = {};
    liste.forEach(function(r){ (nachJahr[r.jahr || 0] = nachJahr[r.jahr || 0] || []).push(r); });
    Object.keys(nachJahr).sort(function(x, y){ return y - x; }).forEach(function(j){
      var g = nachJahr[j].slice().reverse(), summe = g.reduce(function(m, r){ return m + (r.gesamt || 0); }, 0);
      add(tb, add(el("tr", "gr"), el("td", null, (+j ? j : "ohne Jahr") + " · " + g.length + (g.length === 1 ? " Monat · " : " Monate · ") + euro(summe)))); tb.lastChild.firstChild.colSpan = 6;
      g.forEach(function(r){ var ok = ja(r.z3) || (ja(r.z1) && ja(r.z2)), tr = el("tr"), nm = el("th");
        add(nm, el("b", null, r.monat)); if(r.bem) add(nm, el("small", null, r.bem));
        add(tr, nm, el("td", "m", r.stunden != null ? zahlText(r.stunden) : "–"), el("td", "m geb breit", r.satz != null ? euro(r.satz) : "–"), el("td", "m geb", euro(r.gesamt)),
          add(el("td", "m bez"), bezahltChip(r, ok)), el("td", "pf", darf("verwaltung") ? "›" : ""));
        if(darf("verwaltung")) matrixKlick(tr, function(){ fJahr.value = r.jahr; fMonat.value = r.monat; neu(); f.scrollIntoView({behavior: "smooth", block: "start"}); fStd.focus({preventScroll: true}); });
        add(tb, tr); }); });
    add(t, tb); add(s, add(el("div", "scroll"), t));
  }).catch(function(e){ fehlerZeigen(fehlerText(e)); });
}

/* --- Ausleihliste --- */
var AUSWAHL_JAHR = null;
/* Kennzahlen der Ausleihliste (Spalten L/M der Excel) als Kassen-Rechnung mit Balken:
   Überschuss Vorjahr + Einnahmen − Ausgaben = IST-Stand; offene Posten getrennt darunter.
   Erkannt wird über die Beschriftung in der Excel. Fehlt etwas, bleibt es bei der einfachen Liste. */
function kasseBild(kz, jahr){
  var f = {}, rest = [];
  kz.forEach(function(r){ var b = txt(r[0]), k = /vorjahr|übertrag/i.test(b) ? "vor" : /einnahm/i.test(b) ? "ein" : /ausgab/i.test(b) ? "aus" : /^ist/i.test(b) ? "ist" : /offen/i.test(b) ? "offen" : null;
    if(k && typeof r[1] === "number" && !f[k]) f[k] = {b: b, v: r[1]}; else rest.push(r); });
  if(!f.ist || !(f.vor || f.ein || f.aus)){
    var c = el("div", "summe"); kz.forEach(function(r){ add(c, add(el("span"), r[0] + " ", el("b", null, typeof r[1] === "number" ? euro(r[1]) : txt(r[1])))); }); return c; }
  var wert = function(k){ return f[k] ? f[k].v : 0; };
  var rechnet = Math.abs(wert("vor") + wert("ein") - wert("aus") - wert("ist")) < 0.01;
  var max = Math.max.apply(null, ["vor", "ein", "aus", "ist"].map(function(k){ return Math.abs(wert(k)); }).concat([0.01]));
  var box = el("div", "kasse"), kopf = el("div", "kasse-kopf");
  add(kopf, add(el("div"), el("div", "kasse-titel", "Kasse " + jahr), el("div", "grau", rechnet ? "Vorjahr + Einnahmen − Ausgaben" : "laut Excel")),
    add(el("div", "kasse-ist" + (f.ist.v < 0 ? " minus" : "")), el("small", null, f.ist.b), el("b", null, euro(f.ist.v))));
  add(box, kopf);
  var zeile = function(k, zeichen, art){ if(!f[k]) return;
    var z = el("div", "kz " + art), balken = el("div", "kz-bahn"), fuell = el("i"); fuell.style.width = Math.max(1.5, Math.abs(f[k].v) / max * 100) + "%";
    add(balken, fuell); add(z, el("span", "kz-op", rechnet ? zeichen : ""), el("span", "kz-name", f[k].b), balken, el("b", "kz-wert", euro(f[k].v))); add(box, z); };
  zeile("vor", "", "vor"); zeile("ein", "+", "ein"); zeile("aus", "−", "aus"); zeile("ist", "=", "ist");
  var fuss = el("div", "kasse-fuss");
  if(f.offen) add(fuss, add(el("span", "chip " + (f.offen.v > 0 ? "offen" : "ok")), f.offen.b + ": " + euro(f.offen.v)), el("span", "grau", f.offen.v > 0 ? " noch nicht bezahlt, im IST-Stand nicht enthalten" : " alles bezahlt"));
  rest.forEach(function(r){ add(fuss, add(el("span", "chip"), txt(r[0]) + ": " + (typeof r[1] === "number" ? euro(r[1]) : txt(r[1])))); });
  if(fuss.childNodes.length) add(box, fuss);
  return box;
}

function seiteAusleihe(s, unter){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Ausleihliste"]]);
  ladeHinweis(s);
  laden().then(function(D){
    s.textContent = "";
    var jahre = D.namen.filter(function(n){ return /^Ausleihliste \d{4}$/.test(n); }).map(function(n){ return +n.slice(13); }).sort().reverse();
    if(!jahre.length){ add(s, el("div", "fehler", "In der Excel gibt es kein Blatt „Ausleihliste JJJJ“.")); return; }
    var jahr = AUSWAHL_JAHR && jahre.indexOf(AUSWAHL_JAHR) > -1 ? AUSWAHL_JAHR : jahre[0];
    var w = D.blaetter[ausleihBlatt(jahr)] || [], liste = buchungen(w);
    if(unter === "neu" && darf("alle")){ formularNeueBuchung(s, D, jahre); return; }
    var bm = /^(\d+)$/.exec(unter || ""); if(bm && darf("ausleihe")){ var b = liste.filter(function(x){ return x.nr === +bm[1]; })[0]; if(b){ formularBuchung(s, b, jahr); return; } }

    add(s, el("h1", null, "Ausleihliste"));
    if(!darf("ausleihe")) add(s, nurLesenHinweis("ausleihe"));
    var kopf = el("div", "reihe"), sel = el("select"); sel.style.maxWidth = "160px";
    jahre.forEach(function(j){ var o = el("option", null, String(j)); o.value = j; add(sel, o); }); sel.value = jahr;
    sel.addEventListener("change", function(){ AUSWAHL_JAHR = +sel.value; route(); });
    var neuBtn = el("a", "btn primary", "+ Neue Buchung"); neuBtn.href = "#/verwaltung/ausleihe/neu"; if(!darf("alle")) neuBtn = null;
    add(kopf, add(el("label", "fld", "Jahr"), sel), el("span", "sp"), neuBtn); add(s, kopf);
    var kz = kennzahlen(w, 12, 13, 1, 14);
    if(kz.length) add(s, kasseBild(kz, jahr));
    if(!liste.length) add(s, el("p", "lead", "Noch keine Buchungen in " + jahr + "."));
    /* Darstellung „Gruppiert mit Matrix“ wie Schlüssel und Inventar: eine Zeile je Buchung, nach Monat gruppiert.
       Name zuerst, darunter Datum und Gegenstände. Antippen öffnet „Bearbeiten“. */
    if(liste.length){
      var schreibt = darf("ausleihe"), such = el("input", "suche"); such.type = "search"; such.placeholder = "Name oder Gegenstand suchen …";
      add(s, add(el("div", "reihe"), such)); var box = el("div", "scroll"); add(s, box);
      var monatVon = function(b){ if(!(typeof b.datum === "number" && b.datum > 20000)) return -1; var d = serieZuDatum(b.datum); return d.getUTCFullYear() * 12 + d.getUTCMonth(); };
      var zeigen = function(){ box.textContent = ""; var q = such.value.trim().toLowerCase(), gruppen = {};
        liste.forEach(function(b){ var text = (b.wer + " " + b.pos.map(function(p){ return p.gegenstand + " " + p.bem; }).join(" ")).toLowerCase();
          if(q && text.indexOf(q) < 0) return; var m = monatVon(b); (gruppen[m] = gruppen[m] || []).push(b); });
        var ms = Object.keys(gruppen).map(Number).sort(function(x, y){ return y - x; });
        if(!ms.length){ add(box, el("p", "lead", "Keine Treffer.")); return; }
        var t = el("table", "matrix"), k = el("tr");
        add(k, el("th", null, "Wer"), el("th", "breit", "Nr."), el("th", "breit", "Datum"), el("th", "m geb", "Preis"), el("th", "m bez", "Bezahlt"), el("th", "pf")); add(t, add(el("thead"), k));
        var tb = el("tbody");
        ms.forEach(function(m){ var g = gruppen[m], summe = g.reduce(function(x, b){ return x + (b.abgesagt ? 0 : b.summe); }, 0);
          add(tb, add(el("tr", "gr"), el("td", null, (m < 0 ? "ohne Datum" : MONATE[m % 12] + " " + Math.floor(m / 12)) + " · " + g.length + " · " + euro(summe)))); tb.lastChild.firstChild.colSpan = 6;
          g.forEach(function(b){ var tr = el("tr", b.abgesagt ? "aus" : null), nm = el("th");
            var dinge = b.pos.map(function(p){ return (p.anzahl > 1 ? p.anzahl + "× " : "") + (p.gegenstand || "–"); }).join(", ");
            add(nm, el("b", null, b.wer || "–"), el("small", "nurhandy", zeitraumText(b.datum, b.bis) + " · Nr. " + b.nr), el("small", null, dinge));
            var bem = b.pos.map(function(p){ return p.bem; }).filter(Boolean).join(" · "); if(bem) add(nm, el("small", null, bem));
            var ue = [istSerie(b.abholung) ? "Abholung " + zeitpunktText(b.abholung) : "", istSerie(b.rueckgabe) ? "Rückgabe " + zeitpunktText(b.rueckgabe) : "",
              b.gibt ? "gibt raus: " + b.gibt : "", b.sammelt ? "sammelt ein: " + b.sammelt : ""].filter(Boolean).join(" · "); if(ue) add(nm, el("small", null, ue));
            var rab = b.liste - b.summe > 0.005 && !b.abgesagt;
            var preis = el("td", "m geb"); add(preis, el("span", null, euro(b.summe))); if(rab) add(preis, el("small", "rabatt", "statt " + euro(b.liste)));
            add(tr, nm, el("td", "breit", String(b.nr)), el("td", "breit", zeitraumText(b.datum, b.bis)), preis,
              add(el("td", "m bez"), b.abgesagt ? el("span", "chip grau", "abgesagt") : el("span", "chip " + (b.bezahlt ? "ok" : "offen"), b.bezahlt ? "✓" : "offen")),
              el("td", "pf", schreibt ? "›" : ""));
            if(schreibt) matrixKlick(tr, function(){ location.hash = "#/verwaltung/ausleihe/" + b.nr; });
            add(tb, tr); }); });
        add(t, tb); add(box, t); };
      such.addEventListener("input", zeigen); zeigen();
    }
  }).catch(function(e){ fehlerZeigen(fehlerText(e)); });
}
function formularNeueBuchung(s, D, jahre){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Ausleihliste", "#/verwaltung/ausleihe"], ["Neue Buchung"]]);
  var inv = inventar(D.blaetter[BLATT.inventar] || []).filter(function(i){ return !/nicht/i.test(i.wer); });
  add(s, el("h1", null, "Neue Buchung"), el("p", "lead", "Der Listenpreis kommt automatisch aus dem Inventar. Weicht der Preis ab, ist die Differenz der Rabatt. " +
    "Bei Gegenständen mit fester Anzahl siehst du, wie viele im Zeitraum noch frei sind."));
  var f = el("form", "karte"); f.noValidate = true;
  var fVon = el("input"); fVon.type = "date"; fVon.value = heuteISO();
  var fBis = el("input"); fBis.type = "date"; fBis.min = fVon.value;
  var fWer = el("input"); fWer.placeholder = "Name oder Verein"; fWer.autocomplete = "off";
  var kopf = el("div", "formular");
  add(kopf, add(el("label", "fld", "Von"), fVon), add(el("label", "fld", "Bis (leer = ein Tag)"), fBis), add(el("label", "fld w2", "Wer leiht aus?"), fWer));
  var posBox = el("div"), belegt = {};
  /* Zeitraum als Seriennummern; Bis leer oder vor Von = nur ein Tag. */
  function zeitraum(){ var a = isoZuDatum(fVon.value), b = isoZuDatum(fBis.value); if(!a) return null;
    var v = datumZuSerie(a), e = b ? datumZuSerie(b) : v; return {von: v, bis: e < v ? v : e, falsch: !!b && datumZuSerie(b) < v}; }
  function schluesselVon(bez){ return String(bez || "").trim().toLowerCase(); }
  /* frei = Höchstmenge − im Zeitraum schon gebucht − in den anderen Positionen dieser Buchung gewählt */
  function frei(i, ausser){ var max = hoechstmenge(i); if(!max) return null;
    var hier = 0; [].forEach.call(posBox.children, function(z){ if(z !== ausser && z._g.value === i.bez) hier += parseInt(z._a.value, 10) || 1; });
    return Math.max(0, max - (belegt[schluesselVon(i.bez)] || 0) - hier); }
  function belegungNeu(){ var zr = zeitraum(); belegt = zr ? belegung(D.blaetter, zr.von, zr.bis) : {}; }
  function alleAktualisieren(){ [].forEach.call(posBox.children, function(z){ z._neu(true); }); summe(); }
  function posZeile(){
    var z = el("div", "pos"), g = el("select"), o0 = el("option", null, "Gegenstand wählen"); o0.value = ""; add(g, o0);
    inv.forEach(function(i){ var o = el("option"); o.value = i.bez; o._i = i; add(g, o); });
    var a = el("input"); a.type = "number"; a.inputMode = "numeric"; a.min = 1; a.value = 1;
    var p = el("input"); p.inputMode = "decimal"; p.placeholder = "Gesamtpreis €";
    var b = el("input"); b.placeholder = "Bemerkung (optional)";
    var hinweis = el("small"); hinweis.style.color = "var(--muted)";
    function artikel(){ return inv.filter(function(x){ return x.bez === g.value; })[0]; }
    function optionenText(){ [].forEach.call(g.options, function(o){ if(!o._i) return; var i = o._i, fr = frei(i, z), max = hoechstmenge(i);
      o.textContent = i.bez + (i.gebuehr != null ? " (" + euro(i.gebuehr) + ")" : "") + (max ? (fr > 0 ? " · noch " + fr + " von " + max + " frei" : " · im Zeitraum ausgebucht") : "");
      o.disabled = !!max && fr <= 0 && o.value !== g.value; }); }
    /* nurAnzeige: bei Datumswechsel Anzahl begrenzen, Preis aber nur neu rechnen, wenn sich die Anzahl ändert */
    function neuRechnen(nurAnzeige){ var i = artikel(), max = hoechstmenge(i), fr = i ? frei(i, z) : null, n = parseInt(a.value, 10) || 1, vorher = n;
      a.max = fr != null ? fr : "";
      hinweis.textContent = max ? (fr > 0 ? "noch " + fr + " von " + max + " frei" : "im Zeitraum ausgebucht") : "";
      hinweis.style.color = max && fr <= 0 ? "var(--rot, #b3261e)" : "var(--muted)";
      if(fr != null && fr > 0 && n > fr){ n = fr; a.value = fr; }
      if(!nurAnzeige || n !== vorher) p.value = i && i.gebuehr != null ? zahlText(rund(i.gebuehr * n)) : "";
      optionenText(); }
    g.addEventListener("change", function(){ neuRechnen(); andere(); }); a.addEventListener("input", function(){ neuRechnen(); andere(); });
    function andere(){ [].forEach.call(posBox.children, function(y){ if(y !== z) y._neu(true); }); summe(); }
    p.addEventListener("input", summe);
    var x = btn("klein", "Entfernen", function(){ if(posBox.children.length > 1){ z.remove(); alleAktualisieren(); } });
    var la = add(el("label", "fld", "Anzahl"), a, hinweis);
    add(z, add(el("label", "fld breit", "Gegenstand"), g), la, add(el("label", "fld", "Preis gesamt (€)"), p), add(el("label", "fld breit", "Bemerkung"), b), x);
    z._g = g; z._a = a; z._p = p; z._b = b; z._art = artikel; z._neu = neuRechnen; add(posBox, z); optionenText(); }
  var sumEl = el("div", "summe");
  function summe(){ var t = 0; [].forEach.call(posBox.children, function(z){ t += eingabeZahl(z._p.value) || 0; }); sumEl.textContent = ""; add(sumEl, add(el("span"), "Summe ", el("b", null, euro(t)))); }
  [fVon, fBis].forEach(function(e){ e.addEventListener("change", function(){ fBis.min = fVon.value; belegungNeu(); alleAktualisieren(); }); });
  belegungNeu(); posZeile(); summe();
  var speichern = el("button", "btn primary", "Buchung speichern"); speichern.type = "submit";
  var abbrechen = el("a", "btn", "Abbrechen"); abbrechen.href = "#/verwaltung/ausleihe";
  var ueb = uebergabeFelder();
  add(f, kopf, el("h2", null, "Positionen"), posBox, btn("klein", "+ Weitere Position", function(){ posZeile(); alleAktualisieren(); }), sumEl,
    el("h2", null, "Abholung und Rückgabe (optional)"), ueb.box,
    el("p", "grau", "Nach dem Speichern bekommen die Verwaltung und du automatisch eine Mail mit der Buchung."), add(el("div", "reihe"), speichern, abbrechen));
  add(s, f);
  /* Prüft die Mengen gegen die übergebenen Blätter; gibt eine Meldung zurück oder "". */
  function mengenFehler(blaetter, zr, pos){
    var bel = belegung(blaetter, zr.von, zr.bis), summeJe = {};
    pos.forEach(function(x){ if(x.max) summeJe[x.g] = (summeJe[x.g] || 0) + x.n; });
    var g = Object.keys(summeJe).filter(function(k){ var max = pos.filter(function(x){ return x.g === k; })[0].max; return summeJe[k] > max - (bel[schluesselVon(k)] || 0); })[0];
    if(!g) return "";
    var max = pos.filter(function(x){ return x.g === g; })[0].max, rest = Math.max(0, max - (bel[schluesselVon(g)] || 0));
    return "Von „" + g + "“ sind im Zeitraum nur noch " + rest + " von " + max + " frei" + (rest ? "." : " – bitte einen anderen Zeitraum wählen."); }
  f.addEventListener("submit", function(ev){ ev.preventDefault(); if(gesperrt(f, "alle")) return;
    var zr = zeitraum(), d = isoZuDatum(fVon.value), wer = fWer.value.trim();
    var pos = [].map.call(posBox.children, function(z){ return {g: z._g.value, n: parseInt(z._a.value, 10) || 1, max: hoechstmenge(z._art()), p: eingabeZahl(z._p.value), b: z._b.value.trim()}; }).filter(function(x){ return x.g; });
    if(!d || !zr){ zeigeToast("Bitte ein Von-Datum wählen."); return; }
    if(zr.falsch){ zeigeToast("Das Bis-Datum liegt vor dem Von-Datum."); fBis.focus(); return; }
    if(zr.bis - zr.von > 366){ zeigeToast("Der Zeitraum ist länger als ein Jahr – bitte prüfen."); return; }
    if(!wer){ zeigeToast("Bitte eintragen, wer ausleiht."); fWer.focus(); return; }
    if(!pos.length){ zeigeToast("Bitte mindestens einen Gegenstand wählen."); return; }
    var mf = mengenFehler(D.blaetter, zr, pos); if(mf){ zeigeToast(mf); return; }
    var uf = ueb.fehler(); if(uf){ zeigeToast(uf); return; }
    var u = ueb.werte(), mitUeb = !uebergabeLeer(u);
    var blatt = ausleihBlatt(d.getFullYear());
    if(jahre.indexOf(d.getFullYear()) < 0){ add(f, el("div", "fehler", "In der Excel gibt es das Blatt „" + blatt + "“ noch nicht. Bitte zuerst in der Excel anlegen.")); return; }
    speichern.disabled = true;
    var mitBis = zr.bis > zr.von, alleBlaetter = jahre.map(ausleihBlatt);
    /* Vor dem Schreiben alle Ausleihlisten frisch lesen: Hat inzwischen jemand anderes gebucht, wird nicht überbucht. */
    Promise.all(alleBlaetter.map(function(n){ return frisch(n); })).then(function(){
      var mf2 = mengenFehler(D.blaetter, zr, pos); if(mf2){ var e = new Error(mf2 + " (inzwischen gebucht)"); e.menge = true; throw e; }
      var w = D.blaetter[blatt];
      var nr = positionen(w).reduce(function(m, p){ return Math.max(m, p.nr || 0); }, 0) + 1, serie = zr.von, kette = Promise.resolve(), werte = w;
      /* Spaltenkopf O4 „Bis“ anlegen, falls das Jahresblatt ihn noch nicht hat */
      if(mitBis && !txt(zelle(w, 4, 14))) kette = kette.then(function(){ return Q().schreiben(blatt, "O4", [["Bis"]]); });
      /* ebenso P4:S4 für die Übergabe */
      if(mitUeb && !txt(zelle(w, 4, 15))) kette = kette.then(function(){ return Q().schreiben(blatt, "P4:S4", [UEBERGABE_KOPF]); });
      pos.forEach(function(p, i){ kette = kette.then(function(){
        var z = naechsteFreieZeile(werte, 10);
        /* A–E und G–L getrennt schreiben, F (Listenpreis, Formel) nie anfassen. L = Anzahl (v1.3+), O = Bis (leer = ein Tag). */
        return Q().schreiben(blatt, "A" + z + ":E" + z, [[nr, i + 1, serie, wer, p.g]], [[null, null, "dd.mm.yyyy", null, null]])
          .then(function(){ return Q().schreiben(blatt, "G" + z + ":L" + z, [[p.p != null ? p.p : "", "Nein", "", "", p.b, p.n]]); })
          .then(function(){ return mitBis ? Q().schreiben(blatt, "O" + z, [[zr.bis]], [["dd.mm.yyyy"]]) : null; })
          .then(function(){ return mitUeb ? Q().schreiben(blatt, "P" + z + ":S" + z, uebergabeZeile(u), uebergabeFormate(u)) : null; })
          .then(function(){ return frisch(blatt); }).then(function(w2){ werte = w2; }); }); });
      return kette.then(function(){ return nr; });
    }).then(function(nr){
      AUSWAHL_JAHR = d.getFullYear();
      var info = {nr: nr, wer: wer, zeitraum: zeitraumText(zr.von, mitBis ? zr.bis : null), pos: pos, ueb: u};
      return ausleihMail(info).then(function(){ return " · Mail an die Verwaltung und dich verschickt"; }, function(e){ console.warn("Ausleih-Mail", e); return " · Mail konnte nicht verschickt werden"; })
        .then(function(zusatz){ zeigeToast("Buchung Nr. " + nr + " gespeichert ✓" + zusatz); location.hash = "#/verwaltung/ausleihe"; });
    }).catch(function(e){ speichern.disabled = false; if(e && e.menge){ belegungNeu(); alleAktualisieren(); } add(f, el("div", "fehler", e && e.menge ? e.message : fehlerText(e))); });
  });
}
/* Mail bei neuer Ausleihbuchung: vom Konto, das bucht, an die Konten in MAIL_AUSLEIHE, dazu eine Bestätigung an den Buchenden selbst.
   Die Adressen kommen aus den Mitgliedern von MAIL_TEAM (verglichen über den Hash), Recht Mail.Send (delegiert, Admin-Zustimmung). */
function htmlText(t){ return String(t == null ? "" : t).replace(/[&<>"]/g, function(c){ return {"&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;"}[c]; }); }
function hashVon(adresse){ return crypto.subtle.digest("SHA-256", new TextEncoder().encode("spfr1928:" + String(adresse || "").toLowerCase()))
  .then(function(h){ return Array.prototype.map.call(new Uint8Array(h), function(b){ return ("0" + b.toString(16)).slice(-2); }).join(""); }); }
function ausleihMail(info){
  var von = TEST ? "Testmodus" : (konto && (konto.name || konto.username) || ""), selbst = TEST ? "test@example.invalid" : (konto && konto.username || "");
  var link = location.origin + "/#/verwaltung/ausleihe/" + info.nr, summe = info.pos.reduce(function(t, p){ return t + (p.p || 0); }, 0), u = info.ueb || {};
  var zeilen = info.pos.map(function(p){ return "<tr><td>" + (p.n > 1 ? p.n + " × " : "") + htmlText(p.g) + "</td><td style=\"text-align:right\">" + (p.p != null ? htmlText(euro(p.p)) : "–") + "</td><td>" + htmlText(p.b) + "</td></tr>"; }).join("");
  var ueb = [["Abholung", u.abholung != null ? zeitpunktText(u.abholung) : ""], ["Rückgabe", u.rueckgabe != null ? zeitpunktText(u.rueckgabe) : ""], ["Gibt raus", u.gibt], ["Sammelt ein", u.sammelt]]
    .filter(function(x){ return x[1]; }).map(function(x){ return x[0] + ": " + htmlText(x[1]); }).join("<br>");
  var kern = "<p><b>Nr. " + info.nr + "</b> · " + htmlText(info.wer) + "<br>Zeitraum: " + htmlText(info.zeitraum) + (ueb ? "<br>" + ueb : "") + "</p>" +
    "<table cellpadding=\"4\" style=\"border-collapse:collapse\"><tr><th align=\"left\">Gegenstand</th><th align=\"right\">Preis</th><th align=\"left\">Bemerkung</th></tr>" + zeilen +
    "<tr><td><b>Summe</b></td><td style=\"text-align:right\"><b>" + htmlText(euro(summe)) + "</b></td><td></td></tr></table>";
  var mails = [{betreff: "Neue Ausleihe Nr. " + info.nr + ": " + info.wer + " (" + info.zeitraum + ")",
    html: "<p>Neue Ausleihbuchung im Vereinsportal:</p>" + kern + "<p>Eingetragen von " + htmlText(von) + ".</p><p><a href=\"" + htmlText(link) + "\">Buchung im Portal öffnen</a></p>"}];
  var bestaetigung = {betreff: "Bestätigung: Ausleihe Nr. " + info.nr + " (" + info.zeitraum + ")",
    html: "<p>Deine Ausleihbuchung ist eingetragen:</p>" + kern + "<p>Preis und Zahlung legt die Verwaltung fest. Bei Fragen oder Änderungen bitte an die Verwaltung wenden.</p><p>Sportfreunde Schneeberg 1928 e. V.</p>"};
  function senden(m, an){
    if(TEST){ window.__mail = (window.__mail || []).concat([{betreff: m.betreff, html: m.html, an: an}]); return Promise.resolve(); }
    return pca.acquireTokenSilent({scopes: ["Mail.Send"], account: konto}).then(function(t){
      return fetch(GR + "/me/sendMail", {method: "POST", headers: {Authorization: "Bearer " + t.accessToken, "Content-Type": "application/json"},
        body: JSON.stringify({message: {subject: m.betreff, body: {contentType: "HTML", content: m.html}, toRecipients: an.map(function(a){ return {emailAddress: {address: a}}; })}, saveToSentItems: true})}); })
      .then(function(res){ if(!res.ok){ var e = new Error("sendMail " + res.status); e.status = res.status; throw e; } }); }
  /* Empfänger der Verwaltung: Mitglieder von MAIL_TEAM, deren Hash in MAIL_AUSLEIHE steht. */
  var empfaenger = TEST ? Promise.resolve(MAIL_AUSLEIHE.slice()) : gf("/groups?$filter=" + encodeURIComponent("displayName eq '" + MAIL_TEAM + "'") + "&$select=id").then(function(r){
    var g = (r.value || [])[0]; if(!g) throw new Error("Team „" + MAIL_TEAM + "“ nicht gefunden");
    return gf("/groups/" + g.id + "/members?$select=mail,userPrincipalName&$top=999"); }).then(function(r){
    return Promise.all((r.value || []).map(function(u){ var a = u.mail || u.userPrincipalName; return hashVon(a).then(function(h){ return MAIL_AUSLEIHE.indexOf(h) > -1 ? a : null; }); })); })
    .then(function(an){ an = an.filter(Boolean); if(!an.length) throw new Error("keine Empfänger gefunden"); return an; });
  return Promise.all([empfaenger, TEST ? Promise.resolve("") : hashVon(selbst)]).then(function(x){
    var an = x[0], istVerwaltung = TEST ? false : MAIL_AUSLEIHE.indexOf(x[1]) > -1;
    /* Die Verwaltung bekommt die Mail immer; wer bucht und nicht zur Verwaltung gehört, eine eigene Bestätigung. */
    return senden(mails[0], an).then(function(){ return selbst && !istVerwaltung ? senden(bestaetigung, [selbst]) : null; }); });
}
function formularBuchung(s, b, jahr){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Ausleihliste", "#/verwaltung/ausleihe"], ["Nr. " + b.nr]]);
  add(s, el("h1", null, "Buchung Nr. " + b.nr), el("p", "lead", b.wer + " · " + zeitraumText(b.datum, b.bis)));
  var f = el("form", "karte"); f.noValidate = true;
  var felder = b.pos.map(function(p){ var i = el("input"); i.inputMode = "decimal"; i.value = p.preis != null ? zahlText(p.preis) : ""; return i; });
  var t = el("table", "tabelle"), kopf = el("tr"); ["Gegenstand", "Listenpreis", "Preis"].forEach(function(h, i){ add(kopf, el("th", i ? "z" : null, h)); }); add(t, add(el("thead"), kopf));
  var tb = el("tbody"); b.pos.forEach(function(p, i){ var tr = el("tr"); add(tr, el("td", null, (p.anzahl > 1 ? p.anzahl + " × " : "") + (p.gegenstand || "–")), el("td", "z", euro(p.liste)), add(el("td", "z"), felder[i])); add(tb, tr); }); add(t, tb);
  var fRabatt = el("input"); fRabatt.inputMode = "decimal"; fRabatt.placeholder = "0";
  var aktRabatt = b.liste - b.summe; if(aktRabatt > 0.005) fRabatt.value = zahlText(rund(aktRabatt));
  fRabatt.addEventListener("input", function(){ var r = eingabeZahl(fRabatt.value) || 0; var neu = rabattVerteilen(b.pos, r); neu.forEach(function(v, i){ felder[i].value = v != null ? zahlText(v) : ""; }); summe(); });
  felder.forEach(function(i){ i.addEventListener("input", summe); });
  var sumEl = el("div", "summe");
  function summe(){ var tt = felder.reduce(function(a, i){ return a + (eingabeZahl(i.value) || 0); }, 0); sumEl.textContent = ""; add(sumEl, add(el("span"), "Listenwert ", el("b", null, euro(b.liste))), add(el("span"), "Endbetrag ", el("b", null, euro(tt)))); }
  summe();
  var fBez = el("input"); fBez.type = "checkbox"; fBez.checked = b.bezahlt;
  var fAm = el("input"); fAm.type = "date"; fAm.value = heuteISO();
  var fBei = el("input"); fBei.placeholder = "z. B. Vorname"; fBei.value = (b.pos.filter(function(p){ return p.bei; })[0] || {}).bei || "";
  var zahlung = el("div", "formular"), lAm = add(el("label", "fld", "Bezahlt am"), fAm), lBei = add(el("label", "fld", "Bezahlt bei wem?"), fBei);
  var lBez = el("label", "fld"); lBez.style.flexDirection = "row"; lBez.style.alignItems = "center"; add(lBez, fBez, " Bezahlt");
  add(zahlung, lBez, lAm, lBei);
  function sichtbar(){ lAm.hidden = lBei.hidden = !fBez.checked; } fBez.addEventListener("change", sichtbar); sichtbar();
  if(b.bezahlt){ var am = (b.pos.filter(function(p){ return p.am; })[0] || {}).am; var m = /^(\d{2})\.(\d{2})\.(\d{4})$/.exec(datumText(am)); if(m) fAm.value = m[3] + "-" + m[2] + "-" + m[1]; }
  var speichern = el("button", "btn primary", "Änderungen speichern"); speichern.type = "submit";
  var zurueck = el("a", "btn", "Abbrechen"); zurueck.href = "#/verwaltung/ausleihe";
  var ueb = uebergabeFelder(b);
  add(f, add(el("div", "scroll"), t), add(el("div", "formular"), add(el("label", "fld", "Rabatt gesamt (€)"), fRabatt)), sumEl,
    el("p", "lead", "Der Rabatt wird anteilig auf die Positionen verteilt. Beispiel Feuerwehr: Listenwert 50 €, Rabatt 20 € ergibt 30 €."),
    el("h2", null, "Zahlung"), zahlung, el("h2", null, "Abholung und Rückgabe"), ueb.box, add(el("div", "reihe"), speichern, zurueck));
  add(s, f);
  f.addEventListener("submit", function(ev){ ev.preventDefault(); if(gesperrt(f, "ausleihe")) return;
    var uf = ueb.fehler(); if(uf){ zeigeToast(uf); return; }
    var u = ueb.werte(), uAlt = {abholung: istSerie(b.abholung) ? b.abholung : null, rueckgabe: istSerie(b.rueckgabe) ? b.rueckgabe : null, gibt: b.gibt, sammelt: b.sammelt};
    var uNeu = JSON.stringify(uebergabeZeile(u)) !== JSON.stringify(uebergabeZeile(uAlt));
    /* v1.4: „Bezahlt am“ (I) ist ein echtes Datum (Seriennummer mit Datumsformat). */
    var amDatum = isoZuDatum(fAm.value);
    var blatt = ausleihBlatt(jahr), bez = fBez.checked, stempel = bez && amDatum ? datumZuSerie(amDatum) : "", bei = bez ? fBei.value.trim() : "";
    speichern.disabled = true;
    frisch(blatt).then(function(w){
      var aktuell = positionen(w), kette = Promise.resolve();
      b.pos.forEach(function(p, i){
        var jetzt = aktuell.filter(function(x){ return x.zeile === p.zeile; })[0];
        if(!jetzt || jetzt.nr !== p.nr || jetzt.sub !== p.sub){ throw new Error("Die Buchung wurde inzwischen in der Excel verändert. Bitte die Seite neu laden."); }
        var preis = eingabeZahl(felder[i].value);
        /* nur G–K schreiben; Bemerkung (K) bleibt wie sie ist. Ohne Haken und ohne bisherigen Eintrag
           bleiben H–J unverändert (sonst würde aus „leer“ ein „Nein“ und die offenen Posten ändern sich). */
        var warBezahlt = /^ja/i.test(p.bezahlt), unberuehrt = !bez && !p.bezahlt;
        var h = bez ? "Ja" : (unberuehrt ? null : "Nein"), iW = bez ? stempel : (warBezahlt ? "" : null), jW = bez ? bei : (warBezahlt ? "" : null);
        kette = kette.then(function(){ return Q().schreiben(blatt, "G" + p.zeile + ":K" + p.zeile, [[preis != null ? preis : "", h, iW, jW, null]], [[null, null, "dd.mm.yyyy", null, null]]); });
        /* Übergabe (P–S) nur schreiben, wenn sie sich geändert hat */
        if(uNeu) kette = kette.then(function(){ return Q().schreiben(blatt, "P" + p.zeile + ":S" + p.zeile, uebergabeZeile(u), uebergabeFormate(u)); });
      });
      if(uNeu && !uebergabeLeer(u) && !txt(zelle(w, 4, 15))) kette = kette.then(function(){ return Q().schreiben(blatt, "P4:S4", [UEBERGABE_KOPF]); });
      return kette.then(function(){ return frisch(blatt); });
    }).then(function(){ zeigeToast("Buchung Nr. " + b.nr + " gespeichert ✓"); location.hash = "#/verwaltung/ausleihe"; })
      .catch(function(e){ speichern.disabled = false; add(f, el("div", "fehler", e && e.status ? fehlerText(e) : (e.message || "Fehler beim Speichern."))); });
  });
}

/* --- Schlüssel --- */
function seiteSchluessel(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Schlüssel"]]);
  ladeHinweis(s);
  laden().then(function(D){
    s.textContent = "";
    var w = D.blaetter[BLATT.schluessel]; if(!w){ add(s, el("div", "fehler", "Das Blatt „Schlüsselliste“ fehlt in der Excel.")); return; }
    var leute = schluessel(w), farben = typen(D.blaetter[BLATT.typen] || []);
    var schreibt = darf("schluessel");
    add(s, el("h1", null, "Schlüssel"), schreibt ? el("p", "lead", "Schlüsselträger ändern oder neu anlegen. Die Bestandsübersicht rechnet die Excel selbst.") : nurLesenHinweis("schluessel"));
    var zurKarte = el("a", "btn", "🗺️ Schlösser auf der Karte"); zurKarte.href = "#/verwaltung/karte";
    add(s, add(el("div", "reihe"), schreibt ? btn("primary", "+ Neuer Schlüsselträger", function(){ schluesselBearbeiten(null, leute); }) : null, zurKarte));
    /* Bestandsübersicht aus N–Q. Nur Zeilen mit mindestens einer Zahl und nur Spalten, in denen etwas steht
       (in der Excel ist der Bestand noch nicht gepflegt, dann bleibt nur „Im Umlauf“). */
    var statZeilen = [], spaltenAn = [false, false, false];
    for(var z = 1; z <= Math.min(12, w.length); z++){ var b = txt(zelle(w, z, 13)), v = [zelle(w, z, 14), zelle(w, z, 15), zelle(w, z, 16)];
      if(!b || /bestand/i.test(txt(v[0]))) continue; if(!v.some(function(x){ return typeof x === "number"; })) continue;
      v.forEach(function(x, i){ if(!leer(x)) spaltenAn[i] = true; }); statZeilen.push([b, v]); }
    if(statZeilen.length){ var c = el("div", "karte"), t0 = el("table", "matrix"), k0 = el("tr"), namen = ["Bestand", "Im Umlauf", "Frei"];
      add(k0, el("th", null, "Schlüssel")); namen.forEach(function(h, i){ if(spaltenAn[i]) add(k0, el("th", "m geb", h)); }); add(t0, add(el("thead"), k0));
      var tb0 = el("tbody"); statZeilen.forEach(function(r){ var tr = el("tr"); add(tr, el("td", null, r[0])); r[1].forEach(function(x, i){ if(spaltenAn[i]) add(tr, el("td", "m geb", txt(x))); }); add(tb0, tr); }); add(t0, tb0);
      add(c, add(el("div", "scroll"), t0)); add(s, c); }
    var such = el("input", "suche"); such.type = "search"; such.placeholder = "Name suchen …";
    /* Darstellung „Gruppiert mit Matrix“ (Vorschlag D, 24.11.2026): Gruppen nach Status, je Schlüsseltyp eine Spalte mit farbigem Punkt.
       Farben aus dem Blatt „Schlüsseltypen“. Antippen einer Zeile öffnet „Ändern“. */
    var nurAktiv = el("input"); nurAktiv.type = "checkbox"; nurAktiv.checked = false;
    var la = el("label", "fld"); la.style.flexDirection = "row"; la.style.alignItems = "center"; add(la, nurAktiv, " nur aktive");
    add(s, add(el("div", "reihe"), such, la));
    var SP = [["gen", "Gen", "Generalschlüssel", /general/i, "#1e5b2e"], ["t1", "T1", "Hütte Tür 1", /t(ü|ue)r\s*1/i, "#1565c0"], ["t2", "T2", "Hütte Tür 2", /t(ü|ue)r\s*2/i, "#6a1b9a"], ["sonst", "Sonst", "Sonstige", /^sonstige/i, "#e0a800"]];
    SP.forEach(function(x){ var n = Object.keys(farben).filter(function(k){ return x[3].test(k); })[0], f = n && farben[n];
      if(f && /^#?[0-9a-f]{6}$/i.test(f)) x[4] = (f[0] === "#" ? "" : "#") + f; });
    var box = el("div", "scroll"); add(s, box);
    function zeigen(){ box.textContent = ""; var q = such.value.trim().toLowerCase();
      var t = el("table", "matrix"), k = el("tr"); add(k, el("th", null, "Name"));
      SP.forEach(function(x){ var th = el("th", "m"), i = el("i"); i.style.background = x[4]; th.title = x[2]; add(th, i, x[1]); add(k, th); });
      add(k, el("th", "breit", "Sonstige"), el("th", "breit", "Bestätigt"), el("th", "pf")); add(t, add(el("thead"), k));
      var tb = el("tbody"), n = 0, reihen = ["Aktiv", "Warteliste", "Zurückgegeben"];
      leute.forEach(function(p){ var st = p.status || "ohne Status"; if(reihen.indexOf(st) < 0) reihen.push(st); });
      reihen.forEach(function(st){
        var g = leute.filter(function(p){ return (p.status || "ohne Status") === st && !(nurAktiv.checked && !/^aktiv/i.test(st)) && !(q && (p.name + " " + p.funktion + " " + p.sonst).toLowerCase().indexOf(q) < 0); });
        if(!g.length) return; n += g.length;
        add(tb, add(el("tr", "gr"), el("td", null, st + " · " + g.length)));
        tb.lastChild.firstChild.colSpan = SP.length + 4;
        g.forEach(function(p){ var tr = el("tr", /^aktiv/i.test(st) ? null : "aus"), nm = el("th");
          add(nm, el("b", null, p.name)); if(p.funktion) add(nm, el("small", null, p.funktion)); if(p.sonst) add(nm, el("small", "nurhandy", "+ " + p.sonst)); add(tr, nm);
          SP.forEach(function(x){ var v = x[0] === "sonst" ? (p.sonst ? "+" : 0) : p[x[0]], td = el("td", "m");
            if(v){ var pk = el("span", "pk", String(v)); pk.style.background = x[4]; if(x[0] === "sonst") pk.title = p.sonst; add(td, pk); } else add(td, el("span", "leer", "·")); add(tr, td); });
          add(tr, el("td", "breit", p.sonst), el("td", "breit", p.best), el("td", "pf", schreibt ? "›" : ""));
          if(schreibt) matrixKlick(tr, function(){ schluesselBearbeiten(p, leute); });
          add(tb, tr); }); });
      add(t, tb); if(n) add(box, t); else add(box, el("p", "lead", "Keine Treffer.")); }
    such.addEventListener("input", zeigen); nurAktiv.addEventListener("change", zeigen); zeigen();
    var sl = schloesser(D.blaetter[BLATT.schloesser] || []);
    if(sl.length){ add(s, el("h2", null, "Schlösser – welche Tür braucht welchen Schlüssel"));
      var t2 = el("table", "tabelle"), k2 = el("tr"); ["Standort", "Tür", "Schlüssel", "Lagerort"].forEach(function(h){ add(k2, el("th", null, h)); }); add(t2, add(el("thead"), k2));
      var tb2 = el("tbody"); sl.forEach(function(x){ var tr = el("tr"), td = el("td"), pk = el("span", "punkt"); pk.style.background = /^#?[0-9a-f]{6}$/i.test(farben[x.typ] || "") ? (farben[x.typ][0] === "#" ? "" : "#") + farben[x.typ] : "transparent";
        add(td, pk, x.typ); var tuer = el("td", null, x.tuer); if(x.bem){ var bm = el("small", null, x.bem); bm.style.display = "block"; bm.style.color = "var(--muted)"; add(tuer, bm); }
        add(tr, el("td", null, x.standort), tuer, td, el("td", null, x.ort)); add(tb2, tr); }); add(t2, tb2); add(s, add(el("div", "scroll"), t2)); }
  }).catch(function(e){ fehlerZeigen(fehlerText(e)); });
}

/* Schlüsselträger ändern oder neu anlegen. Geschrieben wird A–L der Schlüsselliste; N–Q (Bestand, Formeln) bleiben.
   Unveränderte Felder werden als null geschickt, damit z. B. Datumswerte ihren Zelltyp behalten. */
function schluesselBearbeiten(p, leute){
  var d = el("dialog"), f = el("form", "karte"); f.noValidate = true;
  var stati = ["Aktiv", "Zurückgegeben", "Warteliste"]; leute.forEach(function(x){ if(x.status && stati.indexOf(x.status) < 0) stati.push(x.status); });
  function feld(t, v, cls, typ){ var i = el("input"); if(typ) i.inputMode = typ; i.value = v == null ? "" : v; i._alt = i.value; var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); l._i = i; return l; }
  var sel = el("select"); stati.forEach(function(x){ var o = el("option", null, x); o.value = x; add(sel, o); }); sel.value = p ? (p.status || "Aktiv") : "Aktiv"; sel._alt = sel.value;
  var fN = feld("Nachname", p && p.nn), fV = feld("Vorname", p && p.vn), fF = feld("Funktion", p && p.funktion, "w2"),
    fG = feld("Generalschlüssel", p && p.gen ? p.gen : "", null, "numeric"), fT1 = feld("Hütte Tür 1", p && p.t1 ? p.t1 : "", null, "numeric"), fT2 = feld("Hütte Tür 2", p && p.t2 ? p.t2 : "", null, "numeric"),
    fS = feld("Sonstige", p && p.sonst, "w2"), fB = feld("Bestätigt am/von", p ? p.best : "", null), fA = feld("Austritt am/von", p ? p.aus : "", null), fBe = feld("Bemerkung", p && p.bem, "w2");
  fB._i.placeholder = "z. B. 23.11.2026 Vorname"; fA._i.placeholder = "z. B. 23.11.2026 Vorname";
  /* Neuer Eintrag: „Bestätigt“ mit heutigem Datum und dem Namen des angemeldeten Kontos vorbelegen (änderbar). */
  if(!p){ var hd = new Date(), wer = TEST ? "Testmodus" : (konto && (konto.name || konto.username) || "");
    fB._i.value = ("0" + hd.getDate()).slice(-2) + "." + ("0" + (hd.getMonth() + 1)).slice(-2) + "." + hd.getFullYear() + (wer ? " " + wer : ""); }
  var lS = add(el("label", "fld", "Status"), sel);
  var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
  add(f, el("h2", null, p ? "Schlüsselträger ändern" : "Neuer Schlüsselträger"), add(el("div", "formular"), fN, fV, fF, lS, fG, fT1, fT2, fS, fB, fA, fBe),
    add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ d.close(); d.remove(); })));
  add(d, f); document.body.appendChild(d); d.showModal(); fN._i.focus();
  f.addEventListener("submit", function(ev){ ev.preventDefault(); if(gesperrt(f, "schluessel")) return;
    var nn = fN._i.value.trim(), vn = fV._i.value.trim(); if(!nn && !vn){ zeigeToast("Bitte einen Namen eintragen."); return; }
    function wert(l, zahlFeld){ var v = l._i.value.trim(); if(p && v === String(l._i._alt).trim()) return null; if(!v) return ""; if(zahlFeld){ var n = eingabeZahl(v); return n == null ? "" : n; } return v; }
    ok.disabled = true;
    frisch(BLATT.schluessel).then(function(w2){
      var akt = schluessel(w2), z, nr;
      if(p){ var j = akt.filter(function(x){ return x.zeile === p.zeile; })[0]; if(!j || j.nn !== p.nn || j.vn !== p.vn) throw new Error("Die Zeile wurde inzwischen in der Excel verändert. Bitte die Seite neu laden."); z = p.zeile; nr = null; }
      else { z = naechsteFreieZeile(w2, 11); nr = akt.reduce(function(m, x){ return Math.max(m, x.nr || 0); }, 0) + 1; }
      var zeile = [nr, p ? wert(fN) : nn, p ? wert(fV) : vn, wert(fF), p && sel.value === sel._alt ? null : sel.value,
        wert(fG, true), wert(fT1, true), wert(fT2, true), wert(fS), wert(fB), wert(fA), wert(fBe)];
      return Q().schreiben(BLATT.schluessel, "A" + z + ":L" + z, [zeile]);
    }).then(function(){ return frisch(BLATT.schluessel); }).then(function(){ d.close(); d.remove(); zeigeToast((vn || nn) + " gespeichert ✓"); route(); })
      .catch(function(e){ ok.disabled = false; add(f, el("div", "fehler", e && e.status ? fehlerText(e) : (e.message || "Fehler beim Speichern."))); });
  });
}

/* --- Karte ---
   Wie die Karte der früheren iPhone-App: Lagerorte (Blatt „Lagerorte“), Schlösser (Blatt „Schlösser“) und Kameras (Blatt „Kameras“)
   mit Lat/Lng aus der Excel. Kartenbibliothek Leaflet (cdnjs, mit Prüfsumme), Karten von OpenStreetMap (kostenlos, mit Namensnennung).
   Lagerorte ohne Lat/Lng (z. B. „Allgemein“, „Alter Sportplatz“ – dort lagert nichts) erscheinen nicht. Kameras ohne Stream zeigen im Popup
   das Beispielbild (kameraBeispiel). Bewässerung fehlt bewusst: dort stehen noch Platzhalter-Koordinaten. Texte aus der Excel nur als Text einsetzen, nie als HTML. */
var GELAENDE = [49.63965, 9.25335], gelaendeZoom = function(){ return window.innerWidth < 600 ? 17 : 18; }, KARTE_ARTEN = {ort: true, schloss: true, kamera: true};
function leafletLaden(){
  if(window.L) return Promise.resolve(window.L);
  if(leafletLaden.p) return leafletLaden.p;
  var basis = "https://cdnjs.cloudflare.com/ajax/libs/leaflet/1.9.4/";
  leafletLaden.p = new Promise(function(ok, fehler){
    var c = document.createElement("link"); c.rel = "stylesheet"; c.href = basis + "leaflet.css"; c.integrity = "sha384-sHL9NAb7lN7rfvG5lfHpm643Xkcjzp4jFvuavGOndn6pjVqS6ny56CAt3nsEVT4H"; c.crossOrigin = "anonymous"; document.head.appendChild(c);
    var j = document.createElement("script"); j.src = basis + "leaflet.js"; j.integrity = "sha384-cxOPjt7s7Iz04uaHJceBmS+qpjv2JkIHNVcuOrM+YHwZOmJGBXI00mdUXEq65HTH"; j.crossOrigin = "anonymous";
    j.onload = function(){ ok(window.L); }; j.onerror = function(){ leafletLaden.p = null; fehler(new Error("Die Kartenbibliothek konnte nicht geladen werden. Bitte Internetverbindung prüfen und neu laden.")); };
    document.head.appendChild(j); });
  return leafletLaden.p;
}
function farbeHex(f, std){ return /^#?[0-9a-f]{6}$/i.test(f || "") ? (f[0] === "#" ? "" : "#") + f : std; }
function seiteKarte(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Karte"]]);
  ladeHinweis(s);
  var blattOderLeer = function(n){ return Q().blatt(n).catch(function(){ return []; }); };
  Promise.all([laden(), blattOderLeer("Lagerorte"), blattOderLeer("Kameras"), leafletLaden()]).then(function(r){
    var D = r[0], wO = r[1], wK = r[2], L = r[3];
    s.textContent = "";
    add(s, el("h1", null, "Karte"), el("p", "lead", "Lagerorte, Schlösser und Kameras laut Liegenschaften-Excel. Punkt antippen für Details. Positionen ändern: Lat/Lng in den Blättern „Lagerorte“, „Schlösser“, „Kameras“."));
    var punkte = [], inv = inventar(D.blaetter[BLATT.inventar] || []), leute = schluessel(D.blaetter[BLATT.schluessel] || []), farben = typen(D.blaetter[BLATT.typen] || []);
    for(var z = ERSTE; z <= wO.length; z++){ var n = txt(zelle(wO, z, 1)), la = zahl(zelle(wO, z, 3)), lo = zahl(zelle(wO, z, 4));
      if(n && la != null && lo != null) punkte.push({art: "ort", titel: n, unter: txt(zelle(wO, z, 2)), lat: la, lng: lo, farbe: farbeHex(txt(zelle(wO, z, 5)), "#1565c0")}); }
    schloesser(D.blaetter[BLATT.schloesser] || []).forEach(function(x){ if(x.lat != null && x.lng != null)
      punkte.push({art: "schloss", titel: x.tuer, unter: [x.standort, x.typ].filter(Boolean).join(" · "), lat: x.lat, lng: x.lng, farbe: farbeHex(x.farbe || farben[x.typ], "#666666"), x: x}); });
    for(var k = ERSTE; k <= wK.length; k++){ var kn = txt(zelle(wK, k, 1)), kla = zahl(zelle(wK, k, 3)), klo = zahl(zelle(wK, k, 4));
      if(kn && kla != null && klo != null) punkte.push({art: "kamera", titel: kn, unter: txt(zelle(wK, k, 2)), lat: kla, lng: klo, farbe: farbeHex(txt(zelle(wK, k, 7)), "#37474f"), bem: txt(zelle(wK, k, 8)), stream: txt(zelle(wK, k, 5))}); }
    var ARTEN = [["ort", "📦", "Lagerorte"], ["schloss", "🔑", "Schlösser"], ["kamera", "📷", "Kameras"]];
    var leiste = el("div", "reihe kfilter");
    ARTEN.forEach(function(a){ var n = punkte.filter(function(p){ return p.art === a[0]; }).length; if(!n) return;
      var b = btn(KARTE_ARTEN[a[0]] ? "an" : "", a[1] + " " + a[2] + " (" + n + ")", function(){ KARTE_ARTEN[a[0]] = !KARTE_ARTEN[a[0]]; b.classList.toggle("an", KARTE_ARTEN[a[0]]); b.setAttribute("aria-pressed", KARTE_ARTEN[a[0]]); zeichnen(); });
      b.setAttribute("aria-pressed", !!KARTE_ARTEN[a[0]]); add(leiste, b); });
    add(leiste, el("span", "sp"), btn("", "⌖ Gelände", function(){ karte.setView(GELAENDE, gelaendeZoom()); }), btn("", "Alle Punkte", function(){ var g = sichtbar(); if(g.length) karte.fitBounds(g.map(function(p){ return [p.lat, p.lng]; }), {padding: [30, 30]}); }));
    add(s, leiste);
    var div = el("div", "karte-map"); add(s, div);
    if(!punkte.length) add(s, el("p", "lead", "In der Excel sind noch keine Koordinaten eingetragen."));
    var karte = L.map(div, {scrollWheelZoom: true}).setView(GELAENDE, gelaendeZoom());
    L.tileLayer("https://tile.openstreetmap.org/{z}/{x}/{y}.png", {maxZoom: 19, attribution: "© <a href=\"https://www.openstreetmap.org/copyright\">OpenStreetMap</a>"}).addTo(karte);
    var ebene = L.layerGroup().addTo(karte);
    function sichtbar(){ return punkte.filter(function(p){ return KARTE_ARTEN[p.art]; }); }
    function detail(p){ var d = el("div", "kpop"); add(d, el("b", null, p.titel)); if(p.unter) add(d, el("div", "grau", p.unter));
      if(p.art === "ort"){ var dinge = inv.filter(function(i){ return i.ort1 === p.titel || i.ort2 === p.titel; });
        add(d, el("div", null, dinge.length ? dinge.length + " Inventar-Positionen:" : "Keine Inventar-Positionen mit diesem Lagerort."));
        if(dinge.length){ var ul = el("ul"); dinge.slice(0, 8).forEach(function(i){ add(ul, el("li", null, (i.anzahlRoh != null && i.anzahlRoh !== "" ? txt(i.anzahlRoh) + "× " : "") + i.bez)); }); if(dinge.length > 8) add(ul, el("li", "grau", "… und " + (dinge.length - 8) + " weitere")); add(d, ul); }
        var a = el("a", null, "Im Inventar ansehen ›"); a.href = "#/verwaltung/inventar"; add(d, a); }
      if(p.art === "schloss"){ var f = /general/i.test(p.x.typ) ? "gen" : /t(ü|ue)r\s*1/i.test(p.x.typ) ? "t1" : /t(ü|ue)r\s*2/i.test(p.x.typ) ? "t2" : null;
        if(p.x.ort) add(d, el("div", null, "Lagerort: " + p.x.ort));
        if(f){ var akt = leute.filter(function(x){ return /^aktiv/i.test(x.status) && x[f] > 0; }); add(d, el("div", null, "Schlüssel „" + p.x.typ + "“ bei " + akt.length + " aktiven Schlüsselträgern")); }
        if(p.x.bem) add(d, el("div", "grau", p.x.bem));
        var a2 = el("a", null, "Zur Schlüsselliste ›"); a2.href = "#/verwaltung/schluessel"; add(d, a2); }
      if(p.art === "kamera"){ add(d, el("div", null, p.stream ? "Stream eingetragen" : "Noch nicht verbunden (keine Stream-Adresse)"));
        if(!p.stream && ANLAGEN_SCHLUESSEL[p.unter]){ add(d, add(el("div", "kpop-bild"), kameraBeispiel(p.unter)));
          var a3 = el("a", null, "Zur Bewässerungssteuerung ›"); a3.href = "#/verwaltung/bewaesserung/" + ANLAGEN_SCHLUESSEL[p.unter]; add(d, a3); }
        else if(p.bem) add(d, el("div", "grau", p.bem)); }
      return d; }
    function zeichnen(){ ebene.clearLayers();
      sichtbar().forEach(function(p){ var sym = {ort: "📦", schloss: "🔑", kamera: "📷"}[p.art];
        var i = L.divIcon({className: "kpin-h", html: "<span class=\"kpin " + p.art + "\" style=\"background:" + p.farbe + "\">" + sym + "</span>", iconSize: [28, 28], iconAnchor: [14, 14], popupAnchor: [0, -14]});
        L.marker([p.lat, p.lng], {icon: i, title: p.titel, alt: p.titel, riseOnHover: true}).bindPopup(function(){ return detail(p); }).addTo(ebene); }); }
    zeichnen();
    /* Legende Schlüsseltypen */
    var typenDa = {}; punkte.forEach(function(p){ if(p.art === "schloss" && p.x.typ) typenDa[p.x.typ] = p.farbe; });
    if(Object.keys(typenDa).length){ var lg = el("div", "kleg"); add(lg, el("span", "grau", "Schlüsseltypen: "));
      Object.keys(typenDa).forEach(function(t){ var pk = el("span", "punkt"); pk.style.background = typenDa[t]; add(lg, add(el("span"), pk, t)); }); add(s, lg); }
    setTimeout(function(){ karte.invalidateSize(); }, 50);
  }).catch(function(e){ fehlerZeigen(e && e.status ? fehlerText(e) : (e && e.message) || "Die Karte konnte nicht geladen werden."); });
}

/* --- Inventar --- */
function seiteInventar(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Inventar"]]);
  ladeHinweis(s);
  laden().then(function(D){
    s.textContent = "";
    var w = D.blaetter[BLATT.inventar]; if(!w){ add(s, el("div", "fehler", "Das Blatt „Übersicht“ fehlt in der Excel.")); return; }
    var liste = inventar(w);
    add(s, el("h1", null, "Inventar"), el("p", "lead", "Die Leihgebühr hier ist der Listenpreis in der Ausleihliste."));
    var zurKarte = el("a", "btn", "🗺️ Lagerorte auf der Karte"); zurKarte.href = "#/verwaltung/karte";
    if(darf("verwaltung")) add(s, add(el("div", "reihe"), btn("primary", "+ Neuer Gegenstand", function(){ bearbeiten(null); }), zurKarte)); else add(s, nurLesenHinweis("verwaltung"), add(el("div", "reihe"), zurKarte));
    /* Darstellung „Gruppiert mit Matrix“ (Vorschlag D): nach Lagerort 1 gruppiert, Antippen öffnet „Ändern“. */
    var darf2 = darf("verwaltung"), such = el("input", "suche"); such.type = "search"; such.placeholder = "Gegenstand suchen …";
    add(s, add(el("div", "reihe"), such)); var box = el("div", "scroll"); add(s, box);
    var nat = function(a, b){ return a.localeCompare(b, "de", {numeric: true}); };
    function zeigen(){ box.textContent = ""; var q = such.value.trim().toLowerCase(), orte = {};
      liste.forEach(function(i){ if(q && (i.bez + " " + i.ort1 + " " + i.ort2 + " " + i.bem).toLowerCase().indexOf(q) < 0) return; (orte[i.ort1 || "Ohne Lagerort"] = orte[i.ort1 || "Ohne Lagerort"] || []).push(i); });
      var namen = Object.keys(orte).sort(nat); if(!namen.length){ add(box, el("p", "lead", "Keine Treffer.")); return; }
      var t = el("table", "matrix"), k = el("tr"); add(k, el("th", null, "Gegenstand"), el("th", "breit", "Nr."), el("th", "m", "Anz."), el("th", "m geb", "Gebühr"), el("th", "breit", "Ausleihe"), el("th", "pf")); add(t, add(el("thead"), k));
      var tb = el("tbody");
      namen.forEach(function(o){ add(tb, add(el("tr", "gr"), el("td", null, "📍 " + o + " · " + orte[o].length))); tb.lastChild.firstChild.colSpan = 6;
        orte[o].sort(function(a, b){ return (a.nr || 0) - (b.nr || 0); }).forEach(function(i){ var nicht = /^nicht/i.test(i.wer), tr = el("tr", nicht ? "aus" : null), nm = el("th");
          add(nm, el("b", null, i.bez)); if(i.ort2) add(nm, el("small", null, "auch: " + i.ort2)); if(nicht) add(nm, el("small", "nurhandy", "nicht zum Ausleihen")); if(i.bem) add(nm, el("small", null, i.bem));
          add(tr, nm, el("td", "breit", i.nr != null ? String(i.nr) : ""), el("td", "m", i.anzahl != null ? String(i.anzahl) : (txt(i.anzahlRoh) || "–")), el("td", "m geb", i.gebuehr != null ? euro(i.gebuehr) : "–"), el("td", "breit", i.wer), el("td", "pf", darf2 ? "›" : ""));
          if(darf2) matrixKlick(tr, function(){ bearbeiten(i); });
          add(tb, tr); }); });
      add(t, tb); add(box, t); }
    such.addEventListener("input", zeigen); zeigen();

    function bearbeiten(pos){
      var d = el("dialog"), f = el("form", "karte"); f.noValidate = true;
      function feld(t, v, cls, typ){ var i = el("input"); if(typ) i.inputMode = typ; i.value = v == null ? "" : v; i._alt = i.value; var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); l._i = i; return l; }
      var fB = feld("Bezeichnung", pos && pos.bez, "w2"), fA = feld("Anzahl", pos ? (typeof pos.anzahlRoh === "number" ? pos.anzahlRoh : txt(pos.anzahlRoh)) : "", null, "numeric"), fO1 = feld("Lagerort 1", pos && pos.ort1), fO2 = feld("Lagerort 2", pos && pos.ort2),
        fG = feld("Leihgebühr (€)", pos && pos.gebuehr != null ? zahlText(pos.gebuehr) : "", null, "decimal"), fW = feld("Wer darf ausleihen?", pos ? pos.wer : "Alle Mitglieder", "w2"), fBe = feld("Bemerkung", pos && pos.bem, "w2");
      var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
      add(f, el("h2", null, pos ? "Gegenstand ändern" : "Neuer Gegenstand"), add(el("div", "formular"), fB, fA, fO1, fO2, fG, fW, fBe), add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ d.close(); d.remove(); })));
      add(d, f); document.body.appendChild(d); d.showModal(); fB._i.focus();
      f.addEventListener("submit", function(ev){ ev.preventDefault(); if(gesperrt(f)) return;
        var bez = fB._i.value.trim(); if(!bez){ zeigeToast("Bitte eine Bezeichnung eintragen."); return; }
        ok.disabled = true;
        frisch(BLATT.inventar).then(function(w2){
          var akt = inventar(w2), z, nr;
          if(pos){ var j = akt.filter(function(x){ return x.zeile === pos.zeile; })[0]; if(!j || j.bez !== pos.bez) throw new Error("Der Gegenstand wurde inzwischen in der Excel verändert. Bitte die Seite neu laden."); z = pos.zeile; nr = pos.nr; }
          else { z = naechsteFreieZeile(w2, 7); nr = akt.reduce(function(m, x){ return Math.max(m, x.nr || 0); }, 0) + 1; }
          /* Unveränderte Felder bleiben unangetastet (null). Geänderte Zahlenfelder: Zahl, wenn lesbar, sonst der Text. */
          function wert(l, zahlFeld){ var v = l._i.value.trim(); if(pos && v === String(l._i._alt).trim()) return null; if(!v) return ""; if(zahlFeld){ var n = eingabeZahl(v); return n == null ? v : n; } return v; }
          return Q().schreiben(BLATT.inventar, "A" + z + ":H" + z, [[pos ? null : nr, pos ? wert(fB) : bez, wert(fA, true), wert(fO1), wert(fO2), wert(fG, true), wert(fW), wert(fBe)]]);
        }).then(function(){ return frisch(BLATT.inventar); }).then(function(){ d.close(); d.remove(); zeigeToast("„" + bez + "“ gespeichert ✓"); route(); })
          .catch(function(e){ ok.disabled = false; add(f, el("div", "fehler", e && e.status ? fehlerText(e) : (e.message || "Fehler beim Speichern."))); });
      });
    }
  }).catch(function(e){ fehlerZeigen(fehlerText(e)); });
}

/* ---------- Teamwear-Status ----------
 * Excel „Teamwear_Bestellungen.xlsx“ im Team Vorstandschaft, Tabelle „Bestellungen“ (Kopf in Zeile 4).
 * Spalten: A Eingang · B Bestell-Nr · C Nachname · D Vorname · E E-Mail · F Telefon · G Mannschaft · H Artikel · I Größe
 * J Anzahl · K Initialen · L–N Preise (Formeln) · O Bestellt · P Geliefert · Q Ausgehändigt · R Bezahlt · S Storniert
 * T Status (Formel) · U Bemerkung. Geschrieben werden nur O–S und U, und nur vom Teamwear-Verantwortlichen.
 * Die Datei nie ersetzen (Power Automate hängt an der Datei-ID). */
var TW = { gruppe: "Vorstandschaft", datei: "General/Teamwear/Teamwear_Bestellungen.xlsx" };
var STUFEN = [["Bestellt", 14], ["Geliefert", 15], ["Ausgehändigt", 16], ["Bezahlt", 17], ["Storniert", 18]];
/* „Geliefert“ wird im Portal nicht mehr gezeigt (Entscheidung 23.11.2026, läuft intern). Damit die Status-Formel in Spalte T
   stimmt, setzt „Ausgehändigt“ die Spalte Geliefert (P) automatisch mit. */
var TW_SICHTBAR = [0, 2, 3, 4];
var twIds = null, twSess = null;
function twFinden(){
  if(twIds) return Promise.resolve(twIds);
  return gf("/groups?$filter=" + encodeURIComponent("displayName eq '" + TW.gruppe + "'") + "&$select=id").then(function(r){
    var g = (r.value || [])[0]; if(!g){ var e = new Error("Team"); e.status = 404; throw e; }
    return gf("/groups/" + g.id + "/drive?$select=id"); }).then(function(d){
    return gf("/drives/" + d.id + "/root:/" + pfadK(TW.datei) + "?$select=id").then(function(it){ return twIds = {wb: "/drives/" + d.id + "/items/" + it.id + "/workbook"}; }); });
}
var TwLive = {
  /* Lesen in derselben Excel-Sitzung wie das Schreiben, sonst kommt kurz nach dem Abhaken noch der alte Stand zurück. */
  lesen: function(){ return twFinden().then(function(I){ var pf = I.wb + "/tables('Bestellungen')/range?$select=address,values";
    return (twSess ? gf(pf, {sitzung: twSess}).catch(function(e){ if(e && (e.status === 401 || e.status === 403)) throw e; twSess = null; return gf(pf); }) : gf(pf)); }).then(function(b){ return ausrichten(b.address, b.values || []); }); },
  preise: function(){ return twFinden().then(function(I){ return gf(I.wb + "/tables('Artikel')/range?$select=values"); }).then(function(b){ return twPreisliste(b.values || []); }); },
  schreiben: function(adresse, werte){
    var einmal = function(){ return twFinden().then(function(I){
      return (twSess ? Promise.resolve() : gf(I.wb + "/createSession", {method: "POST", body: {persistChanges: true}}).then(function(a){ twSess = a.id; })).then(function(){
        return gf(I.wb + "/worksheets('Bestellungen')/range(address='" + adresse + "')", {method: "PATCH", sitzung: twSess, body: {values: werte}}); }); }); };
    return einmal().catch(function(e){ if(twSess && e.status && e.status !== 401 && e.status !== 403){ twSess = null; return einmal(); } throw e; });
  }
};
var TwTest = {
  db: null,
  lesen: function(){ if(TwTest.db) return Promise.resolve(JSON.parse(JSON.stringify(TwTest.db)));
    return fetch("/Teamwear/test.json").then(function(r){ return r.json(); }).then(function(j){ TwTest.db = j; return JSON.parse(JSON.stringify(j)); }); },
  schreiben: function(adresse, werte){ return Test.schreibenIn(TwTest.db, "Teamwear", adresse, werte); },
  preise: function(){ return Promise.resolve(twPreisliste([["Artikel", "Preis Kind", "Preis Erwachsene"], ["Jersey", 20, 22], ["Rucksack", 18, 18], ["„1928“ Shirt", 20, 20]])); }
};
function TWQ(){ return TEST ? TwTest : TwLive; }
function twPreisliste(v){ var out = {}; v.slice(1).forEach(function(r){ var n = txt(r[0]); if(n) out[n] = {kind: zahl(r[1]), erw: zahl(r[2])}; }); return out; }
function darfTeamwearSchreiben(){ return darf("teamwear"); }
function twZeilen(w){ var out = []; for(var z = ERSTE; z <= w.length; z++){ var art = txt(zelle(w, z, 7)); if(!art) continue;
  out.push({zeile: z, eingang: zelle(w, z, 0), nr: txt(zelle(w, z, 1)), name: [txt(zelle(w, z, 3)), txt(zelle(w, z, 2))].filter(Boolean).join(" "), mannschaft: txt(zelle(w, z, 6)),
    artikel: art, groesse: txt(zelle(w, z, 8)), anzahl: zahl(zelle(w, z, 9)), initialen: txt(zelle(w, z, 10)), einzel: zahl(zelle(w, z, 11)), aufpreis: zahl(zelle(w, z, 12)), summe: zahl(zelle(w, z, 13)),
    stufen: STUFEN.map(function(s){ return /^ja/i.test(txt(zelle(w, z, s[1]))); }), status: txt(zelle(w, z, 19)).replace(/^geliefert$/, "bestellt"), bem: txt(zelle(w, z, 20))}); }
  return out; }
/* Status wie die Formel in Spalte T, damit die Anzeige nach dem Klicken sofort stimmt. */
function twStatus(st){ if(st[4]) return "storniert"; if(st[0] && st[1] && st[2] && st[3]) return "abgeschlossen";
  if(!st[0]) return "zu bestellen"; if(!st[2]) return "bestellt"; if(!st[3]) return "Zahlung offen"; return "abgeschlossen"; }
var TW_FILTER = "offen";
/* Lampenfarbe je Status: rot = noch nichts passiert, gelb = läuft, grün = fertig, grau = storniert */
function twLampe(st){ return st === "abgeschlossen" ? "gruen" : (st === "storniert" ? "grau" : (st === "zu bestellen" ? "rot" : "gelb")); }
/* Preisprüfung gegen das Blatt „Artikel“: Kindergrößen (reine Zahl bis 176) zum Kinderpreis, sonst Erwachsene; Initialen +4 €.
 * Gibt einen Hinweistext zurück, wenn Einzelpreis, Aufpreis oder Summe nicht zur Preisliste passen. */
function twPreisPruefen(r, preise){
  var p = preise && preise[r.artikel]; if(!p) return preise ? "Artikel nicht in der Preisliste" : "";
  var kind = /^\d+$/.test(r.groesse) && +r.groesse <= 176, soll = p.kind === p.erw ? p.kind : (kind ? p.kind : p.erw);
  if(!/^\d+$/.test(r.groesse) && /\d+\s*-\s*\d+/.test(r.groesse) && p.kind !== p.erw) soll = null; /* z. B. Sockengrößen: nicht eindeutig */
  var aufSoll = r.initialen && r.initialen !== "-" ? 4 : 0, n = r.anzahl || 1, f = [];
  if(soll != null && r.einzel != null && Math.abs(r.einzel - soll) > 0.005) f.push("Einzelpreis " + euro(r.einzel) + " statt " + euro(soll));
  if(r.aufpreis != null && Math.abs(r.aufpreis - aufSoll) > 0.005) f.push("Aufpreis Initialen " + euro(r.aufpreis) + " statt " + euro(aufSoll));
  var basis = r.einzel != null ? r.einzel : soll;
  if(basis != null && r.summe != null && Math.abs(r.summe - n * (basis + (r.aufpreis != null ? r.aufpreis : aufSoll))) > 0.005) f.push("Summe passt nicht zu Anzahl × Preis");
  return f.join(" · ");
}
function seiteTeamwear(s){
  pfad([["Start", "#/"], ["Teamwear-Status"]]);
  ladeHinweis(s);
  var darf = darfTeamwearSchreiben();
  Promise.all([TWQ().lesen(), TWQ().preise().catch(function(){ return null; })]).then(function(x){
    var w = x[0], preise = x[1];
    s.textContent = "";
    var zeilen = twZeilen(w);
    add(s, el("h1", null, "Teamwear-Status"),
      el("p", "lead", darf ? "Du kannst die Stufen hier abhaken. Jeder Klick wird sofort in der Excel gespeichert." : "Stand aller Bestellungen. Abhaken kann nur der Teamwear-Verantwortliche."));
    var c = el("div", "summe"); add(s, c);
    function zaehlen(){ var zaehl = {}; zeilen.forEach(function(r){ zaehl[r.status] = (zaehl[r.status] || 0) + 1; }); c.textContent = "";
      ["zu bestellen", "bestellt", "Zahlung offen", "abgeschlossen", "storniert"].forEach(function(k){ add(c, add(el("span"), el("i", "lampe " + twLampe(k)), k + " ", el("b", null, String(zaehl[k] || 0)))); }); }
    var filter = el("select"); filter.style.maxWidth = "220px";
    [["offen", "Alle offenen"], ["alle", "Alle (ohne stornierte)"], ["zu bestellen", "zu bestellen"], ["bestellt", "bestellt"], ["Zahlung offen", "Zahlung offen"], ["abgeschlossen", "abgeschlossen"], ["pruefen", "Preis prüfen"]]
      .forEach(function(o){ var op = el("option", null, o[1]); op.value = o[0]; add(filter, op); });
    filter.value = TW_FILTER;
    var such = el("input", "suche"); such.type = "search"; such.placeholder = "Name, Artikel, Mannschaft oder Bestell-Nr …";
    add(s, add(el("div", "reihe"), add(el("label", "fld", "Anzeigen"), filter), add(el("label", "fld", "Suchen"), such)));
    var box = el("div", "twliste"), archiv = el("div", "twarchiv"); add(s, box, archiv);
    zeilen.forEach(function(r){ r.pruefen = twPreisPruefen(r, preise); });
    function twTreffer(r, q){ return !q || (r.name + " " + r.artikel + " " + r.mannschaft + " " + (r.nr || "")).toLowerCase().indexOf(q) > -1; }
    function passt(r, q){
      if(r.status === "storniert") return false; /* stornierte stehen nur unten im Archiv */
      if(TW_FILTER === "offen" && r.status === "abgeschlossen") return false;
      if(TW_FILTER === "pruefen" && !r.pruefen) return false;
      if(TW_FILTER !== "offen" && TW_FILTER !== "alle" && TW_FILTER !== "pruefen" && r.status !== TW_FILTER) return false;
      return twTreffer(r, q); }
    /* Bestellungen (gleiche Bestell-Nr) zusammenfassen, neueste zuerst */
    function gruppieren(liste){ var gruppen = [], idx = {};
      liste.slice().reverse().forEach(function(r){ var k = r.nr || ("z" + r.zeile);
        if(!(k in idx)){ idx[k] = gruppen.length; gruppen.push({r: r, pos: []}); } gruppen[idx[k]].pos.unshift(r); });
      return gruppen; }
    var ARCHIV_OFFEN = false;
    function zeigen(){ zaehlen(); box.textContent = ""; archiv.textContent = ""; TW_FILTER = filter.value; var q = such.value.trim().toLowerCase();
      var gruppen = gruppieren(zeilen.filter(function(r){ return passt(r, q); }));
      gruppen.forEach(function(g){ add(box, twBestellung(g, false)); });
      if(!gruppen.length) add(box, el("p", "lead", "Keine Bestellungen in dieser Ansicht."));
      /* Archiv: stornierte Positionen, zugeklappt ganz unten */
      var storno = gruppieren(zeilen.filter(function(r){ return r.status === "storniert" && twTreffer(r, q); }));
      var det = el("details", "karte"); det.open = ARCHIV_OFFEN; det.addEventListener("toggle", function(){ ARCHIV_OFFEN = det.open; });
      add(det, add(el("summary"), el("b", null, "🗄️ Archiv: storniert (" + storno.length + (storno.length === 1 ? " Bestellung" : " Bestellungen") + ")")),
        el("p", "grau", "Stornierte Bestellungen bleiben in der Excel stehen, werden hier aber nicht mehr bei den offenen gezeigt." + (darf ? " „Storno zurücknehmen“ holt sie zurück." : "")));
      storno.forEach(function(g){ add(det, twBestellung(g, true)); });
      if(!storno.length) add(det, el("p", "lead", "Keine stornierten Bestellungen."));
      add(archiv, det); }
    function twBestellung(g, imArchiv){
      var b = el("div", "twbest" + (imArchiv ? " storniert" : "")), r = g.r, h = el("div", "twkopf"), summe = g.pos.reduce(function(m, p){ return m + (p.summe || 0); }, 0);
      var knopf = null;
      if(darf){ knopf = imArchiv ? btn("klein", "Storno zurücknehmen", function(){ bestellungStorno(g, false, knopf); })
        : btn("klein gefahr", "Bestellung stornieren", function(){ bestellungStorno(g, true, knopf); }); }
      add(h, el("b", null, r.name || "–"), el("span", null, r.mannschaft), el("span", null, datumText(r.eingang)), r.nr ? el("span", null, "Nr. " + r.nr) : null, el("span", "sp"), add(el("span"), "Summe ", el("b", null, euro(summe))), knopf);
      add(b, h); g.pos.forEach(function(p){ add(b, imArchiv ? twArchivPosition(p) : twPosition(p)); }); return b; }
    function twArchivPosition(r){ var z = el("div", "twpos"), links = el("div", "twtext");
      add(links, add(el("div", "twart"), el("i", "lampe grau", ""), el("b", null, (r.anzahl > 1 ? r.anzahl + " × " : "") + r.artikel), el("span", null, [r.groesse, r.initialen && r.initialen !== "-" ? "Initialen " + r.initialen : ""].filter(Boolean).join(" · "))),
        add(el("div", "twmeta"), el("span", null, "storniert"), el("span", null, euro(r.summe))));
      if(r.bem) add(links, el("div", "twmeta", r.bem));
      add(z, links); return z; }
    /* Ganze Bestellung stornieren bzw. Storno zurücknehmen: Spalte S (Storniert) jeder Position. Vorher frisch lesen und prüfen. */
    function bestellungStorno(g, an, knopf){
      if(an && !confirm("Bestellung " + (g.r.nr ? "Nr. " + g.r.nr + " " : "") + "von " + (g.r.name || "–") + " mit " + g.pos.length + (g.pos.length === 1 ? " Position" : " Positionen") + " stornieren?\n\nSie bleibt in der Excel stehen und wandert unten ins Archiv.")) return;
      if(!darf){ return; }
      if(!TEST && !SCHREIBEN_FREI){ zeigeToast("Eintragen ist im Portal noch gesperrt."); return; }
      knopf.disabled = true; var sp = spalte(STUFEN[4][1]);
      TWQ().lesen().then(function(w2){ var jetzt = twZeilen(w2);
        g.pos.forEach(function(p){ var x = jetzt.filter(function(y){ return y.zeile === p.zeile; })[0];
          if(!x || x.nr !== p.nr || x.artikel !== p.artikel) throw new Error("Die Bestellung hat sich in der Excel verändert. Bitte die Seite neu laden."); });
        return g.pos.reduce(function(k, p){ return k.then(function(){ return TWQ().schreiben(sp + p.zeile + ":" + sp + p.zeile, [[an ? "Ja" : ""]]); }); }, Promise.resolve());
      }).then(function(){ g.pos.forEach(function(p){ p.stufen[4] = an; p.status = twStatus(p.stufen); });
        zeigeToast(an ? "Bestellung storniert – steht jetzt im Archiv" : "Storno zurückgenommen"); zeigen(); })
        .catch(function(e){ knopf.disabled = false; zeigeToast(e && e.status ? twFehler(e) : (e.message || "Fehler beim Speichern.")); });
    }
    function twPosition(r){
      var z = el("div", "twpos"), links = el("div", "twtext");
      add(links, add(el("div", "twart"), el("i", "lampe " + twLampe(r.status), ""), el("b", null, (r.anzahl > 1 ? r.anzahl + " × " : "") + r.artikel), el("span", null, [r.groesse, r.initialen && r.initialen !== "-" ? "Initialen " + r.initialen : ""].filter(Boolean).join(" · "))),
        add(el("div", "twmeta"), el("span", null, r.status || "–"), el("span", null, euro(r.summe))));
      if(r.pruefen) add(links, el("div", "twwarn", "⚠ Preis prüfen: " + r.pruefen));
      if(r.bem) add(links, el("div", "twmeta", r.bem));
      var st = el("div", "twstufen"), naechste = [0, 2, 3].filter(function(k){ return !r.stufen[k]; })[0];
      TW_SICHTBAR.forEach(function(i){ var s2 = STUFEN[i];
        var an = r.stufen[i], farbe = i === 4 ? (an ? "rot" : "aus") : (an ? "gruen" : (r.stufen[4] ? "aus" : (i === naechste ? "gelb" : "aus")));
        var bt = el("button", "twstufe"); bt.type = "button"; bt.disabled = !darf;
        add(bt, el("i", "lampe gross " + farbe, an ? (i === 4 ? "✕" : "✓") : ""), el("span", null, s2[0]));
        bt.setAttribute("aria-pressed", an ? "true" : "false"); bt.setAttribute("aria-label", s2[0] + (an ? " – erledigt" : " – offen"));
        if(darf) bt.addEventListener("click", function(){ umschalten(r, i, z); });
        add(st, bt); });
      add(z, links, st); return z; }
    function umschalten(r, i, pos){
      if(gesperrt(pos, "teamwear")) return;
      var neu = r.stufen.slice(); neu[i] = !neu[i];
      pos.querySelectorAll(".twstufe").forEach(function(b){ b.disabled = true; });
      TWQ().lesen().then(function(w2){
        var jetzt = twZeilen(w2).filter(function(x){ return x.zeile === r.zeile; })[0];
        if(!jetzt || jetzt.nr !== r.nr || jetzt.artikel !== r.artikel) throw new Error("Die Zeile hat sich in der Excel verändert. Bitte die Seite neu laden.");
        var sp = spalte(STUFEN[i][1]);
        if(i === 2){ neu[1] = neu[2]; return TWQ().schreiben(spalte(STUFEN[1][1]) + r.zeile + ":" + sp + r.zeile, [[neu[2] ? "Ja" : "", neu[2] ? "Ja" : ""]]); }
        return TWQ().schreiben(sp + r.zeile + ":" + sp + r.zeile, [[neu[i] ? "Ja" : ""]]);
      }).then(function(){ r.stufen = neu; r.status = twStatus(neu); zeigeToast(r.artikel + ": " + STUFEN[i][0] + (neu[i] ? " ✓" : " entfernt") + (i === 4 && neu[i] ? " – steht jetzt im Archiv" : "")); if(i === 4) zeigen(); else pos.replaceWith(twPosition(r)); })
        .catch(function(e){ pos.querySelectorAll(".twstufe").forEach(function(b){ b.disabled = false; }); add(pos, el("div", "fehler", e && e.status ? twFehler(e) : (e.message || "Fehler beim Speichern."))); });
    }
    filter.addEventListener("change", zeigen); such.addEventListener("input", zeigen); zeigen();
  }).catch(function(e){ fehlerZeigen(twFehler(e)); });
}
function twFehler(e){
  if(e && (e.status === 403 || e.status === 404)) return "Kein Zugriff auf die Teamwear-Excel. Du musst Mitglied im Team „Vorstandschaft“ sein – bitte bei der Verwaltung melden.";
  return fehlerText(e);
}

/* ---------- Protokolle ----------
 * Nur lesen. Quelle: Team „Sportfreunde Schneeberg 1928 e.V.“, Dokumente › Schriftführer:
 *   05_Protokolle/Ausschusssitzungen/<Jahr>/, 05_Protokolle/Klausurtagungen/ (Jahr im Dateinamen),
 *   04_Generalversammlungen/Generalversammlung <Jahr>/.
 * Gezeigt werden nur Dateien mit „Protokoll“ im Namen (keine Einladungen, Vorlagen, Kopien). PDF vor Word. */
var PR = { site: "/sites/SportfreundeSchneeberg1928e.V", basis: "Schriftführer" };
var PR_MON = ["januar","februar","märz","april","mai","juni","juli","august","september","oktober","november","dezember"];
var prDrive = null;
function prFinden(){ if(prDrive) return Promise.resolve(prDrive);
  return gf("/sites/" + CFG.host + ":" + PR.site + "?$select=id").then(function(s){ return gf("/sites/" + s.id + "/drive?$select=id"); }).then(function(d){ return prDrive = d.id; }); }
function prKinder(pfadTeil){
  return prFinden().then(function(d){ return gf("/drives/" + d + "/root:/" + pfadK(PR.basis + "/" + pfadTeil) + ":/children?$select=name,webUrl,folder,file&$top=999"); })
    .then(function(r){ return (r && r.value) || []; }).catch(function(e){ if(e && e.status === 404) return []; throw e; }); }
var PrLive = {
  jahre: function(){ return Promise.all([prKinder("05_Protokolle/Ausschusssitzungen"), prKinder("04_Generalversammlungen"), prKinder("05_Protokolle/Klausurtagungen")]).then(function(r){
    var j = {}; r[0].forEach(function(x){ if(x.folder && /^\d{4}$/.test(x.name)) j[x.name] = 1; });
    r[1].forEach(function(x){ var m = /(\d{4})/.exec(x.name); if(x.folder && m) j[m[1]] = 1; });
    r[2].forEach(function(x){ var y = prJahrAusName(x.name); if(x.file && y) j[y] = 1; });
    return Object.keys(j).map(Number).sort(function(a, b){ return b - a; }); }); },
  dateien: function(jahr){ return Promise.all([prKinder("05_Protokolle/Ausschusssitzungen/" + jahr), prKinder("04_Generalversammlungen/Generalversammlung " + jahr), prKinder("05_Protokolle/Klausurtagungen")]).then(function(r){
    var out = [];
    r[0].forEach(function(x){ if(x.file) out.push({name: x.name, url: x.webUrl, art: /klausur|tagung/i.test(x.name) ? "Klausurtagung" : "Ausschusssitzung"}); });
    r[1].forEach(function(x){ if(x.file) out.push({name: x.name, url: x.webUrl, art: "Generalversammlung"}); });
    r[2].forEach(function(x){ if(x.file && prJahrAusName(x.name) === jahr) out.push({name: x.name, url: x.webUrl, art: "Klausurtagung"}); });
    return out; }); }
};
var PrTest = {
  jahre: function(){ return Promise.resolve([2026, 2025, 2017]); },
  dateien: function(j){ var t = j === 2017 ? ["Protokolle 2017.pdf"] : ["01_Ausschusssitzung_Protokoll_Januar_" + j + ".pdf", "01_Ausschusssitzung_Protokoll_Januar_" + j + ".docx", "02_Ausschusssitzung_Protokoll_März_" + j + ".docx",
      "05_Einladung_Juli Sitzung.docx", "Vorlage Einladung.docx", "03_Protokoll_April – Kopie.docx", "06_Ausschusssitzung_Protokoll_September_" + j + ".pdf", "Klausurtagung_Protokoll_November_" + j + ".pdf"];
    var out = t.map(function(n){ return {name: n, url: "#", art: /klausur/i.test(n) ? "Klausurtagung" : "Ausschusssitzung"}; });
    if(j === 2026){ out.push({name: "Protokoll_Generalversammlung_09.10.2026.pdf", url: "#", art: "Generalversammlung"}); out.push({name: j + "_Klausurtagung_Protokoll_November.pdf", url: "#", art: "Klausurtagung"}); }
    return Promise.resolve(out); }
};
function PRQ(){ return TEST ? PrTest : PrLive; }
function prJahrAusName(n){ var m = /^(\d{4})[_ -]/.exec(n) || /\d{1,2}[._]\d{1,2}[._](\d{4})/.exec(n) || /_(\d{4})\.\w+$/.exec(n); return m ? +m[1] : null; }
function prMonat(n){ var l = n.toLowerCase().replace("july", "juli");
  for(var i = 0; i < 12; i++) if(l.indexOf(PR_MON[i]) > -1) return i;
  var m = /(\d{1,2})[._](\d{1,2})[._]\d{4}/.exec(l); if(m && +m[2] >= 1 && +m[2] <= 12) return +m[2] - 1;
  return null; }
/* Dateien eines Jahres zu Einträgen bündeln: je Monat und Art ein Eintrag, PDF bevorzugt. */
function prEintraege(dateien){
  var g = {};
  dateien.forEach(function(x){
    if(!/protokoll/i.test(x.name) || /kopie|vorlage|einladung/i.test(x.name)) return;
    if(!/\.(pdf|docx?)$/i.test(x.name)) return;
    var mon = prMonat(x.name), key = (mon == null ? "J" : mon) + "|" + x.art;
    var e = g[key] = g[key] || {monat: mon, art: x.art, pdf: null, word: null};
    if(/\.pdf$/i.test(x.name)){ if(!e.pdf) e.pdf = x; } else if(!e.word) e.word = x; });
  return Object.keys(g).map(function(k){ return g[k]; });
}
var PR_JAHR = null;
function seiteProtokolle(s, jahrTeil){
  pfad([["Start", "#/"], ["Protokolle"]]);
  ladeHinweis(s);
  PRQ().jahre().then(function(jahre){
    s.textContent = "";
    if(!jahre.length){ add(s, el("h1", null, "Protokolle"), el("p", "lead", "Keine Protokolle gefunden.")); return; }
    var jahr = +jahrTeil || PR_JAHR || jahre[0]; if(jahre.indexOf(jahr) < 0) jahr = jahre[0]; PR_JAHR = jahr;
    pfad([["Start", "#/"], ["Protokolle", "#/protokolle"], [String(jahr)]]);
    add(s, el("h1", null, "Protokolle " + jahr), el("p", "lead", "Ausschusssitzungen, Klausurtagungen und Generalversammlung aus dem Ordner des Schriftführers. Ein Klick öffnet das Protokoll."));
    var nav = el("div", "jahre"); jahre.forEach(function(j){ var a = el("a", "chip" + (j === jahr ? " ok" : ""), String(j)); a.href = "#/protokolle/" + j; if(j === jahr) a.setAttribute("aria-current", "page"); add(nav, a); }); add(s, nav);
    var box = el("div"); add(s, box); add(box, el("div", "laden", "Protokolle werden geladen …"));
    return PRQ().dateien(jahr).then(function(dateien){
      box.textContent = "";
      var ein = prEintraege(dateien), rang = {Ausschusssitzung: 0, Klausurtagung: 1, Generalversammlung: 2};
      ein.sort(function(a, b){ return rang[a.art] - rang[b.art]; });
      var t = el("table", "tabelle"), tb = el("tbody");
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Monat"), el("th", null, "Protokoll"))), tb);
      ein.filter(function(e){ return e.monat == null; }).forEach(function(e){ add(tb, prZeile("Ganzes Jahr", [e])); });
      for(var m = 0; m < 12; m++){ var dieser = ein.filter(function(e){ return e.monat === m; }); add(tb, prZeile(MONATE[m], dieser)); }
      add(box, add(el("div", "scroll"), t));
    });
  }).catch(function(e){ fehlerZeigen(prFehler(e)); });
}
function prZeile(titel, eintraege){
  var tr = el("tr" + ""), td = el("td");
  if(!eintraege.length){ tr.className = "leer"; add(td, el("span", "grau", "keine Sitzung")); }
  eintraege.forEach(function(e){ var d = e.pdf || e.word, a = el("a", "doc", e.monat == null ? "Alle Protokolle des Jahres" : e.art); a.href = d.url; a.target = "_blank"; a.rel = "noopener";
    add(td, add(el("div", "docreihe"), a, el("span", "chip" + (e.pdf ? "" : " grau"), e.pdf ? "PDF" : "Word"), e.art !== "Ausschusssitzung" ? el("span", "chip offen", "Sondertermin") : null)); });
  add(tr, el("td", null, titel), td); return tr;
}
function prFehler(e){
  if(e && (e.status === 403 || e.status === 404)) return "Kein Zugriff auf die Protokolle. Du musst Mitglied im Team „Sportfreunde Schneeberg 1928 e.V.“ sein – bitte bei der Verwaltung melden.";
  return fehlerText(e);
}

/* ---------- Vereinskalender ----------
 * Outlook-Kalender „Vereinskalender_Spfr1928“. Er ist in Outlook für die Ausschussmitglieder freigegeben;
 * das Portal findet ihn unter den eigenen Kalendern des angemeldeten Kontos (nach Annahme der Freigabe).
 * Anlegen, Ändern und Löschen nur, wenn Outlook dem Konto „Kann bearbeiten“ gibt (canEdit). Keine Einladungen. */
var KAL = { name: /vereinskalender/i, zone: "W. Europe Standard Time" };
var kalInfo = null, KAL_MONAT = null;
var KalLive = {
  finden: function(){ if(kalInfo) return Promise.resolve(kalInfo);
    return gf("/me/calendars?$select=id,name,canEdit&$top=200").then(function(r){ var c = ((r && r.value) || []).filter(function(x){ return KAL.name.test(x.name); })[0];
      if(!c){ var e = new Error("Kalender"); e.kal = true; throw e; } return kalInfo = {id: c.id, name: c.name, darf: !!c.canEdit}; }); },
  termine: function(von, bis){ return KalLive.finden().then(function(k){
    return gf("/me/calendars/" + encodeURIComponent(k.id) + "/calendarView?startDateTime=" + von + "&endDateTime=" + bis + "&$select=id,subject,start,end,isAllDay,location,bodyPreview&$orderby=start/dateTime&$top=500", {headers: {Prefer: 'outlook.timezone="' + KAL.zone + '"'}}); })
    .then(function(r){ return (r && r.value) || []; }); },
  speichern: function(id, daten){ return KalLive.finden().then(function(k){ var p = "/me/calendars/" + encodeURIComponent(k.id) + "/events";
    return id ? gf(p + "/" + encodeURIComponent(id), {method: "PATCH", body: daten}) : gf(p, {method: "POST", body: daten}); }); },
  loeschen: function(id){ return KalLive.finden().then(function(k){ return gf("/me/calendars/" + encodeURIComponent(k.id) + "/events/" + encodeURIComponent(id), {method: "DELETE"}); }); }
};
var KalTest = {
  liste: null,
  finden: function(){ return Promise.resolve({id: "test", name: "Vereinskalender_Spfr1928", darf: (/[?&]rolle=([a-z]+)/.exec(location.search) || [])[1] !== "gast"}); },
  termine: function(von, bis){ if(!KalTest.liste){ var j = new Date().getFullYear(), m = pad(new Date().getMonth() + 1);
      KalTest.liste = [{id: "1", subject: "Ausschusssitzung", start: {dateTime: j + "-" + m + "-03T19:30:00"}, end: {dateTime: j + "-" + m + "-03T21:30:00"}, isAllDay: false, location: {displayName: "Sportheim"}, bodyPreview: "Beispieldaten"},
        {id: "2", subject: "Arbeitseinsatz Sportplatz", start: {dateTime: j + "-" + m + "-14T00:00:00"}, end: {dateTime: j + "-" + m + "-15T00:00:00"}, isAllDay: true, location: {displayName: ""}, bodyPreview: ""}]; }
    window.__kal = window.__kal || [];
    return Promise.resolve(KalTest.liste.filter(function(t){ return t.start.dateTime.slice(0, 10) >= von.slice(0, 10) && t.start.dateTime.slice(0, 10) < bis.slice(0, 10); }).sort(function(a, b){ return a.start.dateTime < b.start.dateTime ? -1 : 1; })); },
  speichern: function(id, d){ window.__kal = window.__kal || []; window.__kal.push({aktion: id ? "ändern" : "anlegen", id: id, daten: d});
    var t = {id: id || String(Date.now()), subject: d.subject, start: d.start, end: d.end, isAllDay: d.isAllDay, location: d.location, bodyPreview: d.body ? d.body.content : ""};
    KalTest.liste = KalTest.liste.filter(function(x){ return x.id !== id; }).concat([t]); return Promise.resolve(t); },
  loeschen: function(id){ window.__kal.push({aktion: "löschen", id: id}); KalTest.liste = KalTest.liste.filter(function(x){ return x.id !== id; }); return Promise.resolve(); }
};
function KALQ(){ return TEST ? KalTest : KalLive; }
var WT = ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"];
function kalDatum(dt){ var m = /^(\d{4})-(\d{2})-(\d{2})T(\d{2}):(\d{2})/.exec(dt || ""); return m ? {j: +m[1], mo: +m[2], t: +m[3], h: m[4], mi: m[5], iso: m[1] + "-" + m[2] + "-" + m[3], zeit: m[4] + ":" + m[5]} : null; }
function isoPlus(iso, tage){ var d = isoZuDatum(iso); d.setDate(d.getDate() + tage); return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()); }
/* Termine im Ort (nur ansehen): Homepage 1928schneeberg.de („Termine JJJJ“) und Gemeinde (Kalender der Odenwald-Allianz, Schneeberg).
   Der Mac holt sie alle 4 Stunden (Tools/termine_extern.py) und legt sie im Team Liegenschaften ab: General/Kalender/Termine_im_Ort.json.
   Ohne Zugriff auf die Datei zeigt der Kalender einfach nur die Vereinstermine. */
var ORT_PFAD = "General/Kalender/Termine_im_Ort.json", ortCache = null;
/* Abo-Link der Gemeinde (Odenwald-Allianz, nur Schneeberg), geprüft am 24.11.2026 */
var ORT_ABO = "https://www.odenwald-allianz.de/kalender/feed.php?kommune=schneeberg";
/* .ics-Datei (RFC 5545) erzeugen und herunterladen. Termine: {uid, titel, start "JJJJ-MM-TT", ende (letzter Tag), von "HH:MM", bis "HH:MM", ort, notiz} */
function icsEsc(t){ return String(t || "").replace(/\r\n|\r/g, "\n").replace(/\\/g, "\\\\").replace(/;/g, "\;").replace(/,/g, "\\,").replace(/\n/g, "\\n"); }
function icsFalten(z){ var out = [], r = z; while(r.length > 60){ out.push(r.slice(0, 60)); r = " " + r.slice(60); } /* 60 Zeichen, damit auch Umlaute unter 75 Byte bleiben */ out.push(r); return out.join("\r\n"); }
function icsText(liste, name){
  var jetzt = new Date().toISOString().replace(/[-:]/g, "").slice(0, 15) + "Z", z = ["BEGIN:VCALENDAR", "VERSION:2.0", "PRODID:-//Sportfreunde Schneeberg 1928//Vereinsportal//DE", "CALSCALE:GREGORIAN", "METHOD:PUBLISH", "X-WR-CALNAME:" + icsEsc(name),
    "BEGIN:VTIMEZONE", "TZID:Europe/Berlin", "BEGIN:DAYLIGHT", "TZOFFSETFROM:+0100", "TZOFFSETTO:+0200", "TZNAME:CEST", "DTSTART:19700329T020000", "RRULE:FREQ=YEARLY;BYMONTH=3;BYDAY=-1SU", "END:DAYLIGHT",
    "BEGIN:STANDARD", "TZOFFSETFROM:+0200", "TZOFFSETTO:+0100", "TZNAME:CET", "DTSTART:19701025T030000", "RRULE:FREQ=YEARLY;BYMONTH=10;BYDAY=-1SU", "END:STANDARD", "END:VTIMEZONE"];
  var d = function(iso){ return iso.replace(/-/g, ""); }, zt = function(h){ return h.replace(":", "") + "00"; };
  liste.forEach(function(t){ var ende = t.ende || t.start;
    z.push("BEGIN:VEVENT", "UID:" + t.uid, "DTSTAMP:" + jetzt, icsFalten("SUMMARY:" + icsEsc(t.titel)));
    if(t.von){ var bis = t.bis || (("0" + Math.min(23, +t.von.slice(0, 2) + 2)).slice(-2) + t.von.slice(2));
      z.push("DTSTART;TZID=Europe/Berlin:" + d(t.start) + "T" + zt(t.von), "DTEND;TZID=Europe/Berlin:" + d(ende) + "T" + zt(bis)); }
    else z.push("DTSTART;VALUE=DATE:" + d(t.start), "DTEND;VALUE=DATE:" + d(isoPlus(ende, 1)));
    if(t.ort) z.push(icsFalten("LOCATION:" + icsEsc(t.ort))); if(t.notiz) z.push(icsFalten("DESCRIPTION:" + icsEsc(t.notiz)));
    z.push("END:VEVENT"); });
  z.push("END:VCALENDAR"); return z.join("\r\n") + "\r\n"; }
function icsLaden(dateiname, text){ var b = new Blob([text], {type: "text/calendar;charset=utf-8"}), a = document.createElement("a");
  a.href = URL.createObjectURL(b); a.download = dateiname; document.body.appendChild(a); a.click(); setTimeout(function(){ URL.revokeObjectURL(a.href); a.remove(); }, 1000); }
function icsAusOrt(t){ var z = /(\d{2}:\d{2})(?:–(\d{2}:\d{2}))?/.exec(t.zeit || "");
  return {uid: "ort-" + t.start + "-" + t.titel.replace(/[^a-z0-9]/gi, "").slice(0, 30) + "@1928schneeberg.de", titel: t.titel, start: t.start, ende: t.ende, von: z ? z[1] : "", bis: z && z[2] ? z[2] : "",
    ort: t.ort, notiz: [t.veranstalter, "Quelle: " + ({Gemeinde: "Gemeinde Schneeberg (Odenwald-Allianz)", Homepage: "Homepage 1928schneeberg.de", Spiel: "fussball.de", Training: "Übersicht Training_Spiel"}[t.quelle] || t.quelle)].filter(Boolean).join("\n")}; }
function icsAusOutlook(ev){ var a = kalDatum(ev.start.dateTime), e = kalDatum(ev.end.dateTime); if(!a) return null;
  return {uid: (ev.id || a.iso + ev.subject).replace(/[^a-z0-9]/gi, "").slice(-60) + "@vereinskalender.1928schneeberg.de", titel: ev.subject || "(ohne Titel)", start: a.iso,
    ende: ev.isAllDay ? (e ? isoPlus(e.iso, -1) : a.iso) : (e ? e.iso : a.iso), von: ev.isAllDay ? "" : a.zeit, bis: ev.isAllDay || !e ? "" : e.zeit,
    ort: (ev.location && ev.location.displayName) || "", notiz: ev.bodyPreview || ""}; }
function ortLaden(){
  if(ortCache) return ortCache;
  if(TEST){ var j = new Date().getFullYear(), m = pad(new Date().getMonth() + 1);
    return ortCache = Promise.resolve({termine: [
      {quelle: "Gemeinde", titel: "Adventsglühwein", start: j + "-" + m + "-03", ende: j + "-" + m + "-03", zeit: "16:30", ort: "Dorfwiesenhaus", veranstalter: "Musikverein (Beispiel)", link: "#"},
      {quelle: "Homepage", titel: "Arbeitseinsatz", start: j + "-" + m + "-14", ende: j + "-" + m + "-14", zeit: "", ort: "", veranstalter: "Sportfreunde Schneeberg", link: "#"},
      {quelle: "Homepage", titel: "Jugendturnier", start: j + "-" + m + "-20", ende: j + "-" + m + "-21", zeit: "", ort: "", veranstalter: "Sportfreunde Schneeberg", link: "#"},
      {quelle: "Spiel", titel: "Verein A : Verein B (Beispiel)", start: j + "-" + m + "-22", ende: j + "-" + m + "-22", zeit: "15:00", ort: "", veranstalter: "Herren · A Klasse", link: "#"},
      {quelle: "Spiel", titel: "Verein C : Verein D (Absetzung)", start: j + "-" + m + "-08", ende: j + "-" + m + "-08", zeit: "11:30", ort: "", veranstalter: "E-Junioren · Gruppe", link: "#", abgesetzt: true}]}); }
  return ortCache = finden().then(function(i){ return gf("/drives/" + i.drive + "/root:/" + pfadK(ORT_PFAD)); })
    .then(function(it){ return fetch(it["@microsoft.graph.downloadUrl"]); })
    .then(function(r){ if(!r.ok) throw new Error("Datei " + r.status); return r.json(); })
    .catch(function(){ ortCache = null; return null; });
}
/* Zuschaltbare Ebenen im Vereinskalender (je Browser gemerkt): Termine im Ort (Gemeinde, Homepage), Spiele (fussball.de), Training (Übersicht Training_Spiel) */
function ebeneLesen(k, std){ try{ var v = localStorage.getItem(k); return v ? v === "an" : std; }catch(_){ return std; } }
var EBENEN = {ort: ebeneLesen("spfrOrtTermine", false), spiele: ebeneLesen("spfrSpiele", true), training: ebeneLesen("spfrTraining", false)};
var EBENE_KEY = {ort: "spfrOrtTermine", spiele: "spfrSpiele", training: "spfrTraining"};
/* Trainingstermine eines Monats aus der „Übersicht Training_Spiel“ (Team Jugend): Zeilen mit „Training“ in Spalte B,
   Wochentage aus der Kopfzeile (Montag …), Zelle = Uhrzeit (z. B. „17.00 - 18.30“, „19 -20.30 Uhr“, „A - 18.30-20.00“, „x“).
   Ferien, Winterpause und Saisonstart (Bemerkungen) sind nicht berücksichtigt. */
function trainingImMonat(plan, j, mo){
  if(!plan || !plan.werte) return [];
  var w = plan.werte, kopf = -1, tage = {}, WTAG = ["sonntag", "montag", "dienstag", "mittwoch", "donnerstag", "freitag", "samstag"];
  for(var i = 0; i < Math.min(8, w.length); i++){ (w[i] || []).forEach(function(c, k){ var x = WTAG.indexOf(txt(c).toLowerCase()); if(x > -1){ tage[k] = x; kopf = i; } }); if(kopf > -1) break; }
  if(kopf < 0) return [];
  var out = [], team = "", tageImMonat = new Date(j, mo, 0).getDate();
  for(var r = kopf + 1; r < w.length; r++){ var z = w[r] || []; if(txt(z[0])) team = txt(z[0]); if(!/training/i.test(txt(z[1])) || !team) continue;
    Object.keys(tage).forEach(function(k){ var zelle = txt(z[k]); if(!zelle) return;
      var m = /(\d{1,2})(?:[.:](\d{2}))?\s*(?:Uhr)?\s*(?:-|–|bis)\s*(\d{1,2})(?:[.:](\d{2}))?/.exec(zelle) || /(\d{1,2})[.:](\d{2})/.exec(zelle);
      var von = m ? pad(+m[1]) + ":" + (m[2] || "00") : "", bis = m && m[3] ? pad(+m[3]) + ":" + (m[4] || "00") : "";
      var rest = zelle.replace(/\d{1,2}([.:]\d{2})?|uhr|-|–|bis/gi, "").trim();
      for(var t = 1; t <= tageImMonat; t++){ var d = new Date(j, mo - 1, t); if(d.getDay() !== tage[k]) continue;
        out.push({quelle: "Training", titel: "Training " + team, start: j + "-" + pad(mo) + "-" + pad(t), ende: j + "-" + pad(mo) + "-" + pad(t),
          zeit: von ? von + (bis ? "–" + bis : "") : "", ort: "", veranstalter: (rest && !/^x$/i.test(rest) ? "Übersicht: „" + zelle + "“" : (von ? "" : "Uhrzeit laut Übersicht offen")), link: plan.web || ""}); } }); }
  return out; }
/* gleicher Termin wie im Vereinskalender? (gleicher Tag und ein gemeinsames Wort ab 5 Buchstaben, z. B. „Schlachtfest“) */
function ortDoppelt(t, liste){ var w = (t.titel.toLowerCase().match(/[a-zäöüß]{5,}/g) || []);
  return liste.some(function(ev){ var a = kalDatum(ev.start.dateTime); if(!a || a.iso !== t.start) return false; var s2 = (ev.subject || "").toLowerCase(); return w.some(function(x){ return s2.indexOf(x) > -1; }); }); }
function seiteKalender(s, monatTeil){
  pfad([["Start", "#/"], ["Vereinskalender"]]);
  ladeHinweis(s);
  var heute = new Date(), mm = /^(\d{4})-(\d{2})$/.exec(monatTeil || "") || /^(\d{4})-(\d{2})$/.exec(KAL_MONAT || "");
  var j = mm ? +mm[1] : heute.getFullYear(), mo = mm ? +mm[2] : heute.getMonth() + 1; KAL_MONAT = j + "-" + pad(mo);
  var von = j + "-" + pad(mo) + "-01T00:00:00", nj = mo === 12 ? j + 1 : j, nm = mo === 12 ? 1 : mo + 1, bis = nj + "-" + pad(nm) + "-01T00:00:00";
  var vj = mo === 1 ? j - 1 : j, vm = mo === 1 ? 12 : mo - 1;
  KALQ().finden().then(function(k){ return Promise.all([KALQ().termine(von, bis), ortLaden(), EBENEN.training ? MSQ().laden().catch(function(){ return null; }) : null]).then(function(x){ var liste = x[0], ort = x[1], ms = x[2];
    s.textContent = "";
    add(s, el("h1", null, "Vereinskalender"), el("p", "lead", k.darf ? "Termine des Vereins, z. B. Ausschusssitzungen. Du kannst Termine anlegen, ändern und löschen – das landet direkt im Outlook-Kalender." : "Termine des Vereins, z. B. Ausschusssitzungen. Du kannst hier nur lesen."));
    var kopf = el("div", "reihe monat"), zur = el("a", "btn klein", "‹ " + MONATE[vm - 1]), vor = el("a", "btn klein", MONATE[nm - 1] + " ›");
    zur.href = "#/kalender/" + vj + "-" + pad(vm); vor.href = "#/kalender/" + nj + "-" + pad(nm);
    var heuteL = el("a", "btn klein", "Heute"); heuteL.href = "#/kalender/" + heute.getFullYear() + "-" + pad(heute.getMonth() + 1);
    add(kopf, zur, el("h2", null, MONATE[mo - 1] + " " + j), vor, heuteL, el("span", "sp"), k.darf ? btn("primary", "+ Neuer Termin", function(){ kalBearbeiten(null, j + "-" + pad(mo) + "-" + pad(Math.min(28, heute.getDate()))); }) : null);
    add(s, kopf);
    /* Termine im Ort, die in diesen Monat fallen (ohne die, die schon im Vereinskalender stehen) */
    var mVon = von.slice(0, 10), mBis = bis.slice(0, 10);
    var alleExtern = (ort && ort.termine ? ort.termine : []).concat(EBENEN.training && ms ? trainingImMonat(ms.plan, j, mo) : []);
    var imOrt = alleExtern.filter(function(t){ var eb = t.quelle === "Spiel" ? "spiele" : (t.quelle === "Training" ? "training" : "ort");
      return EBENEN[eb] && t.start < mBis && (t.ende || t.start) >= mVon && !ortDoppelt(t, liste); });
    var leiste = el("div", "ebenen"); add(leiste, el("span", "grau", "Zusätzlich zeigen (nur ansehen):"));
    [["ort", "🏛 Termine im Ort"], ["spiele", "⚽ Spiele"], ["training", "🏃 Training"]].forEach(function(e){
      var b = el("button", "ebene" + (EBENEN[e[0]] ? " an" : ""), (EBENEN[e[0]] ? "✓ " : "") + e[1]); b.type = "button"; b.setAttribute("aria-pressed", EBENEN[e[0]] ? "true" : "false");
      b.addEventListener("click", function(){ EBENEN[e[0]] = !EBENEN[e[0]]; try{ localStorage.setItem(EBENE_KEY[e[0]], EBENEN[e[0]] ? "an" : "aus"); }catch(_){} route(); }); add(leiste, b); });
    add(s, leiste);
    if(EBENEN.training && !(ms && ms.plan)) add(s, el("p", "grau", "Training: Die „Übersicht Training_Spiel“ im Team „TEAM Jugend“ ist für dein Konto nicht erreichbar."));
    var ortTage = {}; imOrt.filter(function(t){ return t.quelle === "Gemeinde" || t.quelle === "Homepage"; }).forEach(function(t){ for(var d0 = t.start; d0 <= (t.ende || t.start); d0 = isoPlus(d0, 1)) (ortTage[d0] = ortTage[d0] || []).push(t); });
    var eintraege = liste.map(function(ev){ var a = kalDatum(ev.start.dateTime); return {art: "verein", ev: ev, iso: a ? a.iso : "", zeit: ev.isAllDay ? "" : (a ? a.zeit : "")}; })
      .concat(imOrt.map(function(t){ return {art: "ort", t: t, iso: t.start, zeit: t.zeit || ""}; }))
      .sort(function(a, b){ return a.iso !== b.iso ? (a.iso < b.iso ? -1 : 1) : (a.zeit < b.zeit ? -1 : (a.zeit > b.zeit ? 1 : 0)); });
    if(!eintraege.length){ add(s, el("p", "lead", "Keine Termine in diesem Monat.")); kalAnleitung(s); return; }
    var t = el("table", "tabelle kal"), tb = el("tbody");
    add(t, add(el("thead"), add(el("tr"), el("th", null, "Datum"), el("th", null, "Uhrzeit"), el("th", null, "Termin"), el("th", "ort", "Ort"), el("th", null, ""))), tb);
    eintraege.forEach(function(en){
      if(en.art === "ort"){ var t0 = en.t, d1 = isoZuDatum(t0.start), tg = WT[d1.getDay()] + ", " + t0.start.slice(8, 10) + "." + t0.start.slice(5, 7) + ".";
        if(t0.ende && t0.ende !== t0.start) tg += " – " + t0.ende.slice(8, 10) + "." + t0.ende.slice(5, 7) + ".";
        var QU = {Gemeinde: ["gem", "🏛 Gemeinde"], Homepage: ["hp", "🌐 Homepage"], Spiel: ["sp", "⚽ Spiel"], Training: ["tr", "🏃 Training"]}[t0.quelle] || ["hp", t0.quelle];
        var ti = el("td", "termin"); add(ti, el("span", "chip quelle " + QU[0], QU[1]), " ", el("b", null, t0.quelle === "Training" ? t0.titel.replace(/^Training /, "") : t0.titel));
        if(t0.quelle === "Spiel" && t0.link){ var fl2 = el("a", "notiz", "fussball.de ›"); fl2.href = t0.link; fl2.target = "_blank"; fl2.rel = "noopener"; add(ti, " ", fl2); }
        if(t0.ort) add(ti, el("div", "notiz ortm", "📍 " + t0.ort)); if(t0.veranstalter) add(ti, el("div", "notiz", t0.veranstalter));
        var akt = el("td", "z knoepfe");
        add(akt, btn("klein", "📅 .ics", (function(t1){ return function(){ icsLaden(t1.start + " " + t1.titel.replace(/[\\/:*?"<>|]/g, "").slice(0, 40) + ".ics", icsText([icsAusOrt(t1)], t1.titel)); }; })(t0)));
        if(k.darf && t0.quelle !== "Training") add(akt, btn("klein", "→ Vereinskalender", (function(t1){ return function(){ var z = /(\d{2}:\d{2})(?:–(\d{2}:\d{2}))?/.exec(t1.zeit || "");
          kalBearbeiten({vorlage: true, subject: t1.titel, isAllDay: !z, start: {dateTime: t1.start + "T" + (z ? z[1] : "00:00") + ":00"}, end: {dateTime: (z ? t1.start : isoPlus(t1.ende || t1.start, 1)) + "T" + (z ? (z[2] || pad(Math.min(23, +z[1].slice(0, 2) + 2)) + z[1].slice(2)) : "00:00") + ":00"},
            location: {displayName: t1.ort}, bodyPreview: [t1.veranstalter, "Übernommen aus: " + ({Gemeinde: "Gemeinde Schneeberg", Homepage: "Homepage", Spiel: "fussball.de", Training: "Übersicht Training_Spiel"}[t1.quelle] || t1.quelle)].filter(Boolean).join("\n")}); }; })(t0)));
        var tro = el("tr", "imort" + (t0.abgesetzt ? " abgesetzt" : "") + (t0.quelle === "Training" ? " training" : "")); add(tro, el("td", null, tg), el("td", null, t0.zeit || (t0.quelle === "Training" ? "Zeit offen" : "ganztägig")), ti, el("td", "ort", t0.ort), akt); add(tb, tro); return; }
      var ev = en.ev;
      var a = kalDatum(ev.start.dateTime), e = kalDatum(ev.end.dateTime); if(!a) return;
      var d = isoZuDatum(a.iso), zeit = ev.isAllDay ? "ganztägig" : a.zeit + (e ? "–" + e.zeit : "");
      var tag = WT[d.getDay()] + ", " + pad(a.t) + "." + pad(a.mo) + ".";
      if(ev.isAllDay && e && isoPlus(a.iso, 1) !== e.iso){ var ende = isoZuDatum(isoPlus(e.iso, -1)); tag += " – " + pad(ende.getDate()) + "." + pad(ende.getMonth() + 1) + "."; }
      var tit = el("td", "termin"); add(tit, el("b", null, ev.subject || "(ohne Titel)")); var fe = festVonTitel(ev.subject); if(fe){ var fl = el("a", "chip festlink", fe.sym + " " + fe.name + " " + a.j + " ›"); fl.href = vaLink(fe, a.j); add(tit, " ", fl); } var ortT = (ev.location && ev.location.displayName) || ""; if(ortT) add(tit, el("div", "notiz ortm", "📍 " + ortT)); if(ev.bodyPreview) add(tit, el("div", "notiz", ev.bodyPreview)); if(ortTage[a.iso]) add(tit, el("div", "notiz konflikt", "⚠ Am selben Tag im Ort: " + ortTage[a.iso].map(function(x){ return x.titel; }).join(", ")));
      var tr = el("tr"); add(tr, el("td", null, tag), el("td", null, zeit), tit, el("td", "ort", ortT),
        add(el("td", "z"), k.darf ? btn("klein", "Ändern", function(){ kalBearbeiten(ev); }) : null));
      add(tb, tr); });
    add(s, add(el("div", "scroll"), t));
    kalAnleitung(s);
  }); }).catch(function(e){ fehlerZeigen(kalFehler(e)); });
}
/* Unter dem Kalender: Export als .ics und Anleitung zum Abonnieren */
function kalAnleitung(s){
  /* standardmäßig zugeklappt, damit der Kalender nicht überfrachtet wirkt */
  var box = el("details", "karte anleitung zu");
  var exp = btn("", "📅 Vereinstermine der nächsten 12 Monate als .ics", function(){ exp.disabled = true;
    var h = new Date(), von = h.getFullYear() + "-" + pad(h.getMonth() + 1) + "-01T00:00:00", bis = (h.getFullYear() + 1) + "-" + pad(h.getMonth() + 1) + "-01T00:00:00";
    KALQ().termine(von, bis).then(function(l){ var liste = l.map(icsAusOutlook).filter(Boolean);
      if(!liste.length){ zeigeToast("Keine Termine in den nächsten 12 Monaten."); return; }
      icsLaden("Vereinskalender Spfr 1928.ics", icsText(liste, "Vereinskalender Spfr 1928")); zeigeToast(liste.length + " Termine exportiert ✓"); })
      .catch(function(e){ zeigeToast(kalFehler(e)); }).then(function(){ exp.disabled = false; }); });
  var abo = el("a", "btn", "🏛 Gemeinde-Kalender abonnieren"); abo.href = ORT_ABO.replace(/^https:/, "webcal:");
  var kopie = btn("klein", "Abo-Link kopieren", function(){ (navigator.clipboard ? navigator.clipboard.writeText(ORT_ABO) : Promise.reject()).then(function(){ zeigeToast("Link kopiert ✓"); }, function(){ prompt("Abo-Link der Gemeinde:", ORT_ABO); }); });
  function schritt(titel, teile){ var d = el("details"), su = el("summary", null, titel); add(d, su); teile.forEach(function(x){ add(d, typeof x === "string" ? el("p", null, x) : x); }); return d; }
  function liste(punkte){ var ol = el("ol"); punkte.forEach(function(x){ add(ol, el("li", null, x)); }); return ol; }
  add(box, el("summary", "titel", "📲 Kalender aufs Handy oder in Outlook holen (Export, Abo, Anleitung)"),
    add(el("div", "reihe"), exp, abo, kopie),
    schritt("1. Vereinskalender live in Outlook (für alle Vereinskonten, empfohlen)", [
      "Alle Vereinskonten (…@1928schneeberg.de) haben am 24.11.2026 eine Freigabe-Einladung per Mail bekommen: lesen dürfen alle, eintragen und ändern die Verwaltung und einzelne Ausschussmitglieder.",
      liste(["In deinem Vereinskonto die Freigabe-Mail zum Kalender „Vereinskalender_Spfr1928“ öffnen und annehmen.",
        "Danach steht „Vereinskalender_Spfr1928“ in Outlook (PC, Web und Outlook-App auf dem Handy) in deiner Kalenderliste. Änderungen kommen von selbst.",
        "Mail nicht gefunden oder neu dabei? Bei der Verwaltung melden, dann kommt eine neue Einladung."])]),
    schritt("2. Einmalig als .ics-Datei (Stand von heute)", [
      "Knopf „Vereinstermine … als .ics“ oben drücken. Die Datei enthält alle Vereinstermine der nächsten 12 Monate.",
      liste(["iPhone/iPad: Die heruntergeladene Datei öffnen und die Termine zum Kalender hinzufügen.", "Android: Die Datei mit der Kalender-App öffnen.",
        "Outlook am PC: Die Datei doppelklicken oder per Drag-and-drop in den Kalender ziehen."]),
      "Wichtig: Das ist eine Kopie. Spätere Änderungen kommen nicht automatisch nach – dann neu herunterladen. Einzelne Termine im Ort gibt es über „📅 .ics“ in der jeweiligen Zeile."]),
    schritt("3. Gemeinde-Termine abonnieren (aktualisiert sich selbst)", [
      "Die Gemeinde stellt ihren Schneeberg-Kalender als Abo bereit. Der Kalender aktualisiert sich dann von selbst.",
      liste(["iPhone/iPad: „🏛 Gemeinde-Kalender abonnieren“ antippen und das Abonnement bestätigen.",
        "Outlook im Web: Abo-Link kopieren, dann im Kalender „Kalender hinzufügen“ › „Aus dem Internet abonnieren“ und den Link einfügen.",
        "Google-Kalender: Abo-Link kopieren, dann „Weitere Kalender“ › „Per URL“ und den Link einfügen."]),
      "Hinweis: Die genauen Menübezeichnungen können je nach Version und Sprache abweichen."]));
  add(s, box); }
function kalBearbeiten(ev, isoVorschlag){
  /* ev.vorlage = neuer Termin mit vorausgefüllten Feldern (z. B. aus „Termine im Ort“) */
  var neu = !ev || !!ev.vorlage;
  var d = el("dialog"), f = el("form", "karte"); f.noValidate = true;
  var a = ev && kalDatum(ev.start.dateTime), e = ev && kalDatum(ev.end.dateTime);
  function feld(t, typ, v, cls){ var i = el("input"); i.type = typ; i.value = v || ""; var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); l._i = i; return l; }
  var fT = feld("Titel", "text", ev ? ev.subject : "", "w2"), fD = feld("Datum", "date", a ? a.iso : isoVorschlag),
    fGanz = el("input"); fGanz.type = "checkbox"; fGanz.checked = !!(ev && ev.isAllDay);
  var endeIso = ev && ev.isAllDay && e ? isoPlus(e.iso, -1) : (a ? a.iso : "");
  var fBisD = feld("Bis Datum (mehrtägig)", "date", ev && ev.isAllDay && endeIso !== a.iso ? endeIso : ""),
    fVon = feld("Beginn", "time", a && !ev.isAllDay ? a.zeit : "19:30"), fBis = feld("Ende", "time", e && !ev.isAllDay ? e.zeit : "21:00"),
    fO = feld("Ort", "text", ev && ev.location ? ev.location.displayName : "", "w2"),
    fN = el("textarea"); fN.rows = 3; fN.value = ev && ev.bodyPreview ? ev.bodyPreview : "";
  var lGanz = add(el("label", "fld haken"), fGanz, " Ganztägig"), lN = add(el("label", "fld w2", "Notiz"), fN);
  function sicht(){ fVon.hidden = fBis.hidden = fGanz.checked; fBisD.hidden = !fGanz.checked; }
  fGanz.addEventListener("change", sicht); sicht();
  var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
  var loe = !neu ? btn("gefahr", "Löschen", function(){
    if(!confirm("Termin „" + (ev.subject || "") + "“ wirklich löschen? Er verschwindet für alle aus dem Vereinskalender.")) return;
    loe.disabled = true; KALQ().loeschen(ev.id).then(function(){ d.close(); d.remove(); zeigeToast("Termin gelöscht"); route(); })
      .catch(function(x){ loe.disabled = false; add(f, el("div", "fehler", kalFehler(x))); }); }) : null;
  add(f, el("h2", null, !neu ? "Termin ändern" : (ev ? "In den Vereinskalender übernehmen" : "Neuer Termin")), add(el("div", "formular"), fT, fD, lGanz, fVon, fBis, fBisD, fO, lN),
    add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ d.close(); d.remove(); }), el("span", "sp"), loe));
  add(d, f); document.body.appendChild(d); d.showModal(); fT._i.focus();
  f.addEventListener("submit", function(x){ x.preventDefault();
    var titel = fT._i.value.trim(), tag = fD._i.value; if(!titel || !tag){ zeigeToast("Bitte Titel und Datum eintragen."); return; }
    var daten = {subject: titel, isAllDay: fGanz.checked, location: {displayName: fO._i.value.trim()}, body: {contentType: "text", content: fN.value.trim()}};
    if(fGanz.checked){ var bisTag = fBisD._i.value && fBisD._i.value >= tag ? fBisD._i.value : tag;
      daten.start = {dateTime: tag + "T00:00:00", timeZone: KAL.zone}; daten.end = {dateTime: isoPlus(bisTag, 1) + "T00:00:00", timeZone: KAL.zone}; }
    else { var v = fVon._i.value || "19:30", b = fBis._i.value || v; if(b <= v){ zeigeToast("Das Ende muss nach dem Beginn liegen."); return; }
      daten.start = {dateTime: tag + "T" + v + ":00", timeZone: KAL.zone}; daten.end = {dateTime: tag + "T" + b + ":00", timeZone: KAL.zone}; }
    if(!neu && fN.value.trim() === (ev.bodyPreview || "").trim()) delete daten.body; /* Vorschau ist gekürzt: unverändert nie zurückschreiben */
    ok.disabled = true;
    KALQ().speichern(!neu ? ev.id : null, daten).then(function(){ d.close(); d.remove(); zeigeToast(titel + " gespeichert ✓"); KAL_MONAT = tag.slice(0, 7); var ziel = "#/kalender/" + KAL_MONAT; if(location.hash !== ziel) location.hash = ziel; else route(); })
      .catch(function(y){ ok.disabled = false; add(f, el("div", "fehler", kalFehler(y))); });
  });
}
function kalFehler(e){
  if(e && e.kal) return "Der Vereinskalender ist für dein Konto noch nicht sichtbar. Er muss dir in Outlook freigegeben sein und du musst die Freigabe-Einladung in Outlook angenommen haben – bitte bei der Verwaltung melden.";
  if(e && (e.status === 403 || e.status === 404)) return "Kein Zugriff auf den Vereinskalender (oder keine Bearbeitungsrechte) – bitte bei der Verwaltung melden.";
  return fehlerText(e);
}

/* ---------- Aufgaben Liegenschaften (Planner, vorerst nur anzeigen) ----------
 * Plan im Team „TEAM Liegenschaften“ (Gruppe mailNickname TEAMLiegenschaften). Bevorzugt der Plan mit „Aufgaben“ im Titel,
 * sonst der erste Plan. Gepflegt wird in Planner (Teams); das Portal zeigt den Stand für die monatliche Ausschusssitzung. */
var AU = { gruppe: "TEAMLiegenschaften", titel: /aufgaben/i };
var AU_FILTER = "offen";
function alle(pfadA){ var out = []; function weiter(u){ return gf(u).then(function(r){ out = out.concat((r && r.value) || []); return r && r["@odata.nextLink"] ? weiter(r["@odata.nextLink"]) : out; }); } return weiter(pfadA); }
var AuLive = {
  laden: function(){
    return gf("/groups?$filter=" + encodeURIComponent("mailNickname eq '" + AU.gruppe + "'") + "&$select=id").then(function(r){
      var g = r && r.value && r.value[0]; if(!g){ var e = new Error("Gruppe"); e.status = 404; throw e; }
      return gf("/groups/" + g.id + "/planner/plans?$select=id,title").then(function(p){
        var plaene = (p && p.value) || [], plan = plaene.filter(function(x){ return AU.titel.test(x.title); })[0] || plaene[0];
        if(!plan) return {plan: null};
        return Promise.all([alle("/planner/plans/" + plan.id + "/tasks"), alle("/planner/plans/" + plan.id + "/buckets"), alle("/groups/" + g.id + "/members?$select=id,displayName")])
          .then(function(x){ var leute = {}; x[2].forEach(function(m){ leute[m.id] = m.displayName; });
            return {plan: plan, aufgaben: x[0], buckets: x[1], leute: leute}; }); }); }); }
};
var AuTest = {
  laden: function(){ var j = new Date().getFullYear();
    return Promise.resolve({plan: {id: "p", title: "Liegenschaften – Aufgaben"}, leute: {u1: "Max Muster", u2: "Erika Beispiel"},
      buckets: [{id: "b1", name: "Sportheim", orderHint: "1"}, {id: "b2", name: "Sportplatz", orderHint: "2"}, {id: "b3", name: "Sonstiges", orderHint: "3"}],
      aufgaben: [
        {id: "t1", bucketId: "b1", title: "Beispiel: Feuchtigkeit Treppenhaus prüfen", percentComplete: 50, priority: 1, dueDateTime: (j - 1) + "-12-01T00:00:00Z", assignments: {u1: {}}},
        {id: "t2", bucketId: "b2", title: "Beispiel: Torbefestigungen erneuern", percentComplete: 0, priority: 5, dueDateTime: null, assignments: {u2: {}}},
        {id: "t3", bucketId: "b2", title: "Beispiel: Motorsensen warten", percentComplete: 0, priority: 5, dueDateTime: j + 1 + "-03-15T00:00:00Z", assignments: {}},
        {id: "t4", bucketId: "b3", title: "Beispiel: Bandenwerbung abrechnen", percentComplete: 100, priority: 5, dueDateTime: null, completedDateTime: j + "-10-02T10:00:00Z", assignments: {u1: {}}}]}); }
};
function AUQ(){ return TEST ? AuTest : AuLive; }
function auLink(t){ return "https://tasks.office.com/" + CFG.tenantId + "/Home/Task/" + t.id + "?Type=TaskLink"; }
function auPlanLink(p){ return "https://tasks.office.com/" + CFG.tenantId + "/Home/PlanViews/" + p.id + "?Type=PlanLink"; }
function auStatus(t){ return t.percentComplete >= 100 ? "erledigt" : (t.percentComplete > 0 ? "in Arbeit" : "offen"); }
function auAmpel(st, titel){ var a = el("span", "ampel klein"); a.title = titel || ""; ["rot", "gelb", "gruen"].forEach(function(f, i){ add(a, el("i", f + (i === st ? " an" : ""))); }); return a; }
function auDatum(dt){ var m = /^(\d{4})-(\d{2})-(\d{2})/.exec(dt || ""); return m ? m[3] + "." + m[2] + "." + m[1] : ""; }
function seiteAufgaben(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Aufgaben"]]);
  ladeHinweis(s);
  AUQ().laden().then(function(D){
    s.textContent = "";
    add(s, el("h1", null, "Aufgaben Liegenschaften"));
    erinnerungenKarte(s);
    add(s, el("h2", null, "Aus Planner"));
    if(!D.plan){ add(s, el("p", "lead", "Es gibt noch keinen Planner-Plan im Team „TEAM Liegenschaften“."),
      el("div", "hinweis", "Anlegen in Teams: Team „TEAM Liegenschaften“ › Kanal „General“ › „+“ › Planner › neuer Plan „Liegenschaften – Aufgaben“. Danach erscheinen die Aufgaben hier automatisch.")); return; }
    var heute = new Date().toISOString().slice(0, 10);
    var lead = el("p", "lead", "Stand aus Planner („" + D.plan.title + "“) für die monatliche Ausschusssitzung. Bearbeitet wird in Planner. ");
    var pl = el("a", null, "Plan in Planner öffnen"); pl.href = auPlanLink(D.plan); pl.target = "_blank"; pl.rel = "noopener"; add(lead, pl); add(s, lead);
    var zaehl = {offen: 0, "in Arbeit": 0, erledigt: 0, ueber: 0};
    D.aufgaben.forEach(function(t){ var st = auStatus(t); zaehl[st]++; if(st !== "erledigt" && t.dueDateTime && t.dueDateTime.slice(0, 10) < heute) zaehl.ueber++; });
    var c = el("div", "summe"); [["offen", zaehl.offen], ["in Arbeit", zaehl["in Arbeit"]], ["überfällig", zaehl.ueber], ["erledigt", zaehl.erledigt]].forEach(function(k){ add(c, add(el("span"), k[0] + " ", el("b", null, String(k[1])))); }); add(s, c);
    var filter = el("select"); filter.style.maxWidth = "220px";
    [["offen", "Alle offenen"], ["ueber", "Überfällig"], ["alle", "Alle"], ["erledigt", "Erledigt"]].forEach(function(o){ var op = el("option", null, o[1]); op.value = o[0]; add(filter, op); });
    filter.value = AU_FILTER;
    add(s, add(el("div", "reihe"), add(el("label", "fld", "Anzeigen"), filter), btn("klein", "Drucken für die Sitzung", function(){ window.print(); })));
    var box = el("div"); add(s, box);
    var buckets = D.buckets.slice().sort(function(a, b){ return (a.orderHint || "") < (b.orderHint || "") ? -1 : 1; }), namen = {};
    buckets.forEach(function(b){ namen[b.id] = b.name; });
    /* Matrix-Darstellung wie Schlüssel/Inventar: eine Tabelle, Buckets als grüne Gruppenzeilen, Stand als Ampel
       (rot offen, gelb in Arbeit, grün erledigt). Antippen öffnet die Aufgabe in Planner. */
    function zeigen(){ box.textContent = ""; AU_FILTER = filter.value; var n = 0;
      var t = el("table", "matrix aufg2"), tb = el("tbody");
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Aufgabe"), el("th", "breit", "Zuständig"), el("th", "m dat", "Fällig"), el("th", "m amp", "Stand"), el("th", "pf"))), tb);
      var gruppen = buckets.map(function(b){ return b.id; }).concat(["?"]);
      gruppen.forEach(function(bid){
        var liste = D.aufgaben.filter(function(t){ var b = namen[t.bucketId] ? t.bucketId : "?"; if(b !== bid) return false; var st = auStatus(t);
          if(AU_FILTER === "offen") return st !== "erledigt"; if(AU_FILTER === "erledigt") return st === "erledigt";
          if(AU_FILTER === "ueber") return st !== "erledigt" && t.dueDateTime && t.dueDateTime.slice(0, 10) < heute; return true; });
        if(!liste.length) return;
        liste.sort(function(a, b){ return (a.dueDateTime || "9999") < (b.dueDateTime || "9999") ? -1 : 1; });
        add(tb, add(el("tr", "gr"), el("td", null, (namen[bid] || "Ohne Bucket") + " · " + liste.length))); tb.lastChild.firstChild.colSpan = 5;
        liste.forEach(function(a){ n++;
          var st = auStatus(a), ueber = st !== "erledigt" && a.dueDateTime && a.dueDateTime.slice(0, 10) < heute;
          var wer = Object.keys(a.assignments || {}).map(function(id){ return D.leute[id] || ""; }).filter(Boolean).join(", ");
          var nm = el("th"); add(nm, add(el("b"), a.priority <= 1 ? el("span", "dring", "!") : null, a.title)); add(nm, el("small", "nurhandy", wer || "niemand zugewiesen"));
          var tr = el("tr", st === "erledigt" ? "aus" : null);
          add(tr, nm, el("td", "breit", wer || "–"), el("td", "m dat" + (ueber ? " faellig" : ""), auDatum(a.dueDateTime) || "–"),
            add(el("td", "m amp"), auAmpel(st === "erledigt" ? 2 : (st === "in Arbeit" ? 1 : 0), st)), el("td", "pf", "›"));
          matrixKlick(tr, function(){ window.open(auLink(a), "_blank", "noopener"); }); tr.title = "In Planner öffnen";
          add(tb, tr); }); });
      if(!n){ add(box, el("p", "lead", "Keine Aufgaben in dieser Ansicht.")); return; }
      add(box, add(el("div", "scroll"), t)); }
    filter.addEventListener("change", zeigen); zeigen();
  }).catch(function(e){ fehlerZeigen(e && (e.status === 403 || e.status === 404) ? "Kein Zugriff auf die Aufgaben. Du musst Mitglied im Team „TEAM Liegenschaften“ sein – bitte bei der Verwaltung melden." : fehlerText(e)); });
}

/* ---------- Erinnerungen (iCloud-Liste, vom Mac abgeglichen) ----------
 * Der Mac liest alle 4 Stunden die Erinnerungsliste (Tools/erinnerungen_parser.py, mit Unteraufgaben und Zuständigen)
 * und lädt sie als JSON ins Team „TEAM - Liegenschaften“ (Tools/erinnerungen_upload.py). Das Portal liest die Datei nur.
 * Bearbeitet wird in der Erinnerungen-App. */
var ER_PFAD = "General/Aufgabenliste/Erinnerungen_offen.json";
var ER_FILTER = "alle";
function erinnerungenLaden(){
  if(TEST){ var j = new Date().getFullYear(); return Promise.resolve({liste: "Beispielliste", offen: 5, stand: j + "-11-24T15:00+01:00", aufgaben: [
    {titel: "Beispiel: Mülltonne raus", faellig: j + "-12-14T20:30", prioritaet: "hoch", notiz: "", zustaendig: [], anhaenge: 0, unteraufgaben: []},
    {titel: "Beispiel: Arbeitseinsatz", faellig: null, prioritaet: "", notiz: "", zustaendig: [], anhaenge: 0, unteraufgaben: [
      {titel: "Steine setzen", notiz: "", zustaendig: [], anhaenge: 1, unteraufgaben: []},
      {titel: "Torbefestigung anschweißen", notiz: "hinteres Tor", zustaendig: ["Max"], anhaenge: 0, unteraufgaben: []}]},
    {titel: "Beispiel: Torbefestigungen", faellig: (j - 1) + "-10-01", prioritaet: "hoch", notiz: "Netzhaken fehlen", zustaendig: ["Erika"], anhaenge: 0, unteraufgaben: []}]}); }
  return finden().then(function(i){ return gf("/drives/" + i.drive + "/root:/" + pfadK(ER_PFAD) + ""); })
    .then(function(it){ return fetch(it["@microsoft.graph.downloadUrl"]); })
    .then(function(r){ if(!r.ok){ var e = new Error("Datei " + r.status); e.status = r.status; throw e; } return r.json(); });
}
function erFaellig(f){ if(!f) return ""; var m = /^(\d{4})-(\d{2})-(\d{2})(?:T(\d{2}:\d{2}))?/.exec(f); return m ? m[3] + "." + m[2] + "." + m[1] + (m[4] ? ", " + m[4] : "") : f; }
function erinnerungenKarte(s){
  var k = el("div", "karte"); add(k, el("h2", null, "📝 Aus der Erinnerungsliste"), el("p", "lead", "Wird geladen …")); add(s, k);
  erinnerungenLaden().then(function(D){
    k.textContent = ""; add(k, el("h2", null, "📝 Aus der Erinnerungsliste „" + (D.liste || "") + "“"));
    var st = D.stand ? new Date(D.stand) : null, alle = D.aufgaben || [], heute = heuteISO();
    function zaehle(l){ return l.reduce(function(n, a){ return n + 1 + zaehle(a.unteraufgaben || []); }, 0); }
    add(k, el("p", "lead", (D.offen || zaehle(alle)) + " offen · Stand " + (st && !isNaN(st) ? st.toLocaleString("de-DE", {dateStyle: "medium", timeStyle: "short"}) : "–") + ". Bearbeitet wird in der Erinnerungen-App; der Abgleich läuft alle 4 Stunden, solange der Mac der Verwaltung an ist."));
    var filter = el("select"); filter.style.maxWidth = "240px";
    [["alle", "Alle offenen"], ["dringend", "Dringend"], ["faellig", "Mit Fälligkeit"], ["zugewiesen", "Mit Zuständigen"]].forEach(function(o){ var op = el("option", null, o[1]); op.value = o[0]; add(filter, op); });
    filter.value = ER_FILTER;
    add(k, add(el("div", "reihe"), add(el("label", "fld", "Anzeigen"), filter)));
    var box = el("div"); add(k, box);
    function passt(a){ if(ER_FILTER === "dringend") return a.prioritaet === "hoch"; if(ER_FILTER === "faellig") return !!a.faellig; if(ER_FILTER === "zugewiesen") return (a.zustaendig || []).length > 0; return true; }
    /* Matrix-Darstellung: Hauptaufgaben fett, Unteraufgaben eingerückt und zugeklappt (antippen klappt auf). */
    var auf = {}, alleAuf = true; /* standardmäßig alles ausgeklappt (Wunsch 24.11.2026) */
    var knopf = btn("klein", "Alle zuklappen", function(){ alleAuf = !alleAuf; knopf.textContent = alleAuf ? "Alle zuklappen" : "Alle aufklappen"; auf = {}; zeigen(); });
    filter.parentNode.parentNode.appendChild(knopf);
    function zeile(a, tiefe, tb, offen, schluessel){ var ueber = a.faellig && a.faellig.slice(0, 10) < heute, unter = (a.unteraufgaben || []).length;
      var nm = el("th", tiefe ? "unter" : null); if(tiefe) nm.style.paddingLeft = (8 + tiefe * 20) + "px";
      var titel = el(tiefe ? "span" : "b"); add(titel, a.prioritaet === "hoch" ? el("span", "dring", "!") : null, tiefe ? "↳ " : null, a.titel);
      add(nm, titel);
      var info = [unter ? (offen ? "▾ " : "▸ ") + unter + " Unteraufgabe" + (unter === 1 ? "" : "n") : "", a.anhaenge ? "📎 " + a.anhaenge : ""].filter(Boolean);
      if(info.length) add(nm, el("small", null, info.join(" · ")));
      if((a.zustaendig || []).length) add(nm, el("small", "nurhandy", "👤 " + a.zustaendig.join(", ")));
      if(a.notiz) add(nm, el("small", "notiz", a.notiz));
      var tr = el("tr", tiefe ? "unter" : "oben");
      add(tr, nm, el("td", "breit", (a.zustaendig || []).join(", ") || "–"), el("td", "m dat" + (ueber ? " faellig" : ""), erFaellig(a.faellig) || "–"));
      if(unter && !tiefe){ tr.classList.add("klickbar"); tr.tabIndex = 0; tr.title = offen ? "Zuklappen" : "Unteraufgaben zeigen";
        var um = function(){ auf[schluessel] = !offen; zeigen(); }; tr.addEventListener("click", um); tr.addEventListener("keydown", function(e){ if(e.key === "Enter") um(); }); }
      add(tb, tr); }
    function zeigen(){ box.textContent = ""; ER_FILTER = filter.value;
      var t = el("table", "matrix er2"), tb = el("tbody"), n = 0;
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Aufgabe"), el("th", "breit", "Zuständig"), el("th", "m dat", "Fällig"))), tb);
      (function lauf(liste, tiefe, sichtbar){ liste.forEach(function(a, i){
        var unter = a.unteraufgaben || [], trifft = ER_FILTER === "alle" ? true : (passt(a) || unter.some(function u(x){ return passt(x) || (x.unteraufgaben || []).some(u); }));
        if(!trifft) return; var sl = tiefe + ":" + (a.id || a.titel), offen = ER_FILTER !== "alle" || tiefe > 0 || (sl in auf ? auf[sl] : alleAuf);
        if(sichtbar) zeile(a, tiefe, tb, offen, sl); n++;
        lauf(ER_FILTER === "alle" || passt(a) ? unter : unter.filter(function u(x){ return passt(x) || (x.unteraufgaben || []).some(u); }), tiefe + 1, sichtbar && offen); }); })(alle, 0, true);
      if(!n){ add(box, el("p", "lead", "Keine Erinnerungen in dieser Ansicht.")); return; }
      add(box, add(el("div", "scroll"), t)); }
    filter.addEventListener("change", zeigen); zeigen();
  }).catch(function(e){ k.textContent = ""; add(k, el("h2", null, "📝 Aus der Erinnerungsliste"),
    el("p", "lead", e && e.status === 404 ? "Noch kein Abgleich vorhanden (Datei „Aufgabenliste/Erinnerungen_offen.json“ fehlt)." : "Die Erinnerungen konnten nicht geladen werden: " + fehlerText(e))); });
}

/* ---------- Veranstaltungen (Team „Veranstaltungen“, nur lesen) ----------
 * Je Fest ein Kanal-Ordner im Team, darin Ordner je Jahr (z. B. „Weihnachtsfeier 2025“ oder „2025“).
 * Das Portal zeigt je Fest die Jahre, je Jahr runde Knöpfe für die Bereiche. Die Bereiche sind die Unterordner
 * des Jahresordners und die Dateien, nach Namen sortiert (Dienstplan, Getränke, Essen, Tombola …).
 * Kalendertermine mit dem Festnamen im Titel verlinken auf das Fest im passenden Jahr.
 * Termine, deren Tag noch nicht feststeht, stehen nur hier als „Vorschlag“ (nicht im Kalender). */
var VA = { gruppe: "Veranstaltungen" };
var FESTE = [
  {key: "schlachtfest", name: "Schlachtfest", sym: "🐖", ordner: /schlachtfest/i, titel: /schlachtfest/i, monat: "Februar oder März", mon: 3, alle: 1},
  {key: "ortsmeisterschaft", name: "Ortsmeisterschaft", sym: "⚽", ordner: /ortsmeister/i, titel: /ortsmeister|(^|\W)OM(\W|$)/i, monat: "Juni", mon: 6, alle: 1},
  {key: "biergartenfest", name: "Biergartenfest", sym: "🍻", ordner: /biergarten/i, titel: /biergarten/i, monat: "", alle: 2, ab: 2029},
  {key: "kerb", name: "Kerb", sym: "🎡", ordner: /^kerb/i, titel: /(^|\W)kerb/i, monat: "Oktober", mon: 10, alle: 1},
  {key: "weihnachtsfeier", name: "Weihnachtsfeier", sym: "🎄", ordner: /weihnacht/i, titel: /weihnacht/i, monat: "Dezember", mon: 12, alle: 1},
  {key: "jubilaeum", name: "100 Jahre Sportfreunde", sym: "🎉", ordner: /jubil|julil|100\s*jahre/i, titel: /jubil|100 jahre/i, monat: "2.–5. Juni 2028", festplaner: true, ohneJahre: true}
];
/* Reihenfolge zählt: der erste passende Bereich nimmt die Datei. */
var BEREICHE = [
  {key: "dienstplan", name: "Dienstplan", sym: "🗓️", muster: /dienstplan|^dienst/i},
  {key: "tombola", name: "Tombola", sym: "🎁", muster: /tombola|tompola/i},
  {key: "anmeldungen", name: "Anmeldungen", sym: "📝", muster: /anmeld|mitglieder f/i},
  {key: "genehmigungen", name: "Genehmigungen", sym: "📋", muster: /antrag|bescheid|gestattung|verkehrsanordnung|sicherheitskonzept|nutzungsmeld|jugendschutz/i},
  {key: "rechnungen", name: "Rechnungen", sym: "🧾", muster: /rechnung|gutschrift|^sr\d|^ar\s?\d|^re-\d/i},
  {key: "getraenke", name: "Getränke", sym: "🍺", muster: /getränk|getraenk|bierdeckel|moschd|\bbar\b/i},
  {key: "essen", name: "Essen", sym: "🍽️", muster: /speise|essen|hähnchen|haehnchen|schlachtplatte|kuchen|kaffee|flammkuchen|kerbbacken|bedienung/i},
  {key: "aufbau", name: "Aufbau & Zelt", sym: "⛺", muster: /zelt|garnitur|pavil|toilette|elektro|wasser|auf-?abbau/i},
  {key: "werbung", name: "Werbung", sym: "📣", muster: /plakat|flyer|einladung|werbung/i},
  {key: "organisation", name: "Organisation", sym: "🧭", muster: /orga|vorbereitung|ansprechpartner|turnier|bestellung|angebot|reservier|public viewing|preisliste/i},
  {key: "rueckblick", name: "Rückblick", sym: "🔁", muster: /verbesser|optimier|feedback|verbrauch|vergleich/i},
  {key: "bilder", name: "Bilder", sym: "📷", muster: /bild|foto|\.(jpe?g|png|heic|gif)$|^img|^whatsapp|^\d{8}_\d+/i},
  {key: "sonstiges", name: "Sonstiges", sym: "📁", muster: /./}
];
function festVonTitel(t){ t = t || ""; for(var i = 0; i < FESTE.length; i++) if(FESTE[i].titel.test(t)) return FESTE[i]; return null; }
function festVonKey(k){ for(var i = 0; i < FESTE.length; i++) if(FESTE[i].key === k) return FESTE[i]; return null; }
function jahrAus(n){ var m = /(19|20)\d\d/.exec(n || ""); return m ? +m[0] : null; }
function bereichVon(name){ for(var i = 0; i < BEREICHE.length; i++) if(BEREICHE[i].muster.test(name)) return BEREICHE[i]; return BEREICHE[BEREICHE.length - 1]; }
/* „Dezember 2027 – Tag offen (Vorschlag)“, ohne bekannten Monat „2029 – Monat und Tag offen (Vorschlag)“ */
function offenText(f, j){ return f.monat ? f.monat + " " + j + " – Tag offen (Vorschlag)" : j + " – Monat und Tag offen (Vorschlag)"; }
function vaLink(f, jahr, ber){ return "#/veranstaltungen/" + f.key + (jahr ? "/" + jahr : "") + (ber ? "/" + encodeURIComponent(ber) : ""); }
/* Nächste geplante Jahre ohne festen Termin: jährlich ab nächstem Jahr, sonst ab „ab“ im Abstand „alle“. */
function geplanteJahre(f, bis){ var out = [], j = new Date().getFullYear(); if(!f.alle) return out;
  var start = f.ab || (f.mon && new Date().getMonth() + 1 > f.mon ? j + 1 : j); for(var y = start; y <= bis; y += f.alle) if(y >= j) out.push(y); return out; }

var vaCache = null;
var VaLive = {
  drive: function(){ if(vaCache) return Promise.resolve(vaCache);
    return gf("/groups?$filter=" + encodeURIComponent("mailNickname eq '" + VA.gruppe + "'") + "&$select=id").then(function(r){
      var g = r && r.value && r.value[0]; if(!g){ var e = new Error("Gruppe"); e.status = 404; throw e; }
      return gf("/groups/" + g.id + "/drive?$select=id,webUrl"); }).then(function(d){ return vaCache = {drive: d.id, web: d.webUrl}; }); },
  kinder: function(itemId){ return VaLive.drive().then(function(D){
    return alle("/drives/" + D.drive + "/" + (itemId ? "items/" + itemId : "root") + "/children?$select=id,name,folder,file,webUrl,size,lastModifiedDateTime&$top=200"); }); },
  blatt: function(itemId){ return VaLive.drive().then(function(D){ var wb = "/drives/" + D.drive + "/items/" + itemId + "/workbook";
    return gf(wb + "/worksheets?$select=name").then(function(l){ var n = l.value[0].name;
      return gf(wb + blattPfad(n) + "/usedRange(valuesOnly=true)?$select=address,values").then(function(b){ return {name: n, werte: ausrichten(b.address, b.values || [])}; }); }); }); },
  schreiben: function(itemId, blatt, adresse, werte){ return VaLive.drive().then(function(D){
    return gf("/drives/" + D.drive + "/items/" + itemId + "/workbook" + blattPfad(blatt) + "/range(address='" + adresse + "')", {method: "PATCH", body: {values: werte}}); }); },
  termine: function(){ var j = new Date().getFullYear(), jahre = [j - 1, j, j + 1, j + 2];
    return KalLive.finden().then(function(){ return Promise.all(jahre.map(function(y){ return KalLive.termine(y + "-01-01T00:00:00", (y + 1) + "-01-01T00:00:00"); })); })
      .then(function(l){ return [].concat.apply([], l); }).catch(function(){ return []; }); }
};
var VaTest = {
  baum: null,
  bauen: function(){ if(VaTest.baum) return VaTest.baum; var j = new Date().getFullYear(), n = 0;
    function d(name, kinder){ return {id: "i" + (++n), name: name, folder: {childCount: (kinder || []).length}, webUrl: "#", kinder: kinder || []}; }
    function f(name){ return {id: "i" + (++n), name: name, file: {}, webUrl: "#", size: 20000, lastModifiedDateTime: j + "-10-01T10:00:00Z"}; }
    VaTest.baum = d("root", [d("General", [d("Aufgaben Veranstaltungen", [f("Aufgabe Getränkestand.xlsx")])]),
      d("Weihnachtsfeier", [d("Weihnachtsfeier " + (j - 1), [f("Anmeldungen.xlsx"), f("Tombolapreise.docx"), f("Getränke.docx"), f("Bestellung Essen.docx"), f("Rückblick Verbesserungen.docx")]), d("Weihnachtsfeier " + j, [f("Tombola " + j + ".docx"), f("Tombola " + j + ".xlsx"), f("Dienstplan Weihnachtsfeier.xlsx")]),
        d("Weihnachtsfeier " + (j + 1), [d("Dienstplan"), d("Getränke"), d("Essen"), d("Tombola", [f("Tombola " + (j + 1) + ".xlsx")])])]),
      d("Schlachtfest", [d("Schlachtfest " + j, [f("Dienstplan Schlachtfest " + j + ".xlsx"), f("Plakat.pdf"), f("Rechnung Beispiel.pdf")])]),
      d("Kerb", [d("Kerb " + j, [f("Dienstplan Kerb.xlsx"), f("Speisekarte " + j + ".docx")])])]);
    return VaTest.baum; },
  suchen: function(id, k){ k = k || VaTest.bauen(); if(k.id === id) return k; for(var i = 0; i < (k.kinder || []).length; i++){ var r = VaTest.suchen(id, k.kinder[i]); if(r) return r; } return null; },
  drive: function(){ return Promise.resolve({drive: "test", web: "#"}); },
  kinder: function(id){ var k = id ? VaTest.suchen(id) : VaTest.bauen(); return Promise.resolve((k && k.kinder) || []); },
  tombola: null,
  blatt: function(id){ var it = VaTest.suchen(id);
    if(it && /tombola/i.test(it.name)){ var T = VaTest.tombola = VaTest.tombola || {};
      if(!T[id]){ var neu = it.name.indexOf(String(new Date().getFullYear() + 1)) > -1;
        T[id] = [["Tombola (Beispieldaten)"], ["Hinweis"], [], neu ? ["Nr", "Firma / Spender", "Preis", "Kümmert sich", "Stand", "Zugesagt", "Angefragt am", "Ansprechpartner", "Telefon", "Wert (€)", "Bemerkung"]
          : ["Nr", "Preis", "Firma / Spender", "Ansprechpartner", "Telefon", "Angefragt am", "Angefragt von", "Zugesagt", "Abgeholt", "Wert (€)", "Bemerkung"]];
        for(var i = 1; i <= 6; i++){ var fi = i < 4 ? "Firma " + String.fromCharCode(64 + i) : "", pr = i === 1 ? "Gutschein" : "", vo = i === 1 ? "AB" : "", zu = i === 1 ? "Ja" : "offen", we = i === 1 ? 25 : "";
          T[id].push(neu ? [i, fi, pr, vo, i === 1 ? TB_STAND[1] : (fi ? TB_STAND[0] : ""), fi ? zu : "", "", "", "", we, ""] : [i, pr, fi, "", "", "", vo, zu, "", we, ""]); } }
      return Promise.resolve({name: "Tombola", werte: JSON.parse(JSON.stringify(T[id]))}); }
    if(it && /weihnacht/i.test(it.name)){ if(!VaTest.dienste){ var j0 = new Date().getFullYear(), tag = datumZuSerie(new Date(j0, 11, 19));
        VaTest.dienste = [["Dienstplan Weihnachtsfeier (Beispieldaten)"], ["Veranstaltung", "Weihnachtsfeier " + j0, "Datum", tag, "Beginn", "14:00", "Öffentlich buchbar", "Ja"], ["Hinweis"], ["ID", "Bereich", "Datum", "Von", "Bis", "Platz", "Name", "E-Mail", "Telefon", "Quelle", "Eingetragen am", "Bemerkung", "Gesamtverantwortung", "Teilverantwortung"]];
        [["Aufbau", tag - 1, "", 2], ["Getränkestand", tag, "14:00", 2], ["Essensstand", tag, "14:00", 3], ["Abbau", tag + 1, "", 2]].forEach(function(x){ for(var p = 1; p <= x[3]; p++){ var n = VaTest.dienste.length - 3;
          VaTest.dienste.push(["T-" + (n < 10 ? "0" : "") + n, x[0], x[1], x[2], "", p, x[0] === "Getränkestand" && p === 1 ? "Person A" : (x[0] === "Essensstand" && p < 3 ? "Person " + (p === 1 ? "B" : "C") : ""), "", "", x[0] === "Getränkestand" && p === 1 ? "intern" : (x[0] === "Essensstand" && p < 3 ? "Formular" : ""), x[0] === "Essensstand" && p < 3 ? datumZuSerie(new Date()) + 0.4 : "", p === 1 && !x[2] ? "Zeit Vorschlag" : "", "Person G", x[0] === "Getränkestand" ? "Person D" : (x[0] === "Essensstand" ? "Person E" : "?")]); } }); }
      return Promise.resolve({name: "Dienste", werte: JSON.parse(JSON.stringify(VaTest.dienste))}); }
    return Promise.resolve({name: "Dienstplan", werte: [["Dienstplan (Beispieldaten)", "", ""], ["Zeit", "Theke", "Kasse"], ["14–16 Uhr", "Person A", "Person B"], ["16–18 Uhr", "Person C", "Person D"]]}); },
  schreiben: function(id, blatt, adresse, werte){ window.__tombola = (window.__tombola || []).concat([{blatt: blatt, adresse: adresse, werte: werte}]); return Test.schreibenIn(blatt === "Dienste" ? VaTest.dienste : VaTest.tombola[id], blatt, adresse, werte); },
  termine: function(){ var j = new Date().getFullYear(); return Promise.resolve([{subject: "Weihnachtsfeier", start: {dateTime: j + "-12-19T18:00:00"}, end: {dateTime: j + "-12-19T23:00:00"}, isAllDay: false}]); }
};
function VAQ(){ return TEST ? VaTest : VaLive; }
function vaFehler(e){ return e && (e.status === 403 || e.status === 404) ? "Kein Zugriff auf das Team „Veranstaltungen“. Du musst Mitglied in diesem Team sein – bitte bei der Verwaltung melden." : fehlerText(e); }
function terminText(ev){ var a = kalDatum(ev.start.dateTime); if(!a) return ""; var d = isoZuDatum(a.iso);
  return WT[d.getDay()] + ", " + pad(a.t) + "." + pad(a.mo) + "." + a.j + (ev.isAllDay ? "" : ", " + a.zeit + " Uhr"); }
function terminLink(ev){ var a = kalDatum(ev.start.dateTime), l = el("a", null, "📅 " + terminText(ev)); l.href = "#/kalender/" + a.j + "-" + pad(a.mo); return l; }

/* Ordnerstruktur eines Fests: Jahresordner und Übriges („Allgemein“). */
function vaFestLaden(f){
  return VAQ().kinder(null).then(function(wurzel){
    var o = wurzel.filter(function(x){ return x.folder && f.ordner.test(x.name); })[0];
    if(!o) return {ordner: null, jahre: {}, allgemein: []};
    return VAQ().kinder(o.id).then(function(k){ var jahre = {}, allgemein = [];
      k.forEach(function(x){ var j = x.folder && !f.ohneJahre ? jahrAus(x.name) : null; if(j) jahre[j] = x; else allgemein.push(x); });
      return {ordner: o, jahre: jahre, allgemein: allgemein}; }); });
}
function seiteVeranstaltungen(s, key, jahr, ber){
  if(key) return seiteFest(s, key, jahr, ber);
  pfad([["Start", "#/"], ["Veranstaltungen"]]);
  s.textContent = "";
  add(s, el("h1", null, "Veranstaltungen und Dienstpläne"), el("p", "lead", "Alle Feste des Vereins. Die Unterlagen liegen im Team „Veranstaltungen“ in Teams – je Fest und Jahr ein Ordner. Termine ohne festen Tag sind Vorschläge."));
  var k = el("div", "kacheln"); add(s, k);
  var hinweis = el("div"); add(s, hinweis);
  var heute = heuteISO();
  VAQ().termine().then(function(termine){
    FESTE.forEach(function(f){
      var naechster = termine.filter(function(ev){ return festVonTitel(ev.subject) === f && kalDatum(ev.start.dateTime).iso >= heute; })
        .sort(function(a, b){ return a.start.dateTime < b.start.dateTime ? -1 : 1; })[0];
      var text = naechster ? "Nächster Termin: " + terminText(naechster) : (f.festplaner ? f.monat : (function(){ var g = geplanteJahre(f, new Date().getFullYear() + 4)[0];
        var dieses = new Date().getFullYear(); if(g === dieses && termine.some(function(ev){ return festVonTitel(ev.subject) === f && kalDatum(ev.start.dateTime).j === dieses; })) g = geplanteJahre(f, dieses + 4)[1];
        return g ? "Nächstes Mal: " + offenText(f, g) : ""; })());
      add(k, kachel(f.sym, f.name, text, vaLink(f), true));
    });
    return VAQ().kinder(null).then(function(wurzel){
      var fremd = wurzel.filter(function(x){ return x.folder && !/^general$/i.test(x.name) && !FESTE.some(function(f){ return f.ordner.test(x.name); }); });
      var gen = wurzel.filter(function(x){ return x.folder && /^general$/i.test(x.name); })[0];
      if(gen) add(k, kachel("🗂️", "Allgemein", "Aufgabenlisten der Stände und allgemeine Unterlagen", "#/veranstaltungen/allgemein", true));
      if(fremd.length) add(hinweis, el("div", "hinweis", "Weitere Ordner im Team, die noch keinem Fest zugeordnet sind: " + fremd.map(function(x){ return x.name; }).join(", ") + "."));
    });
  }).catch(function(e){ add(hinweis, el("div", "fehler", vaFehler(e))); });
}
function seiteFest(s, key, jahr, ber){
  if(key === "allgemein") return seiteVaAllgemein(s, jahr);
  var f = festVonKey(key);
  if(!f){ pfad([["Start", "#/"], ["Veranstaltungen", "#/veranstaltungen"], ["?"]]); fehlerZeigen("Dieses Fest gibt es nicht."); return; }
  if(jahr) return seiteFestJahr(s, f, jahr, ber);
  pfad([["Start", "#/"], ["Veranstaltungen", "#/veranstaltungen"], [f.name]]);
  ladeHinweis(s); seite().firstChild.textContent = "Ordner werden aus Teams geladen …";
  Promise.all([vaFestLaden(f), VAQ().termine()]).then(function(x){
    var D = x[0], termine = x[1].filter(function(ev){ return festVonTitel(ev.subject) === f; }), dieses = new Date().getFullYear();
    s.textContent = "";
    add(s, el("h1", null, f.sym + " " + f.name));
    var lead = el("p", "lead", (f.alle === 2 ? "Alle zwei Jahre" + (f.ab ? ", nächstes Mal " + f.ab : "") : (f.alle ? "Jedes Jahr" : "Einmalig")) + (f.monat ? ", " + f.monat : "") + (f.alle ? " (Vorschlag, solange kein Termin im Kalender steht)" : "") + ". ");
    if(D.ordner && D.ordner.webUrl){ var o = el("a", null, "Ordner in Teams öffnen"); o.href = D.ordner.webUrl; o.target = "_blank"; o.rel = "noopener"; add(lead, o); }
    add(s, lead);
    if(f.festplaner){ var fp = el("a", "btn primary", "Zum Festplaner 2028"); fp.href = "/festplaner/"; add(s, add(el("div", "reihe"), fp)); }
    if(!D.ordner) add(s, el("div", "hinweis", "Im Team „Veranstaltungen“ gibt es für dieses Fest noch keinen Kanal bzw. Ordner. Anlegen in Teams: Team „Veranstaltungen“ › „+“ Kanal „" + f.name + "“."));
    var jahre = Object.keys(D.jahre).map(Number);
    termine.forEach(function(ev){ var j = kalDatum(ev.start.dateTime).j; if(jahre.indexOf(j) < 0) jahre.push(j); });
    geplanteJahre(f, dieses + 2).forEach(function(j){ if(jahre.indexOf(j) < 0) jahre.push(j); });
    jahre.sort(function(a, b){ return b - a; });
    if(!jahre.length){ if(D.allgemein.length) add(s, el("h2", null, "Unterlagen"), dateiListe(D.allgemein)); return; }
    var t = el("table", "tabelle"), tb = el("tbody");
    add(t, add(el("thead"), add(el("tr"), el("th", null, "Jahr"), el("th", null, "Termin"), el("th", null, "Unterlagen"))), tb);
    jahre.forEach(function(j){
      var evs = termine.filter(function(ev){ return kalDatum(ev.start.dateTime).j === j; }), ord = D.jahre[j];
      var tdT = el("td"); if(evs.length) evs.forEach(function(ev, i){ if(i) add(tdT, el("br")); add(tdT, terminLink(ev)); });
      else add(tdT, el("span", "grau", geplanteJahre(f, j).indexOf(j) > -1 ? offenText(f, j) : "nicht im Kalender"));
      var a = el("a", null, String(j)); a.href = vaLink(f, j);
      add(tb, add(el("tr"), add(el("td"), add(el("b"), a)), tdT, el("td", ord ? null : "grau", ord ? ((ord.folder && ord.folder.childCount) || 0) + " Einträge" : "noch kein Ordner"))); });
    add(s, add(el("div", "scroll"), t));
    if(D.allgemein.length){ add(s, el("h2", null, "Allgemein (für alle Jahre)")); add(s, dateiListe(D.allgemein)); }
  }).catch(function(e){ fehlerZeigen(vaFehler(e)); });
}
/* ---------- Bandenwerbung (nur lesen) ----------
 * Team „Sportfreunde Schneeberg 1928 e.V.“ › Schriftführer/06_Bandenwerbung: Vertragsvorlage „Bandenwerbung.docx“,
 * je Jahr „JJJJ Rechnungen“ mit „Bandenwerbung JJJJ.xlsx“ (Blatt „Rechung“ = Datenquelle) und Serienbrief, Verträge in „neu ab 2024“.
 * Das Portal zeigt den Ablauf, die Dateien und die Werbepartner aus der neuesten Jahres-Excel. Bearbeitet wird in Word/Excel. */
var BAND = "06_Bandenwerbung";
var BwLive = {
  laden: function(){ return prFinden().then(function(d){
    return prKinder(BAND).then(function(wurzel){
      var jahre = wurzel.filter(function(x){ return x.folder && /^\d{4}\b/.test(x.name); }).sort(function(a, b){ return b.name.localeCompare(a.name); });
      var vertraege = wurzel.filter(function(x){ return x.folder && /neu ab/i.test(x.name); })[0];
      var jahr = jahre[0];
      var dJahr = jahr ? prKinder(BAND + "/" + jahr.name) : Promise.resolve([]);
      var dVertr = vertraege ? prKinder(BAND + "/" + vertraege.name).then(function(l){
        return Promise.all(l.map(function(x){ return x.folder ? prKinder(BAND + "/" + vertraege.name + "/" + x.name).then(function(u){ return [x].concat(u.map(function(y){ y.unter = x.name; return y; })); }) : [x]; })).then(function(a){ return [].concat.apply([], a); }); }) : Promise.resolve([]);
      return Promise.all([dJahr, dVertr]).then(function(r){
        var xl = r[0].filter(function(x){ return x.file && /\.xlsx$/i.test(x.name) && /bandenwerbung/i.test(x.name); })[0];
        var liste = xl ? gf("/drives/" + d + "/root:/" + pfadK(PR.basis + "/" + BAND + "/" + jahr.name + "/" + xl.name) + "?$select=id").then(function(it){
          var wb = "/drives/" + d + "/items/" + it.id + "/workbook";
          return gf(wb + "/worksheets?$select=name").then(function(ws){ var n = (ws.value.filter(function(w){ return /rech/i.test(w.name); })[0] || ws.value[0]).name;
            return gf(wb + blattPfad(n) + "/usedRange(valuesOnly=true)?$select=values").then(function(b){ return {blatt: n, werte: b.values || []}; }); }); }).catch(function(){ return null; }) : Promise.resolve(null);
        /* Bestand der Banden (Banden_Bestand.xlsx, Blatt „Bestand“, Kopf Zeile 4, ab Zeile 5) */
        var bdatei = wurzel.filter(function(x){ return x.file && /^banden_bestand\.xlsx$/i.test(x.name); })[0];
        var bestand = bdatei ? gf("/drives/" + d + "/root:/" + pfadK(PR.basis + "/" + BAND + "/" + bdatei.name) + "?$select=id").then(function(it){
          var wb = "/drives/" + d + "/items/" + it.id + "/workbook";
          return Promise.all([gf(wb + blattPfad("Bestand") + "/usedRange(valuesOnly=false)?$select=address,values"),
            gf(wb + blattPfad("Partner") + "/usedRange(valuesOnly=false)?$select=address,values").catch(function(){ return null; })]).then(function(b){
            return {wb: wb, datei: bdatei, werte: ausrichten(b[0].address, b[0].values || []), partner: b[1] ? ausrichten(b[1].address, b[1].values || []) : null}; }); }).catch(function(){ return null; }) : Promise.resolve(null);
        var kand = erinnerungenLaden().then(function(E){ return (E.aufgaben || []).filter(function(a){ return /bande/i.test(a.titel); }); }).catch(function(){ return []; });
        return Promise.all([liste, bestand, kand]).then(function(z){ return {wurzel: wurzel, jahr: jahr, jahrDateien: r[0], vertraege: r[1], excel: xl, liste: z[0], bestand: z[1], kandidaten: z[2]}; }); }); }); }); },
  schreiben: function(wb, adresse, werte, blatt){ return gf(wb + blattPfad(blatt || "Bestand") + "/range(address='" + adresse + "')", {method: "PATCH", body: {values: werte}}); }
};
var BwTest = { laden: function(){ var f = function(n, ordner){ return {name: n, webUrl: "#", folder: ordner ? {} : undefined, file: ordner ? undefined : {}, lastModifiedDateTime: "2026-10-19T10:00:00Z"}; };
  return Promise.resolve({wurzel: [f("Bandenwerbung.docx"), f("2026 Rechnungen", 1), f("2025 Rechnungen", 1), f("neu ab 2024", 1)], jahr: f("2026 Rechnungen", 1),
    jahrDateien: [f("Bandenwerbung 2026.xlsx"), f("Serienbrief Rechnung 2026.docx"), f("Serienbrief Rechnung 2026.pdf")], vertraege: [f("Vertrag Firma A (Beispiel).pdf")], excel: f("Bandenwerbung 2026.xlsx"),
    liste: {blatt: "Rechung", werte: [["", "Anschrift1", "Anschrift2", "Straße", "PLZ", "Ort", "lfdm", "Preisl", "Netto", "MWST", "Brutto", "", "", "", "", "renr"],
      ["Bande 1", "Firma A (Beispiel)", "", "", "", "Schneeberg", 3, 33.23, 99.69, 18.94, 118.63, "", "", "", "", 2020001],
      ["", "Firma B (Beispiel)", "", "", "", "Miltenberg", 6, 33.23, 199.38, 37.88, 237.26, "", "", "", "", 2020002],
      ["Bande 2", "Firma C (Beispiel)", "", "", "", "Amorbach", 3, "35,00", 105, 19.95, 124.95, "", "", "", "", 2020003]]},
    bestand: {wb: "test", datei: f("Banden_Bestand.xlsx"), werte: (function(){ var w = [["Banden – Bestand"], [""], [], ["Nr", "Standort", "Art", "Länge (m)", "Höhe (m)", "Status", "Werbepartner", "Bemerkung"]];
      w.push([1, "Längsseite Hütte", "Bande", 3, 0.8, "belegt", "Firma A (Beispiel)", ""], [2, "Längsseite Hütte", "Bande", 3, 0.8, "frei", "", ""], [3, "Hütte (Lager)", "Bande", 3, 0.8, "Reserve", "", "Beispiel"]);
      for(var i = 4; i <= 8; i++) w.push([i, "", "", "", "", "", "", ""]); return w; })(),
      partner: [["Werbepartner"], [""], [], ["Nr", "Firma", "Ort", "Bemerkung", "2024", "2025", "2026", "2027", "2028"],
        [1, "Firma A (Beispiel)", "Schneeberg", "", "x", "", "x", "", ""], [2, "Firma B (Beispiel)", "Miltenberg", "", "", "x", "", "", ""], [3, "Firma C (Beispiel)", "Amorbach", "", "", "", "", "", ""], [4, "", "", "", "", "", "", "", ""]]},
    kandidaten: [{titel: "Bandenwerbung", unteraufgaben: [{titel: "Firma X (Beispiel)", unteraufgaben: []}, {titel: "Firma Y (Beispiel)", unteraufgaben: []}]}]}); },
  schreiben: function(wb, adresse, werte, blatt){ window.__banden = (window.__banden || []).concat([{blatt: blatt || "Bestand", adresse: adresse, werte: werte}]); return Promise.resolve(); } };
function BWQ(){ return TEST ? BwTest : BwLive; }
function bandenBestand(s, D){
  var box = el("div"); add(s, box);
  var schreibt = darf("verwaltung"), B = D.bestand;
  add(box, el("h2", null, "Bestand der Banden"));
  if(!B){ add(box, el("p", "lead", "„Banden_Bestand.xlsx“ wurde im Ordner 06_Bandenwerbung nicht gefunden oder ist nicht lesbar.")); return; }
  var w = B.werte, zeilen = [];
  for(var z = 5; z <= w.length; z++){ var nr = zelle(w, z, 0); if(typeof nr !== "number") continue;
    zeilen.push({zeile: z, nr: nr, standort: txt(zelle(w, z, 1)), art: txt(zelle(w, z, 2)), laenge: bwZahl(zelle(w, z, 3)), hoehe: bwZahl(zelle(w, z, 4)), status: txt(zelle(w, z, 5)), partner: txt(zelle(w, z, 6)), bem: txt(zelle(w, z, 7))}); }
  var belegt = function(x){ return x.standort || x.laenge != null || x.status || x.partner; };
  var sum = {anz: 0, m: 0, belegt: 0, frei: 0, res: 0, resAnz: 0, freiAnz: 0};
  zeilen.forEach(function(x){ if(!belegt(x)) return; sum.anz++; var l = x.laenge || 0; sum.m += l;
    if(/^reserve/i.test(x.status)){ sum.res += l; sum.resAnz++; } else if(/^frei/i.test(x.status)){ sum.frei += l; sum.freiAnz++; } else if(/^belegt/i.test(x.status)) sum.belegt += l; });
  var vermietet = 0; (function(){ var w2 = D.liste && D.liste.werte || []; if(w2.length < 2) return; var k = w2[0].map(function(x){ return txt(x).toLowerCase(); }), cL = k.indexOf("lfdm"), cF = k.indexOf("anschrift1");
    w2.slice(1).forEach(function(r){ if(txt(r[cF < 0 ? 1 : cF])) vermietet += bwZahl(r[cL < 0 ? 6 : cL]) || 0; }); })();
  add(box, add(el("div", "summe"), add(el("span"), "Banden ", el("b", null, String(sum.anz))), add(el("span"), "Gesamtlänge ", el("b", null, zahlText(rund(sum.m)) + " m")),
    add(el("span"), "belegt ", el("b", null, zahlText(rund(sum.belegt)) + " m")), add(el("span"), "frei am Platz ", el("b", null, sum.freiAnz + " · " + zahlText(rund(sum.frei)) + " m")),
    add(el("span"), "Reserve im Lager ", el("b", null, sum.resAnz + " · " + zahlText(rund(sum.res)) + " m")), add(el("span"), "vermietet laut Jahresliste ", el("b", null, zahlText(rund(vermietet)) + " lfdm"))));
  if(!sum.anz) add(box, el("div", "hinweis", "Noch keine Banden erfasst. Bitte je Bande eine Zeile anlegen: Standort, Länge, Höhe und Status (belegt, frei oder Reserve im Lager)."));
  var ex = el("a", null, "In Excel öffnen"); ex.href = B.datei.webUrl; ex.target = "_blank"; ex.rel = "noopener";
  add(box, add(el("div", "reihe"), schreibt ? btn("primary", "+ Bande erfassen", function(){ var z0 = zeilen.filter(function(x){ return !belegt(x); })[0]; if(!z0){ zeigeToast("Keine freie Zeile mehr – bitte in Excel Zeilen ergänzen."); return; } dialog(z0); }) : null, ex));
  if(sum.anz){
    var t = el("table", "matrix"), tb = el("tbody"), ST = {belegt: ["ok", "belegt"], frei: ["offen", "frei"], reserve: ["grau", "Reserve"]};
    add(t, add(el("thead"), add(el("tr"), el("th", null, "Standort"), el("th", "m", "Länge"), el("th", "m breit", "Höhe"), el("th", "m bez", "Status"), el("th", "breit", "Werbepartner"), el("th", "pf"))), tb);
    var gruppen = {}; zeilen.filter(belegt).forEach(function(x){ var g = x.standort || "ohne Standort"; (gruppen[g] = gruppen[g] || []).push(x); });
    Object.keys(gruppen).forEach(function(g){ var l = gruppen[g], m = l.reduce(function(a, x){ return a + (x.laenge || 0); }, 0);
      add(tb, add(el("tr", "gr"), el("td", null, "📍 " + g + " · " + l.length + " · " + zahlText(rund(m)) + " m"))); tb.lastChild.firstChild.colSpan = 6;
      l.forEach(function(x){ var st = ST[(x.status || "").toLowerCase()] || ["", x.status || "–"], nm = el("th");
        add(nm, el("b", null, (x.art || "Bande") + " Nr. " + x.nr), el("small", "nurhandy", x.partner || ""), x.bem ? el("small", null, x.bem) : null);
        var tr = el("tr", /^reserve/i.test(x.status) ? "aus" : null);
        add(tr, nm, el("td", "m", x.laenge != null ? zahlText(x.laenge) + " m" : "–"), el("td", "m breit", x.hoehe != null ? zahlText(x.hoehe) + " m" : "–"),
          add(el("td", "m bez"), el("span", "chip " + st[0], st[1])), el("td", "breit", x.partner || "–"), el("td", "pf", schreibt ? "›" : ""));
        if(schreibt) matrixKlick(tr, function(){ dialog(x); });
        add(tb, tr); }); });
    add(box, add(el("div", "scroll"), t)); }
  /* Mögliche neue Werbepartner aus der Erinnerungsliste */
  var kand = []; (D.kandidaten || []).forEach(function(a){ (a.unteraufgaben || []).forEach(function(u){ kand.push(u); }); });
  if(kand.length){ add(box, el("h3", null, "Mögliche neue Werbepartner (aus der Erinnerungsliste „Bandenwerbung“)"));
    var ul = el("ul", "kandidaten"); kand.forEach(function(u){ add(ul, add(el("li"), el("b", null, u.titel), u.notiz ? el("span", "grau", " – " + u.notiz) : null, (u.zustaendig || []).length ? el("span", "grau", " · 👤 " + u.zustaendig.join(", ")) : null)); });
    add(box, ul, el("p", "grau", "Freie Banden am Platz: " + sum.freiAnz + ", in Reserve: " + sum.resAnz + ". Gepflegt wird die Liste in der Erinnerungen-App.")); }
  function dialog(x){
    var dl = el("dialog"), f = el("form", "karte"); f.noValidate = true;
    function feld(t, v, cls, typ){ var i = el("input"); if(typ) i.inputMode = typ; i.value = v == null ? "" : v; var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); l._i = i; return l; }
    var fS = feld("Standort (z. B. Längsseite Hütte)", x.standort, "w2"), fA = feld("Art", x.art || "Bande"), fL = feld("Länge (m)", x.laenge != null ? zahlText(x.laenge) : "", null, "decimal"),
      fH = feld("Höhe (m)", x.hoehe != null ? zahlText(x.hoehe) : "", null, "decimal"), fP = feld("Werbepartner", x.partner, "w2"), fB = feld("Bemerkung", x.bem, "w2");
    var sel = el("select"); ["belegt", "frei", "Reserve"].forEach(function(v){ var o = el("option", null, v === "Reserve" ? "Reserve (im Lager)" : v); o.value = v; add(sel, o); }); sel.value = x.status || "frei";
    var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
    add(f, el("h2", null, "Bande Nr. " + x.nr), add(el("div", "formular"), fS, fA, fL, fH, add(el("label", "fld", "Status"), sel), fP, fB),
      add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ dl.close(); dl.remove(); })));
    add(dl, f); document.body.appendChild(dl); dl.showModal(); fS._i.focus();
    f.addEventListener("submit", function(ev){ ev.preventDefault();
      var l = fL._i.value.trim(), h = fH._i.value.trim(); if(l && eingabeZahl(l) == null){ zeigeToast("Länge bitte als Zahl, z. B. 3 oder 2,5."); return; }
      ok.disabled = true;
      var werte = [[fS._i.value.trim(), fA._i.value.trim(), l ? eingabeZahl(l) : "", h ? (eingabeZahl(h) == null ? h : eingabeZahl(h)) : "", sel.value, fP._i.value.trim(), fB._i.value.trim()]];
      BWQ().schreiben(B.wb, "B" + x.zeile + ":H" + x.zeile, werte).then(function(){ dl.close(); dl.remove(); zeigeToast("Bande Nr. " + x.nr + " gespeichert ✓"); route(); })
        .catch(function(e){ ok.disabled = false; add(f, el("div", "fehler", e && e.status ? fehlerText(e) : "Speichern hat nicht geklappt.")); });
    });
  }
}
/* Werbepartner-Übersicht mit Jahresspalten „Partner des Monats“ (Banden_Bestand.xlsx, Blatt „Partner“: Kopf Zeile 4, Nr | Firma | Ort | Bemerkung | Jahre …) */
function bandenPartner(s, D){
  var B = D.bestand, box = el("div"); add(s, box);
  add(box, el("h2", null, "Werbepartner und „Partner des Monats“"));
  if(!B || !B.partner){ add(box, el("p", "lead", "Das Blatt „Partner“ in Banden_Bestand.xlsx fehlt.")); return; }
  var w = B.partner, kopf = (w[3] || []).map(txt), jahre = [], schreibt = darf("verwaltung"), dieses = new Date().getFullYear();
  kopf.forEach(function(h, i){ if(/^\d{4}$/.test(h)) jahre.push({j: +h, sp: i}); });
  var spB = String.fromCharCode(65 + Math.max.apply(null, jahre.map(function(x){ return x.sp; }).concat([3])));
  var zeilen = []; for(var z = 5; z <= w.length; z++){ var nr = zelle(w, z, 0); if(typeof nr !== "number") continue;
    zeilen.push({zeile: z, nr: nr, firma: txt(zelle(w, z, 1)), ort: txt(zelle(w, z, 2)), bem: txt(zelle(w, z, 3)), x: jahre.map(function(j){ return /^x|✓|ja/i.test(txt(zelle(w, z, j.sp))); })}); }
  var aktiv = zeilen.filter(function(x){ return x.firma; });
  add(box, el("p", "grau", "Alle Werbepartner (vorbelegt aus der Jahresliste 2026). Jahr antippen = in diesem Jahr als „Partner des Monats“ im WhatsApp-Kanal vorgestellt."));
  if(schreibt) add(box, add(el("div", "reihe"), btn("", "+ Werbepartner ergänzen", function(){ var z0 = zeilen.filter(function(x){ return !x.firma; })[0]; if(!z0){ zeigeToast("Keine freie Zeile mehr – bitte in Excel Zeilen ergänzen."); return; } dialog(z0); })));
  var t = el("table", "matrix partner"), tb = el("tbody"), k = el("tr");
  add(k, el("th", null, "Firma")); jahre.forEach(function(j){ add(k, el("th", "m jahr" + (j.j === dieses ? " heute" : ""), String(j.j))); }); add(t, add(el("thead"), k), tb);
  aktiv.forEach(function(x){ var tr = el("tr"), nm = el("th"); add(nm, el("b", null, x.firma), el("small", null, [x.ort, x.bem].filter(Boolean).join(" · ")));
    if(schreibt){ nm.classList.add("klickbar"); nm.title = "Ändern"; nm.addEventListener("click", function(){ dialog(x); }); }
    add(tr, nm);
    jahre.forEach(function(j, i){ var td = el("td", "m jahr" + (j.j === dieses ? " heute" : "")), an = x.x[i];
      if(schreibt){ var b = el("button", "haken" + (an ? " an" : ""), an ? "✓" : ""); b.type = "button"; b.title = x.firma + " " + j.j + (an ? ": war Partner des Monats" : ": noch nicht");
        b.addEventListener("click", function(){ b.disabled = true; var col = String.fromCharCode(65 + j.sp);
          BWQ().schreiben(B.wb, col + x.zeile, [[an ? "" : "x"]], "Partner").then(function(){ x.x[i] = !an; zeigeToast(x.firma + " " + j.j + (an ? " entfernt" : " abgehakt ✓")); route(); }).catch(function(e){ b.disabled = false; zeigeToast(fehlerText(e)); }); });
        add(td, b); } else add(td, an ? el("span", "haken an", "✓") : el("span", "leer", "·"));
      add(tr, td); });
    add(tb, tr); });
  add(box, add(el("div", "scroll"), t));
  /* Vorschlag: wer war dieses Jahr noch nicht dran (die mit den wenigsten Haken zuerst) */
  var ji = jahre.map(function(j){ return j.j; }).indexOf(dieses);
  if(ji > -1){ var noch = aktiv.filter(function(x){ return !x.x[ji]; }).sort(function(a, b){ return a.x.filter(Boolean).length - b.x.filter(Boolean).length; });
    add(box, add(el("p", "hinweis"), el("b", null, "Partner des Monats " + dieses + ": "), (aktiv.length - noch.length) + " von " + aktiv.length + " vorgestellt. ",
      noch.length ? "Noch nicht dran (wenigste Vorstellungen zuerst): " + noch.slice(0, 5).map(function(x){ return x.firma; }).join(", ") + (noch.length > 5 ? " …" : "") : "Alle waren dran.")); }
  function dialog(x){
    var dl = el("dialog"), f = el("form", "karte"); f.noValidate = true;
    function feld(t0, v, cls){ var i = el("input"); i.value = v || ""; var l = el("label", "fld" + (cls ? " " + cls : ""), t0); add(l, i); l._i = i; return l; }
    var fF = feld("Firma", x.firma, "w2"), fO = feld("Ort", x.ort), fB = feld("Bemerkung", x.bem, "w2");
    var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
    add(f, el("h2", null, x.firma ? "Werbepartner ändern" : "Werbepartner ergänzen"), add(el("div", "formular"), fF, fO, fB), add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ dl.close(); dl.remove(); })));
    add(dl, f); document.body.appendChild(dl); dl.showModal(); fF._i.focus();
    f.addEventListener("submit", function(ev){ ev.preventDefault(); if(!fF._i.value.trim()){ zeigeToast("Bitte die Firma eintragen."); return; } ok.disabled = true;
      BWQ().schreiben(B.wb, "B" + x.zeile + ":D" + x.zeile, [[fF._i.value.trim(), fO._i.value.trim(), fB._i.value.trim()]], "Partner").then(function(){ dl.close(); dl.remove(); zeigeToast("Gespeichert ✓"); route(); })
        .catch(function(e){ ok.disabled = false; add(f, el("div", "fehler", fehlerText(e))); }); });
  }
}
function bwZahl(v){ if(typeof v === "number") return v; var n = eingabeZahl(txt(v)); return n == null ? null : n; }
function seiteBandenwerbung(s){
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Bandenwerbung"]]);
  ladeHinweis(s);
  BWQ().laden().then(function(D){
    s.textContent = "";
    var vorlage = D.wurzel.filter(function(x){ return x.file && /^bandenwerbung\.docx$/i.test(x.name); })[0];
    var serien = D.jahrDateien.filter(function(x){ return x.file && /serienbrief/i.test(x.name) && /\.docx$/i.test(x.name); })[0];
    var link = function(x, text){ if(!x) return el("span", "grau", text + " (nicht gefunden)"); var a = el("a", null, text); a.href = x.webUrl; a.target = "_blank"; a.rel = "noopener"; return a; };
    /* Ganze Seite als Entwurf kennzeichnen (Wunsch 24.11.2026): großes schräges Wasserzeichen + Hinweis oben */
    add(s, el("div", "entwurf-zeichen", "ENTWURF"), add(el("div", "entwurf-banner"), el("b", null, "Entwurf – noch nichts verbindlich. "), "Ablauf, Preise, Bestand und Partnerliste sind ein Arbeitsstand und müssen im Ausschuss noch abgestimmt werden."));
    add(s, el("h1", null, "🪧 Bandenwerbung"), el("p", "lead", "Werbebanden am neuen Sportplatz. Unterlagen im Team „Sportfreunde Schneeberg 1928 e.V.“ › Schriftführer › 06_Bandenwerbung. Bearbeitet wird in Word und Excel, das Portal zeigt den Stand."));

    /* Ablauf (Entwurf, 24.11.2026): Schritte laut Verwaltung (Besprechung 24.11.2026), ergänzt um das, was die vorhandenen Dateien zeigen. Offene Punkte stehen am Ende. */
    var frei = 0, res = 0; (function(){ var w0 = D.bestand && D.bestand.werte || []; for(var z = 5; z <= w0.length; z++){ var st = txt(zelle(w0, z, 5)); if(/^frei/i.test(st)) frei++; if(/^reserve/i.test(st)) res++; } })();
    var k = el("details", "karte anleitung zu"); k.open = true; add(s, k);
    add(k, el("summary", "titel", "🧭 Ablauf einer neuen Bandenwerbung (Entwurf)"), el("p", "grau", "Entwurf zur Abstimmung im Ausschuss. „laut Verwaltung“ = so besprochen, „aus den Dateien“ = so wurde es bisher gemacht, „Vorschlag“ = noch zu entscheiden."));
    function schritt(nr, titel, quelle, teile){ var d = el("div", "bwschritt"); add(d, el("div", "nr", String(nr)));
      var t = el("div"); add(t, el("b", null, titel), el("span", "quelle", quelle)); teile.forEach(function(x){ add(t, typeof x === "string" ? el("p", null, x) : x); }); add(d, t); return d; }
    var serien = D.jahrDateien.filter(function(x){ return x.file && /serienbrief/i.test(x.name) && /\.docx$/i.test(x.name); })[0];
    add(k,
      schritt(1, "Freie Bande prüfen", "laut Verwaltung", ["Gibt es eine freie Tafel am Platz oder einen Rohling in Reserve? Stand jetzt laut Bestand unten: " + frei + " frei am Platz, " + res + " in Reserve (Bestand noch nicht vollständig erfasst)."]),
      schritt(2, "Angebot an den Interessenten", "laut Verwaltung · Preise aus den Dateien", ["Pacht je laufendem Meter und Jahr zzgl. MwSt. (Vorlage: 35 €, Jahresliste 2026: 33,23 € bis 50 €). Zusätzlich einmalig die Kosten für die Bedruckung (Betrag noch offen, siehe unten)."]),
      schritt(3, "Vertrag abschließen", "aus den Dateien", [add(el("p"), "Vorlage ", link(vorlage, "Bandenwerbung.docx"), " ausfüllen (Fläche, Preis, 5 Jahre Laufzeit, danach jährliche Verlängerung). Zwei Ausfertigungen unterschreiben, den Scan in „neu ab 2024“ ablegen.")]),
      schritt(4, "Druckdatei vom Werbepartner", "laut Verwaltung", ["Der Werbepartner (Pächter) stellt eine hochauflösende Datei bereit. Sie geht an die Druckerei Stumpf in Buch-Zell."]),
      schritt(5, "Druckerei: abholen, bedrucken, liefern", "laut Verwaltung", ["Die Druckerei Stumpf holt den Rohling (die Bande) ab, bedruckt ihn und liefert ihn zurück."]),
      schritt(6, "Montage durch den Verein", "laut Verwaltung", ["Wir montieren die Bande am Platz. Danach im Bestand unten die Bande auf „belegt“ setzen und den Werbepartner eintragen."]),
      schritt(7, "Jahresliste und Rechnung", "aus den Dateien", [add(el("p"), "Zeile in ", link(D.excel, D.excel ? D.excel.name : "Bandenwerbung JJJJ.xlsx"), " ergänzen. Die Rechnungen kommen gesammelt per ", link(serien, serien ? serien.name : "Serienbrief"), " (Zeitraum 1. Juni bis 31. Mai, 2026 am 19.10. erstellt).")]),
      schritt(8, "„Partner des Monats“ im WhatsApp-Kanal", "laut Verwaltung", ["Monatlich einen Werbepartner im WhatsApp-Kanal vorstellen und in der Liste unten im passenden Jahr abhaken. Vorschläge für den nächsten Partner stehen unter der Liste."]));
    var offen = el("ul", "kandidaten");
    ["Wie hoch sind die Druckkosten und wer zahlt sie (Werbepartner direkt an die Druckerei oder über den Verein)?",
     "Welches Dateiformat und welche Auflösung braucht die Druckerei Stumpf? Wer schickt die Datei hin?",
     "Wer ist Ansprechpartner für Druckerei und Montage im Verein?",
     "Erstes Jahr: volle Jahrespacht oder anteilig ab Montage?",
     "Wer postet den „Partner des Monats“ und nach welcher Reihenfolge?"].forEach(function(x){ add(offen, el("li", null, x)); });
    add(k, el("h3", null, "Offene Punkte (bitte im Ausschuss klären)"), offen);
    add(k, el("p", "grau", "Neues Jahr (Vorschlag, so sehen die Ordner 2024–2026 aus): Ordner „JJJJ Rechnungen“ anlegen, Jahresliste und Serienbrief vom Vorjahr kopieren, Datum, Zeitraum und Rechnungsnummern anpassen."));

    /* Bestand: wie viele Banden, welche Längen, was liegt in Reserve */
    bandenBestand(s, D);
    bandenPartner(s, D);

    /* Werbepartner aus der neuesten Jahresliste */
    add(s, el("h2", null, "Werbepartner " + (D.jahr ? D.jahr.name.replace(/\D.*$/, "") : "") + (D.excel ? " · aus „" + D.excel.name + "“" : "")));
    var w = D.liste && D.liste.werte || [];
    if(w.length < 2){ add(s, el("p", "lead", "Die Jahresliste konnte nicht gelesen werden.")); }
    else {
      var kopf = w[0].map(function(x){ return txt(x).toLowerCase(); }), sp = function(re, std){ var i = kopf.findIndex(function(x){ return re.test(x); }); return i < 0 ? std : i; };
      var cF = sp(/^anschrift1/, 1), cO = sp(/^ort/, 5), cL = sp(/^lfdm/, 6), cP = sp(/^preisl/, 7), cB = sp(/^brutto/, 10), cR = sp(/^renr/, 15);
      /* Spalte A enthält nur vereinzelt Vermerke (z. B. „Bande 1“, „Gekündigt 2018“) – als Hinweis an der Zeile, keine Gruppen */
      var gruppen = [{name: "Laut Jahresliste", zeilen: w.slice(1).filter(function(r){ return txt(r[cF]); })}];
      var t = el("table", "matrix"), tb = el("tbody"), sumL = 0, sumB = 0, n = 0;
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Firma"), el("th", "m", "lfdm"), el("th", "m geb breit", "€/lfdm"), el("th", "m geb", "Brutto/Jahr"), el("th", "breit", "Re-Nr."))), tb);
      gruppen.forEach(function(gr){ var gl = gr.zeilen.reduce(function(a, r){ return a + (bwZahl(r[cL]) || 0); }, 0);
        add(tb, add(el("tr", "gr"), el("td", null, gr.name + " · " + gr.zeilen.length + " Partner · " + zahlText(gl) + " lfdm"))); tb.lastChild.firstChild.colSpan = 5;
        gr.zeilen.forEach(function(r){ n++; var l = bwZahl(r[cL]), b = bwZahl(r[cB]), p = bwZahl(r[cP]); sumL += l || 0; sumB += b || 0;
          var vermerk = txt(r[0]), gek = /gekündigt|kündig/i.test(vermerk), nm = el("th"); add(nm, el("b", null, txt(r[cF])), el("small", null, txt(r[cO]) + (vermerk ? " · Vermerk: " + vermerk : "")));
          add(tb, add(el("tr", gek ? "aus" : null), nm, el("td", "m", l != null ? zahlText(l) : "–"), el("td", "m geb breit", p != null ? euro(p) : "–"), el("td", "m geb", b != null ? euro(rund(b)) : "–"), el("td", "breit", txt(r[cR])))); }); });
      add(s, add(el("div", "summe"), add(el("span"), "Werbepartner ", el("b", null, String(n))), add(el("span"), "laufende Meter ", el("b", null, zahlText(sumL))), add(el("span"), "Brutto/Jahr ", el("b", null, euro(rund(sumB))))));
      add(s, add(el("div", "scroll"), t));
      add(s, el("p", "grau", "„Vermerk“ = Eintrag in Spalte A der Excel. Summen sind aus der Liste gerechnet, maßgeblich sind die Rechnungen."));
    }

    /* Dateien */
    add(s, el("h2", null, "Dateien"));
    add(s, el("h3", null, "Vorlage und Jahresordner"), dateiListe(D.wurzel));
    if(D.jahr) add(s, el("h3", null, D.jahr.name), dateiListe(D.jahrDateien));
    if(D.vertraege.length) add(s, el("h3", null, "Verträge (neu ab 2024)"), dateiListe(D.vertraege.map(function(x){ var y = Object.assign({}, x); if(x.unter) y.name = x.unter + " › " + x.name; return y; })));
  }).catch(function(e){ fehlerZeigen(e && (e.status === 403 || e.status === 404) ? "Kein Zugriff auf die Bandenwerbung. Du musst Mitglied im Team „Sportfreunde Schneeberg 1928 e.V.“ sein – bitte bei der Verwaltung melden." : fehlerText(e)); });
}
function dateiListe(liste){
  var t = el("table", "tabelle"), tb = el("tbody");
  add(t, add(el("thead"), add(el("tr"), el("th", null, "Datei"), el("th", null, "Geändert"))), tb);
  liste.slice().sort(function(a, b){ return (b.folder ? 1 : 0) - (a.folder ? 1 : 0) || a.name.localeCompare(b.name, "de"); }).forEach(function(x){
    var a = el("a", "doc", (x.folder ? "📁 " : dateiSym(x.name)) + x.name); a.href = x.webUrl || "#"; a.target = "_blank"; a.rel = "noopener";
    add(tb, add(el("tr"), add(el("td"), a), el("td", "grau", x.lastModifiedDateTime ? auDatum(x.lastModifiedDateTime) : ""))); });
  if(!liste.length) add(tb, add(el("tr", "leer"), el("td", null, "Keine Dateien."), el("td")));
  return add(el("div", "scroll"), t);
}
function dateiSym(n){ return /\.xlsx?$|\.ods$/i.test(n) ? "📊 " : (/\.docx?$|\.odt$/i.test(n) ? "📄 " : (/\.pdf$/i.test(n) ? "📕 " : (/\.(jpe?g|png|heic|gif)$/i.test(n) ? "🖼️ " : "📎 "))); }
function seiteFestJahr(s, f, jahr, ber){
  jahr = +jahr; ber = ber ? decodeURIComponent(ber) : "";
  pfad([["Start", "#/"], ["Veranstaltungen", "#/veranstaltungen"], [f.name, vaLink(f)], [String(jahr)]]);
  ladeHinweis(s); seite().firstChild.textContent = "Ordner werden aus Teams geladen …";
  Promise.all([vaFestLaden(f), VAQ().termine()]).then(function(x){
    var D = x[0], evs = x[1].filter(function(ev){ return festVonTitel(ev.subject) === f && kalDatum(ev.start.dateTime).j === jahr; }), ord = D.jahre[jahr];
    return (ord ? VAQ().kinder(ord.id) : Promise.resolve([])).then(function(inhalt){
      s.textContent = "";
      add(s, el("h1", null, f.sym + " " + f.name + " " + jahr));
      var lead = el("p", "lead");
      if(evs.length) evs.forEach(function(ev){ add(lead, terminLink(ev), " "); });
      else add(lead, geplanteJahre(f, jahr).indexOf(jahr) > -1 ? offenText(f, jahr) + ". " : "Kein Termin im Vereinskalender. ");
      if(ord && ord.webUrl){ var o = el("a", null, "Ordner in Teams öffnen"); o.href = ord.webUrl; o.target = "_blank"; o.rel = "noopener"; add(lead, " · ", o); }
      add(s, lead);
      if(!ord){ add(s, el("div", "hinweis", "Für " + jahr + " gibt es im Team „Veranstaltungen“ noch keinen Ordner. Anlegen in Teams im Kanal „" + (D.ordner ? D.ordner.name : f.name) + "“: Ordner „" + f.name + " " + jahr + "“.")); return; }
      /* Bereiche: Dateien nach Namen sortiert. Ein Unterordner, dessen Name zu einem Bereich passt (z. B. „Dienstplan“, „Tombola“),
         gehört zu diesem Knopf; andere Unterordner bekommen einen eigenen Knopf. */
      var gruppen = {}, reihenfolge = [];
      function rein(k, name, sym, it){ if(!gruppen[k]){ gruppen[k] = {key: k, name: name, sym: sym, dateien: [], ordner: []}; reihenfolge.push(k); } if(it) gruppen[k].dateien.push(it); return gruppen[k]; }
      BEREICHE.forEach(function(b){ if(b.key === "dienstplan" || b.key === "getraenke" || b.key === "essen" || b.key === "tombola") rein(b.key, b.name, b.sym); });
      inhalt.forEach(function(it){
        var b = bereichVon(it.name);
        if(it.folder){ if(b.key !== "sonstiges" && b.key !== "bilder" && b.name.toLowerCase().indexOf(it.name.toLowerCase().split(" ")[0]) === 0) rein(b.key, b.name, b.sym).ordner.push(it);
          else rein("ordner:" + it.name, it.name, b.key === "sonstiges" ? "📁" : b.sym).ordner.push(it); return; }
        rein(b.key, b.name, b.sym, it); });
      var knoepfe = el("div", "bereiche");
      reihenfolge.forEach(function(k){ var g = gruppen[k], n = g.dateien.length + g.ordner.reduce(function(m, o){ return m + ((o.folder && o.folder.childCount) || 0); }, 0);
        var a = el("a", "bereich" + (ber === k ? " an" : "") + (n ? "" : " leer")); a.href = vaLink(f, jahr, k);
        add(a, add(el("span", "rund"), g.sym, n ? el("span", "zahl", String(n)) : null), el("span", "name", g.name)); add(knoepfe, a); });
      add(s, knoepfe);
      var box = el("div"); add(s, box);
      if(!ber){ add(box, el("p", "lead", "Wähle einen Bereich.")); return; }
      var g = gruppen[ber]; if(!g){ add(box, el("p", "lead", "Diesen Bereich gibt es in " + jahr + " nicht.")); return; }
      var karte = el("div", "karte"); add(box, karte); add(karte, el("h2", null, g.sym + " " + g.name));
      if(g.ordner.length){ var lp = el("p", "lead"); g.ordner.forEach(function(o, i){ var lo = el("a", null, "Ordner „" + o.name + "“ in Teams öffnen"); lo.href = o.webUrl; lo.target = "_blank"; lo.rel = "noopener"; if(i) add(lp, " · "); add(lp, lo); }); add(karte, lp); }
      var platz = el("div", "laden", "Wird geladen …"); add(karte, platz);
      Promise.all(g.ordner.map(function(o){ return VAQ().kinder(o.id); })).then(function(l){
        var alleD = g.dateien.concat([].concat.apply([], l));
        if(!alleD.length){ platz.replaceWith(el("p", "lead", "Noch keine Unterlagen für " + g.name + " " + jahr + ". Dateien dafür " + (g.ordner.length ? "in den Ordner „" + g.ordner[0].name + "“" : "in den Jahresordner") + " in Teams legen; im Jahresordner entscheidet der Name über den Bereich (z. B. „Dienstplan …“, „Getränke …“, „Tombola …“).")); return; }
        platz.replaceWith(dateiListe(alleD));
        /* Dienstplan und Tombola: Excel direkt als Tabelle zeigen */
        if(ber === "dienstplan" || ber === "tombola") alleD.filter(function(d){ return !d.folder && /\.xlsx$/i.test(d.name); }).forEach(function(d){
          var platz2 = el("div", "laden", "„" + d.name + "“ wird geladen …"); add(karte, platz2);
          VAQ().blatt(d.id).then(function(b){ var c = el("div");
              if(ber === "tombola" && tombolaListe(b.werte)) add(c, el("h2", null, d.name), tombolaEditor(d, b));
              else if(ber === "dienstplan" && dienstListe(b.werte)) add(c, el("h2", null, d.name), dienstEditor(d, b));
              else add(c, el("h2", null, d.name + " · Blatt „" + b.name + "“"), tabelleAus(b.werte));
              platz2.replaceWith(c); })
            .catch(function(){ platz2.replaceWith(el("p", "grau", "„" + d.name + "“ ließ sich nicht als Tabelle anzeigen – bitte in Excel öffnen.")); }); });
      }).catch(function(e){ platz.replaceWith(el("div", "fehler", vaFehler(e))); });
    });
  }).catch(function(e){ fehlerZeigen(vaFehler(e)); });
}
/* Tombola-Liste (Vorlage Tools/make_tombola.py): Kopf in Zeile 4, Einträge ab Zeile 5 mit Nr in Spalte A.
   Spalten B–K: Preis, Firma, Ansprechpartner, Telefon, Angefragt am, Angefragt von, Zugesagt, Abgeholt, Wert, Bemerkung.
   Geschrieben wird je Zeile B–K; Nr (A) und die Zähler unter der Liste (Formeln) bleiben unberührt. */
var TB_SP = ["preis", "firma", "ansprech", "tel", "am", "von", "zugesagt", "abgeholt", "wert", "bem"];
/* Aufbau ab 2027, erkannt an „Stand“ in E4: gleiche Angaben wie hier im Portal, Stand steht ausdrücklich in Spalte E. Ebenfalls B–K. */
var TB_NEU = ["firma", "preis", "von", "stand", "zugesagt", "am", "ansprech", "tel", "wert", "bem"];
var TB_STAND = ["noch nicht angesprochen", "in Besorgung", "erledigt"];
var TB_NAME = {preis: "Preis", firma: "Firma / Spender", ansprech: "Ansprechpartner", tel: "Telefon", am: "Angefragt am", von: "Kümmert sich", zugesagt: "Zugesagt", abgeholt: "Besorgt", stand: "Stand", wert: "Wert", bem: "Bemerkung"};
function tombolaKopf(w){ return (w[3] || []).map(function(x){ return txt(x).toLowerCase(); }); }
function tombolaSpalten(w){ return tombolaKopf(w)[4] === "stand" ? TB_NEU : TB_SP; }
function tombolaListe(w){ var k = tombolaKopf(w); return k[0] === "nr" && (k[1] === "preis" && /firma/.test(k[2] || "") || /firma/.test(k[1] || "") && k[2] === "preis" && k[4] === "stand"); }
function tombolaZeilen(w){ var out = [], sp = tombolaSpalten(w); for(var z = 5; z <= w.length; z++){ var nr = zelle(w, z, 0); if(typeof nr !== "number") continue;
  var o = {zeile: z, nr: nr}; sp.forEach(function(k, i){ o[k] = zelle(w, z, i + 1); }); out.push(o); } return out; }
/* Tombola als Liste in fester Reihenfolge (Nr) mit drei Ampeln je Eintrag, von denen immer nur eine leuchtet:
   rot = noch nicht angesprochen, gelb = in Besorgung, grün = erledigt. Abgeleitet aus vorhandenen Spalten (keine neue Spalte):
   Liste bis 2026 (ab 2027 steht der Stand in Spalte E, grün setzt dort auch Zugesagt Ja): grün = Abgeholt „Ja“; gelb = Angefragt am gesetzt oder Zugesagt „Ja“; sonst rot.
   Antippen einer Ampel setzt: grün → Abgeholt Ja; gelb → Abgeholt leer, Angefragt am (falls leer) = heute; rot → Abgeholt leer, Angefragt am leer, Zugesagt offen.
   Die Gesamtampel vor der Liste ist grün, wenn alle Einträge grün sind. Zeile antippen öffnet alle Felder. */
function tombolaEditor(d, b){
  var box = el("div"), sum = el("div", "summe"), SP = tombolaSpalten(b.werte), NEU = SP === TB_NEU, zeilen = tombolaZeilen(b.werte), liste = el("div", "scroll"), gesamt = el("div", "tbgesamt");
  var ex = el("a", null, "In Excel öffnen"); ex.href = d.webUrl; ex.target = "_blank"; ex.rel = "noopener";
  var ja = function(v){ return /^ja/i.test(txt(v)); }, belegt = function(z){ return txt(z.firma) || txt(z.preis); };
  var STUFE = [["rot", "noch nicht angesprochen"], ["gelb", "in Besorgung"], ["gruen", "erledigt"]];
  function stufe(z){ if(NEU) return Math.max(0, TB_STAND.map(function(x){ return x.toLowerCase(); }).indexOf(txt(z.stand).toLowerCase())); return ja(z.abgeholt) ? 2 : ((typeof z.am === "number" || txt(z.am)) || ja(z.zugesagt) ? 1 : 0); }
  function ampel(st, klein){ var a = el("span", "ampel" + (klein ? " klein" : "")); STUFE.forEach(function(x, i){ add(a, el("i", x[0] + (i === st ? " an" : ""))); }); return a; }
  var neuBtn = btn("primary", "+ Neuer Eintrag", function(){ var z = zeilen.filter(function(x){ return !belegt(x); })[0];
    if(!z){ zeigeToast("Keine freie Zeile mehr – bitte in Excel Zeilen einfügen."); return; } dialog(z); });
  var leg = el("div", "tbleg"); STUFE.forEach(function(x){ add(leg, add(el("span"), el("i", x[0] + " an"), x[1])); });
  add(box, add(el("p", "lead"), "Stand per Knopf setzen (✕ noch nicht angesprochen · … in Besorgung · ✓ erledigt). Eintrag antippen für alle Angaben. Gespeichert wird in der Excel in Teams. ", ex), gesamt, sum, leg, add(el("div", "reihe"), neuBtn), liste);
  function zaehlen(){ var n = [0, 0, 0], wert = 0, alle = 0; zeilen.forEach(function(z){ if(!belegt(z)) return; alle++; n[stufe(z)]++; wert += zahl(z.wert) || 0; });
    sum.textContent = ""; add(sum, add(el("span"), "Einträge ", el("b", null, String(alle))), add(el("span"), "offen ", el("b", null, String(n[0]))), add(el("span"), "in Besorgung ", el("b", null, String(n[1]))), add(el("span"), "erledigt ", el("b", null, String(n[2]))), add(el("span"), "Wert ", el("b", null, euro(wert))));
    var g = !alle ? 0 : (n[2] === alle ? 2 : (n[0] === alle ? 0 : 1));
    gesamt.textContent = ""; gesamt.className = "tbgesamt " + STUFE[g][0]; add(gesamt, ampel(g), el("b", null, !alle ? "Noch keine Einträge" : (g === 2 ? "Alles erledigt" : n[2] + " von " + alle + " erledigt"))); }
  function setzen(z, ziel, knopf){ var w = tombolaWerte(z), an = typeof z.am === "number" || txt(z.am);
    if(NEU) w.stand = TB_STAND[ziel];
    if(ziel === 2){ if(NEU) w.zugesagt = "Ja"; else w.abgeholt = "Ja"; }
    else { if(!NEU) w.abgeholt = ""; if(ziel === 1){ if(!an) w.am = datumZuSerie(new Date()); } else { w.am = ""; w.zugesagt = "offen"; } }
    knopf.disabled = true; speichern(z, w).catch(function(){ knopf.disabled = false; }); }
  function zeigen(){ liste.textContent = ""; zaehlen();
    var t = el("table", "matrix tb"), k = el("tr"); add(k, el("th", "breit", "Nr"), el("th", null, "Firma / Spender"), el("th", "breit", "Preis"), el("th", null, "Kümmert sich"), el("th", "m amp", "Stand"), el("th", "pf")); add(t, add(el("thead"), k));
    var tb = el("tbody"), n = 0;
    zeilen.forEach(function(z){ if(!belegt(z)) return; n++; var st = stufe(z), tr = el("tr", /^nein/i.test(txt(z.zugesagt)) ? "aus" : null), nm = el("th");
      add(nm, el("b", null, txt(z.firma) || "–"));
      var info = [txt(z.preis), ja(z.zugesagt) ? "zugesagt" : (/^nein/i.test(txt(z.zugesagt)) ? "abgesagt" : "")].filter(Boolean).join(" · ");
      if(info) add(nm, el("small", "nurhandy", info)); if(ja(z.zugesagt) || /^nein/i.test(txt(z.zugesagt))) add(nm, el("small", "breit", ja(z.zugesagt) ? "zugesagt" : "abgesagt")); if(txt(z.bem)) add(nm, el("small", null, txt(z.bem)));
      var amp = el("td", "m amp"), a = el("span", "ampel");
      STUFE.forEach(function(x, i){ var kn = el("button", x[0] + (i === st ? " an" : ""), ["✕", "…", "✓"][i]); kn.type = "button"; kn.title = x[1]; kn.setAttribute("aria-label", x[1]); kn.setAttribute("aria-pressed", i === st ? "true" : "false");
        kn.addEventListener("click", function(ev){ ev.stopPropagation(); if(i !== stufe(z)) setzen(z, i, kn); }); add(a, kn); });
      add(amp, a);
      add(tr, el("td", "breit", String(z.nr)), nm, el("td", "breit", txt(z.preis)), el("td", null, txt(z.von) || "–"), amp, el("td", "pf", "›"));
      matrixKlick(tr, function(){ dialog(z); }); add(tb, tr); });
    add(t, tb); if(n) add(liste, t); else add(liste, el("p", "lead", "Noch keine Einträge."));
    var wo = NEU ? "innerhalb der Liste Zeilen einfügen und Nr fortführen." : "über der Zusammenfassung Zeilen einfügen und Nr fortführen.", frei = zeilen.filter(function(z){ return !belegt(z); }).length;
    add(liste, el("p", "grau", frei ? frei + " freie Zeilen in der Liste. Mehr Zeilen: in Excel " + wo : "Keine freie Zeile mehr – in Excel " + wo)); }
  function tombolaWerte(z){ var o = {}; SP.forEach(function(k){ var v = z[k]; o[k] = v == null ? "" : v; }); return o; }
  function speichern(z, neuW){ var werte = SP.map(function(k){ return neuW[k]; });
    /* vorher frisch lesen: steht in der Zeile noch dieselbe Nr und derselbe Inhalt wie beim Laden? Sonst nicht speichern, sondern den neuen Stand zeigen. */
    return VAQ().blatt(d.id).then(function(b2){ if(zelle(b2.werte, z.zeile, 0) !== z.nr) throw new Error("Die Liste wurde inzwischen in Excel geändert. Bitte die Seite neu laden.");
      var anders = SP.filter(function(k, i){ return txt(zelle(b2.werte, z.zeile, i + 1)) !== txt(z[k]); });
      if(anders.length){
        tombolaZeilen(b2.werte).forEach(function(n){ zeilen.forEach(function(x){ if(x.zeile === n.zeile && x.nr === n.nr) SP.forEach(function(k){ x[k] = n[k]; }); }); });
        zeigen(); var ko = new Error("Nicht gespeichert: Der Eintrag wurde inzwischen geändert. Hier ist der neue Stand."); ko.konflikt = anders; throw ko; }
      return VAQ().schreiben(d.id, b2.name, "B" + z.zeile + ":K" + z.zeile, [werte]); })
      /* Excel kann Eingaben umwandeln (z. B. Text in Zahl): den zurückgemeldeten Stand merken */
      .then(function(a){ var neu = a && a.values && a.values[0] && a.values[0].length === SP.length ? a.values[0] : werte; SP.forEach(function(k, i){ z[k] = neu[i]; }); zeigen(); zeigeToast((txt(z.firma) || "Zeile " + z.nr) + " gespeichert ✓"); })
      .catch(function(e){ zeigeToast(e && e.status ? vaFehler(e) : (e.message || "Speichern hat nicht geklappt.")); throw e; });
  }
  function dialog(z, hinweis){
    var dl = el("dialog"), f = el("form", "karte"); f.noValidate = true;
    function feld(t, i, cls){ var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); return l; }
    function eingabe(v, typ, ph){ var i = el("input"); i.type = typ || "text"; i.value = v == null ? "" : v; if(ph) i.placeholder = ph; return i; }
    function auswahl(v, werte){ var s2 = el("select"); werte.forEach(function(w){ var o = el("option", null, w || "–"); o.value = w; add(s2, o); }); s2.value = werte.indexOf(txt(v)) > -1 ? txt(v) : werte[0]; return s2; }
    var e = {firma: eingabe(txt(z.firma)), preis: eingabe(txt(z.preis)), von: eingabe(txt(z.von), "text", "Name"), abgeholt: auswahl(z.abgeholt, ["", "Ja", "Nein"]),
      stand: auswahl(TB_STAND[stufe(z)], TB_STAND), zugesagt: auswahl(z.zugesagt, ["offen", "Ja", "Nein"]), ansprech: eingabe(txt(z.ansprech), "text", "Name"), tel: eingabe(txt(z.tel), "tel"),
      am: eingabe(typeof z.am === "number" ? (function(dd){ return dd.getUTCFullYear() + "-" + pad(dd.getUTCMonth() + 1) + "-" + pad(dd.getUTCDate()); })(serieZuDatum(z.am)) : "", "date"),
      wert: eingabe(z.wert === "" || z.wert == null ? "" : zahlText(z.wert), "text", "0"), bem: eingabe(txt(z.bem))};
    e.wert.inputMode = "decimal"; e.abgeholt.options[0].textContent = "offen";
    var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
    add(f, el("h2", null, belegt(z) ? "Tombola-Eintrag ändern" : "Neuer Tombola-Eintrag"), hinweis ? el("p", "hinweis", hinweis) : null,
      add(el("div", "formular"), feld("Firma / Spender", e.firma, "w2"), feld("Preis", e.preis, "w2"), feld("Kümmert sich (angefragt von)", e.von), NEU ? feld("Stand", e.stand) : feld("Besorgt (abgeholt)", e.abgeholt),
        feld("Zugesagt", e.zugesagt), feld("Angefragt am", e.am), feld("Ansprechpartner", e.ansprech), feld("Telefon", e.tel), feld("Wert (€)", e.wert), feld("Bemerkung", e.bem, "w2")),
      add(el("div", "reihe"), ok, btn("", "Abbrechen", function(){ dl.close(); dl.remove(); })));
    add(dl, f); document.body.appendChild(dl); dl.showModal(); e.firma.focus();
    f.addEventListener("submit", function(ev){ ev.preventDefault();
      var wert = eingabeZahl(e.wert.value), d0 = isoZuDatum(e.am.value);
      if(e.wert.value.trim() && wert == null){ zeigeToast("Wert bitte als Zahl eingeben."); return; }
      if(!e.firma.value.trim() && !e.preis.value.trim()){ zeigeToast("Bitte Firma oder Preis eintragen."); return; }
      ok.disabled = true;
      speichern(z, {preis: e.preis.value.trim(), firma: e.firma.value.trim(), ansprech: e.ansprech.value.trim(), tel: e.tel.value.trim(), am: d0 ? datumZuSerie(d0) : "", von: e.von.value.trim(),
        stand: e.stand.value, zugesagt: NEU && e.stand.value === TB_STAND[2] ? "Ja" : e.zugesagt.value, abgeholt: e.abgeholt.value, wert: wert == null ? "" : wert, bem: e.bem.value.trim()})
        .then(function(){ dl.close(); dl.remove(); }).catch(function(er){ ok.disabled = false;
          if(er && er.konflikt){ dl.close(); dl.remove(); dialog(z, "Nicht gespeichert: Dieser Eintrag wurde inzwischen von jemand anderem geändert (" + er.konflikt.map(function(k){ return TB_NAME[k]; }).join(", ") + "). Unten steht der neue Stand. Bitte deine Änderung noch einmal eintragen und speichern."); } });
    });
  }
  zeigen(); return box;
}
/* Buchbarer Dienstplan (Vorlage Tools/make_dienstplan.py): erstes Blatt „Dienste“, Kopfdaten in Zeile 2
   (B2 Veranstaltung, D2 Datum, F2 Beginn, H2 „Öffentlich buchbar“ Ja/Nein), Tabelle ab Zeile 4:
   ID, Bereich, Datum, Von, Bis, Platz, Name, E-Mail, Telefon, Quelle, Eingetragen am, Bemerkung, dahinter optional Gesamtverantwortung und Teilverantwortung (per Überschrift gesucht) – je Platz eine Zeile.
   Intern zuweisen schreibt G–K (Quelle „intern“), Freigeben leert G–K. Vorher wird frisch gelesen, ob die ID noch in der Zeile steht
   und der Platz nicht inzwischen über das Formular gebucht wurde. Freie Plätze erscheinen (ohne Namen) auf der öffentlichen Seite /dienste/. */
var DP_SP = ["id", "bereich", "datum", "von", "bis", "platz", "name", "mail", "tel", "quelle", "am", "bem"];
var WT = ["So", "Mo", "Di", "Mi", "Do", "Fr", "Sa"];
function dienstListe(w){ var k = (w[3] || []).map(function(x){ return txt(x).toLowerCase(); }); return k[0] === "id" && k[1] === "bereich" && k[6] === "name"; }
function dienstZeilen(w){ var out = [], k = (w[3] || []).map(function(x){ return txt(x).toLowerCase(); });
  var iG = k.indexOf("gesamtverantwortung"), iT = k.indexOf("teilverantwortung"); if(iT < 0) iT = k.indexOf("verantwortlich");
  for(var z = 5; z <= w.length; z++){ var id = txt(zelle(w, z, 0)); if(!id) continue;
  var o = {zeile: z}; DP_SP.forEach(function(k, i){ o[k] = zelle(w, z, i); }); o.id = id;
  o.gesamt = iG < 0 ? "" : txt(zelle(w, z, iG)); o.verantw = iT < 0 ? "" : txt(zelle(w, z, iT)); out.push(o); } return out; }
function tagText(v){ if(typeof v !== "number") return txt(v); return WT[serieZuDatum(v).getUTCDay()] + ", " + datumText(v); }
function dienstZeit(z){ var a = txt(z.von), b = txt(z.bis); return a && b ? a + "–" + b + " Uhr" : (a ? "ab " + a + " Uhr" : (b ? "bis " + b + " Uhr" : "Zeit offen")); }
function dienstEditor(d, b){
  var box = el("div"), sum = el("div", "summe"), zeilen = dienstZeilen(b.werte), liste = el("div"), blatt = b.name;
  var spamBox = el("div", "reihe");
  var buchbar = /^ja/i.test(txt(zelle(b.werte, 2, 7)));
  var ex = el("a", null, "In Excel öffnen"); ex.href = d.webUrl; ex.target = "_blank"; ex.rel = "noopener";
  var pub = el("a", null, "Öffentliche Seite „Dienste buchen“"); pub.href = "/dienste/"; pub.target = "_blank"; pub.rel = "noopener";
  var schalter = el("label", "schalter"), cb = el("input"); cb.type = "checkbox"; cb.checked = buchbar;
  add(schalter, cb, " Freie Plätze öffentlich buchbar");
  cb.addEventListener("change", function(){ var neu = cb.checked; cb.disabled = true;
    VAQ().schreiben(d.id, blatt, "H2", [[neu ? "Ja" : "Nein"]]).then(function(){ buchbar = neu; zeigeToast(neu ? "Öffentlich buchbar ✓ (erscheint mit dem nächsten Abgleich)" : "Nicht mehr öffentlich buchbar"); })
      .catch(function(e){ cb.checked = !neu; zeigeToast(e && e.status ? vaFehler(e) : "Speichern hat nicht geklappt."); }).then(function(){ cb.disabled = false; }); });
  add(box, add(el("p", "lead"), "Platz antippen, um jemanden einzutragen oder den Platz wieder freizugeben. Freie Plätze können Externe über die öffentliche Seite buchen (Microsoft Forms); die Buchung landet automatisch hier. ", ex, " · ", pub),
    schalter, sum, spamBox, liste);
  /* Spam/Fehlbuchungen: alle Buchungen über das Formular von heute auf einmal löschen (je Zeile frisch geprüft). */
  function heuteFormular(){ var h = new Date(), t = pad(h.getDate()) + "." + pad(h.getMonth() + 1) + "." + h.getFullYear(), serie = datumZuSerie(h);
    return zeilen.filter(function(z){ return txt(z.name) && txt(z.quelle) === "Formular" && (typeof z.am === "number" ? Math.floor(z.am) === serie : txt(z.am).indexOf(t) === 0); }); }
  function spamKnopf(){ spamBox.textContent = ""; var l = heuteFormular(); if(!l.length) return;
    var b = btn("gefahr", "Heutige Formular-Buchungen löschen (" + l.length + ")", function(){
      if(!confirm(l.length + " Buchung(en) von heute über das Formular löschen?\n" + l.map(function(z){ return "– " + txt(z.name) + " (" + txt(z.bereich) + ")"; }).join("\n") + "\n\nNur bei Spam oder Fehlbuchungen. Es gehen keine Mails raus.")) return;
      b.disabled = true; var i = 0;
      (function weiter(){ if(i >= l.length){ zeigeToast(l.length + " Buchung(en) gelöscht ✓"); return; } var z = l[i++];
        speichern(z, ["", "", "", "", ""]).then(weiter, function(){ b.disabled = false; }); })(); });
    add(spamBox, b, el("span", "grau", " Bei Spam zusätzlich oben „Freie Plätze öffentlich buchbar“ ausschalten.")); }
  function zeigen(){ liste.textContent = ""; sum.textContent = "";
    var belegt = zeilen.filter(function(z){ return txt(z.name); }).length;
    spamKnopf();
    var ges = zeilen.map(function(z){ return z.gesamt; }).filter(Boolean).filter(function(v, i, a){ return a.indexOf(v) === i; });
    if(ges.length) add(sum, add(el("span"), "Gesamtverantwortung ", el("b", null, ges.join(", "))));
    add(sum, add(el("span"), "Plätze ", el("b", null, String(zeilen.length))), add(el("span"), "besetzt ", el("b", null, String(belegt))), add(el("span"), "frei ", el("b", null, String(zeilen.length - belegt))));
    var t = el("table", "matrix dp"), k = el("tr"); add(k, el("th", null, "Platz"), el("th", null, "Wer"), el("th", "breit", "Eingetragen"), el("th", "pf")); add(t, add(el("thead"), k));
    var tb = el("tbody"), gruppe = null;
    zeilen.forEach(function(z){ var g = txt(z.bereich) + "|" + z.datum;
      if(g !== gruppe){ gruppe = g; var alle = zeilen.filter(function(x){ return txt(x.bereich) + "|" + x.datum === g; }), voll = alle.filter(function(x){ return txt(x.name); }).length;
        var gr = el("tr", "gr"), gt = el("td"); gt.colSpan = 4;
        add(gt, el("b", null, txt(z.bereich)), " · " + tagText(z.datum) + " · " + dienstZeit(z) + " ", el("span", "chip" + (voll === alle.length ? " ok" : ""), voll + "/" + alle.length + " besetzt"));
        var ver = alle.map(function(x){ return txt(x.verantw); }).filter(Boolean)[0];
        if(ver) add(gt, el("small", null, "Teilverantwortung: " + ver));
        if(txt(alle[0].bem)) add(gt, el("small", null, txt(alle[0].bem)));
        add(tb, add(gr, gt)); }
      var tr = el("tr", txt(z.name) ? null : "frei"), wer = el("td");
      if(txt(z.name)){ add(wer, el("b", null, txt(z.name))); if(txt(z.mail) || txt(z.tel)) add(wer, el("small", null, [txt(z.mail), txt(z.tel)].filter(Boolean).join(" · "))); }
      else add(wer, el("span", "chip frei", "frei"));
      var q = txt(z.quelle) === "Formular" ? "über Formular" : (txt(z.quelle) ? txt(z.quelle) : "");
      add(tr, el("td", null, "Platz " + txt(z.platz)), wer, el("td", "breit", [q, typeof z.am === "number" ? datumText(Math.floor(z.am)) : txt(z.am)].filter(Boolean).join(" · ")), el("td", "pf", "›"));
      matrixKlick(tr, function(){ dialog(z); }); add(tb, tr); });
    add(t, tb); add(liste, add(el("div", "scroll"), t)); }
  function speichern(z, werte, nurWennFrei){
    return VAQ().blatt(d.id).then(function(b2){ if(txt(zelle(b2.werte, z.zeile, 0)) !== z.id) throw new Error("Der Dienstplan wurde inzwischen in Excel geändert. Bitte die Seite neu laden.");
        var jetzt = txt(zelle(b2.werte, z.zeile, 6));
        if(nurWennFrei && jetzt && jetzt !== txt(z.name)) throw new Error("Dieser Platz wurde inzwischen vergeben (" + jetzt + "). Bitte die Seite neu laden.");
        return VAQ().schreiben(d.id, b2.name, "G" + z.zeile + ":K" + z.zeile, [werte]); })
      .then(function(){ ["name", "mail", "tel", "quelle", "am"].forEach(function(k, i){ z[k] = werte[i]; }); zeigen(); zeigeToast(werte[0] ? werte[0] + " eingetragen ✓" : "Buchung gelöscht, Platz frei ✓"); })
      .catch(function(e){ zeigeToast(e && e.status ? vaFehler(e) : (e.message || "Speichern hat nicht geklappt.")); throw e; }); }
  function dialog(z){
    var dl = el("dialog"), f = el("form", "karte"); f.noValidate = true;
    function feld(t, i, cls){ var l = el("label", "fld" + (cls ? " " + cls : ""), t); add(l, i); return l; }
    function eingabe(v, typ, ph){ var i = el("input"); i.type = typ || "text"; i.value = v == null ? "" : v; if(ph) i.placeholder = ph; return i; }
    var e = {name: eingabe(txt(z.name), "text", "Vor- und Nachname"), mail: eingabe(txt(z.mail), "email", "optional"), tel: eingabe(txt(z.tel), "tel", "optional")};
    var ok = el("button", "btn primary", "Speichern"); ok.type = "submit";
    var frei = txt(z.name) ? btn("gefahr", "Buchung löschen", function(){ if(!confirm("Buchung löschen und Platz wieder freigeben?\n" + txt(z.name) + " wird ausgetragen. Eine Mail geht dabei nicht raus.")) return; frei.disabled = true;
      speichern(z, ["", "", "", "", ""]).then(function(){ dl.close(); dl.remove(); }).catch(function(){ frei.disabled = false; }); }) : null;
    add(f, el("h2", null, txt(z.bereich) + " · Platz " + txt(z.platz)), el("p", "lead", tagText(z.datum) + " · " + dienstZeit(z) + (txt(z.verantw) ? " · Teilverantwortung: " + txt(z.verantw) : "") + (txt(z.bem) ? " · " + txt(z.bem) : "")),
      add(el("div", "formular"), feld("Name", e.name, "w2"), feld("E-Mail", e.mail), feld("Telefon", e.tel)),
      add(el("div", "reihe"), ok, frei, btn("", "Abbrechen", function(){ dl.close(); dl.remove(); })));
    add(dl, f); document.body.appendChild(dl); dl.showModal(); e.name.focus();
    f.addEventListener("submit", function(ev){ ev.preventDefault(); var n = e.name.value.trim();
      if(!n){ zeigeToast("Bitte einen Namen eintragen – oder „Buchung löschen“."); return; }
      var neu = !txt(z.name), am = neu ? datumZuSerie(new Date()) + (new Date().getHours() * 60 + new Date().getMinutes()) / 1440 : z.am;
      ok.disabled = true;
      speichern(z, [n, e.mail.value.trim(), e.tel.value.trim(), neu ? "intern" : (txt(z.quelle) || "intern"), am == null ? "" : am], neu)
        .then(function(){ dl.close(); dl.remove(); }).catch(function(){ ok.disabled = false; }); });
  }
  zeigen(); return box;
}
function tabelleAus(werte){
  var zeilen = werte.filter(function(r){ return r.some(function(v){ return !leer(v); }); }).slice(0, 300);
  var breite = zeilen.reduce(function(m, r){ var l = r.length; while(l && leer(r[l - 1])) l--; return Math.max(m, l); }, 0);
  var t = el("table", "tabelle"), tb = el("tbody"); add(t, tb);
  zeilen.forEach(function(r){ var tr = el("tr"); for(var i = 0; i < breite; i++){ var v = r[i]; add(tr, el("td", null, typeof v === "number" && v > 40000 && v < 60000 ? datumText(v) : (typeof v === "number" && v > 0 && v < 1 ? zeitText(v) : txt(v)))); } add(tb, tr); });
  return add(el("div", "scroll"), t);
}
function zeitText(v){ var m = Math.round(v * 1440); return pad(Math.floor(m / 60)) + ":" + pad(m % 60); }
function seiteVaAllgemein(s){
  pfad([["Start", "#/"], ["Veranstaltungen", "#/veranstaltungen"], ["Allgemein"]]);
  ladeHinweis(s);
  VAQ().kinder(null).then(function(w){ var gen = w.filter(function(x){ return x.folder && /^general$/i.test(x.name); })[0];
    return gen ? VAQ().kinder(gen.id).then(function(l){ return {gen: gen, l: l}; }) : {gen: null, l: []}; }).then(function(D){
    s.textContent = ""; add(s, el("h1", null, "🗂️ Allgemein"), el("p", "lead", "Kanal „General“ im Team „Veranstaltungen“: Aufgabenlisten der Stände und allgemeine Unterlagen."));
    add(s, dateiListe(D.l));
  }).catch(function(e){ fehlerZeigen(vaFehler(e)); });
}

/* ---------- Jugend und Aktive ----------
 * Stand: Homepage 1928schneeberg.de (gelesen am 24.11.2026). Hier stehen bewusst keine Namen –
 * Trainer, Betreuer und Kontakte stehen auf der Homepage (Link je Mannschaft). */
var MANNSCHAFTEN = {
  aktive: {titel: "Aktive", sym: "🥅", lead: "Herrenmannschaften, Saison 2026/2027.", gruppen: [
    {name: "1. & 2. Mannschaft", link: "https://1928schneeberg.de/1-2-mannschaft/", teams: [
      {name: "1. Mannschaft", info: "A-Klasse"}, {name: "2. Mannschaft", info: "B-Klasse"}],
      training: ["Dienstag 19:00–20:45 Uhr", "Freitag 18:30–20:15 Uhr (anschließend Spielersitzung)"], ort: "Ort auf der Homepage nicht angegeben"}]},
  jugend: {titel: "Jugend", sym: "🧒", lead: "Alle Jugendmannschaften mit Trainingszeiten.", gruppen: [
    {name: "Großfeld", link: "https://1928schneeberg.de/jugend-grossfeld/", teams: [
      {name: "A-Jugend", info: "U19", training: ["Montag 19:00–20:30 Uhr (Amorbach)", "Mittwoch 19:00–20:30 Uhr (Amorbach)"]},
      {name: "B-Jugend", info: "U17", training: ["Montag 18:00–19:30 Uhr (Kirchzell)", "Mittwoch 18:00–19:30 Uhr (Kirchzell)"]},
      {name: "C-Jugend", info: "U15", training: ["Dienstag 18:00–19:30 Uhr (Amorbach)", "Donnerstag 18:00–19:30 Uhr (Schneeberg)"]},
      {name: "D-Jugend", info: "U13", training: ["Dienstag 17:30–19:00 Uhr (Schneeberg)", "Donnerstag 17:30–19:00 Uhr (Amorbach)"]}]},
    {name: "Kleinfeld", link: "https://1928schneeberg.de/jugend-kleinfeld/", teams: [
      {name: "E-Jugend", info: "U11", training: ["Montag 17:00–18:30 Uhr (Schneeberg)", "Mittwoch 17:00–18:30 Uhr (Schneeberg)"]},
      {name: "F-Jugend", info: "U9", training: ["Dienstag 17:00–18:30 Uhr (Schneeberg)", "Donnerstag 17:00–18:30 Uhr (Schneeberg)"]},
      {name: "Bambini", info: "", training: ["Donnerstag 16:45–18:00 Uhr (Schneeberg)"]}]},
    {name: "Mädchen", link: "https://1928schneeberg.de/maedchenmannschaft/", teams: [
      {name: "Mädchenmannschaft", info: "12 bis 18 Jahre", training: ["Mittwoch 19:00–20:15 Uhr (Sportplatz Schneeberg)"]}]}]}
};
/* Daten aus Teams: Team „TEAM Jugend“ (Gruppe TEAMJugend), Ordner General.
 *  - „Mannschaften.xlsx“, Blatt „Mannschaften“ (Kopf Zeile 4): A Bereich · B Gruppe · C Mannschaft · D Klasse/Alter · E Trainer
 *    F Betreuer · G Ansprechpartner · H Telefon · I E-Mail · J Homepage · K Bemerkung
 *  - „Übersicht Training_Spiel.xlsx“: Wochenplan je Saison (Blattname z. B. „2026_27“); angezeigt wird die neueste Saison.
 * Ohne Zugriff auf das Team zeigt das Portal die Angaben von der Homepage (MANNSCHAFTEN, ohne Namen). */
var MS = { gruppe: "TEAMJugend", liste: "General/Mannschaften.xlsx", plan: "General/Übersicht Training_Spiel.xlsx" };
var msCache = null;
function msArt(name){ name = txt(name); if(/^u\s?\d|bambini|jugend|mädchen|maedchen/i.test(name)) return "jugend"; if(/mannschaft|damen|herren|^ah\b|alte herren/i.test(name)) return "aktive"; return ""; }
var MsLive = {
  laden: function(){ if(msCache) return Promise.resolve(msCache);
    return gf("/groups?$filter=" + encodeURIComponent("mailNickname eq '" + MS.gruppe + "'") + "&$select=id").then(function(r){
      var g = r && r.value && r.value[0]; if(!g){ var e = new Error("Gruppe"); e.status = 404; throw e; }
      var dr = "/groups/" + g.id + "/drive";
      var liste = gf(dr + "/root:/" + pfadK(MS.liste) + "?$select=id,webUrl").then(function(it){
        return gf(dr + "/items/" + it.id + "/workbook/worksheets('Mannschaften')/usedRange(valuesOnly=true)?$select=address,values").then(function(b){ return {web: it.webUrl, werte: ausrichten(b.address, b.values || [])}; }); });
      var plan = gf(dr + "/root:/" + pfadK(MS.plan) + "?$select=id,webUrl").then(function(it){ var wb = dr + "/items/" + it.id + "/workbook";
        return gf(wb + "/worksheets?$select=name").then(function(l){
          var saisons = l.value.map(function(x){ return x.name; }).filter(function(n){ return /^\d{4}_\d{2}$/.test(n); }).sort(), n = saisons[saisons.length - 1] || l.value[0].name;
          return gf(wb + blattPfad(n) + "/usedRange(valuesOnly=true)?$select=values").then(function(b){ return {web: it.webUrl, blatt: n, werte: b.values || []}; }); }); }).catch(function(){ return null; });
      return Promise.all([liste, plan]).then(function(x){ return msCache = {liste: x[0], plan: x[1]}; }); }); }
};
var MsTest = { laden: function(){ return Promise.resolve({
  liste: {web: "#", werte: [[], [], [], ["Bereich"], ["Aktive", "Herren", "1. Mannschaft", "A-Klasse", "Trainer A (Beispiel)", "", "Trainer A", "0170/000000", "", "https://1928schneeberg.de/1-2-mannschaft/", ""],
    ["Jugend", "Großfeld", "C-Jugend", "U15", "Trainer B, Trainer C", "Betreuerin D", "Jugendleiter E", "0170/111111", "e@example.org", "https://1928schneeberg.de/jugend-grossfeld/", "Beispieldaten"],
    ["Jugend", "Kleinfeld", "Bambini", "", "Trainer F", "", "", "", "", "", ""]]},
  plan: {web: "#", blatt: "2026_27", werte: [["Übersicht Training & Spiel - Saison 2026/27"], ["", "", "Montag", "Dienstag", "Mittwoch"], ["Bambini", "Training", "", "", "17.00 - 18.30"], ["", "Spiel", "Turniere"], ["U 15 - C", "Training", "A 18.30", "", "S 18.30"], ["1. Mannschaft", "Training", "", "x", ""], ["Schneeberg", "Juli/August", "November"]]}}); } };
function MSQ(){ return TEST ? MsTest : MsLive; }
function seiteMannschaften(s, art){
  var M = MANNSCHAFTEN[art];
  pfad([["Start", "#/"], [M.titel]]);
  ladeHinweis(s); seite().firstChild.textContent = "Mannschaften werden aus Teams geladen …";
  MSQ().laden().then(function(D){
    s.textContent = "";
    add(s, el("h1", null, M.sym + " " + M.titel));
    var lead = el("p", "lead", "Aus dem Team „TEAM Jugend“: Liste „Mannschaften“ (Trainer, Betreuer, Ansprechpartner) und „Übersicht Training_Spiel“ (Trainingszeiten). Geändert wird dort. ");
    var l1 = el("a", null, "Liste öffnen"); l1.href = D.liste.web; l1.target = "_blank"; l1.rel = "noopener"; add(lead, l1);
    if(D.plan){ var l2 = el("a", null, "Übersicht öffnen"); l2.href = D.plan.web; l2.target = "_blank"; l2.rel = "noopener"; add(lead, " · ", l2); }
    add(s, lead);
    var w = D.liste.werte, gruppen = {}, reihe = [];
    for(var z = ERSTE; z <= w.length; z++){ var name = txt(zelle(w, z, 2)); if(!name) continue;
      var bereich = txt(zelle(w, z, 0)).toLowerCase(); if((art === "jugend") !== (bereich === "jugend")) continue;
      var gr = txt(zelle(w, z, 1)) || "Mannschaften"; if(!gruppen[gr]){ gruppen[gr] = []; reihe.push(gr); }
      gruppen[gr].push({name: name, klasse: txt(zelle(w, z, 3)), trainer: txt(zelle(w, z, 4)), betreuer: txt(zelle(w, z, 5)), ansprech: txt(zelle(w, z, 6)), tel: txt(zelle(w, z, 7)), mail: txt(zelle(w, z, 8)), link: txt(zelle(w, z, 9)), bem: txt(zelle(w, z, 10))}); }
    reihe.forEach(function(gr){ var k = el("div", "karte"); add(s, k); add(k, el("h2", null, gr));
      var t = el("table", "tabelle"), tb = el("tbody");
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Mannschaft"), el("th", null, "Trainer"), el("th", null, "Betreuer"), el("th", null, "Ansprechpartner"))), tb);
      gruppen[gr].forEach(function(m){
        var td1 = add(el("td"), el("b", null, m.name)); if(m.klasse) add(td1, el("div", "grau", m.klasse));
        if(m.link){ var hl = el("a", "grau", "Homepage"); hl.href = m.link; hl.target = "_blank"; hl.rel = "noopener"; add(td1, el("div"), hl); }
        var td4 = add(el("td"), m.ansprech || "–");
        if(m.tel){ var tl = el("a", null, "📞 " + m.tel); tl.href = "tel:" + m.tel.replace(/[^\d+]/g, ""); add(td4, el("br"), tl); }
        if(m.mail){ var ml = el("a", null, "✉️ " + m.mail); ml.href = "mailto:" + m.mail; add(td4, el("br"), ml); }
        var tr = add(el("tr"), td1, el("td", null, m.trainer || "–"), el("td", null, m.betreuer || "–"), td4); add(tb, tr);
        if(m.bem) add(tb, add(el("tr"), add(el("td"), ""), add(el("td"), el("span", "grau", m.bem)), el("td"), el("td"))); });
      add(k, add(el("div", "scroll"), t)); });
    if(!reihe.length) add(s, el("p", "lead", "In der Liste „Mannschaften“ steht noch keine Mannschaft mit Bereich „" + (art === "jugend" ? "Jugend" : "Aktive") + "“."));
    /* Wochenübersicht Training & Spiel: Zeilen der passenden Mannschaften, Kopfzeilen und übrige Zeilen bleiben */
    var k2 = el("div", "karte"); add(s, k2); add(k2, el("h2", null, "Training und Spiele" + (D.plan ? " · Saison " + D.plan.blatt.replace("_", "/") : "")));
    if(!D.plan){ add(k2, el("p", "lead", "„Übersicht Training_Spiel.xlsx“ wurde im Team „TEAM Jugend“ nicht gefunden.")); return; }
    var akt = "", zeilen = [];
    D.plan.werte.forEach(function(r, i){ var a = txt(r[0]); if(a) akt = msArt(a) || (i < 3 || /montag|dienstag/i.test(r.join(" ")) ? "kopf" : "sonst");
      else if(!r.some(function(v){ return !leer(v); })) return;
      if(akt === "kopf" || akt === art) zeilen.push(r); });
    add(k2, tabelleAus(zeilen));
  }).catch(function(e){
    s.textContent = "";
    add(s, el("h1", null, M.sym + " " + M.titel), el("div", "hinweis", e && (e.status === 403 || e.status === 404) ? "Kein Zugriff auf das Team „TEAM Jugend“ – angezeigt werden die Angaben von der Homepage ohne Namen. Für Trainer und Kontakte bitte bei der Verwaltung melden." : "Die Liste aus Teams konnte nicht geladen werden (" + fehlerText(e) + "). Angezeigt werden die Angaben von der Homepage."));
    mannschaftenHomepage(s, M); });
}
function mannschaftenHomepage(s, M){
  add(s, el("p", "lead", M.lead + " Stand laut Homepage (gelesen am 24.11.2026)."));
  M.gruppen.forEach(function(g){
    var k = el("div", "karte"); add(s, k);
    var hl = el("a", null, "Seite auf der Homepage"); hl.href = g.link; hl.target = "_blank"; hl.rel = "noopener";
    add(k, el("h2", null, g.name), add(el("p", "lead"), hl));
    var t = el("table", "tabelle"), tb = el("tbody");
    add(t, add(el("thead"), add(el("tr"), el("th", null, "Mannschaft"), el("th", null, "Klasse/Alter"), el("th", null, "Training"))), tb);
    g.teams.forEach(function(m){ var tr = (m.training || g.training || []).concat(m.training ? [] : (g.ort ? [g.ort] : []));
      var td = el("td"); tr.forEach(function(z, i){ if(i) add(td, el("br")); add(td, z); });
      add(tb, add(el("tr"), add(el("td"), el("b", null, m.name)), el("td", null, m.info || "–"), td)); });
    add(k, add(el("div", "scroll"), t));
  });
  var l = el("a", null, "1928schneeberg.de"); l.href = "https://1928schneeberg.de/"; l.target = "_blank"; l.rel = "noopener";
  add(s, add(el("p", "grau"), "Ergebnisse und Tabellen: ", l));
}

/* ---------- Bewässerungssteuerung (aus der iPhone-App übernommen) ----------
 * Blätter der Liegenschaften-Excel: „Kameras“, „Bewässerung“, „Bewässerung Regner“, „Bewässerung Programme“.
 * Geschaltet wird per HTTP an den Raspberry Pi: POST <Basis-URL><Ein-Pfad>?dauer=<Sekunden>, POST <Basis-URL><Aus-Pfad>,
 * GET <Basis-URL>/druck. Es läuft immer nur ein Regner; nach dem Ausschalten 10 s Sperre. Jedes Einschalten
 * schickt eine Maximaldauer mit. Programme laufen im Browser nur, solange die Seite offen ist.
 * Solange keine Basis-URL eingetragen ist, ist die Steuerung sichtbar, aber ausgegraut. */
var ANLAGEN = {alt: "Alter Sportplatz", neu: "Neuer Sportplatz"}, ANLAGEN_SCHLUESSEL = {"Alter Sportplatz": "alt", "Neuer Sportplatz": "neu"};
var BW_SPERRE = 10;
var BW_PROGRAMME_VORGABE = [ /* laut Anleitung, solange das Blatt „Bewässerung Programme“ leer ist */
  {kennung: "A", name: "Langes Programm", dauern: [90, 90, 60, 60, 60, 60, 60, 75, 75]},
  {kennung: "B", name: "Testlauf", dauern: [1, 1, 1, 1, 1, 1, 1, 1, 1]},
  {kennung: "C", name: "Tau-Programm", dauern: [5, 5, 5, 5, 5, 5, 5, 5, 5]},
  {kennung: "D", name: "30 Minuten je Regner", dauern: [30, 30, 30, 30, 30, 30, 30, 30, 30]}];
var BW = {lauf: null, sperreBis: 0, programm: null, meldung: "", fehler: "", druck: null, takt: null};
function bwBlatt(n){ return Q().blatt(n).catch(function(){ return []; }); }
function bwLaden(){
  return Promise.all(["Kameras", "Bewässerung", "Bewässerung Regner", "Bewässerung Programme"].map(bwBlatt)).then(function(b){
    var kameras = [], anlagen = [], regner = [], prog = {};
    for(var z = ERSTE; z <= b[0].length; z++){ var n = txt(zelle(b[0], z, 1)); if(n) kameras.push({name: n, anlage: txt(zelle(b[0], z, 2)), url: txt(zelle(b[0], z, 5)), typ: txt(zelle(b[0], z, 6)).toUpperCase() || "HLS", bem: txt(zelle(b[0], z, 8))}); }
    for(z = ERSTE; z <= b[1].length; z++){ var a = txt(zelle(b[1], z, 1)); if(a) anlagen.push({anlage: a, basis: txt(zelle(b[1], z, 2)), kamera: txt(zelle(b[1], z, 5)), modi: /^ja/i.test(txt(zelle(b[1], z, 6))), bem: txt(zelle(b[1], z, 7)), soll: zahl(zelle(b[1], z, 8))}); }
    for(z = ERSTE; z <= b[2].length; z++){ var r = txt(zelle(b[2], z, 2)); if(r) regner.push({anlage: txt(zelle(b[2], z, 1)), name: r, ein: txt(zelle(b[2], z, 3)), aus: txt(zelle(b[2], z, 4)), folge: zahl(zelle(b[2], z, 5)), dauer: zahl(zelle(b[2], z, 6)), soll: zahl(zelle(b[2], z, 8))}); }
    for(z = ERSTE; z <= b[3].length; z++){ var k = txt(zelle(b[3], z, 2)), an = txt(zelle(b[3], z, 1)); if(!k) continue; var id = an + "|" + k;
      (prog[id] = prog[id] || {anlage: an, kennung: k, name: txt(zelle(b[3], z, 3)), schritte: []}).schritte.push({regner: txt(zelle(b[3], z, 4)), dauer: zahl(zelle(b[3], z, 5)) || 0}); }
    /* Vorgaben wie in der App, falls Blätter fehlen */
    if(!kameras.length) kameras = [{name: "Kamera Alter Sportplatz", anlage: ANLAGEN.alt, url: "", typ: "HLS"}, {name: "Kamera Neuer Sportplatz", anlage: ANLAGEN.neu, url: "", typ: "HLS"}]; /* eine Kamera je Sportplatz */
    if(!anlagen.length) anlagen = [{anlage: ANLAGEN.alt, basis: "", kamera: "Kamera Alter Sportplatz", modi: false, bem: "Ein Ventil, nur ein und aus", soll: 7.5},
      {anlage: ANLAGEN.neu, basis: "", kamera: "Kamera Neuer Sportplatz", modi: true, bem: "Mehrere Regner, Reihenfolge und Dauer", soll: 8}];
    if(!regner.length){ regner.push({anlage: ANLAGEN.alt, name: "Beregnung gesamt", ein: "/ventil/1/ein", aus: "/ventil/1/aus", folge: 1, dauer: 20, soll: 7.5});
      for(var i = 1; i <= 9; i++) regner.push({anlage: ANLAGEN.neu, name: "Regner " + i, ein: "/ventil/" + i + "/ein", aus: "/ventil/" + i + "/aus", folge: i, dauer: 15, soll: i <= 3 ? 9 : 8}); }
    var programme = Object.keys(prog).map(function(k){ return prog[k]; }), vorgabe = false;
    if(!programme.some(function(p){ return p.anlage === ANLAGEN.neu; })){ vorgabe = true;
      BW_PROGRAMME_VORGABE.forEach(function(p){ programme.push({anlage: ANLAGEN.neu, kennung: p.kennung, name: p.name, schritte: p.dauern.map(function(d, i){ return {regner: "Regner " + (i + 1), dauer: d}; })}); }); }
    regner.sort(function(a, b){ return (a.folge || 99) - (b.folge || 99); });
    if(TEST && /[?&]pi\b/.test(location.search)) anlagen.forEach(function(a){ a.basis = "https://pi.test"; }); /* Testmodus: Attrappe der Steuerung */
    return {kameras: kameras, anlagen: anlagen, regner: regner, programme: programme, vorgabe: vorgabe};
  });
}
function bwUrl(an, pfadR, dauerMin){ if(!an.basis || !pfadR) return null; var u = an.basis.replace(/\/$/, "") + (pfadR.charAt(0) === "/" ? "" : "/") + pfadR;
  if(dauerMin > 0) u += (u.indexOf("?") < 0 ? "?" : "&") + "dauer=" + Math.round(dauerMin * 60); return u; }
function bwSenden(u, methode, rumpf){
  if(TEST && u.indexOf("https://pi.test") === 0){ (window.__pi = window.__pi || []).push((methode || "POST") + " " + u.slice(15)); return Promise.resolve({ok: true}); }
  return fetch(u, {method: methode || "POST", headers: rumpf ? {"Content-Type": "application/json"} : undefined, body: rumpf ? JSON.stringify(rumpf) : undefined})
    .then(function(r){ if(!r.ok) throw new Error("Die Steuerung hat mit Fehler " + r.status + " geantwortet."); return r; })
    .catch(function(e){ throw new Error(e && /Fehler \d/.test(e.message) ? e.message : "Die Steuerung ist nicht erreichbar."); });
}
function bwEin(an, r, dauer){
  if(BW.lauf) return Promise.reject(new Error("Es kann nur ein Regner laufen. Erst „" + BW.lauf.name + "“ ausschalten."));
  var rest = Math.ceil((BW.sperreBis - Date.now()) / 1000); if(rest > 0) return Promise.reject(new Error("Bitte noch " + rest + " s warten, dann darf der nächste Regner starten."));
  var u = bwUrl(an, r.ein, dauer); if(!u) return Promise.reject(new Error("Für „" + r.name + "“ ist kein Ein-Pfad hinterlegt."));
  return bwSenden(u).then(function(){ BW.lauf = {name: r.name, bis: Date.now() + dauer * 60000}; BW.meldung = r.name + " eingeschaltet (" + dauer + " min)."; });
}
function bwAus(an, r){
  var u = bwUrl(an, r.aus); if(!u) return Promise.reject(new Error("Für „" + r.name + "“ ist kein Aus-Pfad hinterlegt."));
  return bwSenden(u).then(function(){ if(BW.lauf && BW.lauf.name === r.name){ BW.lauf = null; BW.sperreBis = Date.now() + BW_SPERRE * 1000; } BW.meldung = r.name + " ausgeschaltet."; });
}
function bwAllesAus(an, liste){ if(BW.programm) BW.programm.stop = true; BW.programm = null;
  return liste.reduce(function(p, r){ return p.then(function(){ return r.aus ? bwAus(an, r).catch(function(){}) : null; }); }, Promise.resolve())
    .then(function(){ BW.lauf = null; BW.meldung = "Alles ausgeschaltet."; }); }
function bwWarte(ms, P){ return new Promise(function(ok){ var t0 = Date.now(); (function w(){ if(P.stop || Date.now() - t0 >= ms) ok(); else setTimeout(w, 500); })(); }); }
function bwProgramm(an, prog, liste, neuZeichnen){
  if(BW.programm || BW.lauf){ BW.fehler = "Es läuft schon etwas – erst ausschalten."; neuZeichnen(); return; }
  var P = BW.programm = {kennung: prog.kennung, name: prog.name, schritt: 0, stop: false};
  prog.schritte.reduce(function(kette, st, i){ return kette.then(function(){ if(P.stop) return;
    var r = liste.filter(function(x){ return x.name === st.regner; })[0]; if(!r || !st.dauer) return;
    P.schritt = i; neuZeichnen();
    return bwEin(an, r, st.dauer).then(function(){ neuZeichnen(); return bwWarte(st.dauer * 60000, P); })
      .then(function(){ if(!P.stop) return bwAus(an, r); }).then(function(){ neuZeichnen(); return bwWarte(BW_SPERRE * 1000, P); }); }); }, Promise.resolve())
    .catch(function(e){ BW.fehler = e.message; })
    .then(function(){ if(BW.programm === P) BW.programm = null; if(!P.stop) BW.meldung = "Programm " + prog.kennung + " beendet."; neuZeichnen(); });
}
/* Lage der Regner auf dem neuen Sportplatz, abgelesen vom Luftbild „Bewässerungspunkte“ (Tore links und rechts).
   u = von links nach rechts, v = von oben nach unten, je 0…1. Regner 4, 5, 6 und 7 haben je zwei Köpfe. */
var REGNER_LAGE = {1: [[.28, .42]], 2: [[.51, .42]], 3: [[.71, .42]], 4: [[.94, .17], [.96, .62]], 5: [[.73, .05], [.71, .86]],
  6: [[.25, .075], [.29, .90]], 7: [[.05, .27], [.065, .58]], 8: [[.50, .09]], 9: [[.51, .87]]};
function regnerNr(name){ var m = /(\d+)\s*$/.exec(name || ""); return m ? +m[1] : 0; }
/* Platzplan: Kreise je Regnerkopf. „an“ = läuft (leuchtet und sprüht), „wahl“ = angetippt. Antippen ruft waehle(nr). */
function regnerPlan(an, wahl, waehle){
  var X0 = 14, Y0 = 14, B = 372, H = 222, NS = "http://www.w3.org/2000/svg";
  function e(tag, at){ var x = document.createElementNS(NS, tag); for(var k in at) x.setAttribute(k, at[k]); return x; }
  var svg = e("svg", {viewBox: "0 0 400 250", "class": "rplan", role: "img", "aria-label": "Platzplan neuer Sportplatz mit den Regnern 1 bis 9"});
  svg.appendChild(e("rect", {x: 0, y: 0, width: 400, height: 250, rx: 10, "class": "rplan-rasen"}));
  var linien = e("g", {"class": "rplan-linie"});
  [["rect", {x: X0, y: Y0, width: B, height: H}], ["line", {x1: 200, y1: Y0, x2: 200, y2: Y0 + H}], ["circle", {cx: 200, cy: 125, r: 30}],
   ["rect", {x: X0, y: 125 - 60, width: 58, height: 120}], ["rect", {x: X0 + B - 58, y: 125 - 60, width: 58, height: 120}],
   ["rect", {x: X0, y: 125 - 27, width: 20, height: 54}], ["rect", {x: X0 + B - 20, y: 125 - 27, width: 20, height: 54}],
   ["rect", {x: X0 - 6, y: 125 - 12, width: 6, height: 24}], ["rect", {x: X0 + B, y: 125 - 12, width: 6, height: 24}]]
    .forEach(function(l){ linien.appendChild(e(l[0], l[1])); });
  svg.appendChild(linien);
  Object.keys(REGNER_LAGE).forEach(function(k){ var nr = +k;
    REGNER_LAGE[k].forEach(function(p){ var cx = X0 + p[0] * B, cy = Y0 + p[1] * H;
      var g = e("g", {"class": "rplan-r" + (nr === an ? " an" : "") + (nr === wahl ? " wahl" : ""), tabindex: 0, role: "button", "aria-label": "Regner " + nr});
      g.appendChild(e("circle", {cx: cx, cy: cy, r: 24, "class": "rplan-spray"}));
      g.appendChild(e("circle", {cx: cx, cy: cy, r: 12, "class": "rplan-kopf"}));
      var t = e("text", {x: cx, y: cy + 4.5, "text-anchor": "middle"}); t.textContent = nr; g.appendChild(t);
      g.addEventListener("click", function(){ waehle(nr); });
      g.addEventListener("keydown", function(ev){ if(ev.key === "Enter" || ev.key === " "){ ev.preventDefault(); waehle(nr); } });
      svg.appendChild(g); }); });
  return svg;
}
/* Beispielbild, solange es keine echte Kamera gibt (je Sportplatz eine Kamera geplant): gezeichnete, animierte Szene,
   kein Foto. Alter Sportplatz mit Blick von der Vereinsstraße (Sportheim im Hintergrund), neuer Sportplatz mit Blick
   von der Winterhelle (Hütten im Hintergrund). Zwei Kinder spielen sich den Ball zu, die Regner laufen. Fester Inhalt, keine Excel-Texte. */
var KAMERA_BLICK = {"Alter Sportplatz": "Vereinsstraße", "Neuer Sportplatz": "Winterhelle"};
function kameraBeispiel(anlage){
  var n = (kameraBeispiel.n = (kameraBeispiel.n || 0) + 1), alt = anlage === ANLAGEN.alt, blick = KAMERA_BLICK[anlage] || "";
  function kind(x, y, sk, trikot, hose, spiegel, verz){
    return '<g transform="translate(' + x + ' ' + y + ') scale(' + (spiegel ? -sk : sk) + ' ' + sk + ')">' +
      '<ellipse cx="0" cy="1" rx="14" ry="3.5" fill="rgba(0,0,0,.18)"/>' +
      '<line x1="-3" y1="-30" x2="-6" y2="0" stroke="#3b2a1d" stroke-width="5" stroke-linecap="round"/>' +
      '<g transform="translate(3 -30)"><g class="ks-kick" style="animation-delay:' + verz + 's"><line x1="0" y1="0" x2="2" y2="30" stroke="#3b2a1d" stroke-width="5" stroke-linecap="round"/><ellipse cx="4" cy="30" rx="5" ry="2.6" fill="#111"/></g></g>' +
      '<rect x="-9" y="-36" width="18" height="9" rx="2" fill="' + hose + '"/>' +
      '<rect x="-10" y="-60" width="20" height="26" rx="5" fill="' + trikot + '"/>' +
      '<line x1="-9" y1="-56" x2="-16" y2="-40" stroke="#f1c27d" stroke-width="4" stroke-linecap="round"/><line x1="9" y1="-56" x2="16" y2="-41" stroke="#f1c27d" stroke-width="4" stroke-linecap="round"/>' +
      '<circle cx="0" cy="-69" r="9" fill="#f1c27d"/><path d="M-9 -71 Q0 -82 9 -71 Q4 -76 -9 -71z" fill="#5b3a1e"/></g>'; }
  function regner(x, y, sk, verz){
    var strahl = ""; for(var i = 0; i < 4; i++) strahl += '<path class="ks-wasser" style="animation-delay:-' + (i * .25) + 's" d="M0 -10 Q ' + (30 + i * 14) + ' ' + (-52 - i * 6) + ' ' + (60 + i * 26) + ' ' + (-2 + i * 3) + '"/>';
    return '<g transform="translate(' + x + ' ' + y + ') scale(' + sk + ')"><ellipse cx="40" cy="2" rx="70" ry="10" fill="rgba(120,180,230,.18)"/>' +
      '<rect x="-2.5" y="-12" width="5" height="12" fill="#5d6b63"/><g class="ks-schwenk" style="animation-delay:-' + verz + 's">' + strahl + '</g></g>'; }
  var hinten = alt
    ? '<rect x="18" y="70" width="190" height="78" fill="#efe3c8"/><path d="M8 72 L113 30 L218 72z" fill="#9b4a2c"/>' +
      '<rect x="36" y="92" width="28" height="22" fill="#9cc3dc"/><rect x="80" y="92" width="28" height="22" fill="#9cc3dc"/><rect x="124" y="92" width="28" height="22" fill="#9cc3dc"/><rect x="168" y="96" width="22" height="52" fill="#7a5235"/>' +
      '<rect x="60" y="76" width="106" height="13" rx="2" fill="#1f4d2e"/><text x="113" y="86" font-size="9.5" font-weight="700" fill="#fff" text-anchor="middle" font-family="system-ui,sans-serif">SPORTHEIM</text>'
    : '<rect x="452" y="96" width="70" height="50" fill="#8a5a35"/><path d="M444 98 L487 70 L530 98z" fill="#5e3b22"/><rect x="478" y="116" width="18" height="30" fill="#5e3b22"/>' +
      '<rect x="540" y="104" width="60" height="42" fill="#956441"/><path d="M533 106 L570 82 L607 106z" fill="#6a4429"/><rect x="560" y="122" width="16" height="24" fill="#6a4429"/>' +
      '<rect x="40" y="108" width="48" height="38" fill="#e9e2d6"/><path d="M34 110 L64 88 L94 110z" fill="#a0533a"/>';
  var regnerHtml = alt ? regner(470, 318, 1, 0) : regner(140, 262, .8, .4) + regner(452, 236, .7, 1.1) + regner(300, 186, .5, 1.8);
  var svg = '<svg class="ks" viewBox="0 0 640 360" preserveAspectRatio="xMidYMid slice" role="img" aria-label="Beispielbild ' + anlage + ': zwei Kinder spielen Fußball, die Regner laufen">' +
    '<defs><linearGradient id="ksH' + n + '" x1="0" y1="0" x2="0" y2="1"><stop offset="0" stop-color="#9fd0f0"/><stop offset="1" stop-color="#e3f1f7"/></linearGradient></defs>' +
    '<rect width="640" height="160" fill="url(#ksH' + n + ')"/>' +
    '<path d="M0 122 Q120 92 250 112 T520 104 T640 110 V160 H0z" fill="#7da776"/>' +
    '<g fill="#3f6e3c"><circle cx="250" cy="118" r="20"/><circle cx="282" cy="112" r="24"/><circle cx="330" cy="120" r="18"/><circle cx="380" cy="114" r="22"/><circle cx="612" cy="116" r="22"/><circle cx="430" cy="124" r="15"/></g>' +
    hinten +
    '<path d="M0 146 H640 V360 H0z" fill="#4f8f3f"/>' +
    '<path d="M110 150 L530 150 L700 360 L-60 360z" fill="#5aa046"/>' +
    '<g fill="#63ab4e"><path d="M104 158 L536 158 L548 172 L92 172z"/><path d="M80 188 L560 188 L578 210 L62 210z"/><path d="M44 236 L596 236 L622 268 L18 268z"/><path d="M-6 300 L646 300 L682 344 L-42 344z"/></g>' +
    '<g fill="none" stroke="#fff" stroke-width="2.2" opacity=".9"><path d="M110 150 L530 150 L700 360 M110 150 L-60 360"/><path d="M228 150 L222 172 L418 172 L412 150"/>' +
    '<path d="M-20 312 L660 312"/><ellipse cx="320" cy="312" rx="92" ry="22"/></g>' +
    '<g stroke="#fff" stroke-width="3" fill="none"><path d="M292 150 V128 H348 V150"/></g><path d="M294 130 H346 V149 H294z" fill="rgba(255,255,255,.25)"/>' +
    '<line x1="0" y1="146" x2="640" y2="146" stroke="#d9d4c4" stroke-width="3"/>' +
    regnerHtml +
    kind(236, 300, 1, "#1f4d2e", "#fff", false, 0) + kind(430, 238, .78, "#e6b422", "#1f4d2e", true, 1.2) +
    '<circle r="6.5" fill="#fff" stroke="#222" stroke-width="1.4"><animateMotion dur="2.4s" repeatCount="indefinite" keyPoints="0;1;0" keyTimes="0;0.5;1" calcMode="linear" path="M246 298 Q338 180 422 236"/></circle>' +
    '<g font-family="system-ui,-apple-system,sans-serif" font-weight="700"><rect x="10" y="10" rx="6" width="' + (blick ? 330 : 200) + '" height="26" fill="rgba(10,20,14,.72)"/>' +
    '<text x="22" y="28" font-size="13" fill="#fff">BEISPIELBILD' + (blick ? ' · Blick von der ' + blick : '') + '</text>' +
    '<rect x="508" y="10" rx="6" width="122" height="26" fill="rgba(230,180,34,.92)"/><text x="569" y="28" font-size="13" fill="#1b1b1b" text-anchor="middle">Kamera folgt</text></g></svg>';
  var d = el("div", "ks-rahmen"); d.innerHTML = svg; return d;
}
function seiteBewaesserung(s, platz){
  if(!platz){
    pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Bewässerungssteuerung"]]);
    s.textContent = "";
    add(s, el("h1", null, "💧 Bewässerungssteuerung"), el("p", "lead", "Sportplatz wählen: links das Kamerabild, rechts die Bewässerung."));
    add(s, add(el("div", "kacheln"), kachel("🌱", "Alter Sportplatz", "Ein Ventil: Bewässerung ein und aus", "#/verwaltung/bewaesserung/alt", true),
      kachel("🌿", "Neuer Sportplatz", "Neun Regner, einzeln oder als Programm nacheinander (z. B. Tau-Programm 5 min, langes Programm bis 90 min)", "#/verwaltung/bewaesserung/neu", true)));
    return;
  }
  var name = ANLAGEN[platz]; if(!name){ fehlerZeigen("Diesen Sportplatz gibt es nicht."); return; }
  pfad([["Start", "#/"], ["Liegenschaften", "#/verwaltung"], ["Bewässerungssteuerung", "#/verwaltung/bewaesserung"], [name]]);
  ladeHinweis(s);
  bwLaden().then(function(D){
    var an = D.anlagen.filter(function(a){ return a.anlage === name; })[0] || {anlage: name, basis: ""};
    var liste = D.regner.filter(function(r){ return r.anlage === name; }), progs = D.programme.filter(function(p){ return p.anlage === name; });
    var kams = D.kameras.filter(function(k){ return k.anlage === name; });
    var kam = kams.filter(function(k){ return k.name === an.kamera; })[0] || kams[0];
    var darfSchalten = darf("verwaltung"), verbunden = !!an.basis, httpsProblem = /^http:/i.test(an.basis) && location.protocol === "https:";
    s.textContent = "";
    add(s, el("h1", null, "💧 " + name), el("p", "lead", an.bem || ""));
    var raster = el("div", "bw"), links = el("div", "karte bw-kamera"), rechts = el("div", "karte bw-steuerung");
    add(s, add(raster, links, rechts));
    /* Kamera */
    function kameraZeigen(){ links.textContent = ""; add(links, el("h2", null, "📹 Kamera"));
      if(kams.length > 1){ var w = el("select"); kams.forEach(function(k){ var o = el("option", null, k.name); o.value = k.name; add(w, o); }); w.value = kam ? kam.name : "";
        w.addEventListener("change", function(){ kam = kams.filter(function(k){ return k.name === w.value; })[0]; kameraZeigen(); }); add(links, w); }
      var bild = el("div", "bw-bild"); add(links, bild);
      if(!kam || !kam.url){ add(bild, kameraBeispiel(name));
        add(links, el("p", "grau", "Beispielbild – die Kamera gibt es noch nicht. Sobald sie hängt: Adresse in der Liegenschaften-Excel, Blatt „Kameras“, Spalte F (Stream-URL), Spalte G Typ HLS, MJPEG oder Web.")); return; }
      if(/^http:/i.test(kam.url) && location.protocol === "https:"){ add(bild, el("span", null, "Die Kamera-Adresse beginnt mit http://. Das Portal läuft über https und der Browser blockiert sie – die Kamera braucht eine https-Adresse.")); return; }
      if(kam.typ === "MJPEG"){ var img = el("img"); img.alt = kam.name; img.src = kam.url; add(bild, img); }
      else if(kam.typ === "WEB"){ var fr = el("iframe"); fr.src = kam.url; fr.title = kam.name; add(bild, fr); }
      else { var v = el("video"); v.controls = true; v.muted = true; v.autoplay = true; v.playsInline = true;
        if(v.canPlayType("application/vnd.apple.mpegurl")) { v.src = kam.url; add(bild, v); }
        else add(bild, el("span", null, "Dieser Browser spielt den HLS-Stream nicht direkt ab (Safari auf iPhone und Mac kann es). Über „Groß öffnen“ geht es in einem eigenen Fenster.")); }
      var offen = el("a", "btn klein", "Groß öffnen"); offen.href = kam.url; offen.target = "_blank"; offen.rel = "noopener"; add(links, add(el("div", "reihe"), offen)); }
    kameraZeigen();
    /* Steuerung */
    var statusBox = null;
    function statusFuellen(){ var status = statusBox; if(!status || !status.isConnected) return; status.textContent = "";
      var rest = BW.lauf ? Math.max(0, Math.round((BW.lauf.bis - Date.now()) / 1000)) : 0, sperre = Math.ceil((BW.sperreBis - Date.now()) / 1000);
      add(status, add(el("span"), "Läuft: ", el("b", null, BW.lauf ? BW.lauf.name + " · noch " + Math.floor(rest / 60) + ":" + pad(rest % 60) : "nichts")));
      if(BW.programm) add(status, add(el("span"), "Programm: ", el("b", null, BW.programm.kennung + " „" + BW.programm.name + "“, Schritt " + (BW.programm.schritt + 1))));
      if(sperre > 0) add(status, add(el("span"), "Sperre: ", el("b", null, sperre + " s")));
      add(status, add(el("span"), "Druck: ", el("b", null, BW.druck != null ? String(BW.druck).replace(".", ",") + " bar" : "–"), an.soll ? " (Soll " + String(an.soll).replace(".", ",") + " bar)" : ""));
    }
    function zeichnen(){
      if(!rechts.isConnected) return;
      rechts.textContent = ""; add(rechts, el("h2", null, "🚿 Bewässerung"));
      if(!verbunden) add(rechts, el("div", "hinweis", "Noch keine Steuerung verbunden. Sobald der Raspberry Pi steht: Basis-URL in der Excel, Blatt „Bewässerung“, Spalte C. Bis dahin sind die Knöpfe ausgegraut."));
      if(httpsProblem) add(rechts, el("div", "fehler", "Die Basis-URL beginnt mit http://. Von der https-Seite des Portals blockiert der Browser das – die Steuerung braucht eine https-Adresse (z. B. über Tailscale)."));
      if(!darfSchalten) add(rechts, el("div", "hinweis", "Du kannst hier nur ansehen. Schalten kann nur die Verwaltung."));
      var aus = !verbunden || httpsProblem || !darfSchalten;
      var status = el("div", "summe"); statusBox = status; add(rechts, status); statusFuellen();
      if(BW.fehler) add(rechts, el("div", "fehler", BW.fehler));
      if(BW.meldung) add(rechts, el("p", "grau", BW.meldung));
      function tu(p){ BW.fehler = ""; p.catch(function(e){ BW.fehler = e.message; }).then(zeichnen); }
      var mitPlan = name === ANLAGEN.neu, nrAn = BW.lauf ? regnerNr(BW.lauf.name) : 0;
      if(mitPlan){
        add(rechts, el("h2", null, "📍 Wo steht welcher Regner?"));
        add(rechts, regnerPlan(nrAn, BW.wahl || 0, function(nr){ BW.wahl = BW.wahl === nr ? 0 : nr; zeichnen();
          var z = rechts.querySelector("tr.gewaehlt"); if(z) z.scrollIntoView({block: "nearest", behavior: "smooth"}); }));
        add(rechts, el("p", "grau", "Antippen zeigt den Regner in der Liste darunter. Ein laufender Regner leuchtet blau. 4, 5, 6 und 7 haben je zwei Köpfe."));
      }
      var t = el("table", "tabelle"), tb = el("tbody");
      add(t, add(el("thead"), add(el("tr"), el("th", null, "Regner"), el("th", null, "Dauer"), el("th", null, ""))), tb);
      liste.forEach(function(r){
        var d = el("select"); [1, 5, 10, 15, 20, 30, 45, 60, 75, 90].concat(r.dauer && [1, 5, 10, 15, 20, 30, 45, 60, 75, 90].indexOf(r.dauer) < 0 ? [r.dauer] : []).sort(function(a, b){ return a - b; })
          .forEach(function(m){ var o = el("option", null, m + " min"); o.value = m; add(d, o); }); d.value = r.dauer || 15; d.disabled = aus;
        var laeuft = BW.lauf && BW.lauf.name === r.name;
        var bEin = btn("primary klein", "Ein", function(){ if(mitPlan) BW.wahl = regnerNr(r.name); tu(bwEin(an, r, +d.value)); }), bAus = btn("klein", "Aus", function(){ tu(bwAus(an, r)); });
        bEin.disabled = aus || !!BW.lauf || !!BW.programm; bAus.disabled = aus;
        var gew = mitPlan && BW.wahl && regnerNr(r.name) === BW.wahl, nameB = el("b", null, r.name);
        if(mitPlan && regnerNr(r.name)){ nameB.className = "rplan-name"; nameB.title = "Auf dem Platzplan zeigen";
          nameB.addEventListener("click", function(){ var nr = regnerNr(r.name); BW.wahl = BW.wahl === nr ? 0 : nr; zeichnen(); }); }
        add(tb, add(el("tr", (laeuft ? "laeuft " : "") + (gew ? "gewaehlt" : "")), add(el("td"), nameB, laeuft ? el("span", "chip ok", " läuft ") : null, r.soll ? el("div", "grau", "Solldruck " + String(r.soll).replace(".", ",") + " bar") : null), add(el("td"), d), add(el("td", "z"), bEin, " ", bAus))); });
      add(rechts, add(el("div", "scroll"), t));
      if(an.modi || progs.length){
        add(rechts, el("h2", null, "Programme"), el("p", "grau", "Ein Regner nach dem anderen, dazwischen " + BW_SPERRE + " s Pause. Das Programm läuft nur, solange diese Seite offen ist." + (D.vorgabe ? " Dauern laut Anleitung (Blatt „Bewässerung Programme“ ist noch leer)." : "")));
        var pt = el("table", "tabelle"), pb = el("tbody"); add(pt, add(el("thead"), add(el("tr"), el("th", null, "Programm"), el("th", null, "Ablauf"), el("th", null, ""))), pb);
        progs.forEach(function(p){ var ges = p.schritte.reduce(function(a, x){ return a + x.dauer; }, 0), fehlt = p.schritte.filter(function(x){ return !liste.some(function(r){ return r.name === x.regner; }); }).length;
          var ablauf = p.schritte.map(function(x){ return x.regner.replace("Regner ", "R") + " " + x.dauer; }).join(" · ") + " min";
          var b = btn("klein", "Starten", function(){ BW.fehler = ""; bwProgramm(an, p, liste, zeichnen); zeichnen(); }); b.disabled = aus || !!BW.programm || !!BW.lauf;
          add(pb, add(el("tr", BW.programm && BW.programm.kennung === p.kennung ? "laeuft" : null), add(el("td"), el("b", null, p.kennung + " · " + p.name), el("div", "grau", "gesamt " + Math.floor(ges / 60) + " h " + (ges % 60) + " min")),
            add(el("td"), ablauf, fehlt ? el("div", "grau", fehlt + " Regner nicht in der Excel – werden übersprungen") : null), add(el("td", "z"), b))); });
        add(rechts, add(el("div", "scroll"), pt));
      }
      var notaus = btn("gefahr", "Alles ausschalten", function(){ tu(bwAllesAus(an, liste)); }); notaus.disabled = !verbunden || httpsProblem || !darfSchalten;
      add(rechts, add(el("div", "reihe"), notaus));
    }
    zeichnen();
    clearInterval(BW.takt); var zaehler = 0, vorher = !!BW.lauf;
    BW.takt = setInterval(function(){ if(!rechts.isConnected){ clearInterval(BW.takt); return; }
      if(BW.lauf && BW.lauf.bis <= Date.now()){ BW.lauf = null; BW.sperreBis = Date.now() + BW_SPERRE * 1000; }
      if(verbunden && !httpsProblem && zaehler++ % 10 === 0) fetch(bwUrl(an, "/druck")).then(function(r){ return r.ok ? r.text() : null; }).then(function(t){ var v = null; try{ var j = JSON.parse(t); v = typeof j === "number" ? j : j.bar; }catch(_){ v = parseFloat(t); } BW.druck = isNaN(v) ? null : v; }).catch(function(){ BW.druck = null; });
      if(vorher && !BW.lauf) zeichnen(); else statusFuellen(); vorher = !!BW.lauf; }, 1000);
  }).catch(function(e){ fehlerZeigen(fehlerText(e)); });
}

/* ---------- Ablauf ---------- */
function route(){
  /* Im Anmelde-Popup trägt die Adresse den Antwortcode von Microsoft: dort nichts anzeigen. */
  if(/[#&](code|error|state)=/.test(location.hash)) return;
  var h = location.hash.replace(/^#\/?/, ""), teile = h.split("/").filter(Boolean), alt = seite();
  /* Jede Ansicht bekommt einen frischen Bereich. Lädt die vorige Seite noch (z. B. Aufgaben), schreibt sie in den alten,
     nicht mehr sichtbaren Bereich und überdeckt die neue Seite nicht mehr („Zurück“ ging sonst scheinbar nicht). */
  var s = alt.cloneNode(false); alt.parentNode.replaceChild(s, alt); seitenBeobachter.observe(s, {childList: true, subtree: true});
  if(!angemeldet()){ seiteWillkommen(s); return; }
  if(teile[0] === "teamwear"){ seiteTeamwear(s); }
  else if(teile[0] === "protokolle"){ seiteProtokolle(s, teile[1]); }
  else if(teile[0] === "kalender"){ seiteKalender(s, teile[1]); }
  else if(teile[0] === "veranstaltungen"){ seiteVeranstaltungen(s, teile[1], teile[2], teile[3]); }
  else if(teile[0] === "jugend" || teile[0] === "aktive"){ seiteMannschaften(s, teile[0]); }
  else if(teile[0] !== "verwaltung"){ seiteStart(s); }
  else if(teile[1] === "reinigung") seiteReinigung(s);
  else if(teile[1] === "ausleihe") seiteAusleihe(s, teile[2]);
  else if(teile[1] === "schluessel") seiteSchluessel(s);
  else if(teile[1] === "inventar") seiteInventar(s);
  else if(teile[1] === "karte") seiteKarte(s);
  else if(teile[1] === "aufgaben") seiteAufgaben(s);
  else if(teile[1] === "bewaesserung") seiteBewaesserung(s, teile[2]);
  else if(teile[1] === "bandenwerbung") seiteBandenwerbung(s);
  else seiteVerwaltung(s);
  window.scrollTo(0, 0);
}
$("abmelden").addEventListener("click", abmelden);
/* Handy und Tablet: Tabellen mit Kopfzeile werden auf schmalen Bildschirmen als Karten gestapelt (CSS .stapel).
   Jede Zelle bekommt dafür die Spaltenüberschrift als data-label. Tabellen ohne Kopf (z. B. Dienstplan) bleiben seitlich wischbar. */
function stapeln(wurzel){ (wurzel || document).querySelectorAll("table.tabelle").forEach(function(t){
  var kopf = t.querySelector("thead tr"); if(!kopf) return;
  var namen = Array.prototype.map.call(kopf.children, function(th){ return th.textContent.trim(); });
  t.classList.add("stapel");
  t.querySelectorAll("tbody tr").forEach(function(tr){ Array.prototype.forEach.call(tr.children, function(td, i){ if(!td.hasAttribute("data-label")) td.setAttribute("data-label", namen[i] || ""); }); });
  /* Tablet: ist die Tabelle deutlich breiter als der Platz, ebenfalls als Karten zeigen */
  t.classList.remove("eng"); var box = t.parentElement;
  if(window.innerWidth > 640 && window.innerWidth <= 1100 && box && t.scrollWidth > box.clientWidth * 1.15) t.classList.add("eng"); }); }
window.addEventListener("resize", function(){ clearTimeout(stapeln.r); stapeln.r = setTimeout(function(){ stapeln(seite()); }, 150); });
var seitenBeobachter = new MutationObserver(function(){ clearTimeout(stapeln.t); stapeln.t = setTimeout(function(){ stapeln(seite()); }, 30); });
seitenBeobachter.observe(seite(), {childList: true, subtree: true});
/* Neue Fassung erkennen: GitHub Pages lässt die Startseite bis zu 10 Minuten im Browser-Zwischenspeicher.
   Weicht die Version auf dem Server ab, lädt die Seite einmal frisch nach. */
(function(){ var eigene = ((document.querySelector('script[src^="portal.js"]') || {}).getAttribute || function(){ return ""; }).call(document.querySelector('script[src^="portal.js"]'), "src") || "";
  if(TEST || location.protocol === "file:" || !/v=\d+/.test(eigene) || /[#&](code|error|state)=/.test(location.hash)) return;
  fetch(location.pathname, {cache: "reload"}).then(function(r){ return r.ok ? r.text() : ""; }).then(function(t){
    var m = /portal\.js\?v=(\d+)/.exec(t || ""), mein = /v=(\d+)/.exec(eigene)[1];
    if(m && m[1] !== mein){ var k = "spfrNeuGeladen" + m[1]; try{ if(sessionStorage.getItem(k)) return; sessionStorage.setItem(k, "1"); }catch(_){ return; }
      fetch("portal.css?v=" + m[1], {cache: "reload"}).catch(function(){}).then(function(){ location.reload(); }); } }).catch(function(){}); })();
window.addEventListener("hashchange", route);
if(!TEST && msalBereit()){
  pca.handleRedirectPromise().then(function(r){
      var acc = r && r.account ? r.account : (pca.getAllAccounts().filter(vereinskonto)[0] || pca.getAllAccounts()[0] || null);
      if(r && r.state && /^#\//.test(r.state) && location.hash !== r.state) history.replaceState(null, "", location.pathname + location.search + r.state);
      return kontoSetzen(acc); })
    .catch(function(e){ fehlerAnmeldung = "Die Anmeldung hat nicht geklappt." + (e && e.errorMessage ? " (" + e.errorMessage.split("\n")[0] + ")" : ""); return kontoSetzen(null); })
    .then(function(){ kopfzeile(); route(); });
} else { kopfzeile(); route(); }
window.__portal = {reinigungRechnen: reinigungRechnen, rabattVerteilen: rabattVerteilen};
})();
