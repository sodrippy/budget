'use strict';
const MAANDEN = ['Januari','Februari','Maart','April','Mei','Juni','Juli','Augustus','September','Oktober','November','December'];
const BLOK = { kosten: { van: 26, tot: 60 }, inkomen: { van: 12, tot: 18 } };
const SCHULD = { tab: 'Schulden', van: 12, tot: 23, kol: 8 };
const DOEL = { tab: 'Sparen', van: 9, tot: 20, kol: 6 };

var regels = (function () {
function tab_(naam) { return werkblad.tab(naam); }
function getal_(v) { return typeof v === 'number' && isFinite(v) ? v : 0; }
function ofLeeg_(v) { return typeof v === 'number' && isFinite(v) ? v : null; }
function datum_(v) { if (typeof v !== 'number') return ''; var d = new Date(Date.UTC(1899, 11, 30) + Math.round(v) * 864e5); return d.toISOString().slice(0, 7); }
function maandNr_(m) { m = Number(m); if (!(m >= 0 && m < 12 && m % 1 === 0)) throw new Error('Onbekende maand.'); return m; }

function lees_(m) {
  const t = tab_(MAANDEN[m]);
  const v = t.getRange(1, 1, 61, 7).getValues();
  const rij = function (r) { return v[r - 1]; };
  const regels = function (b) {
    const uit = [];
    for (let r = b.van; r <= b.tot; r++) {
      const x = rij(r);
      if (x[0] === '' && x[2] === '' && x[3] === '') continue;
      uit.push({ r: r, naam: String(x[0]), cat: String(x[1] || ''), begroot: ofLeeg_(x[2]), werk: ofLeeg_(x[3]), telt: getal_(x[6]), ok: x[4] === true });
    }
    return uit;
  };
  const j = tab_('Jaaroverzicht').getRange(5, 1, 35, 14).getValues();
  const s = tab_('Schulden').getRange(1, 1, 34, 14).getValues();
  const d = tab_('Sparen').getRange(1, 1, 20, 11).getValues();
  const schulden = [], doelen = [];
  for (let r = SCHULD.van; r <= SCHULD.tot; r++) {
    const x = s[r - 1];
    if (x[0] === '' && x[1] === '') continue;
    schulden.push({ r: r, naam: String(x[0]), bedrag: ofLeeg_(x[1]), mnd: ofLeeg_(x[2]), start: String(x[3]), rente: ofLeeg_(x[4]), al: x[5] === true, betaald: ofLeeg_(x[6]), min: ofLeeg_(x[7]), pm: ofLeeg_(x[8]), renteTot: ofLeeg_(x[9]), klaar: datum_(x[10]), open: ofLeeg_(x[11]), status: String(x[13]) });
  }
  for (let r = DOEL.van; r <= DOEL.tot; r++) {
    const x = d[r - 1];
    if (x[0] === '' && x[1] === '') continue;
    doelen.push({ r: r, naam: String(x[0]), bedrag: ofLeeg_(x[1]), mnd: ofLeeg_(x[2]), start: String(x[3]), begin: ofLeeg_(x[4]), erbij: ofLeeg_(x[5]), pm: ofLeeg_(x[6]), klaar: datum_(x[7]), open: ofLeeg_(x[8]), status: String(x[10]) });
  }
  const plan = [22, 23].map(function (r) { const x = rij(r); return { r: r, naam: String(x[0]), begroot: getal_(x[2]), werk: ofLeeg_(x[3]), telt: getal_(x[6]), ok: x[4] === true }; });
  return {
    m: m, jaar: tab_('Instellingen').getRange('B4').getValue(),
    kosten: regels(BLOK.kosten), inkomen: regels(BLOK.inkomen), plan: plan, bank: ofLeeg_(rij(9)[2]),
    jaren: j.slice(0, 12).map(function (x) { return { ink: getal_(x[1]), kost: getal_(x[2]), afl: getal_(x[3]), spaar: getal_(x[4]), uit: getal_(x[5]), saldo: getal_(x[6]) }; }),
    cats: j.slice(19, 35).filter(function (x) { return x[0] !== ''; }).map(function (x) { return { naam: String(x[0]), nu: getal_(x[m + 1]), jaar: getal_(x[13]) }; }),
    periode: bankPeriode_(), lijst: tab_('Instellingen').getRange('B18:C30').getValues().filter(function (x) { return x[0] >= 2000 && x[0] < 2200 && /^[\w-]{20,}$/.test(x[1]); }).map(function (x) { return { jaar: x[0], id: x[1] }; }),
    catLijst: tab_('Instellingen').getRange('A16:A30').getValues().map(function (x) { return String(x[0]); }).filter(String),
    schulden: schulden, doelen: doelen, extra: ofLeeg_(s[28][2]),
    aanpak: [33, 34].map(function (r) { return { naam: String(s[r - 1][0]), eerst: String(s[r - 1][1]), mnd: s[r - 1][3], rente: ofLeeg_(s[r - 1][5]) }; }),
    eigen: { mnd: s[31][3], rente: ofLeeg_(s[31][5]) }
  };
}

function laden(m) {
  if (Number(m) === -1) { // eerste keer: de huidige maand, of januari als het budgetjaar nog moet beginnen
    const nu = bankMaand_(bankVandaag_(), bankPeriode_()), jaar = Number(tab_('Instellingen').getRange('B4').getValue());
    m = nu.jaar === jaar ? nu.m : (nu.jaar > jaar ? 11 : 0);
  }
  return lees_(maandNr_(m));
}

function doe_(m, werk) { werk(maandNr_(m)); }

/* ---- invoer controleren ---- */
function naam_(v) {
  const s = String(v == null ? '' : v).replace(/^[\s=+@'-]+/, '').trim().slice(0, 60);
  if (!s) throw new Error('Vul een naam in.');
  return s;
}
function bedrag_(v, verplicht) {
  if (v === null || v === undefined || v === '') { if (verplicht) throw new Error('Vul een bedrag in.'); return ''; }
  v = Number(v);
  if (!isFinite(v) || Math.abs(v) > 1000000) throw new Error('Dat bedrag klopt niet.');
  return Math.round(v * 100) / 100;
}
function plus_(v, verplicht) { v = bedrag_(v, verplicht); if (v !== '' && v < 0) throw new Error('Een bedrag onder nul kan hier niet.'); return v; }
function rij_(b, r) { r = Number(r); if (!(r >= b.van && r <= b.tot && r % 1 === 0)) throw new Error('Onbekende regel.'); return r; }
function blok_(s) { if (!BLOK[s]) throw new Error('Onbekend blok.'); return BLOK[s]; }
function controleer_(t, r, oud) {
  if (String(t.getRange(r, 1).getValue()) !== String(oud)) throw new Error('Deze regel is intussen veranderd. Ik heb de gegevens ververst, probeer het opnieuw.');
}

/* ---- maand ---- */
function vink(m, r, oud, aan) {
  return doe_(m, function (m) {
    r = Number(r);
    if (r !== 22 && r !== 23) rij_(BLOK.kosten, r);
    const t = tab_(MAANDEN[m]); controleer_(t, r, oud);
    t.getRange(r, 5).setValue(aan === true);
  });
}
function bewaarBank(m, v) { return doe_(m, function (m) { zet_(tab_(MAANDEN[m]).getRange('C9'), bedrag_(v)); }); }
function bewaarPlan(m, r, v) {
  return doe_(m, function (m) { r = Number(r); if (r !== 22 && r !== 23) throw new Error('Onbekende regel.'); zet_(tab_(MAANDEN[m]).getRange(r, 4), bedrag_(v)); });
}
function zet_(cel, v) { if (v === '') cel.clearContent(); else cel.setValue(v); }

function blad_(k, b) {
  const g = tab_(MAANDEN[k]).getRange(b.van, 1, b.tot - b.van + 1, 4);
  return { v: g.getValues(), f: g.getFormulas() };
}
/* Volgende maand niet mee laten veranderen: zet de huidige waarden vast. */
function vastzetten_(m, b, r) {
  if (m >= 11) return;
  const x = blad_(m + 1, b), i = r - b.van, t = tab_(MAANDEN[m + 1]);
  [0, 1, 2].forEach(function (c) { if (x.f[i][c]) zet_(t.getRange(r, c + 1), x.v[i][c]); });
}
/* Zoek dezelfde regel in de maanden erna. */
function verder_(m, b, r, naam) {
  const uit = []; let nu = r;
  for (let k = m + 1; k < 12; k++) {
    const x = blad_(k, b);
    let i = nu - b.van;
    if (String(x.v[i][0]) !== naam) i = x.v.findIndex(function (y) { return String(y[0]) === naam; });
    if (i < 0) continue;
    nu = i + b.van; uit.push({ k: k, r: nu, f: x.f[i] });
  }
  return uit;
}
function bewaarRegel(m, soort, r, oud, w, verder) {
  return doe_(m, function (m) {
    const b = blok_(soort), t = tab_(MAANDEN[m]);
    const naam = naam_(w.naam), begroot = bedrag_(w.begroot), werk = bedrag_(w.werk);
    const cat = soort === 'kosten' ? String(w.cat || '') : '';
    if (cat && tab_('Instellingen').getRange('A16:A30').getValues().every(function (x) { return String(x[0]) !== cat; })) throw new Error('Onbekende categorie.');
    if (begroot === '' && werk === '') throw new Error('Vul een bedrag in.');
    const nieuw = [naam, cat, begroot];
    const schrijf = function (k, rr, f) {
      const s = tab_(MAANDEN[k]);
      nieuw.forEach(function (v, c) { if ((c !== 1 || soort === 'kosten') && !(f && f[c])) zet_(s.getRange(rr, c + 1), v); });
    };
    if (r === null) {
      const bladen = [];
      for (let k = m; k < (verder ? 12 : m + 1); k++) bladen.push(blad_(k, b));
      const vrij = function (x, i) { return x.v[i][0] === '' && x.v[i][2] === '' && x.v[i][3] === ''; };
      let i = 0; const n = b.tot - b.van + 1;
      while (i < n && !bladen.every(function (x) { return vrij(x, i); })) i++;
      if (i === n) throw new Error('Er is geen lege regel meer in dit blok.');
      r = b.van + i;
      if (!verder) vastzetten_(m, b, r);
      schrijf(m, r, null);
      if (verder) for (let k = m + 1; k < 12; k++) schrijf(k, r, bladen[k - m].f[i]);
    } else {
      r = rij_(b, r); controleer_(t, r, oud);
      const rest = verder ? verder_(m, b, r, String(oud)) : [];
      if (!verder) vastzetten_(m, b, r);
      schrijf(m, r, null);
      rest.forEach(function (x) { schrijf(x.k, x.r, x.f); });
    }
    zet_(t.getRange(r, 4), werk);
  });
}
function verwijderRegel(m, soort, r, oud, verder) {
  return doe_(m, function (m) {
    const b = blok_(soort); r = rij_(b, r);
    controleer_(tab_(MAANDEN[m]), r, oud);
    const rest = verder ? verder_(m, b, r, String(oud)) : [];
    if (!verder) vastzetten_(m, b, r);
    [{ k: m, r: r, f: ['', '', ''] }].concat(rest).forEach(function (x) {
      const t = tab_(MAANDEN[x.k]);
      [0, 1, 2].forEach(function (c) { if (!x.f[c] && (c !== 1 || soort === 'kosten')) t.getRange(x.r, c + 1).clearContent(); });
      t.getRange(x.r, 4).clearContent();
      if (soort === 'kosten') t.getRange(x.r, 5).setValue(false);
    });
  });
}

/* ---- schulden en spaardoelen ---- */
function plek_(lijst, r, oud) {
  const t = tab_(lijst.tab);
  if (r !== null) { r = rij_(lijst, r); controleer_(t, r, oud); return r; }
  const v = t.getRange(lijst.van, 1, lijst.tot - lijst.van + 1, 2).getValues();
  const i = v.findIndex(function (x) { return x[0] === '' && x[1] === ''; });
  if (i < 0) throw new Error('Alle regels zijn vol. Verwijder eerst iets wat klaar is.');
  return lijst.van + i;
}
function looptijd_(w) {
  const n = Number(w.mnd);
  if (!(n >= 1 && n <= 480 && n % 1 === 0)) throw new Error('Vul een heel aantal maanden in, van 1 tot 480.');
  if (MAANDEN.indexOf(w.start) < 0) throw new Error('Kies een startmaand.');
  return n;
}
function bewaarSchuld(m, r, oud, w) {
  return doe_(m, function () {
    const b = plus_(w.bedrag, true); if (!(b > 0)) throw new Error('Vul een bedrag boven nul in.');
    let rente = plus_(w.rente); if (rente !== '') { if (rente > 100) throw new Error('Die rente klopt niet.'); rente = rente / 100; }
    const rij = [naam_(w.naam), b, looptijd_(w), w.start, rente, w.al === true, plus_(w.betaald), plus_(w.min)];
    r = plek_(SCHULD, r, oud);
    tab_('Schulden').getRange(r, 1, 1, 8).setValues([rij]);
  });
}
function bewaarDoel(m, r, oud, w) {
  return doe_(m, function () {
    const b = plus_(w.bedrag, true); if (!(b > 0)) throw new Error('Vul een bedrag boven nul in.');
    const rij = [naam_(w.naam), b, looptijd_(w), w.start, plus_(w.begin), plus_(w.erbij)];
    r = plek_(DOEL, r, oud);
    tab_('Sparen').getRange(r, 1, 1, 6).setValues([rij]);
  });
}
function lijst_(s) { if (s === 'schuld') return SCHULD; if (s === 'doel') return DOEL; throw new Error('Onbekende lijst.'); }
function verwijderPlan(m, soort, r, oud) {
  return doe_(m, function () {
    const l = lijst_(soort); r = plek_(l, Number(r), oud);
    tab_(l.tab).getRange(r, 1, 1, l.kol).clearContent();
    if (soort === 'schuld') tab_(l.tab).getRange(r, 6).setValue(false);
  });
}
function bijboeken(m, soort, r, oud, v) {
  return doe_(m, function () {
    const l = lijst_(soort); r = plek_(l, Number(r), oud); v = bedrag_(v, true);
    const cel = tab_(l.tab).getRange(r, soort === 'schuld' ? 7 : 6);
    const nieuw = Math.round((getal_(cel.getValue()) + v) * 100) / 100;
    if (nieuw < 0) throw new Error('Dan kom je onder nul uit.');
    cel.setValue(nieuw);
  });
}
function bewaarExtra(m, v) { return doe_(m, function () { zet_(tab_('Schulden').getRange('C29'), plus_(v)); }); }
/* ---- banktransacties verwerken: zelfde code in de app en in het bankscript ---- */
var BANKMAX = 4000, REGELMAX = 500, MARKMAX = 600;
function bankSleutel_(s) { return String(s).toLowerCase().replace(/[^a-z\u00c0-\u024f ]+/g, ' ').split(' ').filter(function (x) { return x.length > 1; }).slice(0, 3).join(' '); }
function bankLees_() {
  var v = tab_('Transacties').getRange(2, 1, BANKMAX, 8).getValues(), uit = [];
  for (var i = 0; i < v.length; i++) if (v[i][0] !== '') uit.push({ rij: i + 2, id: String(v[i][0]), datum: String(v[i][1]), bedrag: getal_(v[i][2]), naam: String(v[i][3]), oms: String(v[i][4]), bank: String(v[i][5]), koppel: String(v[i][6]), sleutel: String(v[i][7]) });
  return uit;
}
function bankRegels_() {
  return tab_('Bankregels').getRange(2, 1, REGELMAX, 3).getValues().map(function (x, i) { return { rij: i + 2, sleutel: String(x[0]), kant: String(x[1]), koppel: String(x[2]) }; });
}
/* Budgetmaand: loopt bijvoorbeeld van de 22e tot en met de 21e */
function bankPeriode_() {
  var v = tab_('Instellingen').getRange('B33:B34').getValues(), d = Number(v[0][0]);
  return { dag: d >= 2 && d <= 28 && d % 1 === 0 ? d : 1, telt: v[1][0] === 'dezelfde' ? 'dezelfde' : 'volgende' };
}
/* Datum (jjjj-mm-dd) naar budgetjaar en maand (0 = januari) */
function bankMaand_(datum, p) {
  var n = Number(datum.slice(0, 4)) * 12 + Number(datum.slice(5, 7)) - 1, d = Number(datum.slice(8, 10));
  if (p.dag > 1) n += p.telt === 'volgende' ? (d >= p.dag ? 1 : 0) : (d >= p.dag ? 0 : -1);
  return { n: n, jaar: Math.floor(n / 12), m: n % 12 };
}
function bankVandaag_() { var d = new Date(); return d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2) + '-' + ('0' + d.getDate()).slice(-2); }
function bankKant_(x) { return x.bedrag < 0 ? 'uit' : 'in'; }
function bankVerwerk_(maanden) {
  var jaar = String(tab_('Instellingen').getRange('B4').getValue()), tx = bankLees_(), per = bankPeriode_(), nu = bankMaand_(bankVandaag_(), per).n;
  tx.forEach(function (x) { x.bm = bankMaand_(x.datum, per).n; });
  var mt = tab_('Bankstatus').getRange(2, 5, MARKMAX, 4), merk = {}, anders = false;
  mt.getValues().forEach(function (x) { if (x[0] !== '') merk[x[0] + '|' + x[1] + '|' + x[2]] = x[3]; });
  maanden.forEach(function (m) {
    var pre = Number(jaar) * 12 + m, som = {}, t = tab_(MAANDEN[m]), voorbij = nu > pre;
    tx.forEach(function (x) { if (x.bm === pre && /^(kosten|inkomen):/.test(x.koppel)) som[x.koppel] = (som[x.koppel] || 0) + x.bedrag; });
    ['kosten', 'inkomen'].forEach(function (soort) {
      var b = BLOK[soort], v = t.getRange(b.van, 1, b.tot - b.van + 1, 5).getValues(), gehad = {};
      v.forEach(function (x, i) {
        var naam = String(x[0]), k = soort + ':' + naam, mk = (m + 1) + '|' + soort + '|' + naam, r = b.van + i;
        if (!naam || gehad[naam]) return; gehad[naam] = true;
        var heeft = som.hasOwnProperty(k), was = merk.hasOwnProperty(mk);
        if (!heeft && !was) return;
        var S = Math.round((soort === 'kosten' ? -1 : 1) * (som[k] || 0) * 100) / 100, B = x[2], D = x[3];
        /* Zelf ingevuld? Dan blijft de app eraf. */
        if (D !== '' && D !== S && !(was && D === merk[mk])) return;
        var af = heeft && (voorbij || B === '' || B <= 0 || S >= B * .9);
        if (af) {
          if (D !== S) t.getRange(r, 4).setValue(S);
          if (soort === 'kosten' && x[4] !== true) t.getRange(r, 5).setValue(true);
          if (merk[mk] !== S) { merk[mk] = S; anders = true; }
        } else if (was) {
          t.getRange(r, 4).clearContent(); if (soort === 'kosten') t.getRange(r, 5).setValue(false);
          delete merk[mk]; anders = true;
        }
      });
    });
  });
  if (anders) {
    var rijen = Object.keys(merk).slice(-MARKMAX).map(function (k) { var p = k.split('|'); return [Number(p[0]), p[1], p.slice(2).join('|'), merk[k]]; });
    while (rijen.length < MARKMAX) rijen.push(['', '', '', '']);
    mt.setValues(rijen);
  }
}
function bankToewijzen(m, ids, koppel, onthoud, nieuw) {
  return doe_(m, function () {
    ids = [].concat(ids).map(String);
    var tx = bankLees_(), gekozen = tx.filter(function (y) { return ids.indexOf(y.id) >= 0; });
    if (!gekozen.length || gekozen.length !== ids.length) throw new Error('Een van deze betalingen is niet meer gevonden. Ververs de app.');
    var jaar = String(tab_('Instellingen').getRange('B4').getValue()), per = bankPeriode_(), raak = {};
    function maandVan(y) { var b = bankMaand_(y.datum, per); return String(b.jaar) === jaar ? b.m : -1; }
    var maanden = gekozen.map(maandVan).filter(function (x, i, a) { return x >= 0 && a.indexOf(x) === i; });
    if (nieuw) {
      if (!maanden.length) throw new Error('Deze keuze valt buiten ' + jaar + '. Kies een bestaande post.');
      var naam = naam_(nieuw.naam), soort = nieuw.soort === 'inkomen' ? 'inkomen' : 'kosten', b = BLOK[soort];
      koppel = soort + ':' + naam;
      maanden.sort(function (x, y) { return y - x; }).forEach(function (tm) {
        var g = blad_(tm, b); if (g.v.some(function (y) { return String(y[0]) === naam; })) return;
        var i = g.v.findIndex(function (y) { return y[0] === '' && y[2] === '' && y[3] === ''; });
        if (i < 0) throw new Error('Er is geen lege regel meer in ' + MAANDEN[tm] + '.');
        vastzetten_(tm, b, b.van + i);
        tab_(MAANDEN[tm]).getRange(b.van + i, 1).setValue(naam);
        if (soort === 'kosten' && nieuw.cat) tab_(MAANDEN[tm]).getRange(b.van + i, 2).setValue(String(nieuw.cat));
      });
    }
    if (koppel !== '' && koppel !== 'negeer' && koppel !== 'los' && !/^(kosten|inkomen|doel):./.test(koppel)) throw new Error('Kies waar dit bij hoort.');
    var T = tab_('Transacties');
    function zet(y) { var mm = maandVan(y); if (mm >= 0) raak[mm] = 1; if (y.koppel === koppel) return; T.getRange(y.rij, 7).setValue(koppel); y.koppel = koppel; }
    gekozen.forEach(zet);
    if (onthoud && koppel && koppel !== 'los') {
      var R = bankRegels_(), gehad = {}, B = tab_('Bankregels');
      function regelZet(r, sl, kant, k) { r.sleutel = sl; r.kant = kant; r.koppel = k; B.getRange(r.rij, 1, 1, 3).setValues([[sl, kant, k]]); }
      function leeg() { var r = R.filter(function (r) { return !r.sleutel; })[0]; if (!r) throw new Error('De lijst met regels is vol.'); return r; }
      gekozen.forEach(function (x) {
        var kant = bankKant_(x), s = x.sleutel + '|' + kant; if (!x.sleutel || gehad[s]) return; gehad[s] = 1;
        var mijn = R.filter(function (r) { return r.kant === kant && bankDeel_(r).basis === x.sleutel; }), oudAlgemeen = '';
        var algemeen = mijn.filter(function (r) { return bankDeel_(r).soort === 'naam'; })[0], sl = x.sleutel, zelfde = algemeen;
        if (onthoud.bedrag || onthoud.tekst) {
          if (algemeen) oudAlgemeen = algemeen.koppel;
          /* Een algemene regel wordt 'de rest', zodat de specifieke regel voorgaat */
          if (algemeen && algemeen.sleutel === x.sleutel) regelZet(algemeen, x.sleutel + ' #*', kant, algemeen.koppel);
          if (onthoud.tekst) {
            var tekst = String(onthoud.tekst).toLowerCase().replace(/\s+/g, ' ').trim().slice(0, 40);
            if (tekst.length < 3) throw new Error('Vul minstens drie letters in voor de omschrijving.');
            if ((x.naam + ' ' + x.oms).toLowerCase().indexOf(tekst) < 0) throw new Error('Deze tekst staat niet in de omschrijving van deze betaling.');
            sl = x.sleutel + ' #t' + tekst;
          } else sl = x.sleutel + ' #b' + Math.abs(x.bedrag).toFixed(2);
          zelfde = mijn.filter(function (r) { var d = bankDeel_(r); return onthoud.tekst ? r.sleutel === sl : d.soort === 'bedrag' && Math.abs(d.waarde - Math.abs(x.bedrag)) <= d.waarde * .05; })[0];
        } else if (mijn.some(function (r) { return bankDeel_(r).soort !== 'naam'; })) sl = x.sleutel + ' #*';
        regelZet(zelfde || leeg(), sl, kant, koppel);
        tx.forEach(function (y) {
          if (y.sleutel !== x.sleutel || bankKant_(y) !== kant || (y.koppel && !(oudAlgemeen && y.koppel === oudAlgemeen))) return;
          if (bankPast_(y, R) === koppel) zet(y);
        });
      });
    }
    bankVerwerk_(Object.keys(raak).map(Number)); bankSparen_();
  });
}
function bewaarPeriode(m, dag, telt, metBank) {
  return doe_(m, function () {
    dag = Number(dag); if (!(dag >= 1 && dag <= 28 && dag % 1 === 0)) throw new Error('Kies een dag van 1 tot en met 28.');
    tab_('Instellingen').getRange('A33:B34').setValues([['Budgetmaand begint op dag', dag], ['Telt als (volgende of dezelfde maand)', telt === 'dezelfde' ? 'dezelfde' : 'volgende']]);
    if (metBank) { bankVerwerk_([0, 1, 2, 3, 4, 5, 6, 7, 8, 9, 10, 11]); bankSparen_(); }
  });
}
/* Regel ontleden: 'iza' = op naam, 'iza #b127.77' = bedrag, 'iza #tpremie' = tekst, 'iza #*' = de rest */
function bankDeel_(r) {
  var p = r.sleutel.indexOf(' #'); if (p < 0) return { basis: r.sleutel, soort: 'naam' };
  var t = r.sleutel.charAt(p + 2), w = r.sleutel.slice(p + 3);
  return { basis: r.sleutel.slice(0, p), soort: t === 'b' ? 'bedrag' : t === 't' ? 'tekst' : 'naam', waarde: t === 'b' ? Number(w) : w };
}
function bankPast_(x, R) {
  var kant = bankKant_(x), alles = (x.naam + ' ' + x.oms).toLowerCase().replace(/\s+/g, ' '), bedrag = Math.abs(x.bedrag), best = '', score = 0;
  R.forEach(function (r) {
    if (!r.sleutel || r.kant !== kant) return; var d = bankDeel_(r), s = 0; if (d.basis !== x.sleutel) return;
    if (d.soort === 'tekst') s = alles.indexOf(d.waarde) >= 0 ? 100 + d.waarde.length : 0;
    else if (d.soort === 'bedrag') { var v = Math.abs(d.waarde - bedrag) / d.waarde; s = v <= .05 ? 50 - v * 100 : 0; }
    else s = 1;
    if (s > score) { score = s; best = r.koppel; }
  });
  return best;
}
/* Betalingen die nog niet zijn ingedeeld alsnog langs de regels halen */
function bankToepassen(m) {
  return doe_(m, function () {
    var tx = bankLees_(), R = bankRegels_(), raak = {}, jaar = String(tab_('Instellingen').getRange('B4').getValue()), per = bankPeriode_();
    tx.forEach(function (x) { if (x.koppel) return; var k = bankPast_(x, R); if (!k) return; tab_('Transacties').getRange(x.rij, 7).setValue(k); var b = bankMaand_(x.datum, per); if (String(b.jaar) === jaar) raak[b.m] = 1; });
    bankVerwerk_(Object.keys(raak).map(Number)); bankSparen_();
  });
}
function bankRegelWeg(m, rij, sleutel) {
  return doe_(m, function () {
    var r = bankRegels_().filter(function (y) { return y.rij === Number(rij); })[0];
    if (!r || r.sleutel !== String(sleutel)) throw new Error('Deze regel is al veranderd. Ververs de app.');
    tab_('Bankregels').getRange(r.rij, 1, 1, 3).clearContent();
  });
}
/* Overboekingen naar en van je spaarrekening: tellen bij het doel en bij de regel Sparen van de maand */
function bankSparen_() {
  var jaar = Number(tab_('Instellingen').getRange('B4').getValue()), per = bankPeriode_(), nu = bankMaand_(bankVandaag_(), per).n;
  var doel = {}, mnd = {}, merk = {}, anders = false, mt = tab_('Bankstatus').getRange(2, 5, MARKMAX, 4), S = tab_('Sparen');
  function rond(x) { return Math.round(x * 100) / 100; }
  bankLees_().forEach(function (x) {
    if (x.koppel.indexOf('doel:') !== 0) return; var b = bankMaand_(x.datum, per); if (b.jaar !== jaar) return;
    var n = x.koppel.slice(5); doel[n] = rond((doel[n] || 0) - x.bedrag); mnd[b.m] = rond((mnd[b.m] || 0) - x.bedrag);
  });
  mt.getValues().forEach(function (x) { if (x[0] !== '') merk[x[0] + '|' + x[1] + '|' + x[2]] = x[3]; });
  Object.keys(merk).forEach(function (k) { if (k.indexOf('0|doel|') === 0 && !(k.slice(7) in doel)) doel[k.slice(7)] = 0; });
  var namen = S.getRange(9, 1, 12, 6).getValues();
  Object.keys(doel).forEach(function (n) {
    var k = '0|doel|' + n, was = getal_(merk[k]); if (doel[n] === was) return; anders = true;
    var i = namen.findIndex(function (y) { return String(y[0]) === n; });
    /* Alleen het verschil erbij, zodat wat je zelf hebt bijgeschreven blijft staan */
    if (i >= 0) S.getRange(9 + i, 6).setValue(rond(getal_(namen[i][5]) + doel[n] - was));
    if (doel[n]) merk[k] = doel[n]; else delete merk[k];
  });
  for (var m = 0; m < 12; m++) {
    var key = (m + 1) + '|plan|Sparen', heeft = m in mnd, wasM = key in merk; if (!heeft && !wasM) continue;
    var t = tab_(MAANDEN[m]), r = t.getRange(23, 1, 1, 5).getValues()[0], B = getal_(r[2]), D = r[3], v = mnd[m];
    if (D !== '' && D !== v && !(wasM && D === merk[key])) continue;
    if (heeft && (nu > jaar * 12 + m || B <= 0 || v >= B * .9 || v < 0)) {
      if (D !== v) t.getRange(23, 4).setValue(v); if (r[4] !== true) t.getRange(23, 5).setValue(true);
      if (merk[key] !== v) { merk[key] = v; anders = true; }
    } else if (wasM) { t.getRange(23, 4).clearContent(); t.getRange(23, 5).setValue(false); delete merk[key]; anders = true; }
  }
  if (anders) {
    var rijen = Object.keys(merk).slice(-MARKMAX).map(function (k) { var p = k.split('|'); return [Number(p[0]), p[1], p.slice(2).join('|'), merk[k]]; });
    while (rijen.length < MARKMAX) rijen.push(['', '', '', '']); mt.setValues(rijen);
  }
}

return { laden, vink, bewaarBank, bewaarPlan, bewaarRegel, verwijderRegel, bewaarSchuld, bewaarDoel, verwijderPlan, bijboeken, bewaarExtra, bankToewijzen, bewaarPeriode, bankMaand_, bankVandaag_, bankDeel_, bankPast_, bankToepassen, bankRegelWeg };
})();
/* ---- Google Spreadsheet lezen en schrijven ---- */
var API = 'https://sheets.googleapis.com/v4/spreadsheets/';
var BEREIK = { Jaaroverzicht: 'A1:P40', Schulden: 'A1:N36', Sparen: 'A1:K20', Instellingen: 'A1:C40', Transacties: 'A1:H4001', Bankregels: 'A1:C501', Bankstatus: 'A1:H601' };
function Mist(tab) { this.tab = tab; }
function letter(k) { return String.fromCharCode(64 + k); }

function haal(pad, optie, poging) {
  optie = optie || {}; optie.cache = 'no-store';
  optie.headers = Object.assign({ Authorization: 'Bearer ' + inlog.token() }, optie.headers || {});
  return fetch(API + encodeURIComponent(inst.sheet) + pad, optie).then(function (r) {
    if (r.ok) return r.json();
    /* Korte storing bij Google: nog twee keer proberen. Schrijven zet vaste waarden, dus dubbel kan geen kwaad. */
    if (r.status >= 500 && (poging || 0) < 2) return new Promise(function (k) { setTimeout(k, 800 * ((poging || 0) + 1)); }).then(function () { return haal(pad, optie, (poging || 0) + 1); });
    return r.json().catch(function () { return {}; }).then(function (j) {
      var t = (j.error && j.error.message) || '';
      if (r.status === 401) { inlog.wis(); if (!$('dlg').open) setTimeout(function () { inloggen('Je inlog is verlopen. Log opnieuw in.'); }, 0); throw new Error('Je inlog is verlopen en dit is niet opgeslagen. Sluit de app en open hem opnieuw.'); }
      if (r.status === 403 && /has not been used|disabled/i.test(t)) throw new Error('De Google Sheets API staat nog uit in je Google Cloud-project. Zet hem aan en wacht een paar minuten.');
      if (r.status === 403) throw new Error('Dit Google-account mag niet bij de spreadsheet.');
      if (r.status === 404) throw new Error('Spreadsheet niet gevonden. Controleer de link bij Instellingen.');
      if (r.status === 429) throw new Error('Even te veel achter elkaar. Probeer het over een minuut opnieuw.');
      throw new Error('Google gaf een fout (' + r.status + '). ' + t);
    });
  }, function () { throw new Error('Geen verbinding. Je laatste wijziging is niet opgeslagen.'); });
}

/* Eén kopie van de tabs in het geheugen. De rekenregels hieronder werken daarop. */
function kopie(tabs, waarden, formules) {
  var blad = {}, schrijf = [];
  tabs.forEach(function (n, i) { blad[n] = { v: (waarden[i] && waarden[i].values) || [], f: formules ? ((formules[i] && formules[i].values) || []) : null }; });
  function bereik(naam, r, k, nr, nk) {
    nr = nr || 1; nk = nk || 1; var b = blad[naam];
    function raster(bron, om) { var u = []; for (var i = 0; i < nr; i++) { var rij = []; for (var j = 0; j < nk; j++) { var x = (bron[r - 1 + i] || [])[k - 1 + j]; rij.push(om(x === undefined || x === null ? '' : x)); } u.push(rij); } return u; }
    function zet(waarden) {
      for (var i = 0; i < nr; i++) for (var j = 0; j < nk; j++) {
        var R = r - 1 + i, K = k - 1 + j, x = waarden[i][j];
        (b.v[R] = b.v[R] || [])[K] = x; if (b.f) (b.f[R] = b.f[R] || [])[K] = x;
      }
      schrijf.push({ range: "'" + naam + "'!" + letter(k) + r + ':' + letter(k + nk - 1) + (r + nr - 1), values: waarden });
    }
    return {
      getValues: function () { return raster(b.v, function (x) { return x; }); },
      getValue: function () { return this.getValues()[0][0]; },
      getFormulas: function () { if (!b.f) throw new Mist(naam); return raster(b.f, function (x) { return typeof x === 'string' && x.charAt(0) === '=' ? x : ''; }); },
      setValue: function (x) { zet([[x]]); }, setValues: zet,
      clearContent: function () { var u = []; for (var i = 0; i < nr; i++) { u.push([]); for (var j = 0; j < nk; j++) u[i].push(''); } zet(u); }
    };
  }
  function a1(s) { var m = /^([A-Z])(\d+)(?::([A-Z])(\d+))?$/.exec(s), k = m[1].charCodeAt(0) - 64, r = +m[2]; return m[3] ? [r, k, +m[4] - r + 1, m[3].charCodeAt(0) - 64 - k + 1] : [r, k, 1, 1]; }
  return { schrijf: schrijf, tab: function (naam) {
    if (!blad[naam]) throw new Mist(naam);
    return { getRange: function (r, k, nr, nk) { if (typeof r === 'string') { var q = a1(r); return bereik(naam, q[0], q[1], q[2], q[3]); } return bereik(naam, r, k, nr, nk); } };
  } };
}
function laadTabs(tabs, metFormules) {
  function vraag(soort) {
    return haal('/values:batchGet?valueRenderOption=' + soort + '&dateTimeRenderOption=SERIAL_NUMBER&' + tabs.map(function (n) { return 'ranges=' + encodeURIComponent("'" + n + "'!" + (BEREIK[n] || 'A1:G61')); }).join('&')).then(function (j) { return j.valueRanges; });
  }
  return Promise.all([vraag('UNFORMATTED_VALUE'), metFormules ? vraag('FORMULA') : null]).then(function (x) { return kopie(tabs, x[0], x[1]); });
}
var werkblad = null;
var VAST = ['Jaaroverzicht', 'Schulden', 'Sparen', 'Instellingen'];
function voerUit(fn, args) {
  var m = Number(args[0]);
  if (fn === 'laden') return laadTabs(m < 0 ? VAST.concat(MAANDEN) : VAST.concat(MAANDEN[m])).then(function (k) { werkblad = k; return regels.laden(m); }).then(function (d) {
    return heeftBank().then(function (ja) { return ja ? laadBank().then(function (b) { d.bank_ = b; return d; }) : d; });
  });
  var licht = fn === 'vink' || fn === 'bewaarBank' || fn === 'bewaarPlan';
  var los = !/Regel$/.test(fn);
  var eerst = fn === 'bankRegelWeg' ? laadTabs(['Bankregels']) : fn === 'bewaarPeriode' && !args[3] ? laadTabs(['Instellingen']) : fn === 'bankToewijzen' || fn === 'bewaarPeriode' || fn === 'bankToepassen' ? laadTabs(['Transacties', 'Bankregels', 'Bankstatus', 'Instellingen', 'Sparen'].concat(MAANDEN), true) : licht ? laadTabs([MAANDEN[m]]) : los ? laadTabs(['Schulden', 'Sparen']) : laadTabs(['Instellingen'].concat(MAANDEN.slice(m)), true);
  return eerst.then(function (k) {
    werkblad = k; regels[fn].apply(null, args);
    if (!k.schrijf.length) return null;
    return haal('/values:batchUpdate', { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify({ valueInputOption: 'RAW', data: k.schrijf }) });
  }).then(function () { return voerUit('laden', [m]); });
}
/* Zelfde aanroep als in de vorige versie, zodat het scherm niet hoeft te veranderen */
var google = { script: { run: null } };
(function () {
  function maak(goed, fout) {
    return new Proxy({}, { get: function (_, naam) {
      if (naam === 'withSuccessHandler') return function (f) { return maak(f, fout); };
      if (naam === 'withFailureHandler') return function (f) { return maak(goed, f); };
      return function () { var a = [].slice.call(arguments); new Promise(function (r) { r(voerUit(naam, a)); }).then(goed, function (e) { fout(e instanceof Mist ? new Error('De tab "' + e.tab + '" ontbreekt.') : e); }); };
    } });
  }
  google.script.run = maak(null, null);
})();
var MND='Januari Februari Maart April Mei Juni Juli Augustus September Oktober November December'.split(' ');
var D=null,tab='overzicht',m=-1,rij=[],bezig=false,timer=0;
var $=function(i){return document.getElementById(i)};
function esc(s){return String(s).replace(/[&<>"']/g,function(c){return '&#'+c.charCodeAt(0)+';'})}
function eur(v,d){v=Number(v)||0;if(d===undefined)d=Math.abs(Math.round(v*100)%100)>0?2:0;return (v<=-.005?'−':'')+'€ '+Math.abs(v).toLocaleString('nl-NL',{minimumFractionDigits:d,maximumFractionDigits:d})}
function lees(s){s=String(s).replace(/[€\s%]/g,'').replace('−','-');if(s==='')return null;if(s.indexOf(',')>=0)s=s.replace(/\./g,'').replace(',','.');else if(/^-?\d{1,3}(\.\d{3})+$/.test(s))s=s.replace(/\./g,'');return /^-?\d*\.?\d+$/.test(s)?Number(s):NaN}
function toon(v){return v===null||v===undefined?'':String(v).replace('.',',')}
function wanneer(s){if(!s)return '';var p=s.split('-');return MND[p[1]-1].toLowerCase()+' '+p[0]}
function som(a,k){return a.reduce(function(t,x){return t+(x[k]||0)},0)}
function stand(t,blijf){clearTimeout(timer);$('stand').textContent=t;$('stand').hidden=!t;if(t&&!blijf)timer=setTimeout(function(){$('stand').hidden=true},5000)}

/* Een voor een opslaan, zodat snelle tikken elkaar niet overschrijven */
function stuur(fn,args,klaar,mis,stil){rij.push({fn:fn,a:args,k:klaar,mis:mis,stil:stil});draai()}
function draai(){
  if(bezig||!rij.length)return;bezig=true;var x=rij.shift();
  if(!x.stil)stand(x.fn==='laden'?'Laden…':'Opslaan…',true);
  var g=google.script.run.withSuccessHandler(function(d){
    bezig=false;if(m<0){m=d.m;$('kies').value=m;var hj=regels.bankMaand_(regels.bankVandaag_(),d.periode).jaar,hb=(d.lijst||[]).filter(function(y){return y.jaar===hj})[0];if(hb&&d.jaar!==hj&&hb.id!==inst.sheet&&!rij.length){inst.sheet=hb.id;bewaarInst();m=-1;return stuur('laden',[-1])}}
    if(!rij.length){if(d.m===m){D=d;teken()}else rij.push({fn:'laden',a:[m],stil:true})}
    if(x.k)x.k();
    if(!x.stil&&!rij.length)stand(x.fn==='laden'?'':'Opgeslagen');
    draai();
  }).withFailureHandler(function(e){
    bezig=false;var t=((e&&e.message)||'Er ging iets mis.').replace(/^(\w*Error|Exception):\s*/,'');
    if(x.mis){x.mis(t);stand('')}else stand(t);
    if(x.fn!=='laden')rij.push({fn:'laden',a:[m],stil:true});
    else if(!D)$('uit').innerHTML='<p class="leeg">Laden lukt niet. '+esc(t)+'</p><button class="knop vol" data-doe="opnieuw">Opnieuw proberen</button>';
    draai();
  });
  g[x.fn].apply(g,x.a);
}
function naar(n){if(m<0||n===m)return;if(n<0||n>11){if(D)wissel(jaarLijst()[Number(D.jaar)+(n<0?-1:1)],n<0?11:0);return}m=n;$('kies').value=n;stuur('laden',[n])}

/* ---- schermen ---- */
var ICO={overzicht:'<path d="M4 20V10M10 20V4M16 20v-8M21 20H3"/>',maand:'<rect x="4" y="4" width="16" height="16" rx="3"/><path d="m8 12 3 3 5-6"/>',schulden:'<path d="M4 6l6 6 3-3 7 8M20 12v5h-5"/>',sparen:'<circle cx="12" cy="12" r="8.5"/><circle cx="12" cy="12" r="3.5"/>',bank:'<path d="M3 9l9-5 9 5M5 9v8M10 9v8M14 9v8M19 9v8M3 20h18"/>'};
var NAAM={overzicht:'Overzicht',maand:'Maand',schulden:'Schulden',sparen:'Sparen',bank:'Bank'};
function openstaand(){return D.kosten.concat(D.plan).reduce(function(t,x){return t+(x.ok?0:x.telt)},0)}
function teken(){
  if(tab==='bank'&&D&&!D.bank_)tab='overzicht';var NK=Object.keys(ICO).filter(function(k){return k!=='bank'||(D&&D.bank_)});$('nav').style.gridTemplateColumns='repeat('+NK.length+',1fr)';$('nav').innerHTML=NK.map(function(k){return '<button data-tab="'+k+'"'+(k===tab?' aria-current="page"':'')+'><svg viewBox="0 0 24 24" aria-hidden="true">'+ICO[k]+'</svg>'+NAAM[k]+'</button>'}).join('');
  if(!D)return;
  var ink=som(D.inkomen,'telt'),kost=som(D.kosten,'telt'),plan=som(D.plan,'telt'),saldo=ink-kost-plan;
  $('kop').innerHTML='<div class="groot'+(saldo<0?' min':'')+'"><small>'+(saldo<0?'Tekort':'Over')+' in '+MND[D.m].toLowerCase()+' '+esc(D.jaar)+(D.periode.dag>1?' <span style="white-space:nowrap">('+periodeTekst(D.m,D.periode)+')</span>':'')+'</small><b>'+eur(Math.abs(saldo),0)+'</b></div><div class="drie"><div><small>Inkomen</small><span>'+eur(ink,0)+'</span></div><div><small>Alles eruit</small><span>'+eur(kost+plan,0)+'</span></div><div><small>Nog te betalen</small><span>'+eur(openstaand(),0)+'</span></div></div>';
  tekenJaren();kiesBalk();bankZelf();$('uit').innerHTML={overzicht:overzicht,maand:maand,schulden:schulden,sparen:sparen,bank:bank}[tab]();
}
function overzicht(){
  var J=D.jaren,top=Math.max.apply(0,J.map(function(x){return Math.max(x.ink,x.uit)}).concat(1));
  var h=bankKaart()+'<h2>Heel '+esc(D.jaar)+'</h2><div class="vlak"><div class="jaar">'+J.map(function(x,i){return '<button data-maand="'+i+'" aria-current="'+(i===D.m)+'" aria-label="'+MND[i]+', inkomen '+eur(x.ink,0)+', uitgaven '+eur(x.uit,0)+'"><i><u style="height:'+Math.max(1,x.ink/top*96)+'px"></u><u style="height:'+Math.max(1,x.uit/top*96)+'px"></u></i>'+MND[i].charAt(0)+'</button>'}).join('')+'</div><div class="leg"><span><s></s>Inkomen</span><span><s></s>Alles eruit</span></div></div>';
  var tek=J.filter(function(x){return x.saldo<-.005}),tot=som(J,'saldo'),p=[];
  p.push(tek.length?[1,tek.length+' van de 12 maanden sluiten af met een tekort, samen '+eur(-som(tek,'saldo'),0)+'.']:[0,'Geen enkele maand sluit af met een tekort.']);
  p.push([0,'Over het hele jaar kom je uit op '+eur(tot,0)+', gemiddeld '+eur(tot/12,0)+' per maand.']);
  if(D.schulden.length){var ld=D.schulden.map(function(x){return x.klaar}).sort().pop();p.push([0,'Schulden: nog '+eur(som(D.schulden,'open'),0)+' te gaan'+(ld?', klaar in '+wanneer(ld):'')+'.'])}
  if(D.doelen.length)p.push([0,'Sparen: nog '+eur(som(D.doelen,'open'),0)+' te gaan.']);
  h+='<h2>Wat valt op</h2><div class="vlak">'+p.map(function(x){return '<div class="punt'+(x[0]?' let':'')+'">'+x[1]+'</div>'}).join('')+'</div>';
  var c=D.cats.filter(function(x){return x.nu>.005}).sort(function(a,b){return b.nu-a.nu}),mx=c.length?c[0].nu:1;
  return h+'<h2>Kosten in '+MND[D.m].toLowerCase()+' per categorie</h2><div class="vlak">'+(c.map(function(x){return '<div class="cat"><div><span>'+esc(x.naam)+'</span><b>'+eur(x.nu)+'</b></div><div class="balk"><u style="width:'+(x.nu/mx*100)+'%"></u></div></div>'}).join('')||'<p class="leeg">Nog geen kosten in deze maand.</p>')+'</div>'+periodeKaart()+jaarKaart()+'<p class="leeg">Ingelogd als '+esc(inst.mail||'jezelf')+'<br><button class="tekst" data-start="inst">Instellingen</button> &nbsp; <button class="tekst" data-start="uit">Uitloggen</button><br><small>Versie 10</small></p>';
}
function regel(x,s){
  var sub=[x.cat&&s==='kosten'?esc(x.cat):'',s==='plan'?'':viaBank(s,x.naam),x.werk!==null&&x.begroot!==null&&x.werk!==x.begroot?'begroot '+eur(x.begroot):''].filter(String).join(' · ');
  return '<div class="regel'+(x.ok&&s!=='inkomen'?' klaar':'')+'">'+(s==='inkomen'?'':'<label><input type="checkbox" data-vink="'+s+':'+x.r+'"'+(x.ok?' checked':'')+' aria-label="'+esc(x.naam)+' betaald"></label>')+
   '<button class="open'+(s==='inkomen'?' vol':'')+'" data-open="'+s+':'+x.r+'"><span class="n">'+esc(x.naam||'Zonder naam')+(sub?'<small>'+sub+'</small>':'')+'</span><span class="b">'+eur(x.telt)+'</span></button></div>';
}
function maand(){
  var bank=D.bank===null?'<div class="regel"><button class="open vol" data-open="bank:0"><span class="n">Banksaldo invullen<small>Dan zie je wat er overblijft als alles betaald is</small></span></button></div>':
   '<div class="regel"><button class="open vol" data-open="bank:0"><span class="n">Over als alles betaald is<small>Banksaldo nu '+eur(D.bank)+'</small></span><span class="b">'+eur(D.bank-openstaand())+'</span></button></div>';
  return bankKaart()+'<h2>Kosten <button data-open="kosten:nieuw">+ Kosten</button></h2><div class="vlak">'+(D.kosten.map(function(x){return regel(x,'kosten')}).join('')||'<p class="leeg">Nog geen kosten. Voeg je eerste toe.</p>')+'</div>'+
   '<h2>Uit je plannen</h2><div class="vlak">'+D.plan.map(function(x){return regel(x,'plan')}).join('')+'</div>'+
   '<h2>Inkomsten <button data-open="inkomen:nieuw">+ Inkomsten</button></h2><div class="vlak">'+(D.inkomen.map(function(x){return regel(x,'inkomen')}).join('')||'<p class="leeg">Nog geen inkomsten in deze maand.</p>')+'</div>'+
   '<h2>Bank</h2><div class="vlak">'+bank+'</div>';
}
function kaart(x,s){
  var tot=s==='schuld'?(x.bedrag||0)+(x.renteTot||0):x.bedrag||0,ged=s==='schuld'?x.betaald||0:(x.begin||0)+(x.erbij||0),pc=tot?Math.max(0,Math.min(1,ged/tot)):0;
  var klaar=x.open===0;
  return '<div class="vlak kaart"><div class="kop"><b>'+esc(x.naam||'Zonder naam')+'</b><span>'+(x.pm===null?'':eur(x.pm)+' p/m')+'</span></div><div class="balk" style="margin-top:10px"><u style="width:'+pc*100+'%"></u></div><p>'+
   (klaar?(s==='schuld'?'Afbetaald':'Gehaald'):eur(ged)+' van '+eur(tot)+(x.klaar?'. Klaar in '+wanneer(x.klaar)+', '+x.mnd+' '+(x.mnd===1?'maand':'maanden')+' vanaf '+(x.start||'Januari').toLowerCase():''))+
   (s==='schuld'&&x.renteTot>.005?'. Rente samen '+eur(x.renteTot):'')+'</p>'+(s==='schuld'&&x.al?'<p>Betaal je al via je maandkosten</p>':'')+(/^(Vul|Let)/.test(x.status)?'<p class="let">'+esc(x.status==='Let op: staat ook bij kosten'?'Staat ook bij je maandkosten en telt nu dubbel. Pas aan en vink aan dat hij daar al bij staat.':x.status)+'</p>':'')+
   '<div class="rij">'+(klaar?'':'<button class="knop vol" data-open="bij-'+s+':'+x.r+'">'+(s==='schuld'?'Betaling':'Inleg')+' bijschrijven</button>')+'<button class="knop" data-open="'+s+':'+x.r+'">Aanpassen</button></div></div>';
}
function schulden(){
  var h='<h2>Schulden <button data-open="schuld:nieuw">+ Schuld</button></h2>';
  if(!D.schulden.length)return h+'<div class="vlak leeg">Voeg een schuld toe met het bedrag en het aantal maanden. Je ziet dan meteen wat het per maand kost en wanneer je klaar bent.</div>';
  h+=D.schulden.map(function(x){return kaart(x,'schuld')}).join('');
  var r=[{naam:'Jouw eigen plan',eerst:'Alles tegelijk',mnd:D.eigen.mnd,rente:D.eigen.rente}].concat(D.aanpak);
  return h+'<h2>Kan het sneller?</h2><div class="vlak">'+r.map(function(x){var n=typeof x.mnd==='number';return '<div class="regel"><div class="open vol"><span class="n">'+esc(x.naam)+'<small>Begin met: '+esc(x.eerst)+'</small></span><span class="b">'+(n?x.mnd+(x.mnd===1?' maand':' maanden'):esc(x.mnd))+(x.rente===null?'':'<small>'+eur(x.rente)+' rente</small>')+'</span></div></div>'}).join('')+
   '<div class="regel"><button class="open vol" data-open="extra:0"><span class="n">Extra aflossen per maand<small>Telt alleen mee in deze vergelijking</small></span><span class="b">'+eur(D.extra||0)+'</span></button></div></div><p class="leeg">De twee onderste aanpakken schuiven het geld van een afbetaalde schuld door naar de volgende.</p>';
}
function sparen(){return '<h2>Spaardoelen <button data-open="doel:nieuw">+ Doel</button></h2>'+(D.doelen.map(function(x){return kaart(x,'doel')}).join('')||'<div class="vlak leeg">Voeg een doel toe met het bedrag en het aantal maanden. Je ziet dan hoeveel je per maand opzij moet zetten.</div>')}

/* ---- formulieren ---- */
function veld(id,l,v,uitleg,soort){return '<label class="veld"><span>'+l+'</span><input id="'+id+'" value="'+esc(v===null||v===undefined?'':v)+'" autocomplete="off" '+(soort==='tekst'?'maxlength="60"':'inputmode="'+(soort||'decimal')+'"')+'>'+(uitleg?'<small>'+uitleg+'</small>':'')+'</label>'}
function kies(id,l,o,v){return '<label class="veld"><span>'+l+'</span><select id="'+id+'">'+o.map(function(x){return '<option'+(x===v?' selected':'')+'>'+esc(x)+'</option>'}).join('')+'</select></label>'}
function aan(id,l,u,v){return '<label class="aan"><input type="checkbox" id="'+id+'"'+(v?' checked':'')+'><span>'+l+'<small>'+u+'</small></span></label>'}
function num(id,wat){var v=lees($(id).value);if(v!==v)throw 'Vul bij '+wat+' alleen een getal in.';return v}
var bewaar=null,weg=null;
function formulier(t,velden,op,verwijder){
  $('dlg').innerHTML='<form novalidate><h3>'+t+'</h3>'+velden+'<div class="fout" id="fout" role="alert"></div><div class="rij" style="display:flex;gap:8px">'+(verwijder?'<button type="button" class="knop weg" data-doe="weg">Verwijderen</button>':'')+'<button type="button" class="knop" data-doe="dicht">Annuleren</button><button class="knop vol">Opslaan</button></div></form>';
  bewaar=op;weg=verwijder;$('dlg').showModal();if($('som'))reken();
}
function klaar(){$('dlg').close()}
function mis(t){var f=$('fout');if(f)f.textContent=t;[].forEach.call($('dlg').querySelectorAll('button'),function(b){b.disabled=false})}
function uitvoeren(f){try{f();[].forEach.call($('dlg').querySelectorAll('button'),function(b){b.disabled=true})}catch(e){mis(typeof e==='string'?e:'Er klopt iets niet in het formulier.')}}
function reken(){
  var b=lees($('fb').value),n=lees($('fm').value),r=$('fi')?lees($('fi').value)||0:0,g=$('fg')?lees($('fg').value)||0:0,s=MND.indexOf($('fs').value);
  if(!(b>0&&n>=1&&n%1===0)){$('som').textContent='Vul bedrag en maanden in, dan zie je het maandbedrag.';return}
  var i=r/1200,pm=$('fi')?(i?b*i/(1-Math.pow(1+i,-n)):b/n):Math.max(0,b-g)/n,e=s+n-1;
  $('som').textContent=eur(pm,2)+' per maand, van '+MND[s].toLowerCase()+' tot en met '+MND[e%12].toLowerCase()+' '+(Number(D.jaar)+Math.floor(e/12));
}
function open_(s,r){
  var n=r==='nieuw',R=n?null:Number(r),x,z=function(l){return l.filter(function(y){return y.r===R})[0]};
  if(s==='kosten'||s==='inkomen'){
    x=n?{naam:'',cat:'',begroot:null,werk:null}:z(D[s]);var oud=x.naam,M=D.m;
    var vd=M<11?aan('fv','Ook voor de maanden hierna','Zonder vinkje verandert alleen '+MND[M].toLowerCase()+'.',false):'';
    var v=function(){return $('fv')?$('fv').checked:false};
    formulier((n?(s==='kosten'?'Kosten toevoegen':'Inkomsten toevoegen'):esc(x.naam)),veld('fn','Naam',x.naam,'','tekst')+'<div class="twee">'+veld('fb','Begroot',toon(x.begroot))+veld('fw','Werkelijk',toon(x.werk))+'</div>'+(s==='kosten'?kies('fc','Categorie',[''].concat(D.catLijst),x.cat):'')+vd,
      function(){stuur('bewaarRegel',[M,s,R,oud,{naam:$('fn').value,cat:s==='kosten'?$('fc').value:'',begroot:num('fb','Begroot'),werk:num('fw','Werkelijk')},v()],klaar,mis)},
      n?null:function(){stuur('verwijderRegel',[M,s,R,oud,v()],klaar,mis)});
  }else if(s==='plan'){
    x=z(D.plan);var M2=D.m;formulier(esc(x.naam),'<p class="som">Gepland: '+eur(x.begroot,2)+'. Dit komt uit je '+(R===22?'schulden':'spaardoelen')+'.</p>'+veld('fw','Werkelijk',toon(x.werk),'Alleen invullen als het deze maand anders was.'),function(){stuur('bewaarPlan',[M2,R,num('fw','Werkelijk')],klaar,mis)});
  }else if(s==='bank'){var M3=D.m;formulier('Banksaldo nu',veld('fw','Bedrag',toon(D.bank)),function(){stuur('bewaarBank',[M3,num('fw','Bedrag')],klaar,mis)});
  }else if(s==='extra'){formulier('Extra aflossen per maand',veld('fw','Bedrag',toon(D.extra)),function(){stuur('bewaarExtra',[m,num('fw','Bedrag')],klaar,mis)});
  }else if(s==='schuld'||s==='doel'){
    var S=s==='schuld';x=n?{naam:'',bedrag:null,mnd:null,start:MND[D.m]}:z(S?D.schulden:D.doelen);var o=x.naam;
    formulier(n?(S?'Schuld toevoegen':'Spaardoel toevoegen'):esc(o),veld('fn',S?'Welke schuld?':'Waar spaar je voor?',x.naam,'','tekst')+'<div class="twee">'+veld('fb',S?'Bedrag':'Doelbedrag',toon(x.bedrag))+veld('fm','Aantal maanden',toon(x.mnd),'','numeric')+'</div>'+kies('fs','Startmaand',MND,x.start||'Januari')+
      '<div class="som" id="som"></div>'+(S?'<div class="twee">'+veld('fi','Rente per jaar in %',x.rente?toon(Math.round(x.rente*1e4)/100):'')+veld('fe','Al betaald',toon(x.betaald))+'</div>'+veld('fq','Minimum per maand',toon(x.min),'Alleen als je verplicht een minimum moet betalen.')+aan('fa','Staat al bij mijn maandkosten','Dan wordt het niet nog een keer bij je uitgaven opgeteld.',x.al):
      '<div class="twee">'+veld('fg','Al gespaard bij start',toon(x.begin))+veld('fe','Erbij gespaard',toon(x.erbij))+'</div>'),
      function(){var w={naam:$('fn').value,bedrag:num('fb','Bedrag'),mnd:num('fm','Aantal maanden'),start:$('fs').value};
        if(S){w.rente=num('fi','Rente');w.betaald=num('fe','Al betaald');w.min=num('fq','Minimum');w.al=$('fa').checked}else{w.begin=num('fg','Al gespaard');w.erbij=num('fe','Erbij gespaard')}
        stuur(S?'bewaarSchuld':'bewaarDoel',[m,R,o,w],klaar,mis)},
      n?null:function(){stuur('verwijderPlan',[m,s,R,o],klaar,mis)});
  }else if(s==='bij-schuld'||s==='bij-doel'){
    var B=s==='bij-schuld';x=z(B?D.schulden:D.doelen);formulier((B?'Betaling voor ':'Inleg voor ')+esc(x.naam),veld('fw','Bedrag',toon(x.pm===null?null:Math.min(x.pm,x.open===null?x.pm:x.open)),'Dit komt bij het bedrag dat je al '+(B?'betaald':'gespaard')+' hebt.'),function(){stuur('bijboeken',[m,B?'schuld':'doel',R,x.naam,num('fw','Bedrag')],klaar,mis)});
  }
}

/* ---- bediening ---- */
document.addEventListener('click',function(e){
  var b=e.target.closest('button');if(!b){if(e.target===$('dlg'))klaar();return}
  var d=b.dataset;
  if(b.id==='vorige')naar(m-1);else if(b.id==='volgende')naar(m+1);
  else if(d.tab){tab=d.tab;teken();scrollTo(0,0)}
  else if(d.maand)naar(Number(d.maand));
  else if(d.open&&D){if(vers())return;if(D.m!==m||rij.length)return stand('Even wachten, er wordt nog opgeslagen.');var p=d.open.split(':');open_(p[0],p[1])}
  else if(d.doe==='dicht')klaar();
  else if(d.doe==='opnieuw')stuur('laden',[m]);
  else if(d.doe==='weg'){if(b.dataset.zeker)uitvoeren(weg);else{b.dataset.zeker=1;b.textContent='Zeker weten?'}}
});
document.addEventListener('change',function(e){
  var t=e.target;if(t.id==='kies')return naar(Number(t.value));
  if(t.dataset.vink){if(D.m!==m){t.checked=!t.checked;return}
    var p=t.dataset.vink.split(':'),x=D[p[0]].filter(function(y){return y.r===Number(p[1])})[0];
    x.ok=t.checked;var y=t.dataset.vink;teken();var u=document.querySelector('[data-vink="'+y+'"]');if(u)u.focus({preventScroll:true});stuur('vink',[D.m,x.r,x.naam,x.ok])}
});
document.addEventListener('input',function(){if($('fout'))$('fout').textContent='';if($('dlg').open&&$('som'))reken()});
document.addEventListener('submit',function(e){e.preventDefault();uitvoeren(bewaar)});
$('kies').innerHTML=MND.map(function(x,i){return '<option value="'+i+'">'+x+'</option>'}).join('');
/* ---- een nieuw jaar maken en tussen jaren wisselen ---- */
function jaarLijst() {
  var l = {}; if (D) { (D.lijst || []).forEach(function (x) { l[x.jaar] = x.id; }); l[D.jaar] = inst.sheet; }
  return l;
}
function wissel(id, maandNr) {
  if (!id || id === inst.sheet) return;
  if (bezig || rij.length) return stand('Even wachten, er wordt nog opgeslagen.');
  inst.sheet = id; bewaarInst(); D = null; m = maandNr; if (m >= 0) $('kies').value = m;
  $('uit').innerHTML = '<p class="leeg">Je budget wordt geladen…</p>'; $('kop').innerHTML = '';
  stuur('laden', [m]);
}
function tekenJaren() {
  var l = jaarLijst(), j = Object.keys(l).sort(), s = $('jaar');
  s.hidden = j.length < 2; s.innerHTML = j.map(function (x) { return '<option' + (Number(x) === Number(D.jaar) ? ' selected' : '') + '>' + esc(x) + '</option>'; }).join('');
}
function jaarKaart() {
  var n = Number(D.jaar) + 1, nu = new Date();
  if (jaarLijst()[n]) return '<h2>Volgend jaar</h2><div class="vlak kaart"><p style="margin:0">Budget ' + n + ' staat klaar.</p><div class="rij"><button class="knop vol" data-jaar="open">Openen</button><button class="knop" data-jaar="maak">Opnieuw maken</button></div></div>';
  var tijd = nu.getFullYear() > D.jaar || (nu.getFullYear() === Number(D.jaar) && nu.getMonth() === 11);
  return '<h2>Volgend jaar</h2><div class="vlak kaart"><p style="margin:0 0 12px">' + (tijd ? 'Het is tijd voor ' + n + '. ' : '') + 'De app maakt een nieuwe spreadsheet voor ' + n + ' in je Google Drive. Je kosten en inkomsten van december, lopende schulden en spaardoelen gaan mee.</p><button class="knop' + (tijd ? ' vol' : '') + '" style="width:100%" data-jaar="maak">Budget ' + n + ' maken</button></div>';
}
/* Wat blijft er na december over? */
function restSchuld(x) {
  if (!x.bedrag || !x.mnd) return null;
  var k = Math.min(x.mnd, 12 - Math.max(0, MND.indexOf(x.start))), i = (x.rente || 0) / 12, pm = x.pm || 0;
  var open = i ? x.bedrag * Math.pow(1 + i, k) - pm * (Math.pow(1 + i, k) - 1) / i : x.bedrag - pm * k;
  if (x.betaald) open += pm * k - x.betaald;
  open = Math.round(open * 100) / 100;
  return open > .5 ? { bedrag: open, mnd: Math.max(1, x.mnd - k) } : null;
}
function restDoel(x) {
  if (!x.bedrag || !x.mnd || x.open === 0) return null;
  var k = Math.min(x.mnd, 12 - Math.max(0, MND.indexOf(x.start)));
  var g = Math.round(((x.begin || 0) + (x.erbij ? x.erbij : (x.pm || 0) * k)) * 100) / 100;
  return g < x.bedrag - .5 ? { begin: g, mnd: Math.max(1, x.mnd - k) } : null;
}
function nieuwJaar() {
  if (vers()) return; if (bezig || rij.length) return stand('Even wachten, er wordt nog opgeslagen.');
  var n = Number(D.jaar) + 1, S = [], G = [];
  D.schulden.forEach(function (x) { var r = restSchuld(x); if (r) S.push([x, r]); });
  D.doelen.forEach(function (x) { var r = restDoel(x); if (r) G.push([x, r]); });
  var h = '<p class="som">Je kosten en inkomsten van december worden de begroting voor heel ' + n + '. Vinkjes en werkelijke bedragen beginnen leeg.</p>';
  function blok(t, l, soort, veldnaam) { return l.length ? '<h2 style="margin-top:8px">' + t + '</h2>' + l.map(function (y, i) { return aan(soort + 'a' + i, esc(y[0].naam), soort === 's' ? 'Meenemen naar ' + n : 'Doel ' + eur(y[0].bedrag), true) + '<div class="twee">' + veld(soort + 'b' + i, veldnaam, toon(soort === 's' ? y[1].bedrag : y[1].begin)) + veld(soort + 'm' + i, 'Maanden over', y[1].mnd, '', 'numeric') + '</div>'; }).join('') : ''; }
  if (jaarLijst()[n]) h = '<p class="punt let" style="border-radius:12px;margin-bottom:14px">Er is al een budget voor ' + n + '. De app maakt een nieuw bestand en gebruikt dat voortaan. Wat je in het oude ' + n + ' hebt ingevuld, gaat niet mee. Dat bestand blijft in je Drive staan.</p>' + h;
  h += blok('Lopende schulden', S, 's', 'Nog open') + blok('Lopende spaardoelen', G, 'g', 'Al gespaard');
  if (S.length || G.length) h += '<p class="leeg" style="padding:0 0 14px">Dit is berekend volgens je plan. Pas het aan als het in het echt anders is.</p>';
  formulier('Budget ' + n + ' maken', h, function () {
    function lees2(l, soort) { return l.map(function (y, i) {
      if (!$(soort + 'a' + i).checked) return null;
      var b = num(soort + 'b' + i, y[0].naam), k = num(soort + 'm' + i, y[0].naam);
      if (b === null || b < 0 || (soort === 's' && !b)) throw 'Vul een bedrag in bij ' + y[0].naam + '.';
      if (!(k >= 1 && k <= 480 && k % 1 === 0)) throw 'Vul een heel aantal maanden in bij ' + y[0].naam + '.';
      return soort === 's' ? [y[0].naam, b, k, 'Januari', y[0].rente === null ? '' : y[0].rente, y[0].al, '', y[0].min === null ? '' : y[0].min] : [y[0].naam, y[0].bedrag, k, 'Januari', b, ''];
    }).filter(Boolean); }
    var s = lees2(S, 's'), g = lees2(G, 'g');
    bezig = true;
    maakJaar(n, s, g).then(function (id) { bezig = false; klaar(); wissel(id, 0); stand('Budget ' + n + ' staat klaar in je Google Drive.'); },
      function (e) { bezig = false; stand(''); mis('Het maken van ' + n + ' is niet gelukt. ' + (e && e.message || '').replace(/([^.!?])$/, '$1.') + ' Je budget van ' + D.jaar + ' is niet veranderd. Staat er een bestand met "(bezig)" in je Drive, dan kun je dat weggooien.'); });
  });
}

function api(url, body) {
  return fetch(url, { method: body ? 'POST' : 'GET', cache: 'no-store', headers: Object.assign({ Authorization: 'Bearer ' + inlog.token() }, body ? { 'Content-Type': 'application/json' } : {}), body: body ? JSON.stringify(body) : undefined })
    .then(function (r) { return r.json().catch(function () { return {}; }).then(function (j) { if (!r.ok) throw new Error('Google zegt: ' + ((j.error && j.error.message) || r.status).toString().slice(0, 200)); return j; }); }, function () { throw new Error('Geen verbinding.'); });
}
function naElkaar(l, f) { return l.reduce(function (p, x, i) { return p.then(function () { return f(x, i); }); }, Promise.resolve()); }

function maakJaar(jaar, schuldRijen, doelRijen) {
  var bron = API + encodeURIComponent(inst.sheet), basis, nieuw, dec, nu = jaarLijst(), tel = 0, tot = 1;
  function stap() { tel++; stand('Budget ' + jaar + ' maken… ' + Math.min(99, Math.round(tel / tot * 100)) + '%', true); }
  stand('Budget ' + jaar + ' maken…', true);
  return Promise.all([laadTabs(['December', 'Schulden'].concat(['Instellingen'])), api(bron + '?fields=' + encodeURIComponent('properties(locale,timeZone),sheets(properties,merges,conditionalFormats,charts)'))]).then(function (x) {
    dec = x[0]; basis = x[1];
    basis.sheets = basis.sheets.filter(function (s) { return ['Maandoverzicht', 'Tesr', 'Transacties', 'Bankregels', 'Bankstatus'].indexOf(s.properties.title) < 0; });
    MAANDEN.concat(['Schulden', 'Sparen', 'Jaaroverzicht', 'Instellingen', 'Berekening']).forEach(function (t) { if (!basis.sheets.some(function (s) { return s.properties.title === t; })) throw new Error('De tab "' + t + '" ontbreekt.'); });
    tot = basis.sheets.length * 2 + 4;
    return api(API.slice(0, -1), { properties: { title: 'Jaarbudget ' + jaar + ' (bezig)', locale: basis.properties.locale, timeZone: basis.properties.timeZone },
      sheets: basis.sheets.map(function (s, i) { var p = Object.assign({}, s.properties); p.index = i; delete p.dataSourceSheetProperties;
        /* Google weigert samengevoegde vakken over de rand van een vastgezette kolom of rij */
        var gp = p.gridProperties = Object.assign({}, p.gridProperties);
        [['frozenColumnCount', 'startColumnIndex', 'endColumnIndex'], ['frozenRowCount', 'startRowIndex', 'endRowIndex']].forEach(function (z) {
          if (gp[z[0]] && (s.merges || []).some(function (x) { return (x[z[1]] || 0) < gp[z[0]] && x[z[2]] > gp[z[0]]; })) delete gp[z[0]];
        }); return { properties: p }; }) });
  }).then(function (j) {
    nieuw = j.spreadsheetId; stap();
    return naElkaar(basis.sheets, function (s) {
      var t = s.properties.title, id = s.properties.sheetId, reken = t === 'Berekening';
      var velden = 'sheets(data(startRow,startColumn,rowData(values(userEnteredValue' + (reken ? '' : ',userEnteredFormat,dataValidation,textFormatRuns') + ')),rowMetadata(pixelSize,hiddenByUser),columnMetadata(pixelSize,hiddenByUser)))';
      return api(bron + '?ranges=' + encodeURIComponent("'" + t + "'") + '&fields=' + encodeURIComponent(velden)).then(function (g) {
        stap();
        var d = (g.sheets[0].data || [])[0] || {}, rijen = (d.rowData || []).map(function (r) { return { values: r.values || [] }; });
        vulNieuw(t, rijen, jaar, dec, schuldRijen, doelRijen);
        var laatste = rijen.length;
        while (laatste > 1 && !rijen[laatste - 1].values.some(function (c) { return c.userEnteredValue; })) laatste--;
        rijen = rijen.slice(0, laatste);
        rijen = JSON.parse(JSON.stringify(rijen).split(inst.sheet).join(nieuw));
        var v = [];
        for (var i = 0; i < rijen.length; i += 60) v.push({ updateCells: { start: { sheetId: id, rowIndex: i, columnIndex: 0 }, rows: rijen.slice(i, i + 60), fields: 'userEnteredValue' + (reken ? '' : ',userEnteredFormat,dataValidation,textFormatRuns') } });
        [['ROWS', (d.rowMetadata || []).slice(0, laatste)], ['COLUMNS', d.columnMetadata]].forEach(function (q) {
          var a = q[1] || [], b = 0;
          for (var k = 1; k <= a.length; k++) if (k === a.length || a[k].pixelSize !== a[b].pixelSize || !!a[k].hiddenByUser !== !!a[b].hiddenByUser) {
            if (a[b].pixelSize) v.push({ updateDimensionProperties: { range: { sheetId: id, dimension: q[0], startIndex: b, endIndex: k }, properties: { pixelSize: a[b].pixelSize, hiddenByUser: !!a[b].hiddenByUser }, fields: 'pixelSize,hiddenByUser' } });
            b = k;
          }
        });
        (s.merges || []).forEach(function (x) { v.push({ mergeCells: { range: x, mergeType: 'MERGE_ALL' } }); });
        (s.conditionalFormats || []).forEach(function (x, i) { v.push({ addConditionalFormatRule: { rule: x, index: i } }); });
        return api(API + nieuw + ':batchUpdate', { requests: v }).then(stap);
      });
    });
  }).then(function () {
    /* Grafieken los: lukt er een niet, dan blijft de rest gewoon goed */
    var g = []; basis.sheets.forEach(function (s) { (s.charts || []).forEach(function (c) { g.push(c); }); });
    return naElkaar(g, function (c) { return api(API + nieuw + ':batchUpdate', { requests: [{ addChart: { chart: { spec: c.spec, position: c.position } } }] }).catch(function () {}); });
  }).then(function () {
    stap();
    return laadUit(nieuw, ["'Instellingen'!B4", "'Jaaroverzicht'!B5:G5", "'Januari'!G19", "'Januari'!G61", "'December'!G61"]);
  }).then(function (w) {
    /* Pas als alles klopt krijgt het bestand zijn definitieve naam */
    var ok = w[0][0][0] === jaar && w[1][0].every(function (x) { return typeof x === 'number'; }) && Math.abs(w[2][0][0] - dec.som) < .01 && Math.abs(w[3][0][0] - dec.kost) < .01 && Math.abs(w[4][0][0] - dec.kost) < .01;
    if (!ok) throw new Error('De controle van het nieuwe bestand klopte niet.');
    nu[jaar] = nieuw;
    var lijst = Object.keys(nu).sort().slice(-13).map(function (j) { return [Number(j), nu[j]]; });
    return api(API + nieuw + ':batchUpdate', { requests: [{ updateSpreadsheetProperties: { properties: { title: 'Jaarbudget ' + jaar }, fields: 'title' } }] }).then(function () {
      return naElkaar(Object.keys(nu), function (j) {
        var p = api(API + encodeURIComponent(nu[j]) + '/values:batchUpdate', { valueInputOption: 'RAW', data: [{ range: "'Instellingen'!B17:C17", values: [['Jaar', 'Bestand (houdt de app bij)']] }, { range: "'Instellingen'!B18:C" + (17 + lijst.length), values: lijst }] });
        return nu[j] === nieuw || nu[j] === inst.sheet ? p : p.catch(function () {});
      });
    });
  }).then(function () { return nieuw; });
}
function laadUit(id, r) {
  return api(API + id + '/values:batchGet?valueRenderOption=UNFORMATTED_VALUE&' + r.map(function (x) { return 'ranges=' + encodeURIComponent(x); }).join('&')).then(function (j) { return j.valueRanges.map(function (x) { return x.values || [[]]; }); });
}
function vulNieuw(t, rijen, jaar, dec, schuldRijen, doelRijen) {
  function zet(r, k, v) {
    while (rijen.length < r) rijen.push({ values: [] });
    var c = rijen[r - 1].values; while (c.length < k) c.push({});
    delete c[k - 1].textFormatRuns;
    if (v === '' || v === null || v === undefined) delete c[k - 1].userEnteredValue;
    else c[k - 1].userEnteredValue = typeof v === 'number' ? { numberValue: v } : typeof v === 'boolean' ? { boolValue: v } : v.charAt(0) === '=' ? { formulaValue: v } : { stringValue: v };
  }
  var i, k, r;
  if (t === 'Instellingen') {
    zet(4, 2, jaar);
    for (i = 0; i < rijen.length; i++) { var a = rijen[i].values[0]; if (a && a.userEnteredValue && a.userEnteredValue.stringValue === 'Oude tabs') { zet(i + 1, 1, ''); zet(i + 1, 2, ''); } }
  }
  if (t === 'Dashboard') zet(4, 3, 'Januari');
  if (t === 'Schulden') for (i = 0; i < 12; i++) for (k = 0; k < 8; k++) zet(12 + i, k + 1, schuldRijen[i] ? schuldRijen[i][k] : k === 5 ? false : '');
  if (t === 'Sparen') for (i = 0; i < 12; i++) for (k = 0; k < 6; k++) zet(9 + i, k + 1, doelRijen[i] ? doelRijen[i][k] : '');
  var n = MAANDEN.indexOf(t); if (n < 0) return;
  /* Scheidingsteken van formules overnemen (komma of puntkomma, afhankelijk van de landinstelling) */
  var vb = rijen[11].values[6].userEnteredValue.formulaValue, sep = vb.indexOf(';') > 0 ? ';' : ',';
  var oud = dec.tab('December'), som = 0, kost = 0;
  [[12, 18, [1, 3]], [26, 60, [1, 2, 3]]].forEach(function (b, bi) {
    var w = oud.getRange(b[0], 1, b[1] - b[0] + 1, 3).getValues();
    for (r = b[0]; r <= b[1]; r++) {
      var x = w[r - b[0]], leeg = x[2] === '' && bi === 1;
      if (typeof x[2] === 'number') { if (bi) kost += x[2]; else som += x[2]; }
      b[2].forEach(function (k) {
        var A = letter(k) + r, p = MAANDEN[n - 1];
        zet(r, k, n ? '=IF(' + p + '!' + A + '=""' + sep + '""' + sep + p + '!' + A + ')' : leeg ? '' : typeof x[k - 1] === 'string' ? x[k - 1].replace(/^=+/, '') : x[k - 1]);
      });
      zet(r, 4, ''); if (bi) zet(r, 5, false);
    }
  });
  dec.som = Math.round(som * 100) / 100; dec.kost = Math.round(kost * 100) / 100;
  zet(9, 3, ''); [22, 23].forEach(function (r) { zet(r, 4, ''); zet(r, 5, false); });
}
document.addEventListener('click', function (e) { var b = e.target.closest('[data-jaar]'); if (!b) return; if (b.dataset.jaar === 'open') wissel(jaarLijst()[Number(D.jaar) + 1], 0); else nieuwJaar(); });
document.addEventListener('change', function (e) { if (e.target.id === 'jaar') { var j = e.target.value; if (bezig || rij.length) { tekenJaren(); return stand('Even wachten, er wordt nog opgeslagen.'); } wissel(jaarLijst()[j], m); } });
/* ---- scherm Bank ---- */
var bankTabs = {};
function heeftBank() {
  var s = inst.sheet; if (bankTabs[s]) return Promise.resolve(true);
  return haal('?fields=sheets.properties.title').then(function (j) { return bankTabs[s] = j.sheets.some(function (x) { return x.properties.title === 'Bankstatus'; }); });
}
function laadBank() {
  var r = ["'Transacties'!A2:H4001", "'Bankstatus'!A2:B12", "'Bankregels'!A2:C501", "'Bankstatus'!E2:H601"].concat(MAANDEN.map(function (m) { return "'" + m + "'!A12:C60"; }));
  return haal('/values:batchGet?valueRenderOption=UNFORMATTED_VALUE&' + r.map(function (x) { return 'ranges=' + encodeURIComponent(x); }).join('&')).then(function (j) {
    var w = j.valueRanges.map(function (x) { return x.values || []; }), st = {};
    w[1].forEach(function (x) { if (x[0]) st[x[0]] = x[1] === undefined ? '' : x[1]; });
    return { status: st, regels: w[2].map(function (x, i) { return { rij: i + 2, sleutel: String(x[0] || ''), kant: String(x[1] || ''), koppel: String(x[2] || '') }; }).filter(function (x) { return x.sleutel; }), merk: w[3], namen: w.slice(4).map(function (v) { var u = { inkomen: [], kosten: [] }; v.forEach(function (x, i) { var s = i <= 6 ? 'inkomen' : i >= 14 ? 'kosten' : ''; if (s && x[0] && u[s].indexOf(String(x[0])) < 0) u[s].push(String(x[0])); }); return u; }),
      tx: w[0].filter(function (x) { return x[0]; }).map(function (x) { return { id: String(x[0]), datum: String(x[1]), bedrag: Number(x[2]) || 0, naam: String(x[3] || ''), oms: String(x[4] || ''), bank: String(x[5] || ''), koppel: String(x[6] || ''), sleutel: String(x[7] || '') }; }).sort(function (a, b) { return a.datum < b.datum ? 1 : a.datum > b.datum ? -1 : 0; }) };
  });
}
function txMaand(x) { var b = regels.bankMaand_(x.datum, D.periode); return b.jaar === Number(D.jaar) ? b.m : -1; }
function periodeTekst(k, p) {
  if (p.dag === 1) return '';
  var v = p.telt === 'volgende' ? (k + 11) % 12 : k; function kort(x) { return MND[x].toLowerCase().slice(0, 3); }
  return p.dag + ' ' + kort(v) + ' t/m ' + (p.dag - 1) + ' ' + kort((v + 1) % 12);
}
function periodeKaart() {
  var t = periodeTekst(D.m, D.periode);
  return '<h2>Budgetmaand</h2><div class="vlak"><div class="regel"><button class="open vol" data-periode="1"><span class="n">' + MND[D.m] + ' loopt van ' + (t || 'de eerste tot de laatste dag') + '<small>Tik om dit te veranderen</small></span><span class="b">›</span></button></div></div>';
}
function periodeForm() {
  var p = D.periode, dagen = []; for (var i = 1; i <= 28; i++) dagen.push(String(i));
  formulier('Budgetmaand', kies('pd', 'Begint op dag', dagen, String(p.dag)) + '<label class="veld"><span>Telt mee voor</span><select id="pt"><option value="volgende"' + (p.telt === 'volgende' ? ' selected' : '') + '>De volgende maand</option><option value="dezelfde"' + (p.telt === 'dezelfde' ? ' selected' : '') + '>Dezelfde maand</option></select></label><p class="som" id="pv"></p>',
    function () { stuur('bewaarPeriode', [m, Number($('pd').value), $('pt').value, !!D.bank_], klaar, mis); });
  periodeVoorbeeld();
}
function periodeVoorbeeld() { var t = periodeTekst(0, { dag: Number($('pd').value), telt: $('pt').value }); $('pv').textContent = t ? 'Januari loopt dan van ' + t + '.' : 'Gewone kalendermaanden.'; $('pt').disabled = !t; }
document.addEventListener('click', function (e) { if (e.target.closest('[data-periode]') && D) { if (vers()) return; if (rij.length || D.m !== m) return stand('Even wachten, er wordt nog opgeslagen.'); periodeForm(); } });
document.addEventListener('change', function (e) { if (e.target.id === 'pd' || e.target.id === 'pt') periodeVoorbeeld(); });
function txNamen(x) { var k = txMaand(x); return D.bank_.namen[k < 0 ? D.m : k]; }
function txOpen(x) {
  if (x.koppel === 'negeer') return false; if (!x.koppel || x.koppel === 'los') return true;
  var p = x.koppel.indexOf(':'), s = x.koppel.slice(0, p); if (s === 'doel') return false;
  return txMaand(x) >= 0 && (txNamen(x)[s] || []).indexOf(x.koppel.slice(p + 1)) < 0;
}
function txMaandVan(s) { return txMaand({ datum: s }); }
function dagTekst(s) { var p = s.split('-'); return Number(p[2]) + ' ' + MND[p[1] - 1].toLowerCase().slice(0, 3) + (p[0] === String(D.jaar) || p[0] === String(D.jaar - 1) && txMaandVan(s) >= 0 ? '' : ' ' + p[0]); }
var gekozen = {}, openGroep = {};
function txRegel(x, vink) {
  var bij = x.koppel === 'negeer' ? 'Telt niet mee' : txOpen(x) ? '' : x.koppel.slice(x.koppel.indexOf(':') + 1), n = x.naam || x.oms || 'Onbekend';
  return '<div class="regel">' + (vink ? '<label><input type="checkbox" data-kies="' + esc(x.id) + '"' + (gekozen[x.id] ? ' checked' : '') + ' aria-label="' + esc(n) + ' kiezen"></label>' : '') +
    '<button class="open' + (vink ? '' : ' vol') + '" data-tx="' + esc(x.id) + '"><span class="n">' + esc(n) + '<small>' + dagTekst(x.datum) + (bij && vink ? ' · ' + esc(bij) : '') + '</small></span><span class="b"' + (x.bedrag > 0 ? ' style="color:var(--groen)"' : '') + '>' + (x.bedrag > 0 ? '+' : '') + eur(x.bedrag, 2) + '</span></button></div>';
}
function telTekst(n) { return n + (n === 1 ? ' betaling' : ' betalingen'); }
/* Alles wat bij dezelfde post hoort als een regel, open te klappen */
function txGroepen(l) {
  var g = {}, v = []; l.forEach(function (x) { if (!g[x.koppel]) { g[x.koppel] = []; v.push(x.koppel); } g[x.koppel].push(x); });
  return v.sort(function (a, b) { return a === 'negeer' ? 1 : b === 'negeer' ? -1 : Math.abs(som(g[b], 'bedrag')) - Math.abs(som(g[a], 'bedrag')); }).map(function (k) {
    var t = som(g[k], 'bedrag');
    return '<details class="groep" data-groep="' + esc(k) + '"' + (openGroep[k] ? ' open' : '') + '><summary><span class="n">' + esc(k === 'negeer' ? 'Telt niet mee' : (k.indexOf('doel:') === 0 ? 'Sparen: ' : '') + k.slice(k.indexOf(':') + 1)) + '<small>' + telTekst(g[k].length) + '</small></span><span class="b">' + (k === 'negeer' ? '' : (t > 0 ? '+' : '') + eur(t, 2)) + ' <i>›</i></span></summary>' + g[k].map(function (x) { return txRegel(x, false); }).join('') + '</details>';
  }).join('');
}
function kiesBalk() {
  var l = D && D.bank_ && tab === 'bank' ? D.bank_.tx.filter(function (x) { return gekozen[x.id]; }) : [], b = $('balk');
  b.hidden = !l.length; document.body.classList.toggle('metbalk', !!l.length); if (!l.length) return;
  b.innerHTML = '<div><span><b>' + telTekst(l.length) + '</b><small>' + eur(som(l, 'bedrag'), 2) + '</small></span><button class="tekst" data-samen="wis">Wissen</button><button class="knop vol" data-samen="ja">' + (l.length > 1 ? 'Samenvoegen' : 'Indelen') + '</button></div>';
}
/* Tot nu toe via de bank bij een post, voor het maandscherm */
function viaBank(soort, naam) {
  if (!D.bank_) return ''; var k = soort + ':' + naam, l = D.bank_.tx.filter(function (x) { return x.koppel === k && txMaand(x) === D.m; });
  return l.length ? telTekst(l.length) + ', ' + eur(Math.abs(som(l, 'bedrag')), 2) : '';
}
function bankKaart() {
  if (!D.bank_) return '';
  var n = D.bank_.tx.filter(txOpen).length;
  return n ? '<button class="vlak bankmelding" data-tab="bank"><b>' + n + (n === 1 ? ' betaling' : ' betalingen') + ' indelen</b><span>Bekijken ›</span></button>' : '';
}
function bank() {
  var b = D.bank_, s = b.status, open = b.tx.filter(txOpen), rest = b.tx.filter(function (x) { return !txOpen(x); }), h = '';
  var tot = String(s['Toestemming tot'] || ''), dagen = tot ? Math.ceil((new Date(tot) - new Date()) / 864e5) : 99;
  h += '<h2>Bank</h2><div class="vlak">' + (s.Melding ? '<div class="punt let">' + esc(s.Melding) + '</div>' : '') +
    (dagen <= 14 ? '<div class="punt let">' + (dagen > 0 ? 'Je toestemming verloopt over ' + dagen + (dagen === 1 ? ' dag' : ' dagen') : 'Je toestemming is verlopen') + '. Koppel je bank opnieuw via het bankscript.</div>' : '') +
    '<div class="punt">' + esc(s.Banken || 'Nog geen bank gekoppeld') + (s.Laatste ? '<br><small style="color:var(--zacht)">Laatst opgehaald: ' + esc(s.Laatste) + '</small>' : '') + '</div></div>';
  function hier(x) { return txMaand(x) === D.m; } function elders(x) { return !hier(x); }
  function lijst(l) { return l.map(function (x) { return txRegel(x, true); }).join(''); }
  var nu = open.filter(hier), ander = open.filter(elders), klaarHier = rest.filter(hier), mnd = MND[D.m].toLowerCase();
  h += '<h2>Nog indelen in ' + mnd + (nu.length ? ' (' + nu.length + ')' : '') + '</h2>' + (nu.length > 1 ? '<p class="uitleg">Vink meerdere betalingen aan om ze samen te voegen tot één post.</p>' : '') + '<div class="vlak">' + (lijst(nu) || '<p class="leeg">Alles in ' + mnd + ' is ingedeeld.</p>') + '</div>';
  if (klaarHier.length) h += '<h2>Ingedeeld in ' + mnd + '</h2><div class="vlak">' + txGroepen(klaarHier) + '</div>';
  if (ander.length) h += '<h2>Andere maanden (' + ander.length + ')</h2><div class="vlak">' + lijst(ander.slice(0, 150)) + '</div>';
  return h + regelLijst();
}
function txRaad(x) {
  if (x.koppel && !txOpen(x)) return x.koppel;
  var s = x.bedrag < 0 ? 'kosten' : 'inkomen', t = ' ' + (x.naam + ' ' + x.oms).toLowerCase() + ' ', l = txNamen(x)[s];
  var g = l.filter(function (n) { return n.length > 2 && t.indexOf(n.toLowerCase()) >= 0; }).sort(function (a, b) { return b.length - a.length; })[0];
  if (!g && s === 'kosten' && /albert heijn|jumbo|lidl|aldi|dirk|plus super|picnic|hoogvliet|ekoplaza/.test(t)) g = l.filter(function (n) { return /eten|boodschap/i.test(n); })[0];
  return g ? s + ':' + g : '';
}
function txForm(id) {
  var x = D.bank_.tx.filter(function (y) { return y.id === id; })[0]; if (!x) return;
  return txKeuze([x]);
}
function txKeuze(l) {
  var x = l[0], veel = l.length > 1, t = som(l, 'bedrag'), namen = l.map(function (y) { return y.naam; }).filter(function (y, i, a) { return a.indexOf(y) === i; });
  onthoudTx = null;
  if (veel) x = Object.assign({}, x, { bedrag: t, koppel: '', datum: (l.filter(function (y) { return txMaand(y) >= 0; })[0] || x).datum, naam: namen.length === 1 ? namen[0] : '', oms: namen.join(' ') });
  var N = txNamen(x), raad = txRaad(x), k = txMaand(x), uit = x.bedrag < 0;
  function groep(t, s) { return N[s].length ? '<optgroup label="' + t + '">' + N[s].map(function (n) { var v = s + ':' + n; return '<option value="' + esc(v) + '"' + (v === raad ? ' selected' : '') + '>' + esc(n) + '</option>'; }).join('') + '</optgroup>' : ''; }
  var opties = '<option value="">Kies…</option>' + (uit ? groep('Kosten', 'kosten') + groep('Inkomsten', 'inkomen') : groep('Inkomsten', 'inkomen') + groep('Kosten (terugbetaling)', 'kosten')) +
    '<optgroup label="Sparen">' + D.doelen.map(function (y) { return y.naam; }).filter(function (n) { return n && n !== 'Algemeen'; }).concat('Algemeen').map(function (n) { var v = 'doel:' + n; return '<option value="' + esc(v) + '"' + (v === raad ? ' selected' : '') + '>' + (n === 'Algemeen' ? 'Sparen zonder doel' : esc(n)) + '</option>'; }).join('') + '</optgroup><optgroup label="Anders">' + (!veel && x.koppel && x.koppel !== 'los' ? '<option value="los">Nog niet indelen (loshalen)</option>' : '') + (k >= 0 ? '<option value="nieuw">' + (uit ? 'Nieuwe kostenpost…' : 'Nieuwe inkomstenpost…') + '</option>' : '') + '<option value="negeer"' + (raad === 'negeer' ? ' selected' : '') + '>Telt niet mee (eigen rekening)</option></optgroup>';
  formulier(veel ? l.length + ' betalingen samenvoegen' : esc(x.naam || 'Betaling'), (veel ? '<p class="som">Samen ' + eur(t, 2) + '<br><small style="font-weight:400">' + esc(namen.slice(0, 5).join(', ') + (namen.length > 5 ? ' en ' + (namen.length - 5) + ' andere' : '')) + '</small></p>' : '<p class="som">' + eur(x.bedrag, 2) + ' op ' + dagTekst(x.datum) + (x.oms && x.oms !== x.naam ? '<br><small style="font-weight:400">' + esc(x.oms.slice(0, 140)) + '</small>' : '') + '</p>') +
    (k < 0 ? '<p class="leeg" style="padding:0 0 14px">Deze valt buiten ' + esc(D.jaar) + ' en telt niet mee. Je keuze wordt wel onthouden voor de volgende keer.</p>' : '') +
    '<label class="veld"><span>Hoort bij</span><select id="tk">' + opties + '</select></label><div id="tn" hidden>' + veld('tnaam', 'Naam', x.naam.slice(0, 40), '', 'tekst') + (uit ? kies('tcat', 'Categorie', [''].concat(D.catLijst), '') : '') + '</div>' +
    (!x.sleutel ? '' : !veel ? onthoudVeld(x) : aan('to', 'Voortaan automatisch', veel ? 'Deze namen gaan dan altijd naar deze post, ook wat nog niet is ingedeeld. Zonder vinkje geldt het alleen voor wat je nu hebt gekozen.' : 'Geldt ook voor andere betalingen met deze naam die nog niet zijn ingedeeld.', false)),
    function () {
      var v = $('tk').value; if (!v) throw 'Kies waar dit bij hoort.';
      stuur('bankToewijzen', [m, l.map(function (y) { return y.id; }), v === 'nieuw' ? '' : v, v === 'los' ? false : veel ? !!($('to') && $('to').checked) : onthoudKeuze(), v === 'nieuw' ? { naam: $('tnaam').value, soort: uit ? 'kosten' : 'inkomen', cat: uit ? $('tcat').value : '' } : null], function () { gekozen = {}; klaar(); kiesBalk(); bankZelf(); }, mis);
    });
  onthoudRaad();
}
document.addEventListener('click', function (e) { var b = e.target.closest('[data-tx]'); if (!b || !D) return; if (vers()) return; if (rij.length || D.m !== m) return stand('Even wachten, er wordt nog opgeslagen.'); txForm(b.dataset.tx); });
document.addEventListener('change', function (e) { if (e.target.id === 'tk') { $('tn').hidden = e.target.value !== 'nieuw'; onthoudRaad(); } if (e.target.id === 'th') { e.target.dataset.zelf = 1; $('tw').hidden = e.target.value !== 'tekst'; } });
document.addEventListener('change', function (e) { var i = e.target.dataset.kies; if (!i) return; if (e.target.checked) gekozen[i] = 1; else delete gekozen[i]; kiesBalk(); });
document.addEventListener('toggle', function (e) { var g = e.target.dataset && e.target.dataset.groep; if (g) { if (e.target.open) openGroep[g] = 1; else delete openGroep[g]; } }, true);
document.addEventListener('click', function (e) {
  var b = e.target.closest('[data-samen]'); if (!b || !D || !D.bank_) return;
  if (b.dataset.samen === 'wis') { gekozen = {}; teken(); return; }
  if (vers()) return; if (rij.length || D.m !== m) return stand('Even wachten, er wordt nog opgeslagen.');
  var l = D.bank_.tx.filter(function (x) { return gekozen[x.id]; }); if (l.length) txKeuze(l);
});
/* ---- wat onthouden we van deze betaling? ---- */
var onthoudTx = null;
function zelfdeNaam(x) { return D.bank_.tx.filter(function (y) { return y.id !== x.id && y.sleutel === x.sleutel && (y.bedrag < 0) === (x.bedrag < 0); }); }
/* Een woord dat alleen bij deze soort betaling staat, zoals 'premie' of 'betalingsregeling' */
function eigenWoord(x) {
  var ander = zelfdeNaam(x).filter(function (y) { return Math.abs(y.bedrag - x.bedrag) > Math.abs(x.bedrag) * .05; }).map(function (y) { return y.oms.toLowerCase(); }).join(' ');
  if (!ander) return '';
  return (x.oms.toLowerCase().match(/[a-z\u00c0-\u024f]{5,}/g) || []).filter(function (w) { return ander.indexOf(w) < 0 && MND.join(' ').toLowerCase().indexOf(w) < 0 && x.sleutel.indexOf(w) < 0; }).sort(function (a, b) { return b.length - a.length; })[0] || '';
}
function onthoudVeld(x) {
  onthoudTx = x; var w = eigenWoord(x);
  return '<label class="veld"><span>Voortaan automatisch</span><select id="th"><option value="">Nee, alleen deze betaling</option><option value="naam"' + (x.koppel ? '' : ' selected') + '>Ja, alles met deze naam</option><option value="bedrag">Ja, alleen rond ' + eur(Math.abs(x.bedrag), 2) + '</option><option value="tekst">Ja, alleen met deze tekst in de omschrijving</option></select><small>Betaal je hier verschillende dingen? Kies dan op bedrag of op tekst.</small></label><div id="tw" hidden>' + veld('twoord', 'Tekst in de omschrijving', w, 'Bijvoorbeeld premie of betalingsregeling', 'tekst') + '</div>';
}
/* Hoort een andere betaling met deze naam al ergens anders bij? Stel dan de specifieke keuze voor. */
function onthoudRaad() {
  var t = $('th'); if (!t || t.dataset.zelf || !onthoudTx || onthoudTx.koppel) return; var v = $('tk').value, x = onthoudTx;
  var botst = v && v !== 'negeer' && v !== 'los' && (zelfdeNaam(x).some(function (y) { return y.koppel && y.koppel !== 'los' && y.koppel !== 'negeer' && y.koppel !== v; }) || D.bank_.regels.some(function (r) { var d = regels.bankDeel_(r); return d.basis === x.sleutel && r.koppel !== v; }));
  if (botst) t.value = eigenWoord(x) ? 'tekst' : 'bedrag'; else t.value = 'naam';
  $('tw').hidden = t.value !== 'tekst';
}
function onthoudKeuze() {
  var t = $('th'); if (!t || !t.value) return false; if (t.value === 'naam') return 'naam'; if (t.value === 'bedrag') return { bedrag: true };
  var w = $('twoord').value.trim(); if (w.length < 3) throw 'Vul een stukje tekst uit de omschrijving in.'; return { tekst: w };
}
/* Specifieke regels past de app zelf toe zodra er nieuwe betalingen zijn */
var geprobeerd = {};
function bankZelf() {
  if (!D || !D.bank_ || bezig || rij.length || D.m !== m || $('dlg').open) return;
  var l = D.bank_.tx.filter(function (x) { return !x.koppel && !geprobeerd[x.id] && regels.bankPast_(x, D.bank_.regels); });
  /* Spaargeld dat het script heeft ingedeeld maar nog niet is bijgeteld */
  var som2 = {}, stil; D.bank_.tx.forEach(function (x) { if (x.koppel.indexOf('doel:') === 0 && txMaand(x) >= 0) som2[x.koppel.slice(5)] = (som2[x.koppel.slice(5)] || 0) - x.bedrag; });
  D.bank_.merk.forEach(function (r) { if (r[0] === 0 && r[1] === 'doel') som2[r[2]] = (som2[r[2]] || 0) - (Number(r[3]) || 0); });
  stil = Object.keys(som2).filter(function (n) { return Math.abs(som2[n]) > .004; }).map(function (n) { return n + som2[n].toFixed(2); }).join('|');
  if (!l.length && (!stil || geprobeerd['s' + stil])) return; geprobeerd['s' + stil] = 1; l.forEach(function (x) { geprobeerd[x.id] = 1; });
  setTimeout(function () { stuur('bankToepassen', [m], null, function () {}, true); }, 0);
}
function regelLijst() {
  var l = D.bank_.regels; if (!l.length) return '';
  return '<h2>Automatisch indelen</h2><div class="vlak"><details class="groep" data-groep="_regels"' + (openGroep._regels ? ' open' : '') + '><summary><span class="n">' + l.length + (l.length === 1 ? ' regel' : ' regels') + '<small>Bekijken of verwijderen</small></span><span class="b"><i>›</i></span></summary>' + l.map(function (r) {
    var d = regels.bankDeel_(r), w = d.soort === 'bedrag' ? 'rond ' + eur(d.waarde, 2) : d.soort === 'tekst' ? 'met "' + d.waarde + '"' : / #\*$/.test(r.sleutel) ? 'al het andere' : 'alles met deze naam';
    return '<div class="regel"><span class="open vol"><span class="n">' + esc(d.basis) + '<small>' + esc(w) + ' → ' + esc(r.koppel === 'negeer' ? 'telt niet mee' : r.koppel.slice(r.koppel.indexOf(':') + 1)) + '</small></span><button class="tekst" style="color:var(--rood)" data-regelweg="' + r.rij + '" data-sl="' + esc(r.sleutel) + '">Weg</button></span></div>';
  }).join('') + '</details></div>';
}
document.addEventListener('click', function (e) {
  var b = e.target.closest('[data-regelweg]'); if (!b) return;
  if (!b.dataset.zeker) { b.dataset.zeker = 1; b.textContent = 'Zeker weten?'; return; }
  if (rij.length || D.m !== m) return stand('Even wachten, er wordt nog opgeslagen.'); stuur('bankRegelWeg', [m, Number(b.dataset.regelweg), b.dataset.sl]);
});
/* ---- instellingen en inloggen ---- */
var inst = { client: '', sheet: '', mail: '' };
try { inst = Object.assign(inst, JSON.parse(localStorage.getItem('budget.inst') || '{}')); } catch (e) {}
function bewaarInst() { localStorage.setItem('budget.inst', JSON.stringify(inst)); }
var ADRES = location.origin + location.pathname.replace(/index\.html$/, '');
var SCOPES = 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/userinfo.email';
var inlog = {
  lees: function () { try { return JSON.parse(localStorage.getItem('budget.inlog') || 'null'); } catch (e) { return null; } },
  token: function () { var x = this.lees(); return x ? x.t : ''; },
  over: function () { var x = this.lees(); return x ? x.tot - Date.now() : 0; },
  wis: function () { localStorage.removeItem('budget.inlog'); },
  ga: function (stil) {
    var s = Array.from(crypto.getRandomValues(new Uint8Array(16)), function (b) { return b.toString(16).padStart(2, '0'); }).join('');
    localStorage.setItem('budget.state', s);
    sessionStorage.setItem('budget.plek', JSON.stringify({ tab: tab, m: m, s: D ? inst.sheet : '' }));
    var p = { client_id: inst.client, redirect_uri: ADRES, response_type: 'token', scope: SCOPES, state: s };
    if (stil) p.prompt = 'none';
    if (inst.mail) p.login_hint = inst.mail;
    location.assign('https://accounts.google.com/o/oauth2/v2/auth?' + new URLSearchParams(p));
  },
  /* Komt de pagina net terug van Google? Dan staat het antwoord achter het hekje. */
  terug: function () {
    var h = new URLSearchParams(location.hash.slice(1));
    if (!h.has('access_token') && !h.has('error')) return null;
    history.replaceState(null, '', ADRES);
    var s = localStorage.getItem('budget.state'); localStorage.removeItem('budget.state');
    if (!s || h.get('state') !== s) return { fout: 'Het inloggen is niet goed afgerond. Probeer het opnieuw.' };
    if (h.has('error')) return { fout: /required|interaction/.test(h.get('error')) ? '' : h.get('error') === 'access_denied' ? 'Je hebt geen toestemming gegeven.' : 'Google gaf een fout: ' + h.get('error') };
    if ((h.get('scope') || '').indexOf('auth/spreadsheets') < 0) return { fout: 'De app mag nog niet bij je spreadsheets. Log opnieuw in en zet het vinkje bij Google Spreadsheets aan.' };
    localStorage.setItem('budget.inlog', JSON.stringify({ t: h.get('access_token'), tot: Date.now() + (Number(h.get('expires_in')) || 3600) * 1000 }));
    return { goed: true };
  }
};
function scherm(kop, html) { document.body.classList.add('buiten'); $('kop').innerHTML = '<div class="groot"><b style="font-size:30px">' + kop + '</b></div>'; $('uit').innerHTML = html; }
function inloggen(fout) {
  scherm('Budget', '<div class="vlak kaart" style="margin-top:20px"><p style="font-size:16px;color:var(--ink);margin:0 0 16px">' + (fout ? esc(fout) : 'Log in met het Google-account waar je spreadsheet in staat.') + '</p><button class="knop vol" style="width:100%" data-start="login">Inloggen met Google</button></div><p class="leeg"><button class="tekst" data-start="inst">Instellingen</button></p>');
}
function instellen(fout) {
  scherm('Budget instellen', '<form id="instform" class="vlak" style="margin-top:20px" novalidate><div class="veld"><span>Adres van deze app</span><div class="adres"><code>' + esc(ADRES) + '</code><button type="button" class="knop" data-start="adres">Kopiëren</button></div><small>Plak dit in Google Cloud bij Authorized redirect URIs.</small></div>' +
    veld('ic', 'Client-ID', inst.client, 'Eindigt op .apps.googleusercontent.com', 'tekst').replace('maxlength="60"', '') + veld('is', 'Link van je spreadsheet', inst.sheet ? 'https://docs.google.com/spreadsheets/d/' + inst.sheet + '/edit' : '', '', 'tekst').replace('maxlength="60"', '') +
    '<div class="fout" id="instfout" role="alert">' + esc(fout || '') + '</div><button class="knop vol" style="width:100%">Opslaan en inloggen</button></form>' +
    (inst.client && inst.sheet ? '<p class="leeg"><button class="tekst" data-start="deel">Link voor je telefoon kopiëren</button><br>Daarmee zijn deze velden op je telefoon al ingevuld. Er staan geen bedragen of wachtwoorden in.</p>' : ''));
}
function kopieer(t) { navigator.clipboard.writeText(t).then(function () { stand('Gekopieerd'); }, function () { prompt('Kopieer dit:', t); }); }
function koppelLink() { return ADRES + '#koppel=' + encodeURIComponent(inst.client + '|' + inst.sheet); }
function sheetId(s) { var x = /\/d\/([\w-]{20,})/.exec(s) || /^([\w-]{20,})$/.exec(s.trim()); return x ? x[1] : ''; }

document.addEventListener('submit', function (e) {
  if (e.target.id !== 'instform') return;
  e.preventDefault(); e.stopImmediatePropagation();
  var c = $('ic').value.trim(), s = sheetId($('is').value);
  if (!/^[\w-]+\.apps\.googleusercontent\.com$/.test(c)) { $('instfout').textContent = 'Dit is geen geldig client-ID. Het eindigt op .apps.googleusercontent.com'; return; }
  if (!s) { $('instfout').textContent = 'Plak de hele link van je spreadsheet.'; return; }
  if (c !== inst.client) { inst.mail = ''; inlog.wis(); }
  inst.client = c; inst.sheet = s; bewaarInst();
  if (inlog.over() > 60000) start(); else inlog.ga(false);
}, true);
document.addEventListener('click', function (e) {
  var b = e.target.closest('[data-start]'); if (!b) return;
  var d = b.dataset.start;
  if (d === 'login') inlog.ga(false); else if (d === 'inst') instellen();
  else if (d === 'adres') kopieer(ADRES); else if (d === 'deel') kopieer(koppelLink());
  else if (d === 'uit') { inlog.wis(); inst.mail = ''; bewaarInst(); D = null; inloggen('Je bent uitgelogd.'); }
});
/* Bijna verlopen? Log stil opnieuw in voordat je iets gaat invullen. */
function vers() {
  if (document.body.classList.contains('buiten') || inlog.over() > 300000 || bezig || rij.length || $('dlg').open || !navigator.onLine) return false;
  inlog.ga(true); return true;
}
document.addEventListener('visibilitychange', function () { if (!document.hidden && !vers() && D && !rij.length && !bezig && !$('dlg').open) stuur('laden', [m], null, null, true); });

function start() {
  document.body.classList.remove('buiten');
  try { var p = JSON.parse(sessionStorage.getItem('budget.plek') || 'null'); if (p) { if (p.s) inst.sheet = p.s; tab = NAAM[p.tab] ? p.tab : tab; m = p.m; if (m >= 0) $('kies').value = m; } } catch (e) {}
  sessionStorage.removeItem('budget.plek');
  $('uit').innerHTML = '<p class="leeg">Je budget wordt geladen…</p>'; $('kop').innerHTML = '';
  teken(); stuur('laden', [m]);
  if (!inst.mail) fetch('https://www.googleapis.com/oauth2/v3/userinfo', { headers: { Authorization: 'Bearer ' + inlog.token() } }).then(function (r) { return r.json(); }).then(function (j) { if (j.email) { inst.mail = j.email; bewaarInst(); } }).catch(function () {});
}
(function () {
  if ('serviceWorker' in navigator) {
    var had = !!navigator.serviceWorker.controller;
    navigator.serviceWorker.addEventListener('controllerchange', function () {
      /* Nieuwe versie binnen: herladen, maar niet midden in iets */
      if (had && !bezig && !rij.length && !$('dlg').open && !$('instform')) location.reload(); had = true;
    });
    navigator.serviceWorker.register('sw.js', { updateViaCache: 'none' }).then(function (r) { document.addEventListener('visibilitychange', function () { if (!document.hidden) r.update().catch(function () {}); }); }).catch(function () {});
  }
  var k = /^#koppel=(.+)$/.exec(location.hash);
  if (k) {
    history.replaceState(null, '', ADRES);
    var x = decodeURIComponent(k[1]).split('|');
    if (/^[\w-]+\.apps\.googleusercontent\.com$/.test(x[0]) && sheetId(x[1] || '')) { if (!inst.client) { inst.client = x[0]; inst.sheet = x[1]; bewaarInst(); return inloggen(); } }
  }
  var t = inlog.terug();
  if (!inst.client || !inst.sheet) return instellen(t && t.fout);
  if (t && !t.goed) return inloggen(t.fout);
  if (inlog.over() > 300000) return start();
  if (!navigator.onLine) return inloggen('Je hebt geen internet. Probeer het zo opnieuw.');
  if (inst.mail) return inlog.ga(true);
  inloggen();
})();
