/** @OnlyCurrentDoc */
const NOKKEL = '__NOKKEL__';
// Egen kode for kalenderen. Uten den kommer verken avtaler eller navn med i svaret
const KODE = '__KODE__';
const SONE = 'Europe/Oslo';
const ARK = {
  varer: ['Varer', ['Id', 'Vare', 'Avdeling', 'Mengde', 'Status', 'Grunnvare', 'Sverige', 'På lista', 'I kurven', 'Antall', 'Enhet', 'Varsle ved']],
  dager: ['Middager', ['Dato', 'Middag', 'Notat']],
  retter: ['Retter', ['Id', 'Rett', 'Ingredienser', 'Notat']],
  gjoremal: ['Gjøremål', ['Id', 'Oppgave', 'Hvem', 'Frist', 'Ferdig', 'Notat']],
  koder: ['Strekkoder', ['Kode', 'Vare', 'Produkt']],
  matvarer: ['Matvarer', ['Vare', 'Avdeling']],
  kalender: ['Kalender', ['Id', 'Hva', 'Hvem', 'Datoer', 'Fra', 'Til', 'Sted', 'Gjentas', 'Unntak']],
  personer: ['Personer', ['Id', 'Navn', 'Farge', 'Voksen', 'Kode']],
  lenker: ['Kalenderlenker', ['Navn', 'Lenke', 'Hvem']]
};
const ST = ['Tomt', 'Lite', 'Har'];
const ja = b => b ? 'Ja' : '', er = t => /^(ja|x|true|sant)$/i.test(t.trim());
const tall = t => { const n = parseFloat(String(t).replace(',', '.')); return isFinite(n) && n >= 0 ? n : null; };
const skrivTall = n => n == null || n === '' ? '' : String(n).replace('.', ',');
// «Varsle ved» kan være Aldri (-1): varen havner aldri på handlelista av seg selv
const grense = t => /^\s*aldri\s*$/i.test(t) ? -1 : tall(t);
// Telles varen, bestemmer antallet statusen
const status = (a, min, st) => a == null ? ST.indexOf(st) : a <= 0 ? 0 : a <= (min == null ? 1 : min) ? 1 : 2;
const TIL = {
  varer: (i, v) => [i, v.n, v.c, v.q, ST[v.s] || '', ja(v.lager), ja(v.sv), ja(v.list), ja(v.done), skrivTall(v.a), v.e, v.mi < 0 ? 'Aldri' : skrivTall(v.mi)],
  dager: (i, v) => [i, v.m, v.d],
  retter: (i, v) => [i, v.n, (v.v || []).join(', '), v.b],
  gjoremal: (i, v) => [i, v.n, v.hvem, v.frist, ja(v.done), v.b],
  koder: (i, v) => [i, v.n, v.p],
  kalender: (i, v) => [i, v.n, (v.h || []).join(', '), (v.d || []).join(', '), v.f, v.t, v.s, v.g ? 'Ukentlig' : '', (v.x || []).join(', ')],
  personer: (i, v) => [i, v.n, v.f, ja(v.v)]
};
const del = t => t.split(',').map(x => x.trim()).filter(String);
const FRA = {
  varer: r => ({ n: r[1], c: r[2] || 'Annet', q: r[3], s: status(tall(r[9]), grense(r[11]), r[4]), a: tall(r[9]), e: r[10], mi: grense(r[11]), lager: er(r[5]), sv: er(r[6]), list: er(r[7]), done: er(r[8]) }),
  dager: r => ({ m: r[1], d: r[2] }),
  retter: r => ({ n: r[1], v: r[2].split(',').map(x => x.trim()).filter(String), b: r[3] }),
  gjoremal: r => ({ n: r[1], hvem: r[2], frist: r[3], done: er(r[4]), b: r[5] }),
  koder: r => ({ n: r[1], p: r[2] }),
  kalender: r => ({ n: r[1], h: del(r[2]), d: del(r[3]), f: r[4], t: r[5], s: r[6], g: /^ukentlig$/i.test(r[7].trim()), x: del(r[8]) }),
  personer: r => ({ n: r[1], f: r[2], v: er(r[3]) })
};
const slug = s => s.trim().toLowerCase().replace(/æ/g, 'ae').replace(/ø/g, 'o').replace(/å/g, 'a').normalize('NFD').replace(/[^a-z0-9]+/g, '-').replace(/^-|-$/g, '');

function ark(k) {
  const b = SpreadsheetApp.getActiveSpreadsheet(), [navn, kol] = ARK[k];
  let a = b.getSheetByName(navn);
  if (!a) {
    a = b.insertSheet(navn);
    a.getRange(1, 1, a.getMaxRows(), kol.length).setNumberFormat('@');
    a.getRange(1, 1, 1, kol.length).setValues([kol]).setFontWeight('bold').setBackground('#a3123a').setFontColor('#ffffff');
    a.setFrozenRows(1);
  }
  return a;
}
function les(k) {
  const a = ark(k), n = a.getLastRow() - 1, o = {};
  if (n < 1) return o;
  a.getRange(2, 1, n, ARK[k][1].length).getDisplayValues().forEach(r => {
    const id = r[0] || (k === 'dager' ? '' : slug(r[1]));
    if (id && (k === 'dager' || r[1])) o[id] = FRA[k](r);
  });
  return o;
}
function skriv(k, o) {
  const a = ark(k), w = ARK[k][1].length;
  const rader = Object.keys(o).sort().map(i => TIL[k](i, o[i]).map(x => { x = String(x == null ? '' : x).slice(0, 2000); return /^[=+'-]/.test(x) ? "'" + x : x; }));
  const gammel = a.getLastRow() - 1;
  if (rader.length) a.getRange(2, 1, rader.length, w).setNumberFormat('@').setValues(rader);
  if (gammel > rader.length) a.getRange(2 + rader.length, 1, gammel - rader.length, w).clearContent();
}
// Barnelenke: koden står i kolonnen Kode i arket Personer («barn-…»). Den gir bare lesing av Uka
// og avkrysning av egne gjøremål, samt antall i lageret og nye varer på handlelista. Slettes koden i arket, slutter lenken å virke.
function barnFor(kode) {
  if (!/^barn-[a-z0-9]{12,40}$/.test(String(kode))) return '';
  const a = ark('personer'), n = a.getLastRow() - 1;
  const r = n < 1 ? null : a.getRange(2, 1, n, 5).getDisplayValues().find(x => x[4].trim() === kode);
  return r ? r[1].trim() : '';
}
function brukBarn(ops, navn) {
  const alle = les('gjoremal'), sin = v => { const h = v.hvem.toLowerCase().split(/[^a-zæøåäöüé]+/); return h.indexOf(navn.toLowerCase()) >= 0 || h.indexOf('alle') >= 0; };
  const varer = les('varer'), har = (o, i) => Object.prototype.hasOwnProperty.call(o, i), tekst = (t, n) => String(t == null ? '' : t).slice(0, n);
  let endret = false, endretV = false;
  // Barn kan rette antall og sette på eller ta av handlelista. Ikke slette, gi nytt navn eller endre oppsettet
  ops.slice(0, 50).forEach(x => {
    const p = String(x.p).split('/'), id = p[1], d = Object(x.d);
    if (p[0] !== 'varer' || !/^[a-z0-9-]{1,80}$/.test(id || '')) return;
    if (x.op === 'set' && !har(varer, id) && String(d.n || '').trim() && d.list === true) {
      varer[id] = { n: tekst(d.n, 80).trim(), c: tekst(d.c, 40) || 'Annet', q: tekst(d.q, 40), s: -1, a: null, e: '', mi: null, lager: false, sv: false, list: true, done: false };
      endretV = true;
    } else if ((x.op === 'update' || x.op === 'set') && har(varer, id)) {
      const v = varer[id];
      if (typeof d.a === 'number' && d.a >= 0 && d.a < 10000 && v.a != null) { v.a = d.a; endretV = true; }
      if ([0, 1, 2].indexOf(d.s) >= 0) { v.s = d.s; endretV = true; }
      if (typeof d.list === 'boolean') { v.list = d.list; if (d.list) v.done = false; endretV = true; }
      if (d.list === true && d.q) v.q = tekst(d.q, 40);
    }
  });
  if (endretV) skriv('varer', varer);
  ops.slice(0, 50).forEach(x => {
    const p = String(x.p).split('/'), v = p[0] === 'gjoremal' && Object.prototype.hasOwnProperty.call(alle, p[1]) ? alle[p[1]] : null, d = Object(x.d);
    if (!v || x.op !== 'update' || !sin(v)) return;
    if (typeof d.done === 'boolean') { v.done = d.done; endret = true; }
    if (/^\d{4}-\d\d-\d\d, hve/.test(v.frist) && /^\d{4}-\d\d-\d\d, hve[a-zå0-9. ]{1,14}$/.test(d.frist || '')) { v.frist = d.frist; endret = true; }
  });
  if (endret) skriv('gjoremal', alle);
  const egne = {}; Object.keys(alle).forEach(i => { if (sin(alle[i])) egne[i] = alle[i]; });
  const kal = les('kalender'); Object.keys(kal).forEach(i => { if (/^svart-/.test(i)) delete kal[i]; });
  return { varer, dager: les('dager'), gjoremal: egne, kalender: kal, personer: les('personer') };
}
function bruk(ops, kal) {
  const data = { varer: les('varer'), dager: les('dager'), retter: les('retter'), gjoremal: les('gjoremal'), koder: les('koder') }, endret = {};
  if (kal) { data.kalender = les('kalender'); data.personer = les('personer'); }
  ops.slice(0, 200).forEach(x => {
    const [k, id] = String(x.p).split('/');
    if (!data[k] || k === 'personer' || !/^[a-z0-9-]{1,120}$/.test(id || '')) return;
    if (x.op === 'delete') delete data[k][id];
    else if (x.op === 'set') data[k][id] = Object(x.d);
    else if (data[k][id] || k === 'dager') data[k][id] = Object.assign({}, data[k][id], x.d);
    else return;
    endret[k] = true;
  });
  Object.keys(endret).forEach(k => skriv(k, data[k]));
  return data;
}
/** Oppslagslista som gir forslag i appen. Rediger den fritt i arket. */
function matvarer() {
  const a = ark('matvarer'), n = a.getLastRow() - 1;
  return n < 1 ? [] : a.getRange(2, 1, n, 2).getDisplayValues().filter(r => r[0].trim()).map(r => [r[0].trim(), r[1].trim() || 'Annet']);
}
/** Henter kalenderne i arket Kalenderlenker (iCal). Hvem: et navn, eller regler som «U13=Per, U10=Kari». */
function eksterne() {
  const a = ark('lenker'), n = a.getLastRow() - 1, ut = { ev: [], feil: [] };
  if (n < 1) return ut;
  const bufre = CacheService.getScriptCache();
  a.getRange(2, 1, n, 3).getDisplayValues().forEach((r, nr) => {
    const url = r[1].trim().replace(/^webcal:/i, 'https:');
    if (!/^https:\/\//.test(url)) return;
    const k = 'ics' + nr + '-' + url.length + '-' + url.slice(-24).replace(/\W/g, '');
    let ev = null;
    try { ev = JSON.parse(bufre.get(k)); } catch (f) {}
    if (!ev) {
      try {
        const sv = UrlFetchApp.fetch(url, { muteHttpExceptions: true });
        if (sv.getResponseCode() !== 200) throw Error('status');
        ev = tolkIcs(sv.getContentText());
        try { bufre.put(k, JSON.stringify(ev), 540); } catch (f) {}
      } catch (f) { ut.feil.push(r[0] || 'Kalender ' + (nr + 1)); return; }
    }
    const regler = del(r[2]).map(x => x.split('=').map(y => y.trim()));
    ev.forEach(e => {
      const t = (e.n + ' ' + e.s + ' ' + e.b).toLowerCase(), h = [];
      regler.forEach(g => { if (g.length === 1) h.push(g[0]); else if (t.indexOf(g[0].toLowerCase()) >= 0) h.push(g[1]); });
      ut.ev.push({ n: e.n, s: e.s, d: e.d, f: e.f, t: e.t, h, k: r[0] });
    });
  });
  return ut;
}
function tolkIcs(tekst) {
  const linjer = tekst.replace(/\r/g, '').replace(/\n[ \t]/g, '').split('\n'), alle = [];
  let e = null, dyp = 0;
  linjer.forEach(l => {
    if (l === 'BEGIN:VEVENT') { e = { x: [] }; dyp = 0; return; }
    if (!e) return;
    if (/^BEGIN:/.test(l)) { dyp++; return; }
    if (l === 'END:VEVENT') { alle.push(e); e = null; return; }
    if (/^END:/.test(l)) { dyp--; return; }
    if (dyp) return;
    const i = l.search(/:(?=(?:[^"]*"[^"]*")*[^"]*$)/), h = l.slice(0, i), v = l.slice(i + 1), navn = h.split(';')[0];
    if (navn === 'DTSTART') e.fra = icsTid(v); else if (navn === 'DTEND') e.til = icsTid(v);
    else if (navn === 'EXDATE') v.split(',').forEach(x => e.x.push(icsTid(x).d));
    else if (navn === 'RECURRENCE-ID') e.rid = icsTid(v).d;
    else if (navn === 'UID') e.uid = v; else if (navn === 'RRULE') e.rr = v; else if (navn === 'STATUS') e.st = v;
    else if (navn === 'SUMMARY') e.n = ren(v); else if (navn === 'LOCATION') e.s = ren(v); else if (navn === 'DESCRIPTION') e.b = ren(v).slice(0, 300);
  });
  const naa = new Date(), fra = pluss(dagT(naa), -7), til = pluss(dagT(naa), 150), ut = [];
  alle.forEach(m => { if (m.rid) alle.forEach(x => { if (x.uid === m.uid && x.rr) x.x.push(m.rid); }); });
  alle.forEach(m => {
    if (!m.fra || m.st === 'CANCELLED') return;
    const slutt = m.til || m.fra, siste = !slutt.t && slutt.d > m.fra.d ? pluss(slutt.d, -1) : slutt.t === '00:00' && slutt.d > m.fra.d ? pluss(slutt.d, -1) : slutt.d, varer = Math.min(60, diff(m.fra.d, siste));
    gjenta(m, til).forEach(d => {
      if (m.x.indexOf(d) >= 0) return;
      for (let i = 0; i <= varer; i++) {
        const dag = pluss(d, i);
        if (dag >= fra && dag <= til && ut.length < 800) ut.push({ n: (m.n || 'Avtale').slice(0, 120), s: (m.s || '').slice(0, 120), b: m.b || '', d: dag, f: i ? '' : m.fra.t, t: i === varer ? slutt.t : '' });
      }
    });
  });
  return ut;
}
function gjenta(m, til) {
  if (!m.rr) return [m.fra.d];
  const p = {}; m.rr.split(';').forEach(x => { const y = x.split('='); p[y[0]] = y[1]; });
  const hver = +(p.INTERVAL || 1), maks = +(p.COUNT || 9999), stopp = p.UNTIL ? icsTid(p.UNTIL).d : til, UD = ['SU', 'MO', 'TU', 'WE', 'TH', 'FR', 'SA'], start = m.fra.d, ukedag = new Date(start + 'T12:00:00Z').getUTCDay(), dager = p.BYDAY ? p.BYDAY.split(',').map(x => UD.indexOf(x.slice(-2))) : [ukedag], man = pluss(start, -((ukedag + 6) % 7)), ut = [];
  for (let i = 0, d = start; i < 4000 && d <= til && d <= stopp && ut.length < maks; i++, d = pluss(start, i)) {
    const w = new Date(d + 'T12:00:00Z').getUTCDay();
    const treff = p.FREQ === 'DAILY' ? i % hver === 0 : p.FREQ === 'WEEKLY' ? Math.floor(diff(man, d) / 7) % hver === 0 && dager.indexOf(w) >= 0
      : p.FREQ === 'YEARLY' ? d.slice(5) === start.slice(5) : p.FREQ === 'MONTHLY' ? !p.BYDAY && d.slice(8) === start.slice(8) : i === 0;
    if (treff) ut.push(d);
  }
  return ut;
}
const ren = t => t.replace(/\\n/gi, ' ').replace(/\\([,;\\])/g, '$1').trim();
const dagT = d => Utilities.formatDate(d, SONE, 'yyyy-MM-dd');
const pluss = (d, n) => new Date(Date.parse(d + 'T12:00:00Z') + n * 864e5).toISOString().slice(0, 10);
const diff = (a, b) => Math.round((Date.parse(b + 'T12:00:00Z') - Date.parse(a + 'T12:00:00Z')) / 864e5);
function icsTid(v) {
  const m = v.trim().match(/^(\d{4})(\d\d)(\d\d)(?:T(\d\d)(\d\d)(\d\d)?(Z)?)?$/);
  if (!m) return { d: '1970-01-01', t: '' };
  if (!m[4]) return { d: m[1] + '-' + m[2] + '-' + m[3], t: '' };
  if (!m[7]) return { d: m[1] + '-' + m[2] + '-' + m[3], t: m[4] + ':' + m[5] };
  const o = Utilities.formatDate(new Date(Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5])), SONE, 'yyyy-MM-dd HH:mm').split(' ');
  return { d: o[0], t: o[1] };
}
function svar(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) {
  let inn;
  try { inn = JSON.parse(e.postData.contents); } catch (f) { return svar({ ok: false, feil: 'format' }); }
  const barn = inn.k === NOKKEL ? '' : barnFor(inn.k);
  if (inn.k !== NOKKEL && !barn) return svar({ ok: false, feil: 'nokkel' });
  const l = LockService.getScriptLock();
  try { l.waitLock(20000); } catch (f) { return svar({ ok: false, feil: 'opptatt' }); }
  const kal = inn.kk === KODE;
  try {
    if (barn) return svar({ ok: true, kal: true, barn, data: brukBarn(inn.ops || [], barn), matvarer: inn.kat ? matvarer() : undefined, ekst: inn.ekst ? eksterne() : undefined });
    return svar({ ok: true, kal, data: bruk(inn.ops || [], kal), matvarer: inn.kat ? matvarer() : undefined, ekst: kal && inn.ekst ? eksterne() : undefined });
  }
  catch (f) { return svar({ ok: false, feil: 'lagring' }); }
  finally { SpreadsheetApp.flush(); l.releaseLock(); }
}
function doGet() { return ContentService.createTextOutput('Mat og lager svarer.'); }

/** Kjør denne for å gi tilgang til å hente kalenderlenker, og se i kjøreloggen om de virker. */
function testKalender() {
  UrlFetchApp.getRequest('https://www.google.com');
  const e = eksterne();
  console.log(e.ev.length + ' hendelser hentet. Feil: ' + (e.feil.join(', ') || 'ingen'));
}
/** Kjøres én gang: lager arkene og fyller Matvarer hvis det er tomt. */
function start() {
  Object.keys(ARK).forEach(k => {
    const kol = ARK[k][1];
    ark(k).getRange(1, 1, 1, kol.length).setValues([kol]).setFontWeight('bold').setBackground('#a3123a').setFontColor('#ffffff');
  });
  if (matvarer().length) return;
  const rader = [];
  KATALOG.trim().split('\n').forEach(l => { const [c, v] = l.split(': '); v.split(', ').forEach(n => rader.push([n, c])); });
  rader.sort((a, b) => a[0].localeCompare(b[0], 'nb'));
  ark('matvarer').getRange(2, 1, rader.length, 2).setValues(rader);
}
const KATALOG = `
Frukt og grønt: Agurk, Ananas, Appelsiner, Aubergine, Avokado, Bananer, Blomkål, Blåbær, Bringebær, Brokkoli, Champignon, Cherrytomater, Chili, Druer, Epler, Grapefrukt, Grønnkål, Gulrøtter, Hodekål, Hvitløk, Ingefær, Isbergsalat, Jordbær, Kiwi, Klementiner, Koriander, Kålrot, Lime, Løk, Mandelpoteter, Mango, Melon, Paprika, Pastinakk, Persille, Plommer, Poteter, Purre, Pærer, Reddik, Rosenkål, Ruccola, Rødbeter, Rødkål, Rødløk, Salat, Sellerirot, Sitron, Spinat, Squash, Sukkererter, Søtpotet, Tomater, Vannmelon, Vårløk
Brød og bakst: Baguetter, Boller, Brød, Flatbrød, Gjær, Hamburgerbrød, Havregryn, Hvetemel, Knekkebrød, Kringle, Lefser, Lomper, Loff, Mel, Pitabrød, Pizzabunn, Polarbrød, Pølsebrød, Rundstykker, Sammalt hvete, Speltmel, Toastbrød
Meieri og egg: Brunost, Cottage cheese, Creme fraiche, Drikkeyoghurt, Egg, Fetaost, Fløte, Gresk yoghurt, Gulost, Kesam, Kremfløte, Kremost naturell, Kulturmelk, Laktosefri melk, Lettmelk, Margarin, Matfløte, Melk, Mozzarella, Norvegia, Parmesan, Prim, Revet ost, Rømme, Sjokolademelk, Skyr, Smør, Vaniljesaus, Yoghurt
Kjøtt og fisk: Bacon, Biff, Entrecôte, Fiskeboller, Fiskegrateng, Fiskekaker, Hamburgere, Julepølse, Karbonader, Karbonadedeig, Kaviar, Kjøttboller, Kjøttdeig, Kjøttkaker, Koteletter, Kokt skinke, Kyllingfilet, Kyllinglår, Kylling hel, Kyllingkjøttdeig, Laks, Leverpostei, Makrell i tomat, Medisterkaker, Middagspølse, Pinnekjøtt, Pølser, Reker, Ribbe, Røkelaks, Salami, Servelat, Skinkestek, Spekeskinke, Strimlet kylling, Svinefilet, Torsk, Tunfisk, Ørret
Frys: Erter frosne, Fiskegrateng frossen, Fiskepinner, Frosne bær, Frosne grønnsaker, Is, Isbiter, Kyllingnuggets, Pizza, Pommes frites, Vafler frosne, Vårruller, Wokgrønnsaker
Tørrvarer: Bakepulver, Bønner, Brun saus, Buljong, Bulgur, Cornflakes, Couscous, Digestivekjeks, Eddik, Fiskebuljong, Grøtris, Hermetiske tomater, Hermetisk ananas, Honning, Hvit saus, Kakao, Kanel, Karri, Kikerter, Kjeks, Kokesjokolade, Kokosmelk, Lasagneplater, Linser, Mais, Majones, Makaroni, Mandler, Melis, Müsli, Nøtter, Nudler, Olivenolje, Oregano, Paprikapulver, Pasta, Pastasaus, Peanøttsmør, Pepper, Pesto, Potetmos, Pålegg sjokolade, Rapsolje, Ris, Riskaker, Rosiner, Rød saus, Salsa, Salt, Sennep, Sirup, Soyasaus, Spagetti, Sukker, Sweet chilisaus, Syltetøy, Tacokrydder, Tacolefser, Tacoskjell, Tomatketsjup, Tomatpuré, Tortillachips, Vaniljesukker, Vaffelrøre
Drikke: Appelsinjuice, Brus, Eplejuice, Farris, Juice, Kaffe, Kakaopulver, Cola Zero, PepsMax, Saft, Smoothie, Solo, Te, Vann, Øl
Hus og bad: Aluminiumsfolie, Bakepapir, Balsam, Batterier, Bind, Bomullspads, Deodorant, Dusjsåpe, Håndsåpe, Kluter, Lyspærer, Matpapir, Mopp, Oppvaskmiddel, Oppvasktabletter, Plaster, Plastfolie, Poser med lynlås, Sjampo, Skyllemiddel, Søppelposer, Tannbørster, Tannkrem, Toalettpapir, Toalettrens, Tørkerull, Vaskemiddel, Våtservietter
Annet: Gavepapir, Godteri, Kattemat, Hundemat, Kinderegg, Lys, Popcorn, Potetgull, Servietter, Sjokolade, Snus, Tyggegummi
`;
