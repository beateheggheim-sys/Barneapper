/** @OnlyCurrentDoc */
const NOKKEL = '__NOKKEL__';
const ARK = {
  varer: ['Varer', ['Id', 'Vare', 'Avdeling', 'Mengde', 'Status', 'Grunnvare', 'Sverige', 'På lista', 'I kurven', 'Antall', 'Enhet', 'Varsle ved']],
  dager: ['Middager', ['Dato', 'Middag', 'Notat']],
  retter: ['Retter', ['Id', 'Rett', 'Ingredienser']],
  gjoremal: ['Gjøremål', ['Id', 'Oppgave', 'Hvem', 'Frist', 'Ferdig']],
  koder: ['Strekkoder', ['Kode', 'Vare', 'Produkt']],
  matvarer: ['Matvarer', ['Vare', 'Avdeling']]
};
const ST = ['Tomt', 'Lite', 'Har'];
const ja = b => b ? 'Ja' : '', er = t => /^(ja|x|true|sant)$/i.test(t.trim());
const tall = t => { const n = parseFloat(String(t).replace(',', '.')); return isFinite(n) && n >= 0 ? n : null; };
const skrivTall = n => n == null || n === '' ? '' : String(n).replace('.', ',');
// Telles varen, bestemmer antallet statusen
const status = (a, min, st) => a == null ? ST.indexOf(st) : a <= 0 ? 0 : a <= (min == null ? 1 : min) ? 1 : 2;
const TIL = {
  varer: (i, v) => [i, v.n, v.c, v.q, ST[v.s] || '', ja(v.lager), ja(v.sv), ja(v.list), ja(v.done), skrivTall(v.a), v.e, skrivTall(v.mi)],
  dager: (i, v) => [i, v.m, v.d],
  retter: (i, v) => [i, v.n, (v.v || []).join(', ')],
  gjoremal: (i, v) => [i, v.n, v.hvem, v.frist, ja(v.done)],
  koder: (i, v) => [i, v.n, v.p]
};
const FRA = {
  varer: r => ({ n: r[1], c: r[2] || 'Annet', q: r[3], s: status(tall(r[9]), tall(r[11]), r[4]), a: tall(r[9]), e: r[10], mi: tall(r[11]), lager: er(r[5]), sv: er(r[6]), list: er(r[7]), done: er(r[8]) }),
  dager: r => ({ m: r[1], d: r[2] }),
  retter: r => ({ n: r[1], v: r[2].split(',').map(x => x.trim()).filter(String) }),
  gjoremal: r => ({ n: r[1], hvem: r[2], frist: r[3], done: er(r[4]) }),
  koder: r => ({ n: r[1], p: r[2] })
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
function bruk(ops) {
  const data = { varer: les('varer'), dager: les('dager'), retter: les('retter'), gjoremal: les('gjoremal'), koder: les('koder') }, endret = {};
  ops.slice(0, 200).forEach(x => {
    const [k, id] = String(x.p).split('/');
    if (!data[k] || !/^[a-z0-9-]{1,120}$/.test(id || '')) return;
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
function svar(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }
function doPost(e) {
  let inn;
  try { inn = JSON.parse(e.postData.contents); } catch (f) { return svar({ ok: false, feil: 'format' }); }
  if (inn.k !== NOKKEL) return svar({ ok: false, feil: 'nokkel' });
  const l = LockService.getScriptLock();
  try { l.waitLock(20000); } catch (f) { return svar({ ok: false, feil: 'opptatt' }); }
  try { return svar({ ok: true, data: bruk(inn.ops || []), matvarer: inn.kat ? matvarer() : undefined }); }
  catch (f) { return svar({ ok: false, feil: 'lagring' }); }
  finally { SpreadsheetApp.flush(); l.releaseLock(); }
}
function doGet() { return ContentService.createTextOutput('Mat og lager svarer.'); }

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
