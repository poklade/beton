/**
 * Betonválasztó – árlista a Google Drive-ból, távolságmérés, ajánlat PDF-ben,
 * megrendelések külön táblázatba.
 *
 * Beállítás (kb. 10 perc, egyszer kell):
 * 1. script.google.com > Új projekt. Töröld, ami benne van, és másold be ezt a teljes fájlt.
 * 2. Ha a megrendelések nem a saját címedre menjenek, írd be a másik címet
 *    az ERTESITES_EMAIL sorba. Más kitöltendő nincs.
 * 3. Fent válaszd ki a "telepites" függvényt, és nyomd meg a Futtatás gombot. Engedélyt kér.
 *    Létrehozza a Drive-ban a "Betonválasztó" mappát az árlistával, és külön a két
 *    táblázatot (Megrendelések, Ajánlatkérések), majd küld egy próbalevelet.
 *    Teherautós útvonalhoz előbb: Projektbeállítások (fogaskerék) > Szkripttulajdonságok,
 *    új tulajdonság ORS_KULCS néven. Ingyenes kulcs: account.heigit.org
 * 4. Bevezetés > Új bevezetés > Webalkalmazás.
 *    Futtatás: a saját nevemben. Hozzáférés: bárki.
 * 5. A kapott, /exec végű cím kerül az index.html API_URL sorába.
 *
 * Ha később módosítod ezt a kódot: Bevezetés > Bevezetések kezelése > új verzió.
 * Az árlista minden sora kikerül a honlapra, önköltség és partnerár ne legyen benne.
 * A két táblázatot ne oszd meg vevőkkel, mert mások adatai vannak bennük.
 */
const ERTESITES_EMAIL = '' || beallitas('EMAIL'); // üresen: annak a címe, aki a telepites függvényt futtatta
// Ezeket a "telepites" tölti ki, és a projekt saját tárolójába kerülnek, nem ebbe a fájlba.
const MAPPA_ID = '' || beallitas('MAPPA');
const AJANLAT_TABLA_ID = '' || beallitas('AJANLAT');
const RENDELES_TABLA_ID = '' || beallitas('RENDELES');
const UZEM_CIM = '6000 Kecskemét, Mindszenti krt. 71., Magyarország'; // innen mér a térkép
// Teherautós útvonal: a mixer és a billenős autó közös, óvatos méretei (tonna, méter). Ha az Önök autói mások, itt írja át.
const TEHERAUTO = { weight: 32, axleload: 10, height: 4, width: 2.55, length: 10 };
const VERZIO = 5;            // a honlap ebből látja, mit tud a szerver
const CSAT_DB = 5, CSAT_MB = 10; // csatolmány: legfeljebb ennyi fájl, összesen ennyi megabájt
const CSATOLMANY_FIOK = ''; // ennek a Google-fióknak a Drive-jában is megjelenik a csatolmányok mappája
const NAPI_LEVELEK = 40;     // ennyi ajánlatnál több nem megy ki egy nap

function beallitas(k) { return PropertiesService.getScriptProperties().getProperty(k) || ''; }

// Egyszer kell lefuttatni. Újrafuttatva a meglévő mappát és táblázatokat nem bántja.
function telepites() {
  const p = PropertiesService.getScriptProperties();
  if (!beallitas('MAPPA')) {
    const mappa = DriveApp.createFolder('Betonválasztó');
    const t = SpreadsheetApp.create('arlista');
    const sorok = csvOlvas(ARLISTA_CSV).map(s => [s[0], s[1], num(s[2]), s[3] || '', s[4] || '']);
    const lap = t.getSheets()[0];
    lap.getRange(1, 1, sorok.length + 1, 2).setNumberFormat('@');
    lap.getRange(1, 1, sorok.length + 1, 5).setValues([['csoport', 'kod', 'ar', 'egyseg', 'megjegyzes']].concat(sorok));
    DriveApp.getFileById(t.getId()).moveTo(mappa);
    p.setProperty('MAPPA', mappa.getId());
  }
  // A táblázatokban vevői adat lesz, ezért nem az árlista mappájába kerülnek.
  if (!beallitas('AJANLAT')) p.setProperty('AJANLAT', SpreadsheetApp.create('Betonválasztó – Ajánlatkérések').getId());
  if (!beallitas('RENDELES')) p.setProperty('RENDELES', SpreadsheetApp.create('Betonválasztó – Megrendelések').getId());
  if (!beallitas('EMAIL')) p.setProperty('EMAIL', Session.getEffectiveUser().getEmail());
  const cim = ERTESITES_EMAIL || beallitas('EMAIL');
  const csatHely = csatMappa();
  const futtato = Session.getEffectiveUser().getEmail();
  const m = tavolsag({ irsz: '6060', telep: 'Tiszakécske', utca: 'Kőrösi utca 2.' });
  const teher = teherautoval({ lat: 46.933, lng: 20.096 });
  const terkep = (m.km >= 0 ? 'A térkép működik: a tiszakécskei próbacím ' + fmt(m.km, 1) + ' km az üzemtől.' : 'A térkép hibát jelzett: ' + m.hiba) +
    (teher.km >= 0 ? ' A teherautós útvonal is működik (' + fmt(teher.km, 1) + ' km' + (teher.ud ? ', díjköteles oda-vissza ' + fmt(teher.ud[0] + teher.ud[1], 1) + ' km' : ', útdíjadat nélkül') + ').' : ' A teherautós útvonal még NEM működik: ' + teher.hiba + '.');
  let muholdSzoveg = '';
  try { const k = muhold({ lat: 46.9068, lng: 19.6917, zoom: 17 }); muholdSzoveg = k.kep ? ' A műholdas térkép működik.' : ' A műholdas térkép hibát jelzett: ' + k.hiba; } catch (e) { muholdSzoveg = ' A műholdas térkép még NEM működik: ' + e.message; }
  MailApp.sendEmail(cim, 'Betonválasztó: a beállítás sikerült', 'Ide érkeznek majd a megrendelések és az ajánlatkérések.\n\n' + terkep + muholdSzoveg +
    '\n\nÁrlista: https://drive.google.com/drive/folders/' + beallitas('MAPPA') + '\nMegrendelések: https://docs.google.com/spreadsheets/d/' + beallitas('RENDELES') + '\nAjánlatkérések: https://docs.google.com/spreadsheets/d/' + beallitas('AJANLAT') +
    '\nCsatolmányok: ' + csatHely.getUrl() + '\nEzek a mappák ennek a fióknak a Drive-jában vannak: ' + futtato + (beallitas('CSATOLMANY_FIOK') ? '. A csatolmányok mappáját megosztottuk ezzel: ' + beallitas('CSATOLMANY_FIOK') + '.' : '.') +
    '\n\nKövetkező lépés: Bevezetés > Új bevezetés > Webalkalmazás, hozzáférés: bárki.');
  Logger.log('Kész. Levél ment ide: ' + cim + '. ' + terkep);
}

function doGet(e) {
  try {
    const t = e && e.parameter && e.parameter.utcak;
    if (t) return valasz(JSON.stringify({ utcak: utcak(String(t)) }));
    return valasz(arlistaGyors());
  } catch (e) {
    return valasz(JSON.stringify({ hiba: String(e.message || e) }));
  }
}

function arlistaGyors() {
  const cache = CacheService.getScriptCache();
  let json = cache.get('arlista_v3');
  if (!json) {
    json = JSON.stringify(arlistaOlvasas());
    cache.put('arlista_v3', json, 300); // 5 perc múlva látszik az új ár
  }
  return json;
}

function arlistaOlvasas() {
  const fajlok = DriveApp.getFolderById(MAPPA_ID).getFiles();
  let uj = null;
  while (fajlok.hasNext()) {
    const f = fajlok.next();
    if (!/^[aá]rlista/i.test(f.getName())) continue;
    if (!uj || f.getLastUpdated() > uj.getLastUpdated()) uj = f;
  }
  if (!uj) throw new Error('Nincs "arlista" kezdetű fájl a mappában.');
  let sorok;
  if (uj.getMimeType() === MimeType.GOOGLE_SHEETS) {
    sorok = SpreadsheetApp.openById(uj.getId()).getSheets()[0].getDataRange().getValues().slice(1);
  } else if (/\.csv$/i.test(uj.getName())) {
    sorok = csvOlvas(uj.getBlob().getDataAsString('UTF-8'));
  } else {
    throw new Error('Az árlista Google Táblázat vagy CSV legyen (Excelből: Fájl > Mentés Google Táblázatként).');
  }
  return {
    verzio: VERZIO,
    fajl: uj.getName(),
    frissitve: uj.getLastUpdated().toISOString(),
    sorok: sorok.filter(s => s[0]).map(s => [String(s[0]), String(s[1]), s[2]]),
  };
}

// Egy település utcanevei. Forrás: data2.openstreetmap.hu, © OpenStreetMap közreműködői (ODbL).
// Településenként egyszer kérjük le, utána a Drive-mappában tárolt példányból megy.
function utcak(telep) {
  const nev = telep.replace(/\s+/g, ' ').trim();
  if (!/^[A-Za-zÁÉÍÓÖŐÚÜŰáéíóöőúüű .-]{2,40}$/.test(nev)) return [];
  const cache = CacheService.getScriptCache();
  const k = 'utcak_' + Utilities.base64EncodeWebSafe(nev.toLowerCase(), Utilities.Charset.UTF_8);
  const volt = cache.get(k);
  if (volt) return JSON.parse(volt);
  const mappa = DriveApp.getFolderById(MAPPA_ID);
  const fajlnev = 'utcak_' + nev.toLowerCase() + '.json';
  const f = mappa.getFilesByName(fajlnev);
  const regi = f.hasNext() ? f.next() : null;
  let lista = regi ? JSON.parse(regi.getBlob().getDataAsString('UTF-8')) : null;
  if (!lista) {
    const db = Number(cache.get('utca_db') || 0); // óránként legfeljebb 60 új település
    if (db >= 60) return [];
    cache.put('utca_db', String(db + 1), 3600);
    const v = UrlFetchApp.fetch('https://data2.openstreetmap.hu/utcanev.php?utcanevek=' + encodeURIComponent(nev), { muteHttpExceptions: true });
    lista = v.getResponseCode() === 200 ? utcaLista(v.getContentText('UTF-8')) : [];
    if (lista.length) mappa.createFile(fajlnev, JSON.stringify(lista), 'application/json');
  }
  const json = JSON.stringify(lista);
  if (json.length < 90000) cache.put(k, json, lista.length ? 21600 : 600);
  return lista;
}

function utcaLista(html) {
  const ki = {}, r = /<a[^>]*0id\.php\?nev=[^>]*>([^<]{2,80})<\/a>/g;
  let m;
  while ((m = r.exec(html))) ki[m[1].replace(/&amp;/g, '&').replace(/&#0?39;/g, "'").replace(/&quot;/g, '"').trim()] = 1;
  return Object.keys(ki);
}

// A vevő fájljai: csak PDF, kép és makró nélküli Excel, a tartalom eleje alapján is ellenőrizve.
function csatolmanyok(fajlok) {
  if (!Array.isArray(fajlok) || !fajlok.length) return [];
  if (fajlok.length > CSAT_DB) throw new Error('Legfeljebb ' + CSAT_DB + ' fájlt lehet csatolni.');
  let meret = 0;
  return fajlok.map((f, i) => {
    const adat = String((f && f.adat) || '');
    meret += adat.length * 0.75;
    if (meret > CSAT_MB * 1048576) throw new Error('A csatolt fájlok együtt legfeljebb ' + CSAT_MB + ' MB-osak lehetnek.');
    const t = [['JVBERi', 'application/pdf', 'pdf'], ['/9j/', 'image/jpeg', 'jpg'], ['iVBORw0KGgo', 'image/png', 'png'],
      ['UEsDB', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet', 'xlsx']].filter(x => adat.indexOf(x[0]) === 0)[0];
    if (!t) throw new Error('Csak PDF, kép és Excel (.xlsx) csatolható.');
    if (t[2] === 'xlsx') {
      // A zip fájlnevei olvashatók: csak makró nélküli Excel-munkafüzet jöhet.
      const zip = Utilities.newBlob(Utilities.base64Decode(adat)).getDataAsString('ISO-8859-1');
      if (zip.indexOf('xl/workbook.xml') < 0 || zip.indexOf('vbaProject') >= 0) throw new Error('Csak makró nélküli Excel-fájl (.xlsx) csatolható.');
    }
    const nev = String(f.nev || '').replace(/\.[^.]*$/, '').replace(/[^\wÁÉÍÓÖŐÚÜŰáéíóöőúüű .-]/g, '_').slice(0, 60) || 'fajl';
    return { nev: (i + 1) + ' ' + nev + '.' + t[2], tipus: t[1], adat };
  });
}

// A csatolmányok mappája. Más nem látja, csak a futtató fiók és a CSATOLMANY_FIOK.
function csatMappa() {
  const p = PropertiesService.getScriptProperties();
  let id = beallitas('CSATOLMANY');
  if (!id) { id = DriveApp.createFolder('Betonválasztó – Csatolmányok').getId(); p.setProperty('CSATOLMANY', id); }
  const mappa = DriveApp.getFolderById(id), fiok = CSATOLMANY_FIOK.trim().toLowerCase();
  if (fiok && fiok !== beallitas('CSATOLMANY_FIOK') && fiok !== Session.getEffectiveUser().getEmail().toLowerCase()) {
    // Ha a megosztás nem sikerül, a fájl mentése akkor is menjen tovább.
    try { mappa.addEditor(fiok); p.setProperty('CSATOLMANY_FIOK', fiok); } catch (e) { console.error('Mappa megosztása: ' + e); }
  }
  return mappa;
}

// Elmenti a fájlokat, és visszaadja a linkjeiket.
function csatMentes(csat, szam) {
  if (!csat.length) return [];
  const mappa = csatMappa();
  return csat.map(c => mappa.createFile(Utilities.newBlob(Utilities.base64Decode(c.adat), c.tipus, szam + ' ' + c.nev)).getUrl());
}

function doPost(e) {
  let zar = null;
  try {
    const d = JSON.parse(e.postData.contents);
    if (d.muvelet === 'tavolsag') return valasz(JSON.stringify(tavolsag(cimTisztit(d.cim))));
    if (d.muvelet === 'terkep') return valasz(JSON.stringify(muhold(d)));
    if (d.web) return valasz('{"ok":true}'); // rejtett mező: robot töltötte ki
    const email = String(d.email || '').trim();
    if (!d.nev || !/^[^\s@,;<>]+@[^\s@,;<>]+\.[^\s@,;<>]+$/.test(email)) throw new Error('Hiányzó név vagy hibás e-mail-cím.');
    const s = tisztit(d.adatok); // hibás kérés ne fogyassza a napi keretet
    const h = cimHiba(s.cim) || napHiba(s.nap, ma());
    if (h) throw new Error(h);
    const rendeles = d.muvelet === 'rendeles';
    if (rendeles && String(d.tel || '').replace(/\D/g, '').length < 7) throw new Error('Adja meg a telefonszámát.');

    const csat = csatolmanyok(d.fajlok);

    zar = LockService.getScriptLock();
    zar.waitLock(20000);
    // Ugyanaz a küldés kétszer (dupla kattintás, újraküldés) csak egyszer számít.
    const cache = CacheService.getScriptCache();
    const egyedi = /^[a-z0-9-]{8,40}$/i.test(d.egyedi || '') ? 'kuldes_' + d.egyedi : '';
    const volt = egyedi && cache.get(egyedi);
    if (volt) return valasz(volt);
    const a = szamol(s);
    korlat(email);
    const vevo = { nev: rovid(d.nev, 100), email, tel: rovid(d.tel, 40), cim: cimSzoveg(s.cim), megjegyzes: rovid(d.megjegyzes, 1500) };
    const ki = JSON.stringify({ ok: true, sorszam: kuldes(vevo, s, a, rendeles, csat) });
    if (egyedi) cache.put(egyedi, ki, 21600);
    return valasz(ki);
  } catch (err) {
    return valasz(JSON.stringify({ hiba: String(err.message || err) }));
  } finally {
    if (zar) zar.releaseLock();
  }
}

// Közúti távolság az üzemtől a Google Térkép szerint. Külön kulcs nem kell hozzá.
function tavolsag(cim) {
  const h = cimHiba(cim);
  if (h) return { hiba: h };
  const cache = CacheService.getScriptCache();
  const szoveg = cimSzoveg(cim);
  const kulcs = 'tav7_' + Utilities.base64EncodeWebSafe(Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, szoveg.toLowerCase() + (cim.pont || ''), Utilities.Charset.UTF_8));
  const regi = cache.get(kulcs);
  if (regi) return JSON.parse(regi);

  // Óránként legfeljebb 120 új keresés, hogy a napi Google-keret ne fogyjon el.
  const db = Number(cache.get('tav_db') || 0);
  if (db >= 120) return { hiba: 'A távolságmérés most túlterhelt.' };
  cache.put('tav_db', String(db + 1), 3600);

  // A Google néha más település azonos nevű utcáját adja. Csak a megadott településen lévő találat jó.
  let t, gond = null;
  if (cim.pont) {
    // A vevő a térképen jelölte meg a helyet. Csak a megadott településen belül fogadjuk el.
    const g = Maps.newGeocoder().setLanguage('hu').setRegion('hu').reverseGeocode(cim.pont[0], cim.pont[1]);
    if (g.status !== 'OK' || !egyezo(g.results, cim)) return { kint: true, hiba: 'A zászló nem ' + cim.telep + ' területén állt, ezért visszatettük a beírt címhez. Ha máshová szállítsunk, írja át a települést.' };
    t = g.results[0];
  } else {
    t = helyben(szoveg, cim);
    gond = t ? utcaGond(t, cim) : { t: 'u' };
    if (!t) t = helyben(cim.irsz + ' ' + cim.telep, cim);
  }
  if (!t) return { hiba: 'A címet nem találjuk a térképen.' };
  const p = cim.pont ? { lat: cim.pont[0], lng: cim.pont[1] } : t.geometry.location;
  const hely = [p.lat, p.lng];
  // Előbb teherautóval próbáljuk. Ha arra nincs út vagy nincs kulcs, a Google személyautós útvonala marad.
  const jel = { hol: t.formatted_address, kozel: !cim.pont && (!!gond || !!t.partial_match || !t.address_components.some(c => c.types.indexOf('street_number') >= 0)) };
  const teher = teherautoval(p);
  if (teher.km >= 0) {
    const kesz = { jo: true, hely, km: teher.km, ud: teher.ud, ut: teher.cel ? 'c' : 't', hol: jel.hol, kozel: jel.kozel, gond };
    cache.put(kulcs, JSON.stringify(kesz), 21600);
    return kesz;
  }
  const u = Maps.newDirectionFinder().setOrigin(UZEM_CIM).setDestination(p.lat, p.lng).setMode(Maps.DirectionFinder.Mode.DRIVING).setAlternatives(true).getDirections();
  if (!u.routes || !u.routes.length) return { hiba: 'Ide nem találtunk útvonalat.' };
  const ki = {
    jo: true,
    hely,
    km: Math.round(Math.min.apply(null, u.routes.map(r => r.legs[0].distance.value)) / 100) / 10,
    ut: teher.tilos ? 'x' : 'a', // x: teherautóval nem járható, a: a teherautós tervező nem felelt
    hol: jel.hol,
    kozel: jel.kozel,
    gond,
  };
  cache.put(kulcs, JSON.stringify(ki), teher.tilos ? 21600 : 300);
  return ki;
}

// Műholdkép utcanevekkel vagy sima térkép a szállítási hely köré. Külön kulcs nem kell hozzá.
function muhold(d) {
  const p = pontJo([Number(d.lat), Number(d.lng)]), z = Math.round(Number(d.zoom));
  if (!p || !(z >= 11 && z <= 20)) return { hiba: 'Hibás térképkérés.' };
  const meret = (x, alap) => Math.max(200, Math.min(1280, Math.round(Number(x)) || alap));
  const cache = CacheService.getScriptCache(), db = Number(cache.get('kep_db') || 0);
  if (db >= 200) return { hiba: 'A térkép most túlterhelt.' };
  cache.put('kep_db', String(db + 1), 3600);
  const kep = Maps.newStaticMap().setSize(meret(d.w, 600), meret(d.h, 400)).setLanguage('hu').setCenter(p[0], p[1]).setZoom(z)
    .setMapType(d.tipus === 'terkep' ? Maps.StaticMap.Type.ROADMAP : Maps.StaticMap.Type.HYBRID).setFormat(Maps.StaticMap.Format.JPG).getBlob();
  return { kep: 'data:' + kep.getContentType() + ';base64,' + Utilities.base64Encode(kep.getBytes()) };
}

// Az első magyarországi találat, amelynek irányítószáma vagy települése egyezik a megadottal.
function helyben(szoveg, cim) {
  const g = Maps.newGeocoder().setLanguage('hu').setRegion('hu').geocode(szoveg + ', Magyarország');
  return g.status === 'OK' ? egyezo(g.results, cim) : null;
}

// Ha a Google nem ismeri az utcát, szó nélkül a települést vagy egy hasonló nevű utcát adja vissza. Ezt itt vesszük észre.
function utcaGond(t, cim) {
  const szavak = x => String(x).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').split(/[^a-z0-9]+/)
    .filter(w => w && !/^(utca|u|ut|utja|ter|tere|korut|krt|koz|setany|sor|fasor|dulo|lakotelep|ltp|hrsz|dr)$/.test(w));
  const beirt = szavak(cim.utca.replace(/\s+(\d|hrsz).*$/i, ''));
  const benne = (mit, miben) => mit.every(a => miben.some(b => a === b || (a.length > 2 || /^[a-z]$/.test(a)) && b.indexOf(a) === 0 || b.length > 2 && a.indexOf(b) === 0));
  const r = t.address_components.filter(c => c.types.indexOf('route') >= 0)[0];
  if (r && (!beirt.length || benne(beirt, szavak(r.long_name)) || benne(szavak(r.long_name), beirt))) return null;
  if (beirt.length && benne(beirt, szavak(t.formatted_address.replace(cim.telep, '')))) return null;
  return r ? { t: 'm', nev: r.long_name } : { t: 'u' };
}

function egyezo(talalatok, cim) {
  const sima = x => String(x).trim().toLowerCase();
  return talalatok.filter(r => {
    const van = (tipus, jo) => r.address_components.some(c => tipus.some(x => c.types.indexOf(x) >= 0) && jo(c));
    return van(['country'], c => c.short_name === 'HU') &&
      (van(['postal_code'], c => c.long_name === cim.irsz) || van(['locality', 'postal_town', 'sublocality', 'neighborhood'], c => sima(c.long_name) === sima(cim.telep)));
  })[0] || null;
}

// Útvonal nehéz tehergépjárművel (openrouteservice, HeiGIT; OpenStreetMap-adat).
// A kulcs a Projektbeállítások > Szkripttulajdonságok között van ORS_KULCS néven, nem ebben a fájlban.
// Ha a szabályos út nagy kerülő, vagy nincs ilyen, a rövidebb utat keresi. A cel jelzi, hogy ehhez teherautós korlátozást kellett átlépni.
function teherautoval(cel) {
  const u = uzemHelye(), f = Math.PI / 180;
  const legvonal = 111.2 * Math.hypot(cel.lat - u.lat, (cel.lng - u.lng) * Math.cos(u.lat * f));
  const nelkul = { avoid_features: ['highways'] }, hgv = { vehicle_type: 'hgv', profile_params: { restrictions: TEHERAUTO } };
  // Sorban: szabályos teherautós út; ugyanez autópálya nélkül; célforgalomként a teherautós tiltás nélkül; végül a súlykorlátok nélkül is.
  const valtozat = [hgv, { ...hgv, ...nelkul }, { ...hgv, ...nelkul, vehicle_type: 'delivery' },
    { ...nelkul, vehicle_type: 'delivery', profile_params: { restrictions: { height: TEHERAUTO.height } } }];
  let jo = null, tilos = false, hiba = '';
  for (let i = 0; i < valtozat.length; i++) {
    const r = teherut(cel, valtozat[i]);
    if (r.km >= 0) { if (!jo || r.fordulo * 1.25 < jo.fordulo) jo = { ...r, cel: i > 1 }; }
    else { hiba = hiba || r.hiba; if (r.tilos) tilos = true; else if (!jo) break; }
    if (jo && jo.fordulo <= Math.max(6, 2.7 * legvonal)) break;
  }
  return jo || { tilos, hiba };
}

function teherut(cel, options) {
  const kulcs = beallitas('ORS_KULCS').trim();
  if (!kulcs) return { hiba: 'nincs ORS_KULCS' };
  try {
    const uzem = uzemHelye();
    const v = UrlFetchApp.fetch('https://api.heigit.org/openrouteservice/v2/directions/driving-hgv', {
      method: 'post', contentType: 'application/json', muteHttpExceptions: true, headers: { Authorization: kulcs },
      payload: JSON.stringify({ coordinates: [[uzem.lng, uzem.lat], [cel.lng, cel.lat], [uzem.lng, uzem.lat]], geometry: false, extra_info: ['tollways', 'waycategory'], options }),
    });
    const j = JSON.parse(v.getContentText());
    const r = j.routes && j.routes[0];
    if (v.getResponseCode() === 200 && r && r.summary && r.summary.distance > 0) {
      const oda = r.segments && r.segments[0] && r.segments[0].distance || r.summary.distance / 2;
      return { km: Math.round(oda / 100) / 10, fordulo: r.summary.distance / 1000, ud: dijkoteles(r.extras) };
    }
    const kod = j.error && j.error.code;
    if (kod === 2009) return { tilos: true, hiba: 'nincs teherautóval járható út' };
    console.error('Teherautós útvonal: ' + v.getResponseCode() + ' ' + v.getContentText().slice(0, 300));
    return { hiba: 'a tervező ezt válaszolta: ' + v.getResponseCode() + (kod ? ', ' + kod : '') };
  } catch (e) {
    console.error('Teherautós útvonal: ' + e);
    return { hiba: String(e.message || e) };
  }
}

// Díjköteles kilométerek a teljes fordulón: [gyorsforgalmi, főút]. Ha a tervező nem küldött ilyen adatot, null.
function dijkoteles(extrak) {
  const hossz = (nev, jo) => extrak[nev].summary.filter(x => jo(x.value)).reduce((n, x) => n + x.distance, 0);
  if (!extrak || !extrak.tollways || !extrak.waycategory) return null;
  const dijas = hossz('tollways', x => x > 0);
  const gyors = Math.min(dijas, hossz('waycategory', x => (x & 1) === 1));
  return [gyors, dijas - gyors].map(x => Math.round(x / 100) / 10);
}

// Az üzem koordinátája, egyszer keressük meg.
function uzemHelye() {
  const p = PropertiesService.getScriptProperties();
  const regi = p.getProperty('UZEM_HELYE');
  if (regi) return JSON.parse(regi);
  const g = Maps.newGeocoder().setLanguage('hu').setRegion('hu').geocode(UZEM_CIM);
  if (g.status !== 'OK' || !g.results[0]) throw new Error('Az üzem címe nem található.');
  const h = g.results[0].geometry.location;
  p.setProperty('UZEM_HELYE', JSON.stringify({ lat: h.lat, lng: h.lng }));
  return { lat: h.lat, lng: h.lng };
}

// Naponta legfeljebb NAPI_LEVELEK ajánlat, egy címre legfeljebb 3.
function korlat(email) {
  const p = PropertiesService.getScriptProperties();
  const ma = Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyyMMdd');
  let n = JSON.parse(p.getProperty('kuldve') || '{}');
  if (n.ma !== ma) n = { ma, db: 0, cimek: {} };
  const c = email.toLowerCase();
  if (n.db >= NAPI_LEVELEK || (n.cimek[c] || 0) >= 3) throw new Error('Ma már nem tudunk több ajánlatot küldeni. Kérjük, hívja az üzemet.');
  n.db++;
  n.cimek[c] = (n.cimek[c] || 0) + 1;
  p.setProperty('kuldve', JSON.stringify(n));
}

function ma() { return Utilities.formatDate(new Date(), 'Europe/Budapest', 'yyyy-MM-dd'); }

// A köbmétert, a távolságot és az árat a szerver számolja újra. A böngészőből jövő összeget nem fogadja el.
function szamol(s) {
  const m = tavolsag(s.cim);
  if (m.kint) throw new Error(m.hiba);
  s.ud = m.ud || null;
  s.gond = gondJo(m.gond);
  s.terkep = m.hely ? 'https://www.google.com/maps?q=' + m.hely.join(',') + (s.cim.pont ? ' (a vevő jelölte meg)' : ' (a cím alapján)') : '';
  if (m.km >= 0) { s.km = m.km; s.mod = 't'; s.kozel = m.kozel; s.ut = m.ut; } else { s.ut = ''; if (s.mod === 't') s.mod = 'k'; }
  const r = arlista(JSON.parse(arlistaGyors()).sorok);
  s.utdij = m.ud ? utdijFt(m.ud, r.L) : null;
  if (r.hiba.length) throw new Error('Hibás árlista: ' + r.hiba[0]);
  const a = ajanlat(s, r.L, '', ma());
  if (a.hibak.length) throw new Error(a.hibak[0]);
  if (a.P.kell.length) throw new Error('Hiányzó adat: ' + a.P.kell.join(', ') + ' távolsága.');
  return a;
}

function lapNyitas(id, fej) {
  const lap = SpreadsheetApp.openById(id).getSheets()[0];
  if (lap.getLastRow() === 0) lap.appendRow(fej);
  // Régebbi táblázat: az azóta bevezetett oszlopok fejléce a végére kerül.
  const van = lap.getLastColumn();
  if (van < fej.length) lap.getRange(1, van + 1, 1, fej.length - van).setValues([fej.slice(van)]);
  return lap;
}

// Évenként 1-től induló sorszám. Törölt sor után sem ismétlődik.
function kovetkezo(jel) {
  const p = PropertiesService.getScriptProperties();
  const ev = ma().slice(0, 4);
  const n = Number(p.getProperty('szam_' + jel + ev) || 0) + 1;
  p.setProperty('szam_' + jel + ev, String(n));
  return jel + '-' + ev + '-' + String(n).padStart(4, '0');
}

function kuldes(vevo, s, a, rendeles, csat) {
  const most = new Date();
  const datum = Utilities.formatDate(most, 'Europe/Budapest', 'yyyy. MM. dd.');
  const szam = kovetkezo(rendeles ? 'R' : 'KB');
  // Ha a fájlok mentése nem sikerül, a rendelés akkor is megmarad.
  let linkek = [];
  try { linkek = csatMentes(csat || [], szam); } catch (e) { console.error('Csatolmány: ' + szam + ' ' + e); linkek = ['A csatolt fájlok mentése nem sikerült, kérje be a vevőtől.']; }
  if (rendeles) {
    const lap = lapNyitas(RENDELES_TABLA_ID, RENDELES_FEJ);
    const sorok = rendelesSorok(a, s, vevo, szam, most, linkek.join(' ')).map(r => r.map(x => typeof x === 'string' ? tablaba(x) : x));
    lap.getRange(lap.getLastRow() + 1, 1, sorok.length, sorok[0].length).setValues(sorok);
  } else {
    const lap = lapNyitas(AJANLAT_TABLA_ID, ['Sorszám', 'Érkezett', 'Név', 'E-mail', 'Telefon', 'Cím', 'Megjegyzés', 'Beton jele', 'm³', 'Távolság km', 'Pumpa', 'Bruttó Ft', 'Állapot', 'Érvényes', 'Betonozás', 'Helyszín', 'Csatolmányok', 'Útdíj fordulónként (nettó, Ft)', 'Hely a térképen']);
    lap.appendRow([szam, most].concat([vevo.nev, vevo.email, vevo.tel, vevo.cim, vevo.megjegyzes].map(tablaba), [a.jel, a.P.V, s.km, s.pumpa === 'i' ? (a.P.pu ? pumpaNev(a.P.pu.kod) : 'egyedi') : 'nem kell', a.ok ? a.P.brutto : 'egyedi', 'új', a.ervenyes, s.nap + (s.ido ? ' ' + s.ido + ':00' : ''), a.helyszin.map(h => h.join(' ')).join('; '), linkek.join(' '), s.utdij == null ? '' : s.utdij, s.terkep]));
  }

  // Ha a levél nem megy ki, a már beírt rendelés akkor is érvényes marad.
  try {
    levelek(vevo, a, szam, datum, rendeles, linkek, s.terkep, s.gond);
  } catch (e) {
    if (!rendeles) throw e;
    console.error('A levél nem ment ki: ' + szam + ' ' + e);
  }
  return szam;
}

// Név szerinti megszólítás. Ha a névmezőben más áll (link, szám, hosszú szöveg), marad az általános, így az űrlap nem használható kéretlen levelekre.
function megszolitas(nev) {
  const n = String(nev || '').replace(/\s+/g, ' ').trim();
  return n.length <= 40 && n.split(' ').length <= 4 && /^[A-Za-zÀ-ɏ][A-Za-zÀ-ɏ.' -]+$/.test(n) && !/\.[A-Za-zÀ-ɏ]/.test(n) ? 'Tisztelt ' + n + '!' : 'Tisztelt Érdeklődő!';
}

function levelek(vevo, a, szam, datum, rendeles, linkek, terkep, gond) {
  const pdf = Utilities.newBlob(ajanlatHtml(a, vevo, szam, datum, rendeles), 'text/html', 'ajanlat.html').getAs('application/pdf').setName((rendeles ? 'Betonrendeles ' : 'Betonajanlat ') + szam + '.pdf');
  // A levélbe nem kerül a vevő által írt szöveg, így az űrlap nem használható kéretlen levelekre.
  const level = { name: UZEM.nev + ' Kecskemét', attachments: [pdf] };
  if (ERTESITES_EMAIL) level.replyTo = ERTESITES_EMAIL;
  const torzs = rendeles
    ? 'Megkaptuk megrendelési igényét, száma ' + szam + '. A részleteket a mellékelt PDF tartalmazza.\n\nEz még nem végleges rendelés. Munkatársunk hamarosan jelentkezik, és visszaigazolja az árat és az időpontot. Kérjük, addig ne szervezze meg a betonozást.'
    : 'Köszönjük, hogy honlapunkon betont választott. Mellékelten küldjük tájékoztató ajánlatunkat.\n\nMunkatársunk hamarosan jelentkezik, hogy egyeztesse a végleges árat és az időpontot.';
  MailApp.sendEmail(vevo.email, (rendeles ? 'Megrendelési igény ' : 'Betonajánlat ') + szam,
    megszolitas(vevo.nev) + '\n\n' + torzs + ' Ha addig kérdése van, válaszoljon erre a levélre.\n\nÜdvözlettel:\n' + UZEM.nev + '\n' + UZEM.hely, level);
  if (ERTESITES_EMAIL) {
    MailApp.sendEmail(ERTESITES_EMAIL, (rendeles ? 'Új megrendelés, visszaigazolásra vár: ' : 'Új ajánlatkérés: ') + szam,
      [vevo.nev, vevo.email, vevo.tel, vevo.cim + (gond ? ' (FIGYELEM: ' + (gond.t === 'u' ? 'ilyen utcát a térkép nem talál' : 'a térkép mást talált: ' + gond.nev) + ')' : ''), vevo.megjegyzes, a.tet.length + ' tétel, ' + fmt(a.P.V, 1) + ' m³', 'Betonozás: ' + a.adat[a.adat.length - 1][1]].concat(terkep ? ['Szállítási hely: ' + terkep] : [], a.helyszin.map(h => h.join(' ')), linkek.length ? ['', 'Csatolt fájlok (ismeretlen feladótól, óvatosan nyissa meg):'].concat(linkek) : []).filter((x, i) => x !== '' || i > 5).join('\n'), { attachments: [pdf], replyTo: vevo.email });
  }
}

function ajanlatHtml(a, vevo, sorszam, datum, rendeles) {
  const h = t => String(t).replace(/[&<>"']/g, c => '&#' + c.charCodeAt(0) + ';');
  const ad = {};
  a.adat.forEach(x => { ad[x[0]] = x[1]; });
  const cim = t => '<table class="cim"><tr><td>' + h(t) + '</td></tr></table>';
  const sor = (b, j, o) => '<tr' + (o ? ' class="' + o + '"' : '') + '><td>' + h(b) + '</td><td class="j">' + h(j) + '</td></tr>';
  const tobb = a.sorok.length > 1;
  const nev = t => (tobb ? t.n + ' ' : '') + t.nev;
  const v = a.ossz[a.ossz.length - 1];
  const resz = a.egyedi.length ? [] : [['Betonok', a.betonossz]].concat(a.csoport.map(g => [g.cim, g.ossz]));
  return '<!DOCTYPE html><html><head><meta charset="utf-8"><style>' +
    // A levél PDF-je a háttérszíneket elhagyja, ezért fehér betű és színes sáv itt nem lehet.
    '@page{size:A4;margin:14mm}body{font-family:Arial,sans-serif;font-size:9pt;color:#161615}tr,.egy{page-break-inside:avoid;break-inside:avoid}h1{font-size:17pt;margin:10pt 0 6pt}' +
    'table{width:100%;border-collapse:collapse}td{padding:3pt 4pt;vertical-align:top;font-size:9pt}.j{text-align:right;white-space:nowrap}.a,td.a{font-size:8pt;color:#555}' +
    '.fej td{border-bottom:2px solid #161615;padding:0 0 6pt}.adat{border:1px solid #bbb}.adat td{padding:2pt 8pt}' +
    '.cim{margin-top:12pt}.cim td{border-left:4px solid #d72622;font-size:10.5pt;font-weight:bold;padding:1pt 6pt}' +
    '.b{margin-top:4pt}.b td{border-bottom:1px solid #d7d7d7}.b .f td{color:#161615;font-size:8.5pt;font-weight:bold;border-top:2px solid #161615;border-bottom:2px solid #161615}.o td{font-weight:bold}' +
    '.sum{margin-top:12pt}.v td{color:#161615;font-size:13pt;font-weight:bold;padding:6pt 4pt;border-top:3px solid #d72622;border-bottom:3px solid #d72622}.k{color:#444;font-size:8pt;margin:3pt 0 0}' +
    '</style></head><body><table class="fej"><tr><td><b>' + h(UZEM.nev) + '</b><br><span class="a">' + h(UZEM.hely) + '<br>' + h(UZEM.tel) + '</span></td><td class="j"><img alt="roxit" width="140" src="data:image/png;base64,' + LOGO + '"></td></tr></table>' +
    '<table><tr><td style="padding:0"><h1>' + (rendeles ? 'Megrendelési igény' : 'Tájékoztató árajánlat') + '</h1></td><td class="j" style="padding-top:12pt">' + '<span class="a">' + (rendeles ? 'Rendelésszám' : 'Ajánlatszám') + ': </span><b>' + h(sorszam) + '</b><br><span class="a">Kelt: ' + h(datum) + '<br>Az ár érvényes: ' + h(a.ervenyes) + '</span></td></tr></table>' +
    (rendeles ? '<p style="margin:0 0 6pt"><b>' + h(UJ_ALLAPOT) + '.</b> Ez még nem végleges rendelés.</p>' : '') +
    '<table class="adat"><tr><td width="36%" class="a">Megrendelő</td><td width="13%" class="a">Szállítás</td><td></td></tr><tr><td rowspan="' + (a.terkep ? 5 : 4) + '">' + [vevo.nev, vevo.tel, vevo.email].filter(String).map(h).join('<br>') + '</td>' +
    [['Cím', 'Építkezés címe']].concat(a.terkep ? [['Pontos hely', 'Pontos hely']] : [], [['Időpont', 'Betonozás napja'], ['Távolság', 'Szállítási övezet'], ['Bedolgozás', 'Bedolgozás']]).map(x => '<td style="color:#555">' + x[0] + '</td><td>' + (x[0] === 'Pontos hely' ? '<a href="' + h(a.terkep) + '">' + h(ad[x[1]]) + '</a>' : h(ad[x[1]])) + '</td></tr>').join('<tr>') + '</table>' +
    cim('Betonok') + '<table class="b"><tr class="f"><td>Szerkezet, méret</td><td>Beton jele</td><td class="j">m³</td><td class="j">nettó Ft/m³</td><td class="j">nettó Ft</td></tr>' +
    a.sorok.map(t => '<tr><td><b>' + h(nev(t)) + '</b><br><span class="a">' + [t.csop].concat(t.meret).map(h).join('<br>') + '</span></td><td><b>' + h(t.jel) + '</b><br><span class="a">' + h(t.szabvany) + '</span></td><td class="j">' + h(t.V) + '</td><td class="j">' + h(t.egys) + '</td><td class="j"><b>' + h(t.ar) + '</b></td></tr>').join('') + '</table>' +
    a.csoport.map(g => '<div class="egy">' + cim(g.cim) + '<table class="b">' + g.sorok.map(s => sor(s[0], s[1])).join('') + (g.sorok.length > 1 ? sor(g.cim + ' összesen', g.ossz, 'o') : '') + '</table></div>').join('') +
    (a.egyedi.length ? cim('Egyedi árú tételek') + '<table class="b">' + a.egyedi.map(t => sor(t, 'egyedi ár')).join('') + '</table>' : '') +
    '<div class="egy"><table class="sum"><tr><td width="50%"></td><td style="padding:0"><table>' + resz.map(x => sor(x[0], x[1])).join('') + a.ossz.slice(0, -1).map(x => sor(x[0], x[1], 'o')).join('') + sor(v[0], v[1], 'v') + '</table></td></tr></table></div>' +
    cim('Így áll össze a köbméterár') + a.sorok.map(t => '<p class="k egy"><b>' + h(nev(t)) + '</b><br>' + h(t.keplet) + '<br>' + h(t.muszaki.charAt(0).toUpperCase() + t.muszaki.slice(1)) + '.</p>').join('') +
    (a.meg.length ? cim('Tudnivalók') + '<p class="k">' + a.meg.map(t => '– ' + h(t)).join('<br>') + '</p>' : '') +
    (a.helyszin.length ? cim('Helyszín') + '<p class="k">' + a.helyszin.map(x => h(x[0]) + ' <b>' + h(x[1]) + '</b>').join('<br>') + '</p>' : '') +
    (vevo.megjegyzes ? cim('Az Ön megjegyzése') + '<p class="k">' + h(vevo.megjegyzes) + '</p>' : '') +
    '<p class="k">' + h(ZARO) + '</p></body></html>';
}

function probaAdatok(tetelek) {
  const n = new Date(Date.now() + 14 * 864e5);
  return tisztit({ tetelek, u: 'cm', pumpa: 'i', tav: 20, cso: '', nap: Utilities.formatDate(n, 'Europe/Budapest', 'yyyy-MM-dd'), cim: { irsz: '6000', telep: 'Kecskemét', utca: 'Kossuth tér 1.' } });
}

function probaKuldes(tetelek, rendeles) {
  if (!ERTESITES_EMAIL) throw new Error('Előbb futtasd a telepites függvényt.');
  const s = probaAdatok(tetelek);
  Logger.log(kuldes({ nev: 'Próba', email: ERTESITES_EMAIL, tel: '06 00 000 0000', cim: cimSzoveg(s.cim), megjegyzes: 'Próba, törölhető' }, s, szamol(s), rendeles));
}

function proba() { probaKuldes([{ csop: 'haz', elem: 'udvar', raah: true }], false); }

function probaRendeles() {
  probaKuldes([{ csop: 'haz', elem: 'udvar', raah: true }, { csop: 'haz', elem: 'pincefal', raah: true }, { csop: 'ipar', elem: 'medence', raah: true }], true);
}

function rovid(x, n) { return String(x == null ? '' : x).trim().slice(0, n); }

// Nem engedi, hogy a beírt szöveg képletként fusson le a táblázatban.
function tablaba(x) { return /^[=+\-@\t\r]/.test(x) ? "'" + x : x; }

function valasz(json) {
  return ContentService.createTextOutput(json).setMimeType(ContentService.MimeType.JSON);
}

// Kiinduló árlista, csak a telepites függvény használja. Utána a Drive-ban lévő táblázat számít.
const ARLISTA_CSV = `csoport;kod;ar;egyseg;megjegyzes
alap;C8/10;31160;Ft/m3;nettó, Dmax 24, F2
alap;C12/15;33820;Ft/m3;
alap;C16/20;34200;Ft/m3;
alap;C20/25;37050;Ft/m3;
alap;C25/30;39995;Ft/m3;
alap;C30/37;40755;Ft/m3;
alap;C35/45;42085;Ft/m3;
alap;C40/50;45315;Ft/m3;
alap;C45/55;49210;Ft/m3;
alap;C50/60;51395;Ft/m3;
ut;CKt-2;24700;Ft/m3;
ut;CKt-4;24985;Ft/m3;
ut;CP 3,5/2,4;49020;Ft/m3;
ut;CP 4/2,7;54055;Ft/m3;
konzisztencia;F1;-600;Ft/m3;
konzisztencia;F2;0;Ft/m3;
konzisztencia;F3;1200;Ft/m3;
konzisztencia;F4;2400;Ft/m3;
konzisztencia;F5;3600;Ft/m3;
dmax;4;3000;Ft/m3;
dmax;8;2000;Ft/m3;
dmax;16;600;Ft/m3;
dmax;24;0;Ft/m3;
dmax;32;-600;Ft/m3;
kornyezet;X0;0;Ft/m3;
kornyezet;XN(H);300;Ft/m3;
kornyezet;X0b(H);600;Ft/m3;
kornyezet;X0v(H);900;Ft/m3;
kornyezet;XA1;600;Ft/m3;
kornyezet;XA2;1000;Ft/m3;
kornyezet;XA3;8000;Ft/m3;
kornyezet;XA4(H);5000;Ft/m3;
kornyezet;XA5(H);11000;Ft/m3;
kornyezet;XA6(H);15000;Ft/m3;
kornyezet;XC1;300;Ft/m3;
kornyezet;XC2;600;Ft/m3;
kornyezet;XC3;900;Ft/m3;
kornyezet;XC4;1200;Ft/m3;
kornyezet;XD1;600;Ft/m3;
kornyezet;XD2;1200;Ft/m3;
kornyezet;XD3;1800;Ft/m3;
kornyezet;XF1;500;Ft/m3;
kornyezet;XF2;2200;Ft/m3;
kornyezet;XF2(H);2200;Ft/m3;
kornyezet;XF3;2400;Ft/m3;
kornyezet;XF3(H);2400;Ft/m3;
kornyezet;XF4;2600;Ft/m3;
kornyezet;XF4(H);2600;Ft/m3;
kornyezet;XK1(H);2000;Ft/m3;
kornyezet;XK2(H);3000;Ft/m3;
kornyezet;XK3(H);5000;Ft/m3;
kornyezet;XK4(H);8000;Ft/m3;
kornyezet;XV1(H);500;Ft/m3;
kornyezet;XV2(H);1000;Ft/m3;
kornyezet;XV3(H);1800;Ft/m3;
specialis;Cölöp;3500;Ft/m3;
specialis;Estrich;10000;Ft/m3;
specialis;Easy crete;10000;Ft/m3;
specialis;Hézagmentes padló;3000;Ft/m3;
specialis;Látszó;45000;Ft/m3;
specialis;Öntömörödő;14000;Ft/m3;
specialis;Padló;5000;Ft/m3;
specialis;Rés;3000;Ft/m3;
specialis;Torkret;12000;Ft/m3;
specialis;Zsugorodás kompenzált;3500;Ft/m3;
szallitas;5;6000;Ft/m3;mixer, 5 km-ig
szallitas;10;6500;Ft/m3;mixer, 10 km-ig
szallitas;15;7200;Ft/m3;mixer, 15 km-ig
szallitas_billencs;5;5500;Ft/m3;billenős autó, 5 km-ig
szallitas_billencs;10;6000;Ft/m3;billenős autó, 10 km-ig
szallitas_billencs;15;6500;Ft/m3;billenős autó, 15 km-ig
szivattyu;29;25500;Ft/óra;29 m gémkinyúlás
szivattyu;32;32500;Ft/óra;32 m gémkinyúlás
szivattyu;36;34000;Ft/óra;36 m gémkinyúlás
szivattyu;44;48000;Ft/óra;40-44 m gémkinyúlás
szivattyu_hatotav;29;24;m;vízszintes hatótáv az autó közepétől, FELTEVÉS
szivattyu_hatotav;32;27;m;vízszintes hatótáv az autó közepétől, FELTEVÉS
szivattyu_hatotav;36;31;m;vízszintes hatótáv az autó közepétől, 36 m-es gépek adatlapja alapján
szivattyu_hatotav;44;35;m;vízszintes hatótáv az autó közepétől, FELTEVÉS, 40 m-es gémmel
egyeb;szallitas_tovabbi_5km;900;Ft/m3;15 km felett, minden megkezdett 5 km
egyeb;szallitas_tovabbi_5km_billencs;700;Ft/m3;billenős autó, 15 km felett
egyeb;min_fuvar_m3;7;m3;mixer törtfuvar: ennél kevesebbre is ennyi fuvardíj jár
egyeb;min_fuvar_billencs_m3;6;m3;billenős törtfuvar
egyeb;billencs_m3;10;m3;FELTEVÉS: egy billenős autó rakománya
egyeb;cp_szivattyu_potlek;3500;Ft/m3;CP beton szivattyúzása
egyeb;utdij_gyorsforgalmi;167.3;Ft/km;nettó HU-GO díj 2027, J4 (4 tengely), EURO V; évente frissítendő
egyeb;utdij_fout;118.48;Ft/km;nettó HU-GO díj 2027, J4 (4 tengely), EURO V; évente frissítendő
egyeb;ajanlat_ervenyes_nap;30;nap;ennyi napig érvényes az ajánlat
egyeb;mixer_m3;7;m3;egy mixer forduló; ha a mennyiség nem osztható ezzel, törtfuvar jár
egyeb;szivattyu_m3_ora;25;m3/óra;FELTEVÉS: szivattyú teljesítménye, nincs az árlistában
egyeb;szivattyu_kiallas_helyi;2;óra;20 km-en belül
egyeb;szivattyu_kiallas_videki;4;óra;20 km-en belül
egyeb;szivattyu_kiallas_20km_felett;2;óra;ennyivel több
egyeb;csoberlet;3500;Ft/fm;telepítés nélkül
egyeb;csoberlet_max;100;fm;felette egyedi megállapodás
egyeb;szivattyu_min_ora;4;óra;ki- és beálláson felül
egyeb;teli_felar;3500;Ft/m3;nov. 15 – márc. 15.
egyeb;hetvegi_felar;3500;Ft/m3;szo. 14:00 – hé. 7:00
egyeb;hetvegi_nyitas;60000;Ft/alkalom;60 m3 alatt
egyeb;hetvegi_nyitas_m3;60;m3;
egyeb;kornyezetterhelesi_dij;300;Ft/m3;
egyeb;kornyezeti_felar_osszeadva;1;0 vagy 1;1: minden osztály felára összeadódik, 0: csak a legnagyobb
egyeb;afa;27;%;`;

// A roxit logó a PDF fejlécéhez (PNG, base64)
const LOGO = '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';

/* ---------- Számoló rész: ugyanaz, mint a honlapon ---------- */
const SZIL = ['C8/10','C12/15','C16/20','C20/25','C25/30','C30/37','C35/45','C40/50','C45/55','C50/60'];
// osztály: [legkisebb szilárdság, legkisebb cement kg/m3, legnagyobb v/c, magyarázat]
// Az MSZ 4798:2016 F1 és NAD F1 táblázatának közzétett értékei. Új szabványnál csak ezt kell cserélni.
const SZABV = {
 'XN(H)':['C8/10',165,.90,'Alárendelt, vasalatlan beton, a szilárdság nem lényeges.'],
 'X0b(H)':['C12/15',230,.75,'Vasalatlan beton, káros környezeti hatás nélkül.'],
 'X0v(H)':['C16/20',250,.70,'Vasalt beton, káros környezeti hatás nélkül.'],
 'XC1':['C20/25',260,.65,'Vasalt beton száraz vagy tartósan nedves helyen.'],
 'XC2':['C25/30',280,.60,'Vasalt beton nedves, ritkán száraz helyen, például talajban.'],
 'XC3':['C30/37',280,.55,'Vasalt beton mérsékelten nedves helyen, esőtől védve.'],
 'XC4':['C30/37',300,.50,'Vasalt beton, amely hol ázik, hol kiszárad.'],
 'XD1':['C30/37',300,.55,'Mérsékelten nedves helyen só éri, ez a betonvasat támadja.'],
 'XD2':['C35/45',320,.50,'Klóros vagy sós víz éri, ez a betonvasat támadja.'],
 'XD3':['C35/45',320,.45,'Hol ázik, hol kiszárad, és só is éri.'],
 'XF1':['C30/37',300,.55,'Függőleges felület, amelyet eső és fagy ér.'],
 'XF2':['C25/30',300,.55,'Függőleges felület fagyban, útszóró sóval. Légbuborékképzővel készül.'],
 'XF2(H)':['C35/45',320,.50,'Függőleges felület fagyban, útszóró sóval, légbuborékképző nélkül.'],
 'XF3':['C30/37',320,.50,'Vízszintes, átázó felület, amely megfagy. Légbuborékképzővel készül.'],
 'XF3(H)':['C40/50',340,.45,'Vízszintes, átázó felület, amely megfagy, légbuborékképző nélkül.'],
 'XF4':['C30/37',340,.45,'Átázó felület fagyban, útszóró sóval. Légbuborékképzővel készül.'],
 'XF4(H)':['C40/50',360,.40,'Átázó felület fagyban, útszóró sóval, légbuborékképző nélkül.'],
 'XA1':['C30/37',300,.55,'Enyhén agresszív talaj vagy talajvíz.'],
 'XA2':['C30/37',320,.50,'Mérsékelten agresszív talaj vagy talajvíz.'],
 'XA3':['C35/45',360,.45,'Erősen agresszív talaj vagy talajvíz.'],
 'XA4(H)':['C35/45',320,.45,'Csapadékvíz, csatornavíz vagy trágyalé éri.'],
 'XA5(H)':['C35/45',330,.43,'Agresszív mezőgazdasági vagy ipari szennyvíz éri.'],
 'XA6(H)':['C40/50',345,.40,'Nagyon agresszív ipari szennyvíz éri.'],
 'XK1(H)':['C30/37',310,.50,'Könnyű koptatás: gyalogos és gumiabroncsos forgalom.'],
 'XK2(H)':['C35/45',330,.45,'Erős koptatás: tömör gumikerekes targonca.'],
 'XK3(H)':['C40/50',350,.40,'Igen erős koptatás: acélkerekes targonca.'],
 'XK4(H)':['C45/55',370,.38,'Igen erős koptatás, fokozott felületi pontossággal.'],
 'XV1(H)':['C25/30',300,.55,'Vízzáró beton, 2 méternél kisebb víznyomásra.'],
 'XV2(H)':['C30/37',300,.50,'Vízzáró beton, 2–10 méter víznyomásra.'],
 'XV3(H)':['C30/37',300,.45,'Vízzáró beton, 10 méter fölötti víznyomásra.']};
// Kézi megadás: a legördülők tartalma. Környezeti osztályból csoportonként egy választható.
const DMAX = ['4','8','16','24','32'];
// F1: billenős autóval megy, a többi mixerrel.
const KONZ = {F1:'földnedves, billenős autó',F2:'képlékeny',F3:'lágy, általános',F4:'folyós, falhoz, pumpához',F5:'nagyon folyós'};
// Útépítési előírások
const EUT = {ckt:['e-UT 06.03.53:2025','Kötőanyag nélküli és hidraulikus kötőanyagú burkolatalapok'],cp:['e-UT 06.03.37:2021','Beton- és kompozitburkolatok tervezése és építése']};
const KORNY = {
 x0:['Nincs káros hatás',{'XN(H)':'alárendelt','X0b(H)':'vasalatlan','X0v(H)':'vasalt'}],
 xc:['Vasalt beton nedvessége',{'XC1':'száraz vagy tartósan nedves','XC2':'nedves, ritkán száraz','XC3':'mérsékelten nedves','XC4':'hol ázik, hol kiszárad'}],
 xd:['Klór, só (nem fagy)',{'XD1':'mérsékelten nedves','XD2':'nedves, például uszoda','XD3':'hol ázik, hol kiszárad'}],
 xf:['Fagy és olvasztó só',{'XF1':'függőleges, só nélkül','XF2':'függőleges, sóval','XF2(H)':'sóval, légbuborék nélkül','XF3':'vízszintes, só nélkül','XF3(H)':'só és légbuborék nélkül','XF4':'vízszintes, sóval','XF4(H)':'sóval, légbuborék nélkül'}],
 xa:['Agresszív talaj, víz',{'XA1':'enyhén','XA2':'mérsékelten','XA3':'erősen','XA4(H)':'csatornavíz, trágyalé','XA5(H)':'silólé, szennyvíz','XA6(H)':'nagyon agresszív ipari'}],
 xk:['Kopás',{'XK1(H)':'gumiabroncsos forgalom','XK2(H)':'tömör gumikerék','XK3(H)':'acélkerék','XK4(H)':'nehéz, precíz padló'}],
 xv:['Vízzáróság',{'XV1(H)':'2 m víznyomásig','XV2(H)':'2–10 m','XV3(H)':'10 m fölött'}]};
const KERD = {
 szb:{t:'Melyik szilárdság kell?',h:'A kiviteli terv adja meg.',o:[['C12/15','C12/15'],['C16/20','C16/20']]},
 ckt:{t:'Melyik keverék kell?',h:'A kiviteli terv adja meg.',o:[['2','CKt-2 (C1,5/2)'],['4','CKt-4 (C3/4)']]},
 cp:{t:'Melyik szilárdsági osztály kell?',h:'A kiviteli terv adja meg.',o:[['3','CP 3,5/2,4'],['4','CP 4/2,7']]},
 cpf:{t:'Hogyan építik be?',o:[['1','Finiserrel, F1'],['2','Vibrogerendával, F2'],['3','Kézzel, F3']]},
 vas:{t:'Lesz benne betonvas?',o:[['i','Igen'],['n','Nem']]},
 hely:{t:'Hol lesz a szerkezet?',o:[['b','Száraz belső térben'],['v','Kint, esőtől védve'],['k','Kint, éri az eső']]},
 so:{t:'Szórják majd télen sóval?',h:'Az autó is hordhat rá sót az útról.',o:[['n','Nem'],['i','Igen, előfordulhat']]},
 viz:{t:'Nyomja majd víz?',h:'Például magas talajvíz a pince körül.',o:[['0','Nem'],['1','Igen, 2 méterig'],['2','Igen, 2–10 méter'],['x','Nem tudom']]},
 mely:{t:'Milyen magasan áll benne a víz?',h:'A falmagassághoz igazítjuk. Ha a víz alacsonyabban áll, válasszon mást.',o:[['1','2 méter alatt'],['2','2–10 méter'],['3','10 méter fölött']]},
 talaj:{t:'Mit mutat a talajvizsgálat?',h:'A szulfátos talajvíz megtámadja a betont.',o:[['x','Nincs vizsgálat'],['0','Nem agresszív'],['1','Enyhén agresszív'],['2','Mérsékelten'],['3','Erősen']]},
 klor:{t:'Klóros vagy sós lesz a víz?',o:[['i','Igen, úszómedence'],['n','Nem, víztároló']]},
 fagy:{t:'Átfagyhat télen a nedves beton?',o:[['i','Igen, kültéri'],['n','Nem']]},
 kopas:{t:'Mi jár majd a padlón?',o:[['1','Gyalogos, gumiabroncsos jármű'],['2','Tömör gumikerekes targonca'],['3','Acélkerekes targonca'],['4','Nehéz forgalom, precíz padló']]},
 le:{t:'Mi éri a betont?',o:[['4','Trágyalé, csatornavíz'],['5','Silólé, agresszív szennyvíz']]}};
// A méretek belül mindig milliméterben vannak. Az űrlap a választott egységre számolja át.
const EGYS = {m:1000,cm:10,mm:1};
const EGYSNEV = {m:'méter',cm:'centiméter',mm:'milliméter'};
const ALAK = {t:'Téglalap',h:'Derékszögű háromszög',k:'Kör vagy körcikk',med:'Szögletes tartály',kor:'Kerek tartály'};
const CSOP = {haz:'Magánház',ipar:'Ipari létesítmény',ut:'Útépítési betonok'};
const LISTA = {haz:['alap','lemez','szerelo','pincefal','aljzat','fodem','jarda','udvar','medence'],ipar:['alap','ipari','medence','mezo'],ut:['cp','ckt','szegely']};
// f: alak, db: darab, a/b/c/d: méretek mm-ben (jelentésük a mezok() függvényben), fok: körcikk szöge
const resz = (a,b,c,d,f)=>({f:f||'t',db:1,a,b,c,d:d||'',fok:360});
const ELEM = {
 alap:{n:'Sávalap, pontalap',q:['vas','viz','talaj'],min:'C16/20',teher:1,m:[resz(20000,500,800)],
  k:v=>[v.vas=='i'?'XC2':'X0b(H)',...vizO(v.viz),...talO(v.talaj)]},
 lemez:{n:'Alaplemez',q:['viz','talaj'],teher:1,vas:1,m:[resz(12000,10000,250)],k:v=>['XC2',...vizO(v.viz),...talO(v.talaj)]},
 pincefal:{n:'Pincefal, támfal',q:['viz','talaj'],teher:1,vas:1,d:16,f:'F4',fal:1,m:[resz(30000,2500,250)],k:v=>['XC2',...vizO(v.viz),...talO(v.talaj)]},
 fodem:{n:'Födém, koszorú, pillér',q:['hely'],teher:1,vas:1,d:16,m:[resz(12000,10000,180)],k:v=>({b:['XC1'],v:['XC3'],k:['XC4','XF1']})[v.hely]},
 aljzat:{n:'Belső aljzat',q:['vas'],min:'C16/20',m:[resz(10000,8000,100)],k:v=>[v.vas=='i'?'XC1':'X0b(H)']},
 udvar:{n:'Kocsibeálló, udvar',q:['vas','so'],m:[resz(10000,4000,150)],k:v=>[...(v.vas=='i'?['XC4']:[]),v.so=='i'?'XF4':'XF3']},
 jarda:{n:'Járda, terasz',q:['vas','so'],m:[resz(15000,1200,120)],k:v=>[...(v.vas=='i'?['XC4']:[]),v.so=='i'?'XF4':'XF3']},
 ipari:{n:'Csarnokpadló',q:['kopas','vas'],teher:1,spec:'Padló',m:[resz(30000,18000,200)],k:v=>[...(v.vas=='i'?['XC1']:[]),'XK'+v.kopas+'(H)']},
 medence:{n:'Medence, víztároló',q:['klor','mely','fagy'],teher:1,vas:1,d:16,f:'F4',alak:['med','kor'],m:[resz(8000,4000,1500,250,'med')],
  k:v=>['XC4',...(v.klor=='i'?['XD2']:[]),...(v.fagy=='i'?['XF3']:[]),'XV'+v.mely+'(H)']},
 mezo:{n:'Trágyatároló, siló',q:['le','mely','fagy'],teher:1,vas:1,alak:['kor','med'],m:[resz(12000,3000,250,'','kor')],k:v=>['XC4',...(v.fagy=='i'?['XF3']:[]),'XA'+v.le+'(H)','XV'+v.mely+'(H)']},
 cp:{n:'Beton útburkolat (CP)',ut:1,q:['cp','cpf'],m:[resz(50000,6000,220)]},
 ckt:{n:'Hidraulikus kötőanyagú útalap (CKt)',ut:1,q:['ckt'],m:[resz(50000,6000,200)]},
 szegely:{n:'Szegélybeton',valaszt:1,f:'F1',q:['szb'],vas:0,m:[resz(100000,400,200)],k:()=>['X0b(H)']},
 szerelo:{n:'Szerelőbeton, kitöltés',q:[],vas:0,f:'F2',m:[resz(12000,10000,80)],k:()=>['XN(H)']}};
const BED = {cs:'Mixerből, csúszdán',ta:'Talicskával'};
const ALAPV = {vas:'i',hely:'b',so:'i',viz:'0',mely:'1',talaj:'x',klor:'i',fagy:'i',kopas:'1',le:'4',ckt:'4',cp:'4',cpf:'2',szb:'C12/15'};
function vizO(x){return x=='1'||x=='2'?['XV'+x+'(H)']:[]}
function talO(x){return +x>0?['XA'+x]:[]}
const nagyobb=(a,b)=>SZIL.indexOf(a)>=SZIL.indexOf(b)?a:b;
function num(x){const n=typeof x=='number'?x:parseFloat(String(x==null?'':x).replace(/[\s\u00a0\u202f]/g,'').replace(',','.'));return Number.isFinite(n)?n:NaN}
function fmt(n,d=0){let[e,t]=Math.abs(+n).toFixed(d).split('.');e=e.replace(/\B(?=(\d{3})+$)/g,'\u00a0');t=(t||'').replace(/0+$/,'');return(n<0?'−':'')+e+(t?','+t:'')}

const alakok=elem=>(ELEM[elem].alak||[]).concat(['t','h','k']);
// Milyen mezők tartoznak az alakhoz: [kulcs, felirat]
function mezok(elem,f){const E=ELEM[elem];
 return f=='med'?[['a','Külső hossz'],['b','Külső szélesség'],['c','Falmagasság'],['d','Fal és alj vastagsága']]:f=='kor'?[['a','Külső átmérő'],['b','Magasság'],['c','Fal és alj vastagsága']]
 :f=='k'?[['a','Sugár'],['c',E.fal||elem!='alap'?'Vastagság':'Mélység'],['fok','Szög, fok']]:[['a','Hossz'],['b',f=='h'?'Másik befogó':E.fal?'Magasság':'Szélesség'],['c',elem=='alap'?'Mélység':'Vastagság']]}
const jo=x=>typeof x=='number'&&x>0&&x<=1e6;
// Hibás vagy hiányzó méretek egy részben. Amíg van ilyen, nincs ár.
function reszHiba(elem,r,i){const n=reszNev(i)+' rész: ',h=[];
 for(const[k,t]of mezok(elem,r.f))if(k=='fok'?!(typeof r.fok=='number'&&r.fok>0&&r.fok<=360):!jo(r[k]))h.push(n+(k=='fok'?'a szög 1 és 360 fok közötti legyen':(r[k]===''||r[k]==null?'hiányzik: ':'hibás: ')+t.toLowerCase()));
 if(!(Number.isInteger(r.db)&&r.db>=1&&r.db<=999))h.push(n+'a darabszám egész szám legyen, 1 és 999 között');
 if(!h.length&&!(reszM3(r)>0))h.push(n+'a fal vastagabb, mint ami a külső méretbe belefér');
 return h}
// kob: a vevő közvetlenül a köbmétert adta meg, ilyenkor a méretek nem számítanak. null: méretekből számolunk.
const kobHiba=t=>typeof t.kob=='number'&&t.kob>0&&t.kob<=5000?[]:[(t.kob===''?'hiányzik':'hibás')+': mennyiség m³-ben'];
const meretSorok=t=>t.kob!=null?[]:t.sorok;
const tetelHiba=t=>[...(t.kob!=null?kobHiba(t):t.sorok.flatMap((r,i)=>reszHiba(t.elem,r,i))),...(t.kezi&&!Object.keys(t.kezi.k).length?['válasszon legalább egy környezeti osztályt']:[])];
// Kézi beton: {sz, d, f, k:{csoport: osztály}}. Üres, ha az ajánlást kéri a vevő.
function tisztitKezi(z){if(!z||typeof z!='object')return null;const k={};
 for(const g in KORNY)if(z.k&&Object.hasOwn(KORNY[g][1],String(z.k[g])))k[g]=z.k[g];
 return{sz:SZIL.includes(z.sz)?z.sz:'C25/30',d:DMAX.includes(String(z.d))?String(z.d):'24',f:Object.hasOwn(KONZ,String(z.f))?z.f:'F3',k}}
function keziAjanlasbol(A){const k={};for(const g in KORNY)for(const x of A.k)if(KORNY[g][1][x])k[g]=x;return{sz:A.sz,d:String(A.d),f:A.f,k}}
// Csak ismert választ és számot enged tovább, így a szerver is megbízhat benne.
function tisztitTetel(t){const el=String(t&&t.elem);if(!Object.hasOwn(ELEM,el))throw new Error('Ismeretlen szerkezet.');
 const E=ELEM[el],csop=Object.hasOwn(CSOP,String(t.csop))?t.csop:'haz';if(!LISTA[csop].includes(el))throw new Error('Ismeretlen szerkezet.');
 const v={...ALAPV};for(const q in KERD)if(t.v&&KERD[q].o.some(o=>o[0]===t.v[q]))v[q]=t.v[q];
 const sz=x=>typeof x=='number'&&Number.isFinite(x)?x:'',al=alakok(el);
 const sorok=(Array.isArray(t.sorok)&&t.sorok.length?t.sorok:E.m).slice(0,20).map(r=>({f:al.includes(r&&r.f)?r.f:al[0],db:sz(r&&r.db),a:sz(r&&r.a),b:sz(r&&r.b),c:sz(r&&r.c),d:sz(r&&r.d),fok:sz(r&&r.fok)}));
 return{csop,elem:el,v,sorok,kob:t.kob==null?null:sz(t.kob),kezi:E.ut?null:tisztitKezi(E.valaszt&&t.kezi?{...t.kezi,f:E.f}:t.kezi),terv:!E.valaszt&&SZIL.includes(t.terv)?t.terv:'',raah:!!t.raah,...(t.np?{np:true}:{})}}
// Melyik tétel megy pumpával: a billenős autós (F1) soha, a többi, ha a vevő nem vette ki. Egyetlen tételnél nincs mit választani.
const pumpas=(x,tet)=>!billencs(x.A)&&!(tet.length>1&&x.t.np);
// A térkép nem találta meg a beírt utcát. t: u = nincs ilyen utca, m = más utcát talált (nev)
const gondJo=g=>g&&(g.t=='u'||g.t=='m')?{t:g.t,nev:String(g.nev||'').slice(0,80)}:null;
function tisztit(s){s=s||{};
 return{tetelek:(Array.isArray(s.tetelek)?s.tetelek:[]).slice(0,100).map(tisztitTetel),u:Object.hasOwn(EGYS,String(s.u))?s.u:'cm',bed:Object.hasOwn(BED,String(s.bed))?s.bed:'cs',pumpa:s.pumpa=='i'?'i':'n',tav:num(s.tav),cso:csoMeter(s.cso),cim:cimTisztit(s.cim),km:num(s.km),mod:['t','b','k'].includes(s.mod)?s.mod:'k',kozel:!!s.kozel,ut:['t','x','a','c'].includes(s.ut)?s.ut:'',nap:String(s.nap||'').slice(0,12),ido:IDOK.includes(String(s.ido))?String(s.ido):'',helyszin:Object.fromEntries(Object.keys(HELYSZIN).map(k=>[k,['i','n','x'].includes(s.helyszin&&s.helyszin[k])?s.helyszin[k]:'']))}}
// Kért kezdési óra. Üres: egyeztetés szerint.
const IDOK=['6','7','8','9','10','11','12','13','14','15','16','17'];
const IGN={i:'igen',n:'nem',x:'nem tudom'};
const HELYSZIN={mixer:{t:'Odafér a 32 tonnás betonmixer?',h:'Kb. 10 m hosszú, 2,5 m széles és 4 m magas. Kapu, kanyar és ág is számít.'},pumpa:{t:'Van szabad hely a betonpumpának?',h:'A pumpa letalpal, ehhez az autó mellett is sík, teherbíró hely kell.'},vezetek:{t:'Van villanyvezeték a közelben?',h:'Az utcán, a telken vagy a ház felett. A pumpa gémje miatt fontos.'}};
// Hétvégi pótlék: szombat 14 órától hétfő 7 óráig
function hetvege(nap,ido){const h=hetNap(nap),o=ido?+ido:NaN;return h==0||h==6&&o>=14||h==1&&o<7}
// Magyar munkaszüneti napok. A húsvéthoz kötötteket évente számoljuk.
function unnep(n){const[y,m,d]=String(n).split('-').map(Number),f={'1-1':'újév','3-15':'nemzeti ünnep','5-1':'a munka ünnepe','8-20':'nemzeti ünnep','10-23':'nemzeti ünnep','11-1':'mindenszentek','12-24':'szenteste','12-25':'karácsony','12-26':'karácsony'}[m+'-'+d];if(f)return f;
 const a=y%19,b=Math.floor(y/100),c=y%100,g=Math.floor((8*b+13)/25),h=(19*a+b-Math.floor(b/4)-g+15)%30,l=(32+2*(b%4)+2*Math.floor(c/4)-h-c%4)%7,q=Math.floor((a+11*h+22*l)/451),x=h+l-7*q+114,husvet=Date.UTC(y,Math.floor(x/31)-1,x%31+1),k=Math.round((Date.UTC(y,m-1,d)-husvet)/864e5);
 return{'-2':'nagypéntek','1':'húsvéthétfő','50':'pünkösdhétfő'}[k]||''}
const napUtan=(n,k)=>{const d=new Date(n+'T00:00:00Z');d.setUTCDate(d.getUTCDate()+k);return d.toISOString().slice(0,10)};
const napSzoveg=n=>n.replace(/-/g,'. ')+'.';
// Az ajánlat eddig érvényes. Az árlista egyeb/ajanlat_ervenyes_nap sora állítja, alapból 30 nap.
const ervenyes=(ma,L)=>napSzoveg(napUtan(ma,L.egyeb.ajanlat_ervenyes_nap||30));
// HU-GO útdíj egy fordulóra (oda-vissza), nettó Ft. ud: [gyorsforgalmi km, főút km] a teljes fordulón.
// Alapból a 2027-es díj: J4 (4 tengely), EURO V, településközi szakasz, infrastruktúra- és külsőköltségdíjjal, áfa nélkül.
const utdijFt=(ud,L)=>Math.round((ud[0]*(L.egyeb.utdij_gyorsforgalmi||167.3)+ud[1]*(L.egyeb.utdij_fout||118.48))/10)*10;
// ma: mai nap ÉÉÉÉ-HH-NN alakban. Csak jövőbeli, legfeljebb egy évvel későbbi, valódi nap jó.
function napHiba(n,ma){const m=/^(\d{4})-(\d\d)-(\d\d)$/.exec(n||'');if(!m)return'Adja meg a betonozás napját.';
 const d=new Date(+m[1],m[2]-1,+m[3]);if(d.getMonth()!=m[2]-1||d.getDate()!=+m[3])return'Ilyen nap nincs a naptárban.';
 if(n<=ma)return'A betonozás napja csak a mai napnál későbbi lehet.';
 if(n>(+ma.slice(0,4)+1)+ma.slice(4))return'Legfeljebb egy évre előre lehet napot választani.';
 const u=unnep(n);if(!u)return'';let k=n;do k=napUtan(k,1);while(unnep(k)||[0,6].includes(new Date(k).getUTCDay()));
 return`Ezen a napon ünnep van (${u}), nem szállítunk. A következő munkanap: ${napSzoveg(k)}`}
// A vevő által kért pumpacső hossza egész méterben. Üresen 0, hibásnál NaN.
function csoMeter(x){const t=String(x==null?'':x).trim();if(!t)return 0;return/^\d{1,5}([.,]\d+)?$/.test(t)?Math.ceil(num(t)):NaN}
function cimTisztit(c){c=c||{};const x=(v,n)=>String(v==null?'':v).replace(/\s+/g,' ').trim().slice(0,n);const p=pontJo(c.pont);return{irsz:x(c.irsz,4),telep:x(c.telep,60),utca:x((c.utca??'')+(c.hsz?' '+c.hsz:''),120),...(p?{pont:p}:{})}}
// A térképen megjelölt hely [szélesség, hosszúság], csak Magyarország környékén
function pontJo(p){return Array.isArray(p)&&p.length==2&&p.every(x=>typeof x=='number')&&p[0]>45.7&&p[0]<48.6&&p[1]>16&&p[1]<23?p.map(x=>+x.toFixed(6)):null}
function cimHiba(c){return!/^[1-9]\d{3}$/.test(c.irsz)?'Az irányítószám négy számjegy.':!c.telep?'Adja meg a települést.':!/\d/.test(c.utca)||c.utca.length<4?'Adja meg az utcát és a házszámot, vagy a helyrajzi számot.':''}
// Közúti távolság a település központjáig, km. Csak addig kell, amíg nincs bekötve a szerver.
// Forrás: OpenStreetMap-útvonaltervező, a leggyorsabb úton.
const TAVOK = {'kecskemét':3.7,'szentkirály':16.4,'nyárlőrinc':16.4,'városföld':11.3,'helvécia':13,'ballószög':13.9,'kerekegyháza':27.4,'kunbaracs':36.2,'ladánybene':26.9,'lajosmizse':20.2,'felsőlajos':38.6,'tiszaug':30.2,'lakitelek':23.9,'tiszaalpár':30.1,'izsák':37.9,'páhi':47.6,'ágasegyháza':28.7,'orgovány':30.2,'jakabszállás':19.2,'szabadszállás':46.4,'fülöpszállás':45.7,'kunpeszér':44.9,'kunadacs':45.3,'kiskunfélegyháza':24.9,'gátér':34.1,'pálmonostora':48.6,'petőfiszállás':39.6,'bugac':41.4,'bugacpusztaháza':30.3,'kunszállás':20.9,'fülöpjakab':24.2,'tiszakécske':31.3,'móricgát':39.4,'kaskantyú':53.2,'bócsa':38.9,'hernád':49.8,'örkény':49.5,'táborfalva':42.7,'cegléd':36.1,'nyársapát':30.7,'csemő':34.7,'mikebuda':49.5,'ceglédbercel':47.9,'kőröstetétlen':36,'törtel':36.9,'nagykőrös':20.7,'kocsér':21.9,'abony':46.3};
function tavBecsles(c){const t=c.telep.toLocaleLowerCase('hu');return Object.hasOwn(TAVOK,t)&&!(t=='kecskemét'&&c.irsz!='6000')?TAVOK[t]:null}
function cimSzoveg(c){return`${c.irsz} ${c.telep}, ${c.utca}`}
// Kecskemét közigazgatási területe (Hetényegyházával és Méntelekkel): helyi pumpa-kiállás
function helyi(c){return/^kecskem[ée]t/i.test(c.telep)||['6000','6008','6044'].includes(c.irsz)}
const tized=x=>Math.round(num(x)*10)/10;
// Szállítási övezetek az árlistából: 0–5, 5,1–10, 10,1–15 km, utána 5 km-enként
function ovezetek(L,db,b){const S=b?L.szallitas_billencs:L.szallitas,z=Object.keys(S).map(Number).sort((a,b)=>a-b),o=z.map((x,i)=>({tol:i?z[i-1]:0,ig:x,dij:S[x]})),t=b?L.egyeb.szallitas_tovabbi_5km_billencs:L.egyeb.szallitas_tovabbi_5km;
 while(o.length&&t&&o.length<db){const u=o.at(-1);o.push({tol:u.ig,ig:u.ig+5,dij:u.dij+t})}
 return o.map(x=>({...x,nev:`${x.tol?fmt(x.tol+.1,1):0}–${x.ig} km`}))}
function ovezet(km,L,b){const k=tized(km);return k>=0&&k<=100?ovezetek(L,20,b).find(x=>x.ig>=k):undefined}
const pumpaNev=k=>(k=='44'?'40–44':k)+' m-es';
// A legkisebb pumpa, amelyik elér a megadott távolságra. Ha egyik sem, a legnagyobb, csőtoldással.
function pumpaValaszt(tav,L,kert){const t=num(tav),g=Object.keys(L.szivattyu).filter(k=>L.szivattyu_hatotav[k]>0).sort((a,b)=>L.szivattyu_hatotav[a]-L.szivattyu_hatotav[b]);
 if(!(t>0)||!g.length)return null;
 const j=g.find(k=>L.szivattyu_hatotav[k]>=t)||g.at(-1),kell=Math.max(0,Math.ceil(t-L.szivattyu_hatotav[j])),cso=Math.max(kell,kert||0);
 return{kod:j,cso,kell,oradij:L.szivattyu[j],tul:cso>(L.egyeb.csoberlet_max||0)}}
function reszM3(r){
 const a=r.a/1000,b=r.b/1000,c=r.c/1000,d=r.d/1000;let v=0;
 if(r.f=='t')v=a*b*c;
 else if(r.f=='h')v=a*b/2*c;
 else if(r.f=='k')v=a*a*Math.PI*r.fok/360*c;
 else if(r.f=='med')v=2*d<Math.min(a,b)?a*b*d+2*(a+b-2*d)*c*d:0;         // alj + körbefutó fal
 else if(r.f=='kor'){const R=a/2;v=c<R?Math.PI*R*R*c+Math.PI*(R*R-(R-c)*(R-c))*b:0} // alj + gyűrűfal
 v*=r.db;return Number.isFinite(v)&&v>0?v:0}
function terfogat(s){if(s.kob!=null)return{r:[],a:s.kob,m3:Math.ceil(s.kob*2-1e-9)/2};const r=s.sorok.map(reszM3),a=r.reduce((x,y)=>x+y,0);return{r,a,m3:Math.ceil(a*(s.raah?1.05:1)*2-1e-9)/2}}
const reszVastag=r=>r.f=='med'?r.d:r.c;
// A vevő által megadott beton. Nem írjuk felül, de jelezzük, ha a szabvány értékei alatt marad.
function keziBeton(s){
 const E=ELEM[s.elem],z=s.kezi,k=Object.keys(KORNY).map(g=>z.k[g]).filter(Boolean),fig=[];
 let szabv='C8/10',cem=0,vc=9;for(const x of k){const r=SZABV[x];szabv=nagyobb(szabv,r[0]);cem=Math.max(cem,r[1]);vc=Math.min(vc,r[2])}
 if(SZIL.indexOf(z.sz)<SZIL.indexOf(szabv))fig.push(`A választott ${z.sz} gyengébb, mint ami a megadott környezeti osztályokhoz tartozik. Ehhez legalább ${szabv} kell.`);
 const vas=E.vas??(z.k.xc||z.k.xd||z.k.x0=='X0v(H)'?1:0);
 if(z.k.x0&&k.length>1)fig.push(`A ${z.k.x0} azt jelenti, hogy a betont nem éri káros hatás, a többi választott osztály viszont igen. Ellenőrizze.`);
 else if(E.vas&&k.length&&!z.k.xc&&!z.k.xd&&z.k.x0!='X0v(H)')fig.push('Ez a szerkezet vasalt szokott lenni, de nem választott hozzá XC osztályt. Ellenőrizze.');
 const h=Math.min(...meretSorok(s).map(reszVastag).filter(x=>typeof x=='number'&&x>0))/(vas?4:3),jod=DMAX.filter(x=>+x<=h).at(-1);
 if(+z.d>h)fig.push(jod?`A ${z.d} mm-es szemcse nagy ehhez a vastagsághoz, legfeljebb ${jod} mm javasolt.`:'Ilyen vékony rétegbe hagyományos beton nem ajánlott.');
 if(E.teher)fig.push('Ez teherhordó szerkezet lehet. A betont a statikus terv szerint adja meg.');
 if(k.some(x=>/^XA/.test(x)))fig.push('Agresszív közegnél a cement fajtáját is ki kell választani. Betontechnológusunk egyeztet Önnel.');
 if(k.includes('XV3(H)')||k.includes('XK4(H)')||k.includes('XA6(H)'))fig.push('Különleges beton, egyedi receptet igényel.');
 return{k,sz:z.sz,szabv,cem,vc,d:z.d,f:z.f,vas,spec:E.spec,fig,kezi:1,jel:[z.sz,...k,z.d,z.f]}}
// Útépítési keverék: az útügyi előírás szerinti jel, környezeti osztály nélkül
function utBeton(s){const ckt=s.elem=='ckt',f=ckt?'F1':'F'+s.v.cpf,sz=ckt?'CKt-'+s.v.ckt:s.v.cp=='4'?'CP 4/2,7':'CP 3,5/2,4';
 return{ut:1,k:[],sz,szabv:sz,cem:0,vc:9,d:ckt?'':'22',f,eloiras:EUT[s.elem],
  fig:[ckt?'A keveréket, a rétegvastagságot és a tömörséget az úttervező adja meg az előírás szerint.':'A rétegvastagságot, a környezeti osztályt (például XF4) és a hézagkiosztást az úttervező adja meg.'],
  jel:ckt?[`${sz} (${s.v.ckt=='4'?'C3/4':'C1,5/2'})`]:[sz,'22',f]}}
const billencs=A=>A.f=='F1';
function ajanl(s){
 if(ELEM[s.elem].ut)return utBeton(s);
 if(s.kezi)return keziBeton(s);
 const E=ELEM[s.elem],v=s.v,vas=E.vas??(v.vas=='i'?1:0),k=E.k(v);
 let sz=(E.valaszt?v.szb:E.min)||'C8/10',cem=0,vc=9;
 for(const x of k){const r=SZABV[x];sz=nagyobb(sz,r[0]);cem=Math.max(cem,r[1]);vc=Math.min(vc,r[2])}
 const szabv=sz,fig=[];
 if(s.terv){if(SZIL.indexOf(s.terv)<SZIL.indexOf(szabv))fig.push(`A tervben ${s.terv} szerepel, de a megadott környezethez legalább ${szabv} tartozik. Egyeztessen a tervezővel.`);sz=nagyobb(sz,s.terv)}
 else if(E.teher)fig.push('Ez teherhordó szerkezet lehet. A szilárdságot a statikusnak kell megadnia, ez csak a környezet szerinti alsó határ.');
 const vek=Math.min(...meretSorok(s).map(reszVastag).filter(x=>typeof x=='number'&&x>0)),h=vek/(vas?4:3);
 let d=h>=24?24:h>=16?16:8;d=Math.min(d,E.d||24);
 if(h<8)fig.push('Ilyen vékony rétegbe hagyományos beton nem ajánlott. Esztrichet vagy habarcsot érdemes választani.');
 const f=E.f||'F3';
 if(E.valaszt)fig.push('Ez a szegélykő alá és mögé kerülő beton, a szegélykő nincs az árban.','A beton alakját és a környezeti osztályt az úttervező adja meg. Vasalatlan betonnal számoltunk.');
 if(E.q.includes('viz')&&v.viz=='x')fig.push('A talajvíz szintjét tisztázni kell. Magas talajvíznél vízzáró beton szükséges.');
 if(k.some(x=>/^XA/.test(x)))fig.push('Agresszív közegnél a cement fajtáját is ki kell választani. Betontechnológusunk egyeztet Önnel.');
 if(k.includes('XV3(H)')||k.includes('XK4(H)'))fig.push('Különleges beton, egyedi receptet igényel.');
 return{k,sz,szabv,cem,vc,d,f,vas,spec:E.spec,fig,jel:[sz,...k,String(d),f]}}
function csvOlvas(t){t=t.replace(/^\uFEFF/,'');const e=t.split('\n')[0].includes(';')?';':',';
 return t.split(/\r?\n/).slice(1).filter(x=>x.trim()).map(x=>x.split(e).map(c=>c.trim().replace(/^"|"$/g,'')))}
function arlista(sorok){const L={alap:{},ut:{},konzisztencia:{},dmax:{},kornyezet:{},specialis:{},szallitas:{},szallitas_billencs:{},szivattyu:{},szivattyu_hatotav:{},egyeb:{}},hiba=[];
 sorok.forEach(r=>{const g=String(r[0]).trim().toLowerCase(),k=String(r[1]).trim(),a=num(r[2]);
  if(!Object.hasOwn(L,g))hiba.push(`Ismeretlen csoport: ${g}`);else if(Number.isNaN(a))hiba.push(`Hibás ár: ${g} ${k}`);else L[g][k]=a});
 for(const x of['mixer_m3','min_fuvar_m3','afa'])if(!(L.egyeb[x]>0))hiba.push(`Hiányzik: egyeb ${x}`);
 if(!Object.keys(L.alap).length)hiba.push('Hiányoznak az alapárak.');
 return{L,hiba}}
const ketJegy=x=>x.toFixed(2).replace('.',',');
// Téli pótlék november 15. és március 15. között jár, mindkét napot beleértve
function telen(n){const m=/^\d+-(\d+)-(\d+)$/.exec(n||'');if(!m)return false;const x=+m[1]*100+ +m[2];return x>=1115||x<=315}
function hetNap(n){const m=/^(\d+)-(\d+)-(\d+)$/.exec(n||'');return m?new Date(+m[1],m[2]-1,+m[3]).getDay():-1}
// Egy tétel: saját beton, köbméter és nettó betonár
function tetelAraz(t,L){
 const A=ajanl(t),T=terfogat(t),hibak=tetelHiba(t),hi=[],V=hibak.length?0:T.m3,e=L.egyeb;
 const kell=(g,k)=>{const x=L[g][k];if(x===undefined)hi.push(`${g} ${k}`);return x||0};
 let kf=A.k.map(x=>[x+' környezeti osztály',kell('kornyezet',x)]);
 if(!e.kornyezeti_felar_osszeadva&&kf.length)kf=[kf.reduce((a,b)=>b[1]>a[1]?b:a)];
 const r=A.ut?[[`${A.sz} keverék${A.d?', 22/F2':''}`,kell('ut',A.sz)],...(A.d?[[`Konzisztencia, ${A.f}`,kell('konzisztencia',A.f)]]:[])]:[[`${A.sz} alapbeton, 24/F2`,kell('alap',A.sz)],[`Konzisztencia, ${A.f}`,kell('konzisztencia',A.f)],[`Szemcseméret, ${A.d} mm`,kell('dmax',A.d)],...kf];
 if(A.spec)r.push([`${A.spec}beton felár`,kell('specialis',A.spec)]);
 const egys=r.reduce((a,x)=>a+x[1],0),jel=A.jel.join(' – ');
 return{t,A,T,V,hibak,hi,egys,resz:r.filter(x=>x[1]),ar:Math.round(V*egys),jel,fajta:jel+(A.spec?` (${A.spec.toLowerCase()}beton)`:''),nev:ELEM[t.elem].n}}
// A teljes rendelés. A különböző betonok külön mixerben mennek, ezért a fuvar betonfajtánként számolódik.
function araz(R,tet,L){
 const V=tet.reduce((a,x)=>a+x.V,0),t=[],hi=[...new Set(tet.flatMap(x=>x.hi))],kell_=[],meg=[],e=L.egyeb,be=(n,x,g)=>{if(x)t.push([n,Math.round(x),g])};
 if(!(V>0))return{V:0,t,hi,kell:kell_,meg,netto:0,afa:0,afaSz:e.afa,brutto:0};
 tet.forEach((x,i)=>be(`${tet.length>1?i+1+'. tétel, ':''}${x.nev}: ${fmt(x.V,1)} m³ × ${fmt(x.egys)} Ft`,x.ar,'Beton'));
 const km=tized(R.km),ov=ovezet(km,L),ovb=ovezet(km,L,1);
 if(!(km>=0))kell_.push('szállítás');else if(!ov)hi.push('szállítás erre a távolságra');
 else{const fajtak=new Map();for(const[i,x]of tet.entries()){const q=fajtak.get(x.fajta)||{v:0,b:billencs(x.A),n:[]};q.v+=x.V;q.n.push(i+1+'.');fajtak.set(x.fajta,q)}
  let kism=false,kisb=false,fordulo=0;
  for(const{v,b,n}of fajtak.values()){
   // b: billenős autó (F1 és CKt), különben mixer. A rakománynál kisebb utolsó fuvar törtfuvar.
   const rak=b?e.billencs_m3:e.mixer_m3,min=b?e.min_fuvar_billencs_m3:e.min_fuvar_m3,o=b?ovb:ov;
   if(!(rak>0&&min>0&&o)){hi.push('szállítás billenős autóval');continue}
   const teli=Math.floor(v/rak),mar=v-teli*rak,fuv=teli+(mar>0?1:0),tort=mar>0?Math.max(0,min-mar):0,ut=fajtak.size>1?` (${n.join(', ')} tétel)`:'';
   fordulo+=fuv;
   be(`Szállítás ${b?'billenős autóval':'mixerrel'}, ${o.nev} övezet, ${fuv} fuvar, ${fmt(v,1)} m³ × ${fmt(o.dij)} Ft${ut}`,v*o.dij,'Szállítás');
   if(tort){if(b)kisb=true;else kism=true;be(`Törtfuvar ${b?'billenős autóval':'mixerrel'}, ${fmt(tort,1)} m³ különbözet ${fmt(min)} m³-ig × ${fmt(o.dij)} Ft${ut}`,tort*o.dij,'Szállítás')}}
  const ud=R.ud?utdijFt(R.ud,L):0;be(`Útdíj, ${fordulo} fuvar oda-vissza × ${fmt(ud)} Ft`,fordulo*ud,'Szállítás');
  if(!R.ud)meg.push('Az útdíj nincs az árban, az üzem egyezteti.');else if(ud)meg.push('Az útdíj számított érték a HU-GO díjtételeivel, négytengelyes, EURO V-ös autóra.');
  if(fajtak.size>1)meg.push('A különböző betonok külön autóban érkeznek, ezért a fuvardíj betonfajtánként jár.');
  if(kism)meg.push(`Törtfuvar: egy mixer forduló ${fmt(e.mixer_m3)} m³. Ha a mennyiség nem osztható ${fmt(e.mixer_m3)}-tel, az utolsó fordulónál is ${fmt(e.min_fuvar_m3)} m³ fuvardíja jár.`);
  if(kisb)meg.push(`Törtfuvar: billenős autóval ${fmt(e.min_fuvar_billencs_m3)} m³-nél kisebb fuvarnál is ${fmt(e.min_fuvar_billencs_m3)} m³ fuvardíja jár.`);
  if(R.mod=='k')meg.push('A távolságot a megrendelő becsülte, az üzem ellenőrzi.');
  else if(R.mod=='b')meg.push('A távolság a település központjáig számított becslés, az üzem ellenőrzi.');
  else if(R.ut=='x')meg.push('A címhez a térkép szerint nem vezet 32 tonnás teherautóval szabályosan járható út. A távolság személyautós útvonal, a megközelítést és a behajtási engedélyt az üzem egyezteti.');
  else if(R.ut=='c')meg.push('A térkép teherautós korlátozást jelez az úton. A legrövidebb úttal, célforgalomként számoltunk, a megközelítést az üzem ellenőrzi.');
  else if(R.ut=='a')meg.push('A távolság személyautós útvonal. A súlykorlátozásokat az üzem ellenőrzi, ez módosíthatja a fuvardíjat.');
  if(R.mod=='t'&&R.gond)meg.push(R.gond.t=='u'?'A megadott utcát a térkép nem találja, ezért a távolság csak a település központjáig mért becslés. A címet az üzem egyezteti.':`A térkép a megadott utca helyett ezt találta: ${R.gond.nev}. A címet az üzem egyezteti.`);
  else if(R.mod=='t'&&R.ut!='x'&&R.kozel)meg.push('A térkép a házszámot nem ismeri, a távolság közelítő.')}
 const po=(n,d)=>be(`${n}, ${fmt(V,1)} m³ × ${fmt(d||0)} Ft`,V*(d||0),'Díjak és pótlékok');
 po('Környezetterhelési díj',e.kornyezetterhelesi_dij);
 if(telen(R.nap))po('Téli pótlék (nov. 15. – márc. 15.)',e.teli_felar);
 if(hetvege(R.nap,R.ido)){po('Hétvégi pótlék',e.hetvegi_felar);if(V<(e.hetvegi_nyitas_m3||0))be('Hétvégi nyitás díja',e.hetvegi_nyitas,'Díjak és pótlékok')}
 if(hetNap(R.nap)==6&&!R.ido)meg.push('Szombaton 14 óra után hétvégi pótlék is jár.');
 let pu=null;
 if(R.pumpa=='i'){const PV=tet.filter(x=>pumpas(x,tet)).reduce((a,x)=>a+x.V,0),CP=tet.filter(x=>x.A.ut&&pumpas(x,tet)).reduce((a,x)=>a+x.V,0);pu=pumpaValaszt(R.tav,L,R.cso);
  if(!pu)kell_.push('pumpa');
  else if(pu.tul)hi.push(pu.kell>(e.csoberlet_max||0)?'betonpumpa ekkora távolságra':`${fmt(e.csoberlet_max)} m-nél hosszabb pumpacső`);
  else{const n=`Betonpumpa, ${pumpaNev(pu.kod)}`,ki=(helyi(R.cim)?e.szivattyu_kiallas_helyi:e.szivattyu_kiallas_videki)+(km>20?e.szivattyu_kiallas_20km_felett||0:0),mu=Math.max(e.szivattyu_min_ora||0,Math.ceil(PV/(e.szivattyu_m3_ora||25)));
   be(`${n}, ki- és beállás ${fmt(ki)} óra × ${fmt(pu.oradij)} Ft`,ki*pu.oradij,'Betonpumpa');be(`${n}, munkaidő ${fmt(mu)} óra × ${fmt(pu.oradij)} Ft`,mu*pu.oradij,'Betonpumpa');
   if(pu.cso)be(`Pumpacső bérlete, ${fmt(pu.cso)} m × ${fmt(e.csoberlet||0)} Ft`,pu.cso*(e.csoberlet||0),'Betonpumpa');
   if(CP)be(`CP beton szivattyúzási pótléka, ${fmt(CP,1)} m³ × ${fmt(e.cp_szivattyu_potlek||0)} Ft`,CP*(e.cp_szivattyu_potlek||0),'Betonpumpa');
   if(tet.some(x=>billencs(x.A)))meg.push('Az F1-es, billenős autóval szállított beton nem szivattyúzható.');if(PV<V)meg.push(`A pumpa díja ${fmt(PV,1)} m³ betonra szól.`);
   meg.push('A pumpa díja a tényleges üzemidő szerint alakul. A gép méretét a helyszín ismeretében a diszpécser hagyja jóvá.');
   if(pu.kell)meg.push('A gém nem ér el a legtávolabbi pontig, ezért csővezeték is kell.');if(pu.cso)meg.push('A pumpacső lerakása nincs az árban.');
   if(!cimHiba(R.cim)&&!helyi(R.cim))meg.push('Kecskeméten kívül a pumpa útdíja külön tétel.')}}
 const netto=t.reduce((a,x)=>a+x[1],0),afa=Math.round(netto*e.afa/100);
 return{V,t,hi,kell:kell_,meg,ov,pu,netto,afa,afaSz:e.afa,brutto:netto+afa}}
function reszNev(i){return String.fromCharCode(65+i)}
const ki=(mm,u)=>String(+(mm/EGYS[u]).toFixed(6)).replace('.',',');
// Egy rész méretei szövegben, a választott mértékegységben
function meretSzoveg(elem,r,u){const x=v=>typeof v=='number'?fmt(v/EGYS[u],6):'?';
 return(r.db>1?r.db+' db, ':'')+(r.f=='med'?`${x(r.a)} × ${x(r.b)} ${u}, falmagasság ${x(r.c)} ${u}, fal és alj ${x(r.d)} ${u}`:r.f=='kor'?`Ø ${x(r.a)} ${u}, magasság ${x(r.b)} ${u}, fal és alj ${x(r.c)} ${u}`:r.f=='k'?`sugár ${x(r.a)} ${u}, ${fmt(r.fok||0,1)}°, vastagság ${x(r.c)} ${u}`
 :ELEM[elem].fal&&r.f=='t'?`hossz ${x(r.a)} ${u}, magasság ${x(r.b)} ${u}, vastagság ${x(r.c)} ${u}`:`${r.f=='h'?'háromszög, ':''}${x(r.a)} × ${x(r.b)} × ${x(r.c)} ${u}`)}
// Egy tétel méretei szövegben
const meretei=(t,u,j)=>t.kob!=null?[`megadott mennyiség: ${fmt(t.kob,2)} m³`]:t.sorok.map((r,i)=>(t.sorok.length>1?reszNev(i)+(j||': '):'')+meretSzoveg(t.elem,r,u));
const NAPOK=['vasárnap','hétfő','kedd','szerda','csütörtök','péntek','szombat'];
// Egy helyen áll össze, mi kerül az ajánlatba: ebből dolgozik a honlap és a kiküldött PDF is.
function ajanlat(R,L,forras,ma){
 const tet=R.tetelek.map(t=>tetelAraz(t,L)),hibak=[];
 if(!tet.length)hibak.push('Nincs tétel a rendelésben.');
 tet.forEach((x,i)=>x.hibak.forEach(h=>hibak.push((tet.length>1?i+1+'. tétel, ':'')+x.nev+', '+h)));
 const nh=napHiba(R.nap,ma);if(nh)hibak.push(nh);
 const mindF1=tet.length>0&&tet.every(x=>billencs(x.A));
 if(R.pumpa=='i'){if(mindF1)hibak.push('F1-es betont nem lehet szivattyúzni. Pumpa nélkül kérje, vagy válasszon más konzisztenciát.');else if(tet.length&&!tet.some(x=>pumpas(x,tet)))hibak.push('Jelölje be, melyik tételhez kell a pumpa.');if(Number.isNaN(R.cso))hibak.push('A pumpacső hossza szám legyen, méterben.')}
 const P=araz(R,hibak.length?[]:tet,L),ok=!hibak.length&&P.V>0&&!P.hi.length&&!P.kell.length;
 const pt=tet.flatMap((x,i)=>pumpas(x,tet)?[i+1+'.']:[]),kez=tet.some(x=>!pumpas(x,tet)&&!billencs(x.A)),resze=R.pumpa=='i'&&pt.length&&pt.length<tet.length?` (${pt.join(', ')} tétel)`+(kez?`, a többi: ${BED[R.bed][0].toLowerCase()+BED[R.bed].slice(1)}`:''):'';
 const pumpa=(mindF1?'Billenős autóból':R.pumpa=='n'?BED[R.bed]:P.pu?`${pumpaNev(P.pu.kod)} betonpumpával, ${fmt(R.tav,1)} m távolságra${P.pu.cso?`, ${fmt(P.pu.cso)} m csővel`:''}`:'betonpumpával')+resze;
 return{tet,P,ok,hibak,forras,mindF1,kez,terkep:R.cim.pont?'https://www.google.com/maps?q='+R.cim.pont.join(','):'',
  jel:[...new Set(tet.map(x=>x.jel))].join('; '),
  adat:[['Mennyiség összesen',fmt(P.V,1)+' m³'],['Bedolgozás',pumpa],['Építkezés címe',cimHiba(R.cim)?'nincs megadva':cimSzoveg(R.cim)],...(R.cim.pont?[['Pontos hely',R.cim.pont.map(x=>x.toFixed(5)).join(', ')+' (a megrendelő jelölte meg a térképen)']]:[]),['Szállítási övezet',P.ov?`${P.ov.nev} (${R.mod=='t'&&!R.gond?'mért':'becsült'} távolság ${fmt(tized(R.km),1)} km)`:'nincs megadva'],['Betonozás napja',nh?'nincs megadva':R.nap.replace(/-/g,'. ')+'., '+NAPOK[hetNap(R.nap)]+(R.ido?`, ${R.ido}:00`:', időpont egyeztetés szerint')]],
  ervenyes:ervenyes(ma,L),helyszin:Object.entries(HELYSZIN).filter(([k])=>R.helyszin&&R.helyszin[k]&&(k!='pumpa'||R.pumpa=='i')).map(([k,x])=>[x.t,IGN[R.helyszin[k]]]),
  // Csoportosított költségek és tömör tételsorok a PDF-hez
  csoport:['Szállítás','Betonpumpa','Díjak és pótlékok'].map(g=>{const s=P.t.filter(x=>x[2]==g);return{cim:g,sorok:s.map(x=>[x[0],fmt(x[1])+' Ft']),ossz:fmt(s.reduce((q,x)=>q+x[1],0))+' Ft'}}).filter(g=>g.sorok.length),
  betonossz:fmt(P.t.filter(x=>x[2]=='Beton').reduce((q,x)=>q+x[1],0))+' Ft',egyedi:P.hi,
  sorok:tet.map((x,i)=>({n:i+1+'.',nev:x.nev,csop:CSOP[x.t.csop],meret:meretei(x.t,R.u,' rész: '),jel:x.jel,szabvany:x.A.ut?x.A.eloiras[0]:'MSZ 4798:2016',V:fmt(x.V,1),egys:x.hi.length?'egyedi':fmt(x.egys),ar:x.hi.length?'egyedi':fmt(x.ar),
   keplet:x.resz.map((y,j)=>`${j?(y[1]<0?' − ':' + '):''}${fmt(Math.abs(y[1]))} (${y[0].replace(/ környezeti osztály|Konzisztencia, |Szemcseméret, /g,'').replace(', ',' ')})`).join('')+` = ${fmt(x.egys)} Ft/m³`,
   muszaki:[x.t.kob!=null?`megadott mennyiség ${fmt(x.t.kob,2)} m³`+(x.V!=x.t.kob?`, kerekítve ${fmt(x.V,1)} m³`:''):x.t.raah?`számított ${fmt(x.T.a,2)} m³, 5% ráhagyással és kerekítve ${fmt(x.V,1)} m³`:`számított ${fmt(x.T.a,2)} m³, kerekítve ${fmt(x.V,1)} m³`,...(x.A.ut?[x.A.eloiras[1]]:[`cement legalább ${x.A.cem} kg/m³`,`víz-cement tényező legfeljebb ${ketJegy(x.A.vc)}`,x.A.kezi?'a betont a megrendelő adta meg':x.t.terv?`tervezői szilárdság ${x.t.terv}`:'']),billencs(x.A)?'billenős autóval':'mixerrel'].filter(Boolean).join(', ')})),
  tetelek:tet.map((x,i)=>({cim:`${tet.length>1?i+1+'. tétel: ':''}${x.nev} (${CSOP[x.t.csop]})`,jel:x.jel+' – '+(x.A.ut?x.A.eloiras[0]:'MSZ 4798:2016').replace(' ','\u00a0'),
   reszek:x.t.kob!=null?[]:x.t.sorok.map((r,j)=>[`${reszNev(j)} rész, ${ALAK[r.f].toLowerCase()}`,meretSzoveg(x.t.elem,r,R.u),fmt(x.T.r[j],2)+' m³']),
   adat:[['Mennyiség',`${fmt(x.V,1)} m³${x.t.kob!=null?', a megrendelő adta meg':x.t.raah?', 5% ráhagyással':''}`],...(x.A.ut?[['Útügyi előírás',x.A.eloiras[1]]]:[x.A.kezi?['Beton kiválasztása','a megrendelő adta meg']:ELEM[x.t.elem].valaszt?['Választott szilárdság',x.A.sz]:['Tervezői szilárdság',x.t.terv||'nincs megadva'],['Cement legalább, víz-cement tényező legfeljebb',`${x.A.cem} kg/m³, ${ketJegy(x.A.vc)}`]]),['Szállítás',billencs(x.A)?'billenős autóval':'mixerrel']],
   resz:x.resz.concat([['Köbméterár, nettó',x.egys]]).map(y=>[y[0],fmt(y[1])+' Ft/m³'])})),
  ar:[...P.t.map(x=>[x[0],fmt(x[1])+' Ft']),...P.hi.map(x=>[x,'egyedi ár'])],
  ossz:P.V>0&&!P.hi.length?[['Nettó összesen',fmt(P.netto)+' Ft'],[`Áfa, ${fmt(P.afaSz||0)}%`,fmt(P.afa)+' Ft'],['Bruttó összesen',fmt(P.brutto)+' Ft']]:[['Összesen','egyedi ajánlat']],
  meg:[...tetelMeg(tet),...P.meg,...helyMeg(R)]}}
// A tételek figyelmeztetései. Több tételnél elöl áll, melyikre vonatkozik.
function tetelMeg(tet){const m=new Map();tet.forEach((x,i)=>x.A.fig.forEach(f=>m.set(f,[...(m.get(f)||[]),i+1+'.'])));
 return[...m].map(([f,n])=>tet.length<2?f:(n.length==tet.length?'Minden tétel: ':n.join(', ')+' tétel: ')+f)}
function helyMeg(R){const h=R.helyszin||{},m=[];
 if(h.mixer=='n')m.push('A megrendelő szerint a 32 tonnás mixer nem fér oda. A szállítás módját a diszpécser egyezteti.');
 if(R.pumpa=='i'&&h.pumpa=='n')m.push('A megrendelő szerint nincs szabad hely a pumpának. A felállást a diszpécser egyezteti.');
 if(h.vezetek=='i')m.push('Villanyvezeték van a közelben. A gép felállását és a munkaterületet a szállítás előtt egyeztetni kell a diszpécserrel.');
 if(Object.values(h).includes('x'))m.push('A helyszín adatait a diszpécser a visszaigazoláskor pontosítja.');return m}
// A megrendelési táblázat: tételenként egy sor, közös rendelésszámmal
const RENDELES_FEJ=['Rendelésszám','Beérkezés ideje','Név','Telefon','E-mail','Cím','Betonozás napja','Csoport','Szerkezet','Méretek','Mértékegység','Beton jele','m³','Pumpa','Tájékoztató ár (nettó beton, Ft)','Állapot','Rendelés összesen (bruttó, Ft)','Megjegyzés','Kért időpont','Helyszín','Csatolmányok','Útdíj fordulónként (nettó, Ft)','Hely a térképen'];
const UJ_ALLAPOT='Új, visszaigazolásra vár';
function rendelesSorok(a,R,vevo,szam,ido,csat){
 return a.tet.map(x=>[szam,ido,vevo.nev,vevo.tel,vevo.email,cimSzoveg(R.cim),R.nap,CSOP[x.t.csop],x.nev,meretei(x.t,R.u).join('; '),R.u,x.jel,x.V,R.pumpa=='n'||!pumpas(x,a.tet)?'nem kell':a.P.pu?pumpaNev(a.P.pu.kod)+(a.P.pu.cso?`, cső ${a.P.pu.cso} m`:'')+(a.P.pu.tul?', egyedi':''):'egyedi',x.hi.length?'egyedi':x.ar,UJ_ALLAPOT,a.P.hi.length?'egyedi':a.P.brutto,vevo.megjegyzes,R.ido?R.ido+':00':'egyeztetés szerint',a.helyszin.map(h=>h.join(' ')).join('; '),csat||'',R.utdij==null?'':R.utdij,R.terkep||''])}
const UZEM = {nev:'Roxit Beton Kft.',hely:'Kecskeméti betonüzem, 6000 Kecskemét, Mindszenti krt. 71.',tel:'+36 1 358 5225'};
const ZARO = 'Ez tájékoztató árajánlat a honlapon megadott adatok alapján. A végleges árat és időpontot az üzem igazolja vissza. Teherhordó szerkezetnél a statikus tervező előírása a mérvadó.';
