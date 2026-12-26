// @ts-nocheck
// TransportPro - Google Apps Script Backend
//
// Tajne NISU u kodu. Upisuju se u: Postavke projekta -> Svojstva skripte
//   LOZINKA_main                 lozinka za Glavnog (najmanje 8 znakova)
//   LOZINKA_<id kamiona>         lozinka za vozaca tog kamiona
//   TELEGRAM_TOKEN, TELEGRAM_CHAT_ID

const SHEET_NAME_TRUCKS = 'Kamioni';
const SHEET_NAME_TRANSPORTS = 'Prijevozi';
const SHEET_NAME_LOCATIONS = 'Mjesta';
const SHEET_NAME_FUEL = 'Tankanja';
const DRIVE_FOLDER_NAME = 'TransportPro';

const SESIJA_DANA = 30;
const MAX_POKUSAJA = 20; // promasenih lozinki u 15 minuta, ukupno
const AKCIJE_VOZACA = ['getTrucks', 'getTransports', 'getFuel', 'getLocations',
  'saveTransport', 'saveFuel', 'deleteFuel', 'saveLocation', 'uploadDoc', 'deleteDoc'];
const AKCIJE_GLAVNI = AKCIJE_VOZACA.concat(['deleteTransport', 'saveTruck', 'deleteTruck']);

// ---------- ULAZ ----------
function doGet() { return output({ error: 'Nije dopusteno.' }); }

function doPost(e) {
  try {
    const body = JSON.parse(e.postData.contents);
    const action = String(body.action || '');
    if (action === 'login') return output(prijava_(body.password));

    const korisnik = provjeriToken_(body.token);
    if (!korisnik) return output({ error: 'Prijavi se ponovno.', auth: false });

    const glavni = korisnik === 'main';
    if ((glavni ? AKCIJE_GLAVNI : AKCIJE_VOZACA).indexOf(action) < 0) {
      return output({ error: 'Nemas ovlasti za ovu radnju.' });
    }
    if (!glavni) ograniciNaKamion_(action, body, korisnik);
    const result = izvrsi_(action, body);
    if (!glavni && action === 'getTrucks') {
      result.trucks = result.trucks.filter(t => t.id === korisnik);
    }
    if (!glavni && action === 'getTransports') {
      result.transports.forEach(t => { delete t.price; delete t.naplacen; });
    }
    return output(result);
  } catch (err) {
    return output({ error: String((err && err.message) || err) });
  }
}

function izvrsi_(action, body) {
  switch (action) {
    case 'getTrucks':       return getTrucks();
    case 'saveTruck':       return saveTruck(body.truck);
    case 'deleteTruck':     return deleteTruck(body.id);
    case 'getTransports':   return getTransports(body.truckId || null, body.since || null);
    case 'saveTransport':   return saveTransport(body.transport);
    case 'deleteTransport': return deleteTransport(body.id);
    case 'getLocations':    return getLocations();
    case 'saveLocation':    return saveLocation(body.name, body.type);
    case 'uploadDoc':       return uploadDoc(body.filename, body.base64, body.mimeType);
    case 'deleteDoc':       return deleteDoc(body.url);
    case 'getFuel':         return getFuel(body.truckId || null);
    case 'saveFuel':        return saveFuel(body.fuel);
    case 'deleteFuel':      return deleteFuel(body.id);
    default:                return { error: 'Nepoznata akcija: ' + action };
  }
}

// Vozac vidi i mijenja samo svoj kamion, bez cijena i kontrole
function ograniciNaKamion_(action, body, kamion) {
  if (action === 'getTransports' || action === 'getFuel') body.truckId = kamion;

  if (action === 'saveTransport') {
    const t = body.transport;
    const stari = getTransports(null, null).transports.find(x => x.id === String(t.id));
    if (stari && stari.truckId !== kamion) throw new Error('Prijevoz pripada drugom kamionu.');
    t.truckId = kamion;
    t.price = ''; // saveTransport zadrzava postojecu cijenu
    t.naplacen = stari ? stari.naplacen : 'ne';
  }
  if (action === 'saveFuel' || action === 'deleteFuel') {
    const id = String(action === 'saveFuel' ? body.fuel.id : body.id);
    const stari = getFuel(null).fuels.find(x => x.id === id);
    if (stari && stari.truckId !== kamion) throw new Error('Unos pripada drugom kamionu.');
    if (action === 'saveFuel') body.fuel.truckId = kamion;
  }
  if (action === 'deleteDoc') {
    const id = idDokumenta_(body.url);
    const tudi = id && getTransports(null, null).transports
      .some(t => t.truckId !== kamion && t.docUrl.indexOf(id) >= 0);
    if (tudi) throw new Error('Dokument pripada drugom kamionu.');
  }
}

function output(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}

// ---------- PRIJAVA ----------
function prijava_(lozinka) {
  const cache = CacheService.getScriptCache();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const promasaji = Number(cache.get('promasaji') || 0);
    if (promasaji >= MAX_POKUSAJA) return { error: 'Previše pokušaja. Pokušaj za 15 minuta.' };
    const sve = PropertiesService.getScriptProperties().getProperties();
    const upis = sazetak_(String(lozinka || ''));
    const kljuc = Object.keys(sve).find(k =>
      k.indexOf('LOZINKA_') === 0 && sve[k].length >= 8 && sazetak_(sve[k]) === upis);
    if (!kljuc) {
      cache.put('promasaji', String(promasaji + 1), 900);
      return { error: 'Pogrešna lozinka.' };
    }
    const korisnik = kljuc.substring('LOZINKA_'.length);
    const istek = Date.now() + SESIJA_DANA * 86400000;
    return { user: korisnik, token: [korisnik, istek, potpis_(korisnik, istek)].join('|') };
  } finally {
    lock.releaseLock();
  }
}
function provjeriToken_(token) {
  const d = String(token || '').split('|');
  if (d.length !== 3 || !(Number(d[1]) > Date.now())) return null;
  const p = potpis_(d[0], d[1]);
  return p && sazetak_(p) === sazetak_(d[2]) ? d[0] : null;
}
/** Lozinka je dio potpisa: promjena lozinke odjavljuje sve uređaje tog korisnika. */
function potpis_(korisnik, istek) {
  const props = PropertiesService.getScriptProperties();
  const lozinka = props.getProperty('LOZINKA_' + korisnik);
  if (!lozinka) return null;
  let tajna = props.getProperty('TAJNI_KLJUC');
  if (!tajna) {
    tajna = Utilities.getUuid() + Utilities.getUuid();
    props.setProperty('TAJNI_KLJUC', tajna);
  }
  return Utilities.base64EncodeWebSafe(
    Utilities.computeHmacSha256Signature([korisnik, istek, lozinka].join('|'), tajna));
}
function sazetak_(s) {
  return Utilities.base64Encode(
    Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, s, Utilities.Charset.UTF_8));
}

// ---------- TELEGRAM ----------
// Obavijest nikad ne smije srusiti spremanje
function sendTelegram(msg) {
  try {
    const props = PropertiesService.getScriptProperties();
    const token = props.getProperty('TELEGRAM_TOKEN');
    const chatId = props.getProperty('TELEGRAM_CHAT_ID');
    const text = String(msg || '').trim();
    if (!text) return { code: 0, body: 'prazna poruka' };
    if (!token || !chatId) return { code: 0, body: 'Telegram nije postavljen' };
    const res = UrlFetchApp.fetch('https://api.telegram.org/bot' + token + '/sendMessage', {
      method: 'post',
      payload: { chat_id: chatId, text: text, parse_mode: 'HTML' },
      muteHttpExceptions: true
    });
    Logger.log('Telegram odgovor: ' + res.getResponseCode());
    return { code: res.getResponseCode(), body: res.getContentText() };
  } catch (e) {
    Logger.log('Telegram greska'); // poruka greske moze sadrzavati token
    return { code: 0, body: 'greska' };
  }
}

function testTelegram() {
  Logger.log(JSON.stringify(sendTelegram('Test poruka iz TransportPro aplikacije.')));
}

// ---------- POMOCNE ----------
// Brojevi idu u tablicu kao brojevi: tekst "1520.9" Google pretvori u datum
function broj_(v) {
  if (typeof v === 'number') return v;
  const s = String(v === undefined || v === null ? '' : v).trim().replace(',', '.');
  return /^\d+(\.\d+)?$/.test(s) ? Number(s) : (v || '');
}

function getDriveFolder() {
  const folders = DriveApp.getFoldersByName(DRIVE_FOLDER_NAME);
  if (folders.hasNext()) return folders.next();
  return DriveApp.createFolder(DRIVE_FOLDER_NAME);
}

function getOrCreateSheet(name, headers) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(name);
  if (!sheet) {
    sheet = ss.insertSheet(name);
    sheet.appendRow(headers);
    sheet.getRange(1, 1, 1, headers.length).setFontWeight('bold');
  }
  return sheet;
}

function cellToString(v) {
  if (v instanceof Date) {
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  }
  return (v !== undefined && v !== null) ? String(v) : '';
}

function sheetToObjects(sheet, keys) {
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];
  return data.slice(1).map(row => {
    const obj = {};
    keys.forEach((k, i) => obj[k] = cellToString(row[i]));
    return obj;
  });
}

function findRowById(sheet, id) {
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]) === String(id)) return i + 1;
  }
  return -1;
}

// ---------- KAMIONI ----------
const TRUCK_KEYS = ['id', 'name', 'driver', 'paletteIdx'];
const TRUCK_HEADERS = ['ID', 'Naziv', 'Vozac', 'Boja'];

function getTrucks() {
  const sheet = getOrCreateSheet(SHEET_NAME_TRUCKS, TRUCK_HEADERS);
  const trucks = sheetToObjects(sheet, TRUCK_KEYS);
  if (trucks.length === 0) {
    saveTruck({ id: 'truck1', name: 'Kamion 1', driver: '', paletteIdx: '0' });
    saveTruck({ id: 'truck2', name: 'Kamion 2', driver: '', paletteIdx: '1' });
    return getTrucks();
  }
  return { trucks };
}

function saveTruck(truck) {
  const sheet = getOrCreateSheet(SHEET_NAME_TRUCKS, TRUCK_HEADERS);
  const row = findRowById(sheet, truck.id);
  const values = [truck.id, truck.name, truck.driver || '', truck.paletteIdx || 0];
  if (row > 0) sheet.getRange(row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  return { ok: true };
}

function deleteTruck(id) {
  const sheet = getOrCreateSheet(SHEET_NAME_TRUCKS, TRUCK_HEADERS);
  const row = findRowById(sheet, id);
  if (row > 0) sheet.deleteRow(row);
  return { ok: true };
}

// ---------- MJESTA ----------
const LOCATION_HEADERS = ['Naziv', 'Tip'];
const DEFAULT_FROM = ['Lagermax'];
const DEFAULT_TO = ['Split', 'Osijek', 'Zadar', 'Zagreb', 'Sibenik', 'Slavonski Brod', 'Vinkovci'];

function getLocations() {
  const sheet = getOrCreateSheet(SHEET_NAME_LOCATIONS, LOCATION_HEADERS);
  const data = sheet.getDataRange().getValues();
  if (data.length <= 1) {
    DEFAULT_FROM.forEach(n => sheet.appendRow([n, 'from']));
    DEFAULT_TO.forEach(n => sheet.appendRow([n, 'to']));
    return getLocations();
  }
  const locations = data.slice(1).map(row => ({ name: String(row[0]), type: String(row[1]) }));
  return { locations };
}

function saveLocation(name, type) {
  const sheet = getOrCreateSheet(SHEET_NAME_LOCATIONS, LOCATION_HEADERS);
  const data = sheet.getDataRange().getValues();
  const exists = data.slice(1).some(row => String(row[0]).toLowerCase() === name.toLowerCase() && String(row[1]) === type);
  if (!exists) sheet.appendRow([name, type]);
  return { ok: true };
}

// ---------- DOKUMENTI ----------
function uploadDoc(filename, base64, mimeType) {
  const folder = getDriveFolder();
  const imageBlob = Utilities.newBlob(
    Utilities.base64Decode(base64),
    mimeType || 'image/jpeg',
    filename
  );
  const file = folder.createFile(imageBlob);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  return { ok: true, url: file.getUrl(), id: file.getId() };
}

function idDokumenta_(url) {
  const m = String(url || '').match(/[-\w]{25,}/);
  return m ? m[0] : null;
}

function deleteDoc(url) {
  try {
    const id = idDokumenta_(url);
    if (!id) return { error: 'Neispravan link dokumenta.' };
    // Brisu se samo datoteke iz mape aplikacije, nikad ostatak Drivea
    const file = DriveApp.getFileById(id);
    const mapa = getDriveFolder().getId();
    const mape = file.getParents();
    let nasa = false;
    while (mape.hasNext()) if (mape.next().getId() === mapa) nasa = true;
    if (!nasa) return { error: 'Dokument nije iz ove aplikacije.' };
    file.setTrashed(true);
    return { ok: true };
  } catch (e) {
    return { error: String(e) };
  }
}

// ---------- TANKANJE ----------
const FUEL_KEYS = ['id', 'truckId', 'datetime', 'type', 'litres', 'km', 'place', 'driver', 'createdAt'];
const FUEL_HEADERS = ['ID', 'Kamion ID', 'Datum', 'Vrsta', 'Litre', 'Kilometraza', 'Postaja', 'Vozac', 'Kreirano'];

function getFuel(truckId) {
  const sheet = getOrCreateSheet(SHEET_NAME_FUEL, FUEL_HEADERS);
  let fuels = sheetToObjects(sheet, FUEL_KEYS);
  if (truckId) fuels = fuels.filter(f => f.truckId === truckId);
  return { fuels };
}

function saveFuel(fuel) {
  const sheet = getOrCreateSheet(SHEET_NAME_FUEL, FUEL_HEADERS);
  if (!fuel.id) fuel.id = 'fu_' + Date.now();
  if (!fuel.createdAt) fuel.createdAt = new Date().toISOString();

  const isNew = findRowById(sheet, fuel.id) === -1;

  // Potrosnja iz razlike kilometraze od prethodnog tankanja iste vrste
  let potrosnja = null;
  const km = parseFloat(fuel.km) || 0;
  const litre = parseFloat(fuel.litres) || 0;
  if ((fuel.type === 'dizel' || fuel.type === 'adblue') && km > 0 && litre > 0) {
    const prijasnji = sheetToObjects(sheet, FUEL_KEYS)
      .filter(f => f.id !== fuel.id
                && f.truckId === fuel.truckId
                && f.type === fuel.type)
      .map(f => parseFloat(f.km) || 0)
      .filter(k => k > 0 && k < km);
    if (prijasnji.length > 0) {
      const razlika = km - Math.max.apply(null, prijasnji);
      if (razlika > 0) potrosnja = litre / razlika * 100;
    }
  }

  const values = [
    fuel.id, fuel.truckId || '', fuel.datetime || '',
    fuel.type || 'dizel', broj_(fuel.litres), broj_(fuel.km),
    fuel.place || '', fuel.driver || '', fuel.createdAt
  ];
  const row = findRowById(sheet, fuel.id);
  if (row > 0) sheet.getRange(row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  sheet.getRange(row > 0 ? row : sheet.getLastRow(), FUEL_KEYS.indexOf('litres') + 1).setNumberFormat('0.##');

  if (isNew) {
    const trucks = getTrucks().trucks;
    const truck = trucks.find(t => t.id === fuel.truckId);
    const naziv = truck ? truck.name : fuel.truckId;
    let msg;
    if (fuel.type === 'stanje') {
      msg = '<b>Stanje na kraju mjeseca</b>\n\n' +
        'Datum: ' + (fuel.datetime || '-') + '\n' +
        'Kamion: ' + naziv + '\n' +
        'Vozac: ' + (fuel.driver || '-') + '\n' +
        'Kilometraza: ' + (fuel.km || '-') + '\n' +
        'Goriva u rezervoaru: ' + (fuel.litres || '-') + ' l';
    } else {
      msg = '<b>Novo tankanje</b>\n\n' +
        'Datum: ' + (fuel.datetime || '-') + '\n' +
        'Kamion: ' + naziv + '\n' +
        'Vozac: ' + (fuel.driver || '-') + '\n' +
        'Vrsta: ' + (fuel.type === 'adblue' ? 'AdBlue' : 'Gorivo') + '\n' +
        'Litre: ' + (fuel.litres || '-') + '\n' +
        'Kilometraza: ' + (fuel.km || '-') + '\n' +
        'Postaja: ' + (fuel.place || '-') +
        (potrosnja ? '\nPotrosnja: ' + potrosnja.toFixed(1) + ' l/100km' : '');
    }
    sendTelegram(msg);
  }

  return { ok: true, id: fuel.id };
}

function deleteFuel(id) {
  const sheet = getOrCreateSheet(SHEET_NAME_FUEL, FUEL_HEADERS);
  const row = findRowById(sheet, id);
  if (row > 0) sheet.deleteRow(row);
  return { ok: true };
}

// ---------- PRIJEVOZI ----------
const TRANSPORT_KEYS = ['id', 'truckId', 'datetime', 'from', 'to', 'ptl', 'cars', 'driver', 'naplacen', 'povrat', 'povratOpis', 'note', 'docUrl', 'createdAt', 'price'];
const TRANSPORT_HEADERS = ['ID', 'Kamion ID', 'Datum', 'Polaziste', 'Odrediste', 'PTL', 'Auta', 'Vozac', 'Naplacen', 'Povrat', 'Opis povrata', 'Napomena', 'Dokument', 'Kreirano', 'Cijena'];

function getTransports(truckId, since) {
  const sheet = getOrCreateSheet(SHEET_NAME_TRANSPORTS, TRANSPORT_HEADERS);
  ensureTransportColumns(sheet);
  let transports = sheetToObjects(sheet, TRANSPORT_KEYS);
  transports.sort((a, b) => b.createdAt.localeCompare(a.createdAt));
  if (truckId) {
    // Vozacu se cijena uopce ne salje
    transports = transports
      .filter(t => t.truckId === truckId)
      .map(t => { t.price = ''; return t; });
  }
  if (since) transports = transports.filter(t => !t.datetime || t.datetime >= since);
  return { transports };
}

function ensureTransportColumns(sheet) {
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  if (headers.length < TRANSPORT_HEADERS.length) {
    for (let i = headers.length; i < TRANSPORT_HEADERS.length; i++) {
      sheet.getRange(1, i + 1).setValue(TRANSPORT_HEADERS[i]).setFontWeight('bold');
    }
  }
}

function saveTransport(transport) {
  const sheet = getOrCreateSheet(SHEET_NAME_TRANSPORTS, TRANSPORT_HEADERS);
  ensureTransportColumns(sheet);
  if (!transport.id) transport.id = 'tr_' + Date.now();
  if (!transport.createdAt) transport.createdAt = new Date().toISOString();

  const row = findRowById(sheet, transport.id);
  const isNew = row === -1;

  // Prazna cijena (vozac je nema) zadrzava postojecu, u izvornom obliku
  const stupacCijena = TRANSPORT_KEYS.indexOf('price') + 1;
  let cijena = broj_(transport.price);
  const novaCijena = cijena !== '';
  if (novaCijena && typeof cijena !== 'number') throw new Error('Cijena nije ispravna: ' + transport.price);
  if (row > 0 && !novaCijena) cijena = sheet.getRange(row, stupacCijena).getValue();

  const values = [
    transport.id, transport.truckId || '', transport.datetime || '',
    transport.from || '', transport.to || '', transport.ptl || '',
    transport.cars || '0', transport.driver || '', transport.naplacen || 'ne',
    transport.povrat || 'ne', transport.povratOpis || '', transport.note || '',
    transport.docUrl || '', transport.createdAt, cijena,
  ];

  if (row > 0) sheet.getRange(row, 1, 1, values.length).setValues([values]);
  else sheet.appendRow(values);
  // Celija koja je prije postala datum mora se vratiti u oblik broja
  if (novaCijena) {
    sheet.getRange(row > 0 ? row : sheet.getLastRow(), stupacCijena).setNumberFormat('0.00');
  }

  if (isNew) {
    const trucks = getTrucks().trucks;
    const truck = trucks.find(t => t.id === transport.truckId);
    const truckName = truck ? truck.name : transport.truckId;
    const msg = '<b>Novi prijevoz!</b>\n\n' +
      'Datum: ' + (transport.datetime || '-') + '\n' +
      'Kamion: ' + truckName + '\n' +
      'Vozac: ' + (transport.driver || '-') + '\n' +
      'Ruta: ' + (transport.from || '-') + ' -> ' + (transport.to || '-') + '\n' +
      'PTL: ' + (transport.ptl || '-') + '\n' +
      'Auta: ' + (transport.cars || '0') + '\n' +
      (transport.povrat === 'da' ? 'Povrat: ' + (transport.povratOpis || '1') + ' auta\n' : '') +
      (transport.docUrl ? 'Dokument: ' + transport.docUrl + '\n' : '') +
      (transport.note ? 'Napomena: ' + transport.note : '');
    sendTelegram(msg);
  }
  return { ok: true, id: transport.id };
}

function deleteTransport(id) {
  const sheet = getOrCreateSheet(SHEET_NAME_TRANSPORTS, TRANSPORT_HEADERS);
  const row = findRowById(sheet, id);
  if (row > 0) sheet.deleteRow(row);
  return { ok: true };
}
