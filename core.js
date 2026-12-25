'use strict';
const ExcelJS = require('exceljs');
const JSZip = require('jszip');
const fs = require('fs');

const ALIAS = {
  time: ['time', 'zeit'], deal: ['deal', 'trade'], symbol: ['symbol'], type: ['type', 'typ'],
  direction: ['direction', 'richtung', 'entry'], volume: ['volume', 'volumen'], price: ['price', 'preis'],
  commission: ['commission', 'kommission'], fee: ['fee', 'gebühr', 'gebuehr'], swap: ['swap'],
  profit: ['profit', 'gewinn'], balance: ['balance', 'kontostand', 'saldo'], comment: ['comment', 'kommentar']
};
const CASHFLOW = /^(DPST|WDRW|Wdr|PayPal|Paypal|Crypto|Apple ?Pay|Google ?Pay|Deposit|Withdraw)/i;
const TRANSFER = /^TR:\s*(\d+)\s*>\s*(\d+)/i;

function val(cell) {
  let v = cell;
  if (v && typeof v === 'object' && !(v instanceof Date)) {
    if (v.richText) v = v.richText.map(t => t.text).join('');
    else if ('result' in v) v = v.result;
    else if ('text' in v) v = v.text;
  }
  return v === null || v === undefined ? '' : v;
}
const str = v => String(v).trim();
// Wurde der Report in Excel geöffnet (deutsches Format), sind Beträge mit 2 Nachkommastellen
// teils zu Datumswerten geworden: "12.72" -> Dez. 1972, "12.05" -> 12. Mai. Hier zurückrechnen.
// Liefert alle möglichen Ursprungswerte (meist genau einen).
function fromDate(date, fileYear) {
  const y = date.getUTCFullYear(), m = date.getUTCMonth() + 1, d = date.getUTCDate();
  if (date.getTime() % 864e5) throw new Error('Betrag als Uhrzeit/Datum gespeichert, nicht lesbar: ' + date.toISOString());
  const dayMonth = (d * 100 + m) / 100, monthYear = (m * 100 + (y % 100)) / 100;
  if (d !== 1) return [dayMonth];
  if (y !== fileYear) {
    if (y % 100 > 0 && y % 100 <= 12) throw new Error('Datum statt Betrag, nicht eindeutig: ' + date.toISOString().slice(0, 10));
    return [monthYear];
  }
  return [dayMonth, monthYear];
}
function num(v, fileYear) {
  if (typeof v === 'number') return v;
  if (v instanceof Date) return fromDate(v, fileYear)[0];
  let s = String(v).replace(/[\s\u00a0]/g, '');
  if (!s) return 0;
  if (s.includes(',') && !s.includes('.')) s = s.replace(',', '.');
  const n = Number(s);
  if (!Number.isFinite(n)) throw new Error('Zahl nicht lesbar: ' + v);
  return n;
}
function parseTime(v) {
  if (v instanceof Date) return v.getTime();
  const m = str(v).match(/^(\d{4})[.\-](\d\d)[.\-](\d\d) (\d\d):(\d\d)(?::(\d\d))?/);
  return m ? Date.UTC(+m[1], m[2] - 1, +m[3], +m[4], +m[5], +(m[6] || 0)) : null;
}
const iso = ms => new Date(ms).toISOString().slice(0, 10);

async function parseReport(file) {
  const wb = new ExcelJS.Workbook();
  // MT5 speichert Teile der Datei in UTF-16, was ExcelJS nicht lesen kann: nach UTF-8 umwandeln
  const zip = await JSZip.loadAsync(await fs.promises.readFile(file));
  for (const n of Object.keys(zip.files)) {
    if (zip.files[n].dir) continue;
    const buf = await zip.files[n].async('nodebuffer');
    const utf16 = buf[0] === 0xff && buf[1] === 0xfe;
    const sheet = /^xl\/worksheets\/[^/]+\.xml$/.test(n);
    if (!utf16 && !sheet) continue;
    let xml = utf16 ? buf.toString('utf16le').slice(1).replace(/encoding="UTF-16"/i, 'encoding="UTF-8"') : buf.toString('utf8');
    // Verbundene Zellen entfernen: macht große Dateien sehr langsam und verdoppelt Werte
    if (sheet) xml = xml.replace(/<mergeCells[\s\S]*?<\/mergeCells>/, '');
    zip.file(n, xml);
  }
  await wb.xlsx.load(await zip.generateAsync({ type: 'nodebuffer', compression: 'STORE' }));
  const ws = wb.worksheets[0];
  const rows = [];
  ws.eachRow({ includeEmpty: false }, r => {
    const a = [];
    for (let i = 1; i <= Math.max(r.cellCount, 15); i++) a.push(val(r.getCell(i).value));
    rows.push(a);
  });
  const acc = { file, number: '', currency: '', broker: '', exported: '', deals: [], reportNet: null, reportGross: null };
  let cols = null, fileYear = new Date().getFullYear(), previous = 0;
  for (let i = 0; i < rows.length; i++) {
    const r = rows[i];
    const first = str(r[0]);
    const rest = () => str(r.slice(1).find(x => str(x) !== '' && str(x) !== first) ?? '');
    if (/^(Account|Konto):$/i.test(first)) {
      const m = rest().match(/^(\d+)\s*\(([A-Z]{3})/);
      if (m) { acc.number = m[1]; acc.currency = m[2]; }
    } else if (/^(Company|Firma|Unternehmen|Broker):$/i.test(first)) acc.broker = rest();
    else if (/^(Date|Datum):$/i.test(first)) {
      const raw = r.slice(1).find(x => x instanceof Date);
      if (raw) { acc.exported = iso(raw.getTime()).replace(/-/g, '.'); fileYear = raw.getUTCFullYear(); }
      else { acc.exported = rest(); fileYear = Number(acc.exported.slice(0, 4)) || fileYear; }
    }

    for (let k = 0; k < r.length; k++) {
      if (/^(Total Net Profit|Nettogewinn gesamt|Gesamter Nettogewinn|Nettogewinn):$/i.test(str(r[k]))) {
        const v = r.slice(k + 1).find(x => str(x) !== '' && str(x) !== str(r[k]));
        if (v !== undefined) acc.reportNet = num(v, fileYear);
      }
      if (/^(Gross Profit|Bruttogewinn|Gesamtgewinn):$/i.test(str(r[k]))) {
        const v = r.slice(k + 1).find(x => str(x) !== '');
        if (v !== undefined) acc.reportGross = num(v, fileYear);
      }
    }
    // Die Deals-Tabelle wird an ihrer Kopfzeile erkannt
    const names = r.map(x => str(x).toLowerCase());
    const found = {};
    for (const [key, al] of Object.entries(ALIAS)) {
      const k = names.findIndex(n => al.includes(n));
      if (k >= 0) found[key] = k;
    }
    if (['time', 'deal', 'type', 'profit', 'balance'].every(k => k in found)) { cols = found; acc.hasDeals = true; continue; }
    if (!cols) continue;
    const t = parseTime(r[cols.time]);
    const id = str(r[cols.deal]);
    if (t === null || !/^\d+$/.test(id)) {
      // Ende der Tabelle (Summen-, Leer- oder Abschnittszeile)
      if (first && t === null) cols = null;
      continue;
    }
    const g = k => (k in cols ? r[cols[k]] : '');
    const options = k => (g(k) instanceof Date ? fromDate(g(k), fileYear) : [num(g(k))]);
    const d = {
      id, t, symbol: str(g('symbol')), type: str(g('type')).toLowerCase(), dir: str(g('direction')).toLowerCase(),
      volume: g('volume') instanceof Date ? String(num(g('volume'), fileYear)) : str(g('volume')),
      price: str(g('price')) === '' ? null : num(g('price'), fileYear), comment: str(g('comment')),
      repaired: ['commission', 'fee', 'swap', 'profit', 'balance'].some(k => g(k) instanceof Date)
    };
    // Bei mehrdeutigen Werten entscheidet, womit der Kontostand aufgeht
    let best = null;
    for (const commission of options('commission')) for (const fee of options('fee'))
      for (const swap of options('swap')) for (const profit of options('profit'))
        for (const balance of str(g('balance')) === '' ? [null] : options('balance')) {
          const off = balance === null ? 0 : Math.abs(previous + commission + fee + swap + profit - balance);
          if (!best || off < best.off) best = { off, commission, fee, swap, profit, balance };
        }
    const { off, ...values } = best;
    Object.assign(d, values);
    previous = d.balance ?? previous + d.commission + d.fee + d.swap + d.profit;
    acc.deals.push(d);
  }
  if (!acc.number || !acc.currency) throw new Error('Keine MT5-Kontozeile gefunden (ist das ein "History"-Report?)');
  if (!acc.hasDeals) throw new Error('Keine Deals-Tabelle gefunden');
  return acc;
}

function parseRates(csv) {
  const lines = csv.trim().split(/\r?\n/);
  const head = lines[0].split(',').map(s => s.trim());
  if (head[0] !== 'Date' || !head.includes('USD')) throw new Error('Das ist nicht die EZB-Datei eurofxref-hist.csv');
  const days = lines.slice(1).map(l => l.split(',')).filter(c => /^\d{4}-\d\d-\d\d$/.test(c[0]))
    .sort((a, b) => a[0].localeCompare(b[0]));
  return { head, days };
}
function rateFor(rates, currency, day) {
  if (currency === 'EUR') return { rate: 1, date: day };
  const cur = currency === 'USC' ? 'USD' : currency;
  const col = rates.head.indexOf(cur);
  if (col < 0) throw new Error('Kein EZB-Kurs für Währung ' + currency);
  let lo = 0, hi = rates.days.length - 1, at = -1;
  while (lo <= hi) {
    const m = (lo + hi) >> 1;
    if (rates.days[m][0] <= day) { at = m; lo = m + 1; } else hi = m - 1;
  }
  for (; at >= 0; at--) {
    const v = Number(rates.days[at][col]);
    if (v > 0) {
      if (Date.parse(day) - Date.parse(rates.days[at][0]) > 8 * 864e5) break;
      return { rate: currency === 'USC' ? v * 100 : v, date: rates.days[at][0] };
    }
  }
  throw new Error(`Kein EZB-Kurs für ${day} (${cur}). Bitte Kurse neu laden.`);
}

const zero = () => ({ n: 0, gain: 0, loss: 0, cost: 0, swapPlus: 0, swapMinus: 0, deposit: 0, withdraw: 0, trIn: 0, trOut: 0, net: 0, netOrig: 0 });
const addInto = (a, b) => { for (const k in a) a[k] += b[k]; };
const baseSymbol = s => s.split(/[._#]/)[0].toUpperCase();

function evaluate(accounts, rates, { year, offset }) {
  // Mehrere Exporte desselben Kontos werden über die Deal-Nummer zusammengeführt
  const byKey = new Map();
  for (const a of accounts) {
    const key = a.broker + '|' + a.number;
    if (!byKey.has(key)) byKey.set(key, []);
    byKey.get(key).push(a);
  }
  const results = [], detail = [], flows = [], checks = [], transferRefs = new Set();
  for (const group of byKey.values()) {
    group.sort((a, b) => a.exported.localeCompare(b.exported));
    const last = group[group.length - 1];
    const warn = [], err = [];
    const map = new Map();
    for (const a of group) {
      const sum = a.deals.filter(d => d.type !== 'balance').reduce((s, d) => s + d.profit + d.commission + d.fee + d.swap, 0);
      if (a.reportNet === null) warn.push('Kein "Total Net Profit" im Report, Abgleich nicht möglich');
      else if (Math.abs(sum - a.reportNet) > 0.02) err.push(`Netto aus Deals ${sum.toFixed(2)} weicht vom Broker (${a.reportNet.toFixed(2)}) ab`);
      const end = [...a.deals].reverse().find(d => d.balance !== null);
      const all = a.deals.reduce((s, d) => s + d.profit + d.commission + d.fee + d.swap, 0);
      if (end && Math.abs(all - end.balance) > 0.02) err.push(`Kontostand geht nicht auf (Differenz ${(all - end.balance).toFixed(2)}). Gesamte Historie exportieren!`);
      for (const d of a.deals) map.set(d.id, d);
    }
    if (group.length > 1) warn.push(`${group.length} Dateien zu diesem Konto, doppelte Deals nur einmal gezählt`);
    const info = [];
    if (group.length === 1 && last.reportGross !== null) {
      const gross = last.deals.filter(d => d.type !== 'balance' && d.profit > 0).reduce((x, d) => x + d.profit, 0);
      const diff = gross - last.reportGross;
      if (Math.abs(diff) > 0.02) info.push(`Info: Brutto-Gewinn je Buchung ${gross.toFixed(2)} ${last.currency}, der Broker weist im Results-Block ${last.reportGross.toFixed(2)} aus (Differenz ${diff.toFixed(2)}, Brutto-Verlust entsprechend). Das Netto ist identisch.`);
    }
    const repaired = group.reduce((x, a) => x + a.deals.filter(d => d.repaired).length, 0);
    if (repaired) warn.push(`${repaired} Buchung(en) enthielten Datumswerte statt Beträge und wurden zurückgerechnet. Besser: Report direkt aus MT5 als Excel speichern und nicht neu speichern`);
    const sums = zero(), symbols = new Set(), rows = [], cash = [];
    const unknown = [];
    for (const d of [...map.values()].sort((a, b) => a.t - b.t || a.id.localeCompare(b.id))) {
      const tr = d.comment.match(TRANSFER);
      if (tr) { transferRefs.add(tr[1]); transferRefs.add(tr[2]); }
      const local = d.t - offset * 36e5;
      const day = iso(local);
      if (+day.slice(0, 4) !== year) continue;
      const total = d.profit + d.commission + d.fee + d.swap;
      let fx;
      try { fx = rateFor(rates, last.currency, day); } catch (e) { err.push(e.message); break; }
      const eur = x => x / fx.rate;
      if (d.type === 'buy' || d.type === 'sell') {
        if (d.symbol) symbols.add(baseSymbol(d.symbol));
        if (d.dir.includes('out')) sums.n++;
        if (d.profit > 0) sums.gain += eur(d.profit); else sums.loss += eur(d.profit);
        sums.cost += eur(d.commission + d.fee);
        if (d.swap > 0) sums.swapPlus += eur(d.swap); else sums.swapMinus += eur(d.swap);
        sums.net += eur(total); sums.netOrig += total;
        rows.push({ acc: last, d, local, fx });
      } else {
        let kind;
        if (d.type === 'balance' && tr) { kind = 'Interner Übertrag'; if (total >= 0) sums.trIn += eur(total); else sums.trOut += eur(total); }
        else if (d.type === 'balance' && CASHFLOW.test(d.comment)) { kind = total >= 0 ? 'Einzahlung' : 'Auszahlung'; if (total >= 0) sums.deposit += eur(total); else sums.withdraw += eur(total); }
        else { kind = 'BITTE PRÜFEN (nicht im Ergebnis)'; unknown.push(`${d.type} "${d.comment}" ${total.toFixed(2)}`); }
        cash.push({ acc: last, d, local, fx, kind, total });
      }
    }
    if (unknown.length) warn.push(`${unknown.length} Buchung(en) bitte prüfen, z. B. ${unknown.slice(0, 3).join('; ')}`);
    if (!map.size) warn.push('Leeres Konto: keine Buchungen');
    else if (!rows.length) warn.push(`Keine Trades in ${year}`);
    if (last.exported && last.exported.slice(0, 10).replace(/\./g, '-') <= `${year}-12-31`)
      warn.push(`Export vom ${last.exported.slice(0, 10)}: spätere Buchungen aus ${year} fehlen eventuell`);
    for (const r of rows) detail.push(r);
    for (const c of cash) flows.push(c);
    results.push({ acc: last, sums, symbols: [...symbols].sort(), excluded: err.length > 0 });
    checks.push({ acc: last, status: err.length ? 'ROT' : warn.length ? 'GELB' : 'GRÜN', notes: [...err, ...warn, ...info], problems: err.length + warn.length });
  }
  const have = new Set(results.map(r => r.acc.number));
  const missing = [...transferRefs].filter(n => !have.has(n)).sort();
  const total = zero();
  // Konten mit Status ROT fließen nicht in die Summen ein
  for (const r of results) if (!r.excluded) addInto(total, r.sums);
  return { results, detail, flows, checks, missing, total, year, offset };
}

const EUR = '#,##0.00 "€";-#,##0.00 "€"';
const NUM = '#,##0.00;-#,##0.00';
const FILL = c => ({ type: 'pattern', pattern: 'solid', fgColor: { argb: c } });

function headRow(ws, values) {
  const r = ws.addRow(values);
  r.font = { bold: true }; r.eachCell(c => { c.fill = FILL('FFDCE6F1'); c.alignment = { wrapText: true, vertical: 'top' }; });
  return r;
}

async function writeWorkbook(res, info, failed, out) {
  const wb = new ExcelJS.Workbook();
  const { total: t, year } = res;
  const draft = failed.length || res.checks.some(c => c.status === 'ROT') || res.missing.length;

  const s = wb.addWorksheet('Deckblatt', { pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0 } });
  s.columns = [46, 24, 22, 10, 9, 17, 17, 18, 15, 17].map(width => ({ width }));
  const title = s.addRow([`${draft ? 'ENTWURF – ' : ''}Aufstellung Termingeschäfte (CFD) – Steuerjahr ${year}`]);
  title.font = { bold: true, size: 14, color: { argb: draft ? 'FFC00000' : 'FF000000' } };
  s.addRow(['Name', info.name || '____________________']);
  s.addRow(['Steuernummer', info.taxId || '____________________']);
  s.addRow(['Konten', res.results.length]);
  s.addRow([]);
  headRow(s, ['Gesamtergebnis', 'EUR']);
  const money = (label, v, bold) => { const r = s.addRow([label, v]); r.getCell(2).numFmt = EUR; if (bold) r.font = { bold: true }; };
  s.addRow(['Anzahl Trades (Abschlüsse)', t.n]);
  money('Brutto-Gewinne (Kurs)', t.gain);
  money('Brutto-Verluste (Kurs)', t.loss);
  money('Kommissionen und Fees', t.cost);
  money('Swaps erhalten', t.swapPlus);
  money('Swaps gezahlt', t.swapMinus);
  money('Netto-Ergebnis', t.net, true);
  if (t.swapMinus) money('Variante: Netto ohne Abzug gezahlter Swaps', t.net - t.swapMinus);
  s.addRow([]);
  headRow(s, [`Anlage KAP (Vorschlag${year === 2025 ? '' : ', Zeilennummern für ' + year + ' prüfen'})`, 'EUR']);
  money('Zeile 19: ausländische Kapitalerträge (Saldo)', t.net);
  money('Zeile 22: darin enthaltene Verluste ohne Aktien', Math.abs(t.loss + Math.min(t.cost, 0) + t.swapMinus));
  s.addRow([]);
  headRow(s, ['Konto', 'Broker', 'Basiswerte', 'Währung', 'Trades', 'Brutto-Gewinne €', 'Brutto-Verluste €', 'Kommission/Fees €', 'Swaps €', 'Netto €']);
  for (const { acc, sums: a, symbols, excluded } of res.results) {
    const r = s.addRow([excluded ? acc.number + ' (ROT, nicht in Summe)' : acc.number, acc.broker, symbols.join(', ') || '–', acc.currency, a.n, a.gain, a.loss, a.cost, a.swapPlus + a.swapMinus, a.net]);
    r.alignment = { wrapText: true, vertical: 'top' };
    for (let k = 6; k <= 10; k++) r.getCell(k).numFmt = EUR;
  }
  s.addRow([]);
  headRow(s, ['Info: Geldbewegungen (kein Handelsergebnis)', 'EUR']);
  money('Einzahlungen', t.deposit); money('Auszahlungen', t.withdraw);
  money('Interne Überträge eingehend', t.trIn); money('Interne Überträge ausgehend', t.trOut);
  s.addRow([]);
  const notes = [
    'Umrechnung: Euro-Referenzkurse der Europäischen Zentralbank (auch von der Deutschen Bundesbank veröffentlicht), je Buchung zum Transaktionstag; an Tagen ohne Kurs gilt der letzte vorherige Kurs.',
    `Transaktionstag = Datum der Buchung in deutscher Zeit (Annahme: Brokerserver ${res.offset} Std. voraus).`,
    'Brutto-Werte je Buchung (Deals-Tabelle). Gewinne und Verluste aus der Umrechnung von Fremdwährungsguthaben sind NICHT enthalten.',
    'Keine Steuerberatung. Zuordnung zu den Formularzeilen und Abzug der Swaps bitte fachlich prüfen lassen.'
  ];
  if (res.missing.length) notes.unshift(`ACHTUNG: In Überträgen genannte Konten ohne Export: ${res.missing.join(', ')}`);
  const red = res.results.filter(r => r.excluded).map(r => r.acc.number);
  if (red.length) notes.unshift(`ACHTUNG: Nicht in den Summen enthalten (Prüfung fehlgeschlagen): ${red.join(', ')}`);
  if (failed.length) notes.unshift(`ACHTUNG: Nicht ausgewertete Dateien: ${failed.map(f => f.name).join(', ')}`);
  for (const n of notes) {
    const r = s.addRow([n]); s.mergeCells(r.number, 1, r.number, 10);
    r.getCell(1).alignment = { wrapText: true, vertical: 'top' }; r.height = n.length > 140 ? 30 : 16;
  }

  const d = wb.addWorksheet('Einzelaufstellung', { views: [{ state: 'frozen', ySplit: 1 }], pageSetup: { paperSize: 9, orientation: 'landscape', fitToPage: true, fitToWidth: 1, fitToHeight: 0, printTitlesRow: '1:1' } });
  const cols = ['Konto', 'Deal-Nr.', 'Zeit Broker', 'Datum DE', 'Symbol', 'Art', 'Richtung', 'Volumen', 'Preis', 'Währung', 'Gewinn/Verlust', 'Kommission+Fee', 'Swap', 'Netto', 'Kursdatum', 'EZB-Kurs (je 1 €)', 'Gewinn/Verlust €', 'Kommission+Fee €', 'Swap €', 'Netto €'];
  d.columns = [11, 14, 19, 11, 12, 6, 9, 9, 11, 9, 14, 14, 9, 12, 12, 11, 14, 14, 10, 12].map(width => ({ width }));
  headRow(d, cols);
  for (const { acc, d: x, local, fx } of res.detail) {
    const n = d.rowCount + 1, fees = x.commission + x.fee, net = x.profit + fees + x.swap;
    const f = (col, v) => ({ formula: `${col}${n}/P${n}`, result: v / fx.rate });
    const r = d.addRow([acc.number, x.id, new Date(x.t).toISOString().slice(0, 19).replace('T', ' '), iso(local), x.symbol, x.type, x.dir, Number(x.volume) || x.volume, x.price, acc.currency,
      x.profit, fees, x.swap, { formula: `K${n}+L${n}+M${n}`, result: net }, fx.date, fx.rate, f('K', x.profit), f('L', fees), f('M', x.swap), f('N', net)]);
    for (const k of [11, 12, 13, 14, 17, 18, 19, 20]) r.getCell(k).numFmt = NUM;
  }
  d.autoFilter = { from: 'A1', to: 'T1' };

  const z = wb.addWorksheet('Zahlungen', { views: [{ state: 'frozen', ySplit: 1 }] });
  z.columns = [11, 14, 12, 34, 44, 9, 13, 12, 11, 13].map(width => ({ width }));
  headRow(z, ['Konto', 'Deal-Nr.', 'Datum DE', 'Einordnung', 'Kommentar Broker', 'Währung', 'Betrag', 'Kursdatum', 'EZB-Kurs', 'Betrag €']);
  for (const c of res.flows) {
    const r = z.addRow([c.acc.number, c.d.id, iso(c.local), c.kind, c.d.comment || c.d.type, c.acc.currency, c.total, c.fx.date, c.fx.rate, c.total / c.fx.rate]);
    r.getCell(7).numFmt = NUM; r.getCell(10).numFmt = NUM;
  }

  const p = wb.addWorksheet('Prüfprotokoll');
  p.columns = [{ width: 14 }, { width: 28 }, { width: 8 }, { width: 110 }];
  headRow(p, ['Konto', 'Broker / Datei', 'Status', 'Hinweise']);
  const color = { 'GRÜN': 'FFC6EFCE', GELB: 'FFFFEB9C', ROT: 'FFFFC7CE' };
  const add = (a, b, st, note) => { const r = p.addRow([a, b, st, note]); r.getCell(3).fill = FILL(color[st]); r.alignment = { wrapText: true, vertical: 'top' }; };
  for (const c of res.checks) add(c.acc.number, c.acc.broker, c.status, [...(c.problems ? [] : ['Netto und Kontostand stimmen mit dem Broker überein']), ...c.notes].join('\n'));
  for (const f of failed) add('?', f.name, 'ROT', f.error);
  if (res.missing.length) add(res.missing.join(', '), '', 'ROT', 'Konten aus internen Überträgen ohne Export');

  await wb.xlsx.writeFile(out);
  return { draft: !!draft };
}

module.exports = { parseReport, parseRates, rateFor, evaluate, writeWorkbook };
