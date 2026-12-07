#!/usr/bin/env node
// Extract ENGINE_JS from DMS-DD Converter.pyw, run Engine on all corpus cases,
// and write canonical tests/corpus/expected.json for Python parity verification.

import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const __filename = fileURLToPath(import.meta.url);
const __dirname = path.dirname(__filename);
const ROOT = path.resolve(__dirname, '..');
const PYW_PATH = path.join(ROOT, 'DMS-DD Converter.pyw');
const CORPUS_DIR = path.join(ROOT, 'tests', 'corpus');
const OUT_PATH = path.join(CORPUS_DIR, 'expected.json');

function loadEngine() {
  const src = fs.readFileSync(PYW_PATH, 'utf8');
  const marker = "ENGINE_JS = r'''";
  const start = src.indexOf(marker);
  if (start < 0) throw new Error('Could not find ENGINE_JS start marker');
  const bodyStart = start + marker.length;
  const end = src.indexOf("'''\n", bodyStart);
  if (end < 0) throw new Error('Could not find ENGINE_JS end marker');
  const engineJs = src.slice(bodyStart, end);
  return new Function(engineJs + '\nreturn Engine;')();
}

const STYLES = ['sym', 'unicode', 'compact', 'space', 'colon', 'prefix', 'signed'];

function serializeCoord(Engine, c, dp) {
  if (!c) return null;
  const dmsByStyle = {};
  const ddmByStyle = {};
  for (const st of STYLES) {
    dmsByStyle[st] = Engine.fmtDMS(c.v, c.axisFinal, dp.DMS, st);
    ddmByStyle[st] = Engine.fmtDDM(c.v, c.axisFinal, dp.DDM, st);
  }
  return {
    v: { neg: c.v.neg, num: c.v.num.toString(), den: c.v.den.toString() },
    kind: c.kind,
    dec: c.dec,
    parts: c.parts,
    packed: c.packed,
    colon: c.colon,
    marker: c.marker,
    hemi: c.hemi,
    signed: c.signed,
    axis: c.axis,
    axisFinal: c.axisFinal,
    errs: c.errs,
    notes: c.notes,
    src: c.src,
    ddAuto: Engine.ddStr(c.v, dp.DD),
    dd10: Engine.ddStr(c.v, 10),
    dmsByStyle,
    ddmByStyle,
  };
}

function runCase(Engine, name, text, convertOpt, tableOpt) {
  const R = Engine.convert(text, convertOpt);
  const dp = Engine.resolveDp(R, tableOpt);
  const T = Engine.buildTable(R, tableOpt);
  const delim = tableOpt.delim === 'match' ? (R.info.delim || ',') : tableOpt.delim;
  return {
    name,
    convertOpt,
    tableOpt,
    info: {
      delim: R.info.delim,
      decComma: R.info.decComma,
      hasHeader: R.info.hasHeader,
      header: R.info.header,
      columnMode: R.info.columnMode,
      layout: R.info.layout,
      shape: R.info.shape,
      order: R.info.order,
      orderNote: R.info.orderNote,
      headerOrder: R.info.headerOrder,
      headerLat: R.info.headerLat,
      headerLon: R.info.headerLon,
      suggest: R.info.suggest,
      kinds: R.info.kinds,
      singleName: R.info.singleName,
      idName: R.info.idName,
      extraCols: R.info.extraCols,
      hasId: R.info.hasId,
      auto: R.info.auto,
      counts: R.info.counts,
      symbols: R.info.symbols,
      colon: R.info.colon,
      packed: R.info.packed,
      plain: R.info.plain,
      letters: R.info.letters,
      signs: R.info.signs,
      lonFirst: R.info.lonFirst,
    },
    rows: R.rows.map(r => ({
      line: r.line,
      raw: r.raw,
      fields: r.fields,
      status: r.status,
      id: r.id,
      extras: r.extras,
      errs: r.errs,
      notes: r.notes,
      lonFirst: !!r.lonFirst,
      far: !!r.far,
      lat: serializeCoord(Engine, r.lat, dp),
      lon: serializeCoord(Engine, r.lon, dp),
      single: serializeCoord(Engine, r.single, dp),
    })),
    textOut: Engine.toText(T, delim),
    csvOut: Engine.toCSV(T),
    geojsonOut: Engine.toGeoJSON(R, tableOpt),
    kmlOut: Engine.toKML(R, tableOpt, name),
  };
}

const DEFAULT_TABLE_OPT = {
  format: 'DD+DMS',
  ddDp: 'auto',
  secDp: 'auto',
  minDp: 'auto',
  style: 'sym',
  order: 'latlon',
  delim: 'match',
  header: 'match',
  id: true,
  source: true,
  extras: true,
};

function main() {
  const Engine = loadEngine();
  const files = fs.readdirSync(CORPUS_DIR).filter(f => f.endsWith('.txt')).sort();
  const cases = [];

  for (const fn of files) {
    const text = fs.readFileSync(path.join(CORPUS_DIR, fn), 'utf8');
    cases.push(runCase(Engine, `${fn} [default]`, text, { decimal: 'auto', idMode: 'auto', order: 'auto' }, DEFAULT_TABLE_OPT));
  }

  // Extra option combinations covering decimal override, idMode, order swap, header/delim/order table options
  const f04 = fs.readFileSync(path.join(CORPUS_DIR, '04_decimal_comma.txt'), 'utf8');
  cases.push(runCase(Engine, '04_decimal_comma.txt [comma+lonlat_out]', f04, { decimal: 'comma', idMode: 'auto', order: 'auto' }, { ...DEFAULT_TABLE_OPT, format: 'all', order: 'lonlat', style: 'unicode', header: 'on' }));

  const f05 = fs.readFileSync(path.join(CORPUS_DIR, '05_order_and_headers.txt'), 'utf8');
  cases.push(runCase(Engine, '05_order_and_headers.txt [forced_latlon]', f05, { decimal: 'auto', idMode: 'auto', order: 'latlon' }, { ...DEFAULT_TABLE_OPT, format: 'DD', ddDp: '8' }));

  const f06 = fs.readFileSync(path.join(CORPUS_DIR, '06_tricky_ids.txt'), 'utf8');
  cases.push(runCase(Engine, '06_tricky_ids.txt [idMode=first]', f06, { decimal: 'auto', idMode: 'first', order: 'auto' }, { ...DEFAULT_TABLE_OPT, format: 'DMS', style: 'compact' }));
  cases.push(runCase(Engine, '06_tricky_ids.txt [idMode=none]', f06, { decimal: 'auto', idMode: 'none', order: 'auto' }, { ...DEFAULT_TABLE_OPT, format: 'DDM', style: 'prefix' }));

  // Plain-number pair dataset + shrunk-window warning dataset
  const plainPair = 'P1 22 07 55.69 55 55 38.13\nP2 22 08 12.40 55 56 03.77\nP3 22 65 10.00 55 56 20.00\n';
  cases.push(runCase(Engine, 'inline_plain_pair [default]', plainPair, { decimal: 'auto', idMode: 'auto', order: 'auto' }, DEFAULT_TABLE_OPT));

  const shrunkWarn = '101 22 07 55.69 N 55 55 38.13 E\n102 22 65 55.69 N 55 55 38.13 E\n';
  cases.push(runCase(Engine, 'inline_shrunk_warn [default]', shrunkWarn, { decimal: 'auto', idMode: 'auto', order: 'auto' }, DEFAULT_TABLE_OPT));

  // Round-trip: take output of 09_desktop_example formatted in each of the 7 DMS styles and feed back into Engine.convert
  const f09 = fs.readFileSync(path.join(CORPUS_DIR, '09_desktop_example.txt'), 'utf8');
  const r09 = Engine.convert(f09, {});
  for (const st of STYLES) {
    const tbl = Engine.buildTable(r09, { ...DEFAULT_TABLE_OPT, format: 'DMS', style: st, header: 'off', source: false, extras: false });
    const roundText = Engine.toText(tbl, '\t');
    cases.push(runCase(Engine, `roundtrip_style_${st}`, roundText, { decimal: 'auto', idMode: 'auto', order: 'auto' }, DEFAULT_TABLE_OPT));
  }

  fs.writeFileSync(OUT_PATH, JSON.stringify({ generatedAt: new Date().toISOString(), styles: STYLES, cases }, null, 2), 'utf8');
  console.log(`Wrote ${cases.length} parity cases to ${OUT_PATH}`);
}

main();
