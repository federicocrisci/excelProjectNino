/* Run with Node, Playwright and Chromium.
 * node tests/test_converter.cjs [Canvas-originale.xlsx] [New.xlsx]
 * The private source workbook is optional and is never bundled.
 */
'use strict';
const assert = require('node:assert/strict');
const fs = require('node:fs');
const os = require('node:os');
const path = require('node:path');
const { chromium } = require('playwright');
const XLSX = require('../vendor/xlsx.full.min.js');
const fflate = require('../vendor/fflate.js');

const ROOT = path.resolve(__dirname, '..');
const ORDER = 'DRC-EGMO--QF-';
const HEADERS = [null, null, null, null, null, null, null, 'PREZZO ORIG.', 'PR. IVATO', 'Varianza', 'IVA', 'CxB', 'TOTALE'];
const SHEET_OPTIONS = { type: 'array', cellFormula: true, cellNF: true, sheetStubs: true };
const SHEET_SCRIPTS = ['vendor/fflate.js', 'vendor/xlsx.full.min.js', 'gifts.js', 'converter.js'];
const FIRST_SHEET = book => book.Sheets[book.SheetNames[0]];
const READ = bytes => XLSX.read(bytes, SHEET_OPTIONS);

function findCanvas49() {
  const directory = '/workspace/attachments';
  if (!fs.existsSync(directory)) return undefined;
  return fs.readdirSync(directory, { recursive: true }).filter(file =>
    path.basename(file) === '49,1 30nov-04dic.xlsx'
  ).map(file => path.join(directory, file))[0];
}

// Convert through the same browser globals as the offline application, with the network disabled.
async function convert(page, bytes) {
  const result = await page.evaluate(base64 => {
    const { bytes, stats, anomalies } = CanvasConverter.convert(Uint8Array.from(atob(base64), ch => ch.charCodeAt(0)));
    const pieces = [];
    for (let i = 0; i < bytes.length; i += 32768) {
      pieces.push(String.fromCharCode(...bytes.subarray(i, i + 32768)));
    }
    return { base64: btoa(pieces.join('')), stats, anomalies };
  }, Buffer.from(bytes).toString('base64'));
  return { bytes: Buffer.from(result.base64, 'base64'), stats: result.stats, anomalies: result.anomalies };
}

function typedValue(cell) {
  if (!cell || cell.t === 'z' || cell.v === undefined || cell.v === null) return null;
  return [cell.t, cell.v];
}

function checkDescription(actual, cells, address) {
  if (cells.length < 2) {
    assert.deepEqual(typedValue(actual), typedValue(cells[0]), address);
    return;
  }
  assert.equal(actual?.t, 's', address);
  const numbers = [];
  const fragments = cells.map(cell => {
    if (cell.t === 'n') {
      numbers.push(cell.v);
      // A separate OOXML verifier compares the exact source numeric spellings.
      return String.raw`([-+]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][-+]?\d+)?)`;
    }
    const value = cell.t === 'b' ? Number(cell.v) : cell.t === 'e' ? cell.w : cell.v;
    return String(value).replace(/[.*+?^${}()|[\]\\]/g, '\\$&');
  });
  const match = new RegExp('^' + fragments.join('\n') + '(?![\\s\\S])').exec(actual.v);
  assert.ok(match, `${address}: multi-line description matches the source cell order and text`);
  assert.deepEqual(match.slice(1).map(Number), numbers, address);
}

function compareCanvas(original, result) {
  const incoming = FIRST_SHEET(READ(original));
  const workbook = READ(result);
  assert.deepEqual(workbook.SheetNames, ['CANVAS', 'OMAGGI']);
  const outgoing = workbook.Sheets.CANVAS;
  const sourceRange = XLSX.utils.decode_range(incoming['!ref']);
  const outputRange = XLSX.utils.decode_range(outgoing['!ref']);
  assert.deepEqual(outputRange.s, { r: 0, c: 0 });
  const markerRows = Object.entries(incoming).filter(([address, cell]) =>
    /^[A-Z]+[0-9]+$/.test(address) && cell.t === 's' &&
    cell.v.replace(/\s+/g, ' ').trim().toUpperCase() === 'PRODOTTI ESCLUSI'
  ).map(([address]) => XLSX.utils.decode_cell(address).r);
  const retainedRows = Math.min(sourceRange.e.r + 1, ...markerRows);
  assert.equal(outputRange.e.r, retainedRows, 'retained source order with one header row');
  assert.equal(outputRange.e.c + 1, ORDER.length, 'only columns A:M');
  for (const [col, label] of HEADERS.entries()) {
    const address = XLSX.utils.encode_cell({ r: 0, c: col });
    assert.deepEqual(typedValue(outgoing[address]), label === null ? null : ['s', label], address);
  }
  let populated = 0;
  let projected = 0;
  for (let row = 0; row <= sourceRange.e.r; row++) {
    const get = source => incoming[source + (row + 1)];
    const extras = [];
    for (let col = 0; col <= sourceRange.e.c; col++) {
      const address = XLSX.utils.encode_cell({ r: row, c: col });
      if (typedValue(incoming[address]) !== null) {
        populated++;
        if (row < retainedRows && col >= 2 && col !== 15) projected++; // A/B and ordinary discounts are outside the projection.
      }
      if (col >= 18) extras.push(XLSX.utils.encode_col(col));
    }
    if (row >= retainedRows) continue;
    const fallback = typedValue(get('E')) === null ? ['I', 'H'].find(col => get(col)?.t === 'n' && typedValue(get(col)) !== null) : undefined;
    const description = [...'GHIJKLN', ...extras].filter(col => col !== fallback)
      .map(get).filter(cell => typedValue(cell) !== null);
    const item = String(get('B')?.v ?? '').trim().toUpperCase() === 'I';
    const note = get('P');
    if (!item && typedValue(note) !== null && (note.v !== '' || description.length === 0)) {
      description.push(note);
      projected++;
    }
    for (const [col, direct] of [...ORDER].entries()) {
      const address = XLSX.utils.encode_cell({ r: row + 1, c: col });
      if (col === 5) {
        checkDescription(outgoing[address], description, address);
        continue;
      }
      if (col === 12) continue; // verify_canvas.py checks every formula and its cache independently.
      if (col === 8) {
        // Every calculated value is checked independently in verify_canvas.py.
        const value = typedValue(outgoing[address]);
        assert.ok(value === null || (value[0] === 'n' && Number.isFinite(value[1]) && value[1] >= 0), address);
        continue;
      }
      const from = direct === 'E' && fallback ? fallback : direct;
      const expected = from === '-' ? null : typedValue(get(from));
      assert.deepEqual(typedValue(outgoing[address]), expected, `${from}${row + 1} → ${address}`);
    }
  }
  return { workbook, outgoing, populated, projected, coordinates: (sourceRange.e.r + 1) * (sourceRange.e.c + 1) };
}

function createFixture(formula, firstRow = 'title', cutoff = false) {
  const rows = [];
  const put = (row, cells) => {
    rows[row - 1] = Array.from({ length: 20 });
    for (const [col, value] of Object.entries(cells)) rows[row - 1][XLSX.utils.decode_col(col)] = value;
  };
  const category = 'LINEA FUTURA';
  if (firstRow === 'title') put(1, { A: category, D: category, M: 'NOVITÀ – solo dal Canvas' });
  if (firstRow === 'item') put(1, { A: category, B: 'I', C: '12345', E: 4, G: 'PRIMA RIGA ARTICOLO', O: 2, Q: 22 });
  put(2, { A: category, G: 'ACQUISTANDO 7 PZ TRA' });
  const product = {
    A: category, B: 'I', C: '000321', E: 4, F: 20,
    G: '  Descrizione invariata \n con spazio finale  ',
    H: '=1+2', J: false, M: 'PROMO originale', N: '  note  ', O: 0.123456789012345,
    P: 0.019876543210987, Q: 22, R: '0002789012345', S: '', T: 'colonna aggiuntiva',
  };
  put(3, product);
  put(4, product);
  put(5, { A: category, B: 'I', C: '000999', E: 12, G: 'IN OMAGGIO 2 PZ DI', J: 'ACCESSORIO FUTURO', P: 'SM' });
  put(6, {});
  put(7, { A: 'ALTRA LINEA', B: 'I', C: 776, E: 4, F: 20, G: 'PRODOTTO CON EAN NUMERICO', O: 2, P: 'TP', Q: 22, R: 12345 });
  put(8, {});
  put(9, { H: 6, I: 7, J: 'COMPOSIZIONE CON I' });
  put(10, { H: 6, I: 'Dettaglio', J: 'COMPOSIZIONE CON H' });
  put(11, { E: '', G: 'Quantità impostata vuota', H: 6, I: 7 });
  put(12, { E: 9, G: 'NOTA SUI NUMERI', H: 0.123456789012345 });
  put(13, { J: 'PREMI', P: '2€/CT' });
  put(14, { B: ' i ', E: 4, G: 'SCONTO TESTUALE', O: 1.5, P: '7%', Q: 22 });
  put(15, { B: 'I', E: 4, G: 'VALORI TESTUALI', O: '1,00', P: '0,075', Q: '0' });
  put(16, { B: 'I', E: 4, G: 'IVA CON PARITA SUPERIORE', O: 1.05, P: 'TP', Q: 10 });
  put(17, { B: 'I', E: 4, G: 'IVA CON PARITA INFERIORE', O: '1.15', P: 'TP', Q: '10' });
  put(18, { B: 'I', E: 4, G: 'PREZZO NEGATIVO', O: -1, P: 0, Q: 22 });
  put(19, { B: 'I', E: 4, G: 'SCONTO NON NUMERICO', O: 1, P: 'NON VALIDO', Q: 22 });
  put(20, { B: 'I', E: 4, G: 'IVA FUORI INTERVALLO', O: 1, Q: 101 });
  put(21, { B: 'I', E: 4, G: 'SCONTO ASSENTE', O: 1.23, Q: 4 });
  put(22, { B: 'I', E: 4, G: 'PREZZO ZERO', O: 0, Q: 22 });
  put(23, { G: 'DETTAGLIO', P: 'NOTA IN P', T: 'COLONNA EXTRA' });
  put(24, { G: 'NESSUN SEPARATORE', P: '' });
  put(25, { P: '' });
  put(26, { P: 0 });
  put(27, { B: 'I', E: '4', G: 'QUANTITÀ TESTUALE', O: 2, P: 'TP', Q: 22 });
  put(28, { B: 'I', G: 'QUANTITÀ DA I', I: 4, O: 2, P: 'TP', Q: 22 });
  put(29, { G: 'PREZZO SENZA FLAG', E: 4, O: 2, Q: 22 });
  put(30, { B: 'I', E: 0, G: 'QUANTITÀ ZERO', O: 2, P: 'TP', Q: 22 });
  if (cutoff) {
    put(31, { G: 'NOTA SUI PRODOTTI ESCLUSI DELLA SETTIMANA' });
    put(32, {});
    put(33, { T: ' \tprodotti \n esclusi  ', B: 'I', E: 4, G: 'ARTICOLO SULLA RIGA TAGLIATA', O: 2, Q: 22 });
    const tail = 'LINEA DOPO IL TAGLIO';
    put(34, { A: tail, D: tail });
    put(35, { A: tail, G: 'ACQUISTANDO 3 CT TRA' });
    put(36, { A: tail, B: 'I', C: '008888', E: 4, G: 'ARTICOLO SCARTATO', O: 2, Q: 22 });
    put(37, { A: tail, B: 'I', C: '008889', G: 'IN OMAGGIO 1 CT DI', J: 'OMAGGIO SCARTATO', P: 'SM' });
  }
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet.G8 = { t: 'e', v: 0x07 }; // #DIV/0!, a saved value in the input.
  sheet.O3.z = '0.00';
  sheet.P3.z = '0%';
  sheet.R7.z = '0000000000000';
  if (formula) sheet.O7 = formula;
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Canvas futuro');
  const files = fflate.unzipSync(XLSX.write(book, { type: 'buffer', bookType: 'xlsx', bookSST: true }));
  const sheetPath = 'xl/worksheets/sheet1.xml';
  const worksheet = fflate.strFromU8(files[sheetPath]);
  const inputNumber = /(<c r="H12"[^>]*><v>)0\.123456789012345(<\/v>)/;
  assert.match(worksheet, inputNumber);
  // The lexical precision of this combined component exceeds the browser's Number precision.
  files[sheetPath] = fflate.strToU8(worksheet.replace(inputNumber, (_, before, after) =>
    before + '1.2345678901234501E-1' + after));
  return fflate.zipSync(files);
}

function assertLineTotal(sheet, row, net) {
  const cell = sheet[`M${row}`];
  assert.equal(cell?.f, `IF(D${row}="","",D${row}*E${row}*${net})`, `M${row}: quantity × units × net`);
  assert.deepEqual(typedValue(cell), ['s', ''], `M${row}: cached empty display`);
}

function assertSum(sheet, lastRow) {
  assert.equal(sheet.M2?.f, `SUM(M3:M${lastRow})`, 'M2 includes the last worksheet row');
  assert.deepEqual(typedValue(sheet.M2), ['n', 0], 'M2 is initialized to zero');
}

function giftRows(workbook) {
  return XLSX.utils.sheet_to_json(workbook.Sheets.OMAGGI, { header: 1, raw: true, blankrows: false }).slice(1);
}

async function main() {
  const originalPath = process.argv[2] || findCanvas49();
  const cloudChromium = '/usr/bin/chromium';
  const executablePath = process.env.CHROMIUM_PATH || (fs.existsSync(cloudChromium) ? cloudChromium : undefined);
  const browser = await chromium.launch({ executablePath });
  try {
    const context = await browser.newContext({ offline: true });
    const page = await context.newPage();
    const requests = [];
    page.on('request', request => requests.push(request.url()));
    for (const script of SHEET_SCRIPTS) await page.addScriptTag({ path: path.join(ROOT, script) });

    const future = createFixture();
    const newResult = await convert(page, future);
    const synthetic = compareCanvas(future, newResult.bytes);
    assert.equal(synthetic.outgoing.B4.v, '0002789012345');
    assert.equal(synthetic.outgoing.C4.v, '000321');
    assert.equal(synthetic.outgoing.C5.v, '000321', 'duplicate retained in position');
    assert.equal(synthetic.outgoing.B8.w, '0000000012345', 'numeric EAN retains original zero-padding');
    assert.equal(synthetic.outgoing.H4.v, 0.123456789012345);
    assert.equal(synthetic.outgoing.H4.w, '0.123456789012345', 'price mask shows all source precision');
    assert.equal(synthetic.outgoing.I4.v, 0.15);
    assert.equal(typedValue(synthetic.outgoing.J4), null, 'the source discount is absent from the output');
    assert.equal(synthetic.outgoing.K4.v, 22);
    assert.equal(synthetic.outgoing.G4.v, 'PROMO originale');
    assert.equal(synthetic.outgoing.F4.v, '  Descrizione invariata \n con spazio finale  \n=1+2\n0\n  note  \n\ncolonna aggiuntiva');
    assert.equal(synthetic.outgoing.F4.f, undefined, 'formula-looking text stays text');
    assert.equal(synthetic.outgoing.F9.t, 'e');
    assert.equal(synthetic.outgoing.E10.v, 7);
    assert.equal(synthetic.outgoing.F10.v, '6\nCOMPOSIZIONE CON I');
    assert.equal(synthetic.outgoing.E11.v, 6);
    assert.equal(synthetic.outgoing.F11.v, 'Dettaglio\nCOMPOSIZIONE CON H');
    assert.equal(synthetic.outgoing.E12.v, '');
    assert.equal(synthetic.outgoing.F12.v, 'Quantità impostata vuota\n6\n7');
    assert.equal(synthetic.outgoing.F13.v, 'NOTA SUI NUMERI\n1.2345678901234501E-1');
    assert.equal(synthetic.outgoing.F14.v, 'PREMI\n2€/CT');
    assert.equal(synthetic.outgoing.F15.v, 'SCONTO TESTUALE', 'trimmed lowercase item flag hides source discount');
    assert.equal(synthetic.outgoing.F24.v, 'DETTAGLIO\nCOLONNA EXTRA\nNOTA IN P');
    assert.equal(synthetic.outgoing.F25.v, 'NESSUN SEPARATORE');
    assert.deepEqual(typedValue(synthetic.outgoing.F26), ['s', '']);
    assert.deepEqual(typedValue(synthetic.outgoing.F27), ['n', 0]);
    assert.equal(newResult.stats.sourceCells, synthetic.projected);
    assert.ok(newResult.anomalies.some(entry => /G8|riga 8/i.test(entry)), 'original Excel error is reported separately');
    console.log(`PASS Canvas futuro: ${synthetic.coordinates} celle di origine, proiezione, precisione, accorpamento in F e fallback in E.`);

    const prices = [1.71, 0.92, 1.16, 1.26, null, null, null, 1.28, 0];
    for (const [offset, expected] of prices.entries()) {
      const row = offset + 15;
      const ivato = synthetic.outgoing[`I${row}`];
      assert.deepEqual(typedValue(ivato), expected === null ? null : ['n', expected], `IVATO at I${row}`);
      if (expected !== null) assert.equal(ivato.w, expected.toFixed(2), `two decimal places at I${row}`);
    }
    assert.equal(typedValue(synthetic.outgoing.I6), null, 'gift without source price keeps I blank');
    console.log('PASS IVATO: prezzi e sconti testuali, arrotondamento pari, zero, valori invalidi e omaggio senza prezzo.');

    assertSum(synthetic.outgoing, 31);
    assertLineTotal(synthetic.outgoing, 4, '0.12');
    assertLineTotal(synthetic.outgoing, 8, '2.00');
    assertLineTotal(synthetic.outgoing, 15, '1.40');
    assertLineTotal(synthetic.outgoing, 16, '0.92');
    assertLineTotal(synthetic.outgoing, 21, '1.00'); // Net can be valid when VAT is invalid.
    assertLineTotal(synthetic.outgoing, 23, '0.00');
    for (const row of [6, 9, 14, 19, 20, 28, 29, 30, 31]) {
      assert.equal(synthetic.outgoing[`M${row}`]?.f, undefined, `M${row} has no line total`);
      assert.equal(typedValue(synthetic.outgoing[`M${row}`]), null);
    }
    const firstItem = createFixture(undefined, 'item');
    const firstItemOutput = compareCanvas(firstItem, (await convert(page, firstItem)).bytes).outgoing;
    assertLineTotal(firstItemOutput, 2, '2.00');
    const missingFirst = createFixture(undefined, 'missing');
    const missingOutput = compareCanvas(missingFirst, (await convert(page, missingFirst)).bytes).outgoing;
    assertSum(missingOutput, 31);
    console.log('PASS TOTALE: formule con imponibile, righe idonee e somma fino all’ultima riga.');

    const futureGifts = giftRows(synthetic.workbook);
    assert.equal(futureGifts.length, 1);
    assert.deepEqual(futureGifts[0].slice(0, 9), [
      'LINEA FUTURA', 'ACQUISTANDO 7 PZ TRA', 7, 'pezzi', 'IN OMAGGIO 2 PZ DI', '000999', 'ACCESSORIO FUTURO', 2, 'pezzi',
    ]);
    assert.match(futureGifts[0][10], /\b2\b/);
    assert.match(futureGifts[0][10], /\b5\b/);
    console.log('PASS Omaggio futuro: unità PZ, codice testuale, fonti e quantità dal nuovo file.');

    const cachedFormula = createFixture({ t: 'n', v: 42, f: '40+2' });
    const cachedResult = await convert(page, cachedFormula);
    const cached = compareCanvas(cachedFormula, cachedResult.bytes);
    assert.equal(cached.outgoing.H8.v, 42);
    assert.equal(cached.outgoing.H8.f, undefined);
    assert.ok(cachedResult.anomalies.some(entry => /O7.*formula/i.test(entry)));
    await assert.rejects(() => convert(page, createFixture({ t: 'n', f: '40+2' })), /formula.*risultato salvato/i);
    console.log('PASS Formule: risultato salvato conservato e segnalato; senza risultato conversione bloccata.');

    const cutoffSource = createFixture(undefined, 'title', true);
    const cutoffResult = await convert(page, cutoffSource);
    const cutoff = compareCanvas(cutoffSource, cutoffResult.bytes);
    assert.equal(cutoff.outgoing['!ref'], 'A1:M33');
    assert.equal(cutoff.outgoing.F32.v, 'NOTA SUI PRODOTTI ESCLUSI DELLA SETTIMANA');
    for (let column = 0; column < ORDER.length; column++) {
      assert.equal(typedValue(cutoff.outgoing[XLSX.utils.encode_cell({ r: 32, c: column })]), null);
    }
    assertSum(cutoff.outgoing, 33);
    assert.equal(cutoffResult.stats.sourceRows, 37);
    assert.equal(cutoffResult.stats.sourceCells, cutoff.projected);
    assert.deepEqual(giftRows(cutoff.workbook), futureGifts);
    const cutoffPackage = fflate.unzipSync(cutoffResult.bytes);
    for (const [filename, contents] of Object.entries(cutoffPackage)) {
      if (filename.endsWith('.xml')) {
        assert.doesNotMatch(fflate.strFromU8(contents), /ARTICOLO SULLA RIGA TAGLIATA|LINEA DOPO IL TAGLIO|ARTICOLO SCARTATO|OMAGGIO SCARTATO|prodotti\s+esclusi/);
      }
    }
    console.log('PASS PRODOTTI ESCLUSI: marcatore normalizzato, righe precedenti e buchi mantenuti, coda assente anche dalle stringhe del pacchetto.');

    await assert.rejects(() => convert(page, Buffer.from('invalid excel')));
    await assert.rejects(() => convert(page, newResult.bytes));
    console.log('PASS Input non valido e file già convertito rifiutati.');

    if (originalPath) {
      const original = fs.readFileSync(originalPath);
      const generated = await convert(page, original);
      const comparison = compareCanvas(original, generated.bytes);
      assert.equal(generated.stats.sourceCells, comparison.projected);
      console.log(`PASS Proiezione Canvas allegato: ${comparison.coordinates} coordinate di origine, di cui ${comparison.populated} con valori.`);

      if (path.basename(originalPath) === '49,1 30nov-04dic.xlsx') {
        const { outgoing, workbook, populated, projected, coordinates } = comparison;
        assert.equal(coordinates, 123444);
        assert.equal(populated, 62561);
        assert.equal(projected, 43412);
        assert.equal(generated.stats.sourceSheets, 1);
        assert.equal(generated.stats.sourceRows, 6858);
        assert.equal(generated.stats.giftRows, 11);
        assert.equal(outgoing.C146.v, 26327);
        assert.equal(outgoing.C147.v, 26327);
        assert.equal(outgoing.E502.v, 12);
        assert.equal(outgoing.F502.v, 'DENT. SENSODYNE 80+20ML FRESH CLEAN');
        assert.equal(outgoing.F3749.v, 'ACQUISTANDO 20 CT TRA');
        assert.equal(outgoing.F3782.v, 'IN OMAGGIO 1 CT DI\nPHON PROFESSIONALE 2200w');
        assert.equal(outgoing.C6786.v, 26718);
        assert.equal(outgoing.F6786.v, 'WINNIS TABS X 24 LAVASTOVIGLIE LEMO');
        for (const row of [6787, 6788]) {
          for (let col = 0; col < ORDER.length; col++) {
            assert.equal(typedValue(outgoing[XLSX.utils.encode_cell({ r: row - 1, c: col })]), null);
          }
        }
        assert.deepEqual(typedValue(outgoing.H3), ['n', 3.25]);
        assert.deepEqual(typedValue(outgoing.I3), ['n', 3.96]);
        assert.equal(typedValue(outgoing.J3), null);
        assert.deepEqual(typedValue(outgoing.K3), ['n', 22]);
        assert.deepEqual(typedValue(outgoing.I2852), ['n', 1.71], 'half-cent normalized to Excel precision before rounding');
        assert.deepEqual(typedValue(outgoing.I2853), ['n', 1.09]);
        assert.equal(typedValue(outgoing.I3782), null);
        assert.equal(outgoing['!ref'], 'A1:M6788');
        assertSum(outgoing, 6788);
        assertLineTotal(outgoing, 3, '3.25');
        assertLineTotal(outgoing, 2852, '1.40');
        assert.equal(typedValue(outgoing.M3782), null);
        assert.equal(typedValue(outgoing.M6787), null);
        assert.equal(typedValue(outgoing.M6788), null);
        const gifts = giftRows(workbook);
        assert.equal(gifts.length, 11);
        const elvive = gifts.find(row => row[0].startsWith('ELVIVE'));
        assert.ok(elvive, 'Elvive present');
        assert.deepEqual(elvive.slice(1, 9), ['ACQUISTANDO 20 CT TRA', 20, 'cartoni', 'IN OMAGGIO 1 CT DI', 36, 'PHON PROFESSIONALE 2200w', 1, 'cartoni']);
        assert.match(elvive[10], /3748/);
        assert.match(elvive[10], /3781/);
        const venus = gifts.find(row => row[0].includes('VENUS'));
        assert.ok(venus && /\(1\+1\)/.test(venus[1]));
        assert.match(venus[12], /Da verificare/i);
        assert.equal(gifts.filter(row => row[0].includes('SCOTTONELLE')).length, 2);
        console.log('PASS Canvas 49: duplicati, composizione, nota Elvive, omaggio, ultimo articolo WINNIS e due righe vuote prima del marcatore; 11 record omaggi.');
      }
      const outputPath = process.argv[3] || path.join(fs.mkdtempSync(path.join(os.tmpdir(), 'canvas-verified-')), 'New.xlsx');
      fs.writeFileSync(outputPath, generated.bytes);
      console.log(`Excel verificato: ${outputPath}`);
    } else {
      console.log('SKIP Canvas reale: passare il percorso dell’allegato per verificare tutte le sue celle.');
    }
    assert.deepEqual(requests, [], 'no outbound requests during any conversion');
    console.log('PASS Conversioni con Chromium offline, senza richieste di rete.');
  } finally {
    await browser.close();
  }
}

main().catch(error => {
  console.error(error);
  process.exitCode = 1;
});
