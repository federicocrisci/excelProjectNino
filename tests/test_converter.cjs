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

const ROOT = path.resolve(__dirname, '..');
const ORDER = [4, 18, 3, null, 5, 7, null, 15, null, null, null, 6, null, 16, 17, 1, 2, 8, 9, 10, 11, 12, 13, 14];
const EXTRA_COLUMNS = ORDER.length - 18;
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

function compareCanvas(original, result) {
  const incoming = FIRST_SHEET(READ(original));
  const workbook = READ(result);
  assert.deepEqual(workbook.SheetNames, ['CANVAS', 'OMAGGI']);
  const outgoing = workbook.Sheets.CANVAS;
  const sourceRange = XLSX.utils.decode_range(incoming['!ref']);
  const outputRange = XLSX.utils.decode_range(outgoing['!ref']);
  assert.equal(outputRange.e.r, sourceRange.e.r, 'same final row');
  assert.equal(outputRange.e.c, sourceRange.e.c + EXTRA_COLUMNS, 'source columns plus empty layout slots');
  let populated = 0;
  // Include all positions, even cells that are absent, empty rows and styled trailing blanks.
  for (let row = 0; row <= sourceRange.e.r; row++) {
    for (let col = 0; col <= outputRange.e.c; col++) {
      const originalCol = col < ORDER.length ? ORDER[col] : col + 1 - EXTRA_COLUMNS;
      const outputAddress = XLSX.utils.encode_cell({ r: row, c: col });
      if (originalCol === null) {
        assert.equal(typedValue(outgoing[outputAddress]), null, `${outputAddress} is an empty layout slot`);
        continue;
      }
      const inputAddress = XLSX.utils.encode_cell({ r: row, c: originalCol - 1 });
      const expected = typedValue(incoming[inputAddress]);
      assert.deepEqual(typedValue(outgoing[outputAddress]), expected, `${inputAddress} → ${outputAddress}`);
      if (expected !== null) populated++;
    }
  }
  return { workbook, outgoing, populated, coordinates: (sourceRange.e.r + 1) * (sourceRange.e.c + 1) };
}

function createFixture(formula) {
  const rows = [];
  const put = (row, cells) => {
    rows[row - 1] = Array.from({ length: 20 });
    for (const [col, value] of Object.entries(cells)) rows[row - 1][XLSX.utils.decode_col(col)] = value;
  };
  const category = 'LINEA FUTURA';
  put(1, { A: category, D: category, M: 'NOVITÀ – solo dal Canvas' });
  put(2, { A: category, G: 'ACQUISTANDO 7 PZ TRA' });
  const product = {
    A: category, B: 'I', C: '000321', E: 4, F: 20,
    G: '  Descrizione invariata \n con spazio finale  ',
    H: '=1+2', J: false, M: 'PROMO originale', N: '  note  ', O: 0.123456789012345,
    P: 0.019876543210987, Q: 22, R: '0002789012345', S: '', T: 'colonna aggiuntiva',
  };
  put(3, product);
  put(4, product);
  put(5, { A: category, B: 'I', C: '000999', G: 'IN OMAGGIO 2 PZ DI', J: 'ACCESSORIO FUTURO', P: 'SM' });
  put(6, {});
  put(7, { A: 'ALTRA LINEA', B: 'I', C: 776, E: 4, F: 20, G: 'PRODOTTO CON EAN NUMERICO', O: 2, P: 'TP', Q: 22, R: 12345 });
  put(8, { I: 'PREMI', P: '1,5€/CT' });
  const sheet = XLSX.utils.aoa_to_sheet(rows);
  sheet.G8 = { t: 'e', v: 0x07 }; // #DIV/0!, a saved value in the input.
  sheet.O3.z = '0.00';
  sheet.P3.z = '0%';
  sheet.R7.z = '0000000000000';
  if (formula) sheet.O7 = formula;
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, sheet, 'Canvas futuro');
  return XLSX.write(book, { type: 'buffer', bookType: 'xlsx', bookSST: true });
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
    assert.equal(synthetic.outgoing.B3.v, '0002789012345');
    assert.equal(synthetic.outgoing.C3.v, '000321');
    assert.equal(synthetic.outgoing.C4.v, '000321', 'duplicate retained in position');
    assert.equal(synthetic.outgoing.B7.w, '0000000012345', 'numeric EAN retains original zero-padding');
    assert.equal(synthetic.outgoing.H3.v, 0.123456789012345);
    assert.equal(synthetic.outgoing.H3.w, '0.123456789012345', 'price mask shows all source precision');
    assert.equal(synthetic.outgoing.N3.v, 0.019876543210987);
    assert.equal(synthetic.outgoing.N3.w, '1.9876543210987%', 'discount mask shows all source precision');
    assert.equal(synthetic.outgoing.O3.v, 22);
    assert.equal(synthetic.outgoing.R3.v, '=1+2');
    assert.equal(synthetic.outgoing.R3.f, undefined, 'formula-looking text stays text');
    assert.equal(synthetic.outgoing.Z3.v, 'colonna aggiuntiva');
    assert.equal(synthetic.outgoing.F8.t, 'e');
    assert.ok(newResult.anomalies.some(entry => /G8|riga 8/i.test(entry)), 'original Excel error is reported separately');
    console.log(`PASS Canvas futuro: ${synthetic.coordinates} celle, tipi, precisione, duplicati, colonne extra ed errore Excel.`);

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
    assert.equal(cached.outgoing.H7.v, 42);
    assert.equal(cached.outgoing.H7.f, undefined);
    assert.ok(cachedResult.anomalies.some(entry => /O7.*formula/i.test(entry)));
    await assert.rejects(() => convert(page, createFixture({ t: 'n', f: '40+2' })), /formula.*risultato salvato/i);
    console.log('PASS Formule: risultato salvato conservato e segnalato; senza risultato conversione bloccata.');

    await assert.rejects(() => convert(page, Buffer.from('invalid excel')));
    await assert.rejects(() => convert(page, newResult.bytes));
    console.log('PASS Input non valido e file già convertito rifiutati.');

    if (originalPath) {
      const original = fs.readFileSync(originalPath);
      const generated = await convert(page, original);
      const comparison = compareCanvas(original, generated.bytes);
      console.log(`PASS Canvas allegato: ${comparison.coordinates} celle confrontate, ${comparison.populated} con valori.`);

      if (path.basename(originalPath) === '49,1 30nov-04dic.xlsx') {
        const { outgoing, workbook, populated, coordinates } = comparison;
        assert.equal(coordinates, 123444);
        assert.equal(populated, 62561);
        assert.deepEqual(generated.stats, { sourceSheets: 1, sourceRows: 6858, sourceCells: 62561, giftRows: 11 });
        assert.equal(outgoing.C145.v, 26327);
        assert.equal(outgoing.C146.v, 26327);
        assert.equal(outgoing.S501.v, 12);
        assert.equal(outgoing.T501.v, 'DENT. SENSODYNE 80+20ML FRESH CLEAN');
        assert.equal(outgoing.F3748.v, 'ACQUISTANDO 20 CT TRA');
        assert.equal(outgoing.T3781.v, 'PHON PROFESSIONALE 2200w');
        assert.equal(outgoing.T6845.v, 'PREMI');
        assert.equal(outgoing.N6857.v, '1,5€/CT');
        assert.equal(outgoing['!ref'], 'A1:X6858');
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
        console.log('PASS Canvas 49: duplicati, composizione, nota Elvive, omaggio, PREMI e righe finali; 11 record omaggi.');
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
