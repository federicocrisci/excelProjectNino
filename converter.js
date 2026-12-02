/* Copia dei valori OOXML e analisi separata degli omaggi, interamente locale. */
(function (root) {
  'use strict';

  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  // New Grieco's A–M layout, with labels for the values actually copied.
  const ORDER = [4, 18, 3, null, 5, 7, 13, 15, null, null, 17, 6, null];
  const HEADERS = [null, null, null, null, null, null, null, 'PREZZO ORIG.', 'PR. IVATO', 'Varianza', 'IVA', 'CxB', 'TOTALE'];
  const WIDTHS = [2.7109375, 16, 6.5703125, 4.28515625, 4.7109375, 47.7109375, 10.7109375,
    13, 9.28515625, 9.28515625, 6, 5, 9.28515625];
  const SOURCE_COLS = 18;
  const ROW_HEIGHT = 12.75;
  const DETAILS = [8, 9, 10, 11, 12, 14];
  const LIMIT = 30 * 1024 * 1024;
  const XML_LIMIT = 128 * 1024 * 1024;
  const decoder = new TextDecoder();
  const encoder = new TextEncoder();
  const serializer = new XMLSerializer();

  function parse(bytes, label) {
    if (!bytes) throw new Error('Parte Excel mancante: ' + label + '.');
    const doc = new DOMParser().parseFromString(decoder.decode(bytes), 'application/xml');
    if (doc.doctype || doc.getElementsByTagNameNS('*', 'parsererror').length) {
      throw new Error('XML Excel non valido: ' + label + '.');
    }
    return doc;
  }

  function write(doc) {
    return encoder.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      serializer.serializeToString(doc.documentElement));
  }

  const children = (parent, name) => parent ? Array.from(parent.children).filter(el => el.localName === name) : [];
  const child = (parent, name) => children(parent, name)[0];
  const firstText = (parent, name) => child(parent, name)?.textContent;
  const hasValue = cell => cell && (child(cell, 'v') || child(cell, 'is'));

  function add(parent, name, attrs = {}) {
    const node = parent.ownerDocument.createElementNS(parent.namespaceURI, name);
    for (const [key, val] of Object.entries(attrs)) node.setAttribute(key, val);
    parent.appendChild(node);
    return node;
  }

  function relationships(files, part) {
    const i = part.lastIndexOf('/') + 1;
    const directory = part.slice(0, i);
    const path = directory + '_rels/' + part.slice(i) + '.rels';
    return files[path] ? parse(files[path], path).documentElement : null;
  }

  function related(rels, part, type, id) {
    const rel = rels && children(rels, 'Relationship').find(r =>
      r.getAttribute('Type') === REL + '/' + type && (!id || r.getAttribute('Id') === id));
    if (!rel || rel.getAttribute('TargetMode') === 'External') return null;
    const target = rel.getAttribute('Target');
    if (!target || target.includes('\\')) throw new Error('Percorso interno Excel non valido.');
    const base = part.slice(0, part.lastIndexOf('/') + 1);
    const bits = [];
    for (const segment of (target.startsWith('/') ? target : base + target).split('/')) {
      if (segment === '..') {
        if (!bits.length) throw new Error('Percorso interno Excel non valido.');
        bits.pop();
      } else if (segment && segment !== '.') {
        bits.push(segment);
      }
    }
    return bits.join('/');
  }

  function bounds(sheet) {
    const dimension = child(sheet, 'dimension')?.getAttribute('ref') || 'A1';
    const end = dimension.split(':').at(-1);
    const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(end);
    if (!match) throw new Error('Area utilizzata del Canvas non valida.');
    return {rows: Number(match[2]), cols: root.XLSX.utils.decode_col(match[1]) + 1};
  }

  function address(column, row) {
    return root.XLSX.utils.encode_col(column - 1) + row;
  }

  function inputCells(sheet, dimensions) {
    const sheetData = child(sheet, 'sheetData');
    if (!sheetData) throw new Error('Area dati Excel mancante.');
    const rows = new Map();
    let previousRow = 0;
    for (const row of children(sheetData, 'row')) {
      const rowNumber = Number(row.getAttribute('r') || previousRow + 1);
      if (!Number.isInteger(rowNumber) || rowNumber <= previousRow || rowNumber > 1048576) {
        throw new Error('Numerazione delle righe Excel non valida.');
      }
      previousRow = rowNumber;
      const cells = new Map();
      let previousCol = 0;
      for (const cell of children(row, 'c')) {
        const ref = cell.getAttribute('r') || address(previousCol + 1, rowNumber);
        const match = /^([A-Z]{1,3})([1-9]\d*)$/.exec(ref);
        if (!match || Number(match[2]) !== rowNumber) throw new Error('Indirizzo Excel non valido: ' + ref + '.');
        const col = root.XLSX.utils.decode_col(match[1]) + 1;
        if (col > 16384 || cells.has(col)) throw new Error('Indirizzo Excel non valido o duplicato: ' + ref + '.');
        previousCol = col;
        dimensions.cols = Math.max(dimensions.cols, col);
        cells.set(col, cell);
      }
      rows.set(rowNumber, cells);
      dimensions.rows = Math.max(dimensions.rows, rowNumber);
    }
    return rows;
  }

  function styleFactory(styles) {
    const styleSheet = styles.documentElement;
    const fonts = child(styleSheet, 'fonts');
    const fills = child(styleSheet, 'fills');
    const borders = child(styleSheet, 'borders');
    const xfs = child(styleSheet, 'cellXfs');
    const originals = children(xfs, 'xf');
    let numFmts = child(styleSheet, 'numFmts');
    if (!numFmts) {
      numFmts = add(styleSheet, 'numFmts', {count: 0});
      styleSheet.insertBefore(numFmts, styleSheet.firstChild);
    }
    const formats = new Map(children(numFmts, 'numFmt').map(el =>
      [Number(el.getAttribute('numFmtId')), el.getAttribute('formatCode')]));
    const formatIds = new Map(Array.from(formats, ([id, code]) => [code, id]));
    let nextNumFmt = Math.max(163, ...formats.keys()) + 1;

    function append(parent, tag, attrs) {
      const index = children(parent, tag).length;
      const node = add(parent, tag, attrs);
      parent.setAttribute('count', index + 1);
      return [index, node];
    }

    function font(color, size, bold, name = 'Calibri') {
      const [id, node] = append(fonts, 'font');
      if (bold) add(node, 'b');
      add(node, 'sz', {val: size});
      add(node, 'color', color ? {rgb: 'FF' + color} : {auto: 1});
      add(node, 'name', {val: name});
      add(node, 'family', {val: 2});
      return id;
    }

    function fill(color) {
      const [id, node] = append(fills, 'fill');
      const pattern = add(node, 'patternFill', {patternType: 'solid'});
      add(pattern, 'fgColor', {rgb: 'FF' + color});
      add(pattern, 'bgColor', {indexed: 64});
      return id;
    }

    const palette = {
      text: font(null, 10, false),
      code: font(null, 10, true),
      ean: font('808080', 9, true),
      quantity: font('003366', 10, false),
      vatPrice: font('003366', 10, true),
      variance: font('008000', 9, true),
      price: font('0066CC', 10, true),
      marker: font('FF0000', 9, true),
      heading: font('FF0000', 13, true),
      headerBlank: font('FF0000', 13, true, 'Aptos Narrow'),
      headerPrice: font('3366FF', 9, true),
      headerVatPrice: font(null, 9, true),
      headerVat: font('000080', 9, true),
      headerAvailability: font('003366', 9, true),
      headerTotal: font('FF0000', 9, true),
      giftsBody: font('203046', 10, false),
      giftsHeader: font('FFFFFF', 10, true)
    };
    const white = fill('FFFFFF');
    const yellow = fill('FFFFCC');
    const giftsBlue = fill('173B5E');

    function border(edges, color = 'FF000000') {
      const [id, lines] = append(borders, 'border');
      ['left', 'right', 'top', 'bottom'].forEach((edge, index) => {
        const weight = edges[index];
        const side = add(lines, edge, weight ? {style: weight} : {});
        if (weight) add(side, 'color', {rgb: color});
      });
      add(lines, 'diagonal');
      return id;
    }

    const hair = border(['hair', 'hair', 'hair', 'hair']);
    const description = border(['hair', null, 'hair', 'hair']);
    const yellowEdges = border(['double', 'double', 'hair', 'hair']);
    const section = border([null, null, 'thin', 'thin']);
    const giftsGrid = border(['thin', 'thin', 'thin', 'thin'], 'FFD7DFE7');
    const looks = {
      description: {font: 'text', border: description, align: 'left'},
      promotion: {font: 'code', border: description, align: 'left'},
      entry: {font: 'code', border: yellowEdges, fill: yellow, align: 'center'},
      heading: {border: section, fill: white, align: 'left'},
      section: {font: 'text', border: section, fill: white},
      marker: {fill: white, align: 'right'},
      headerBlank: {fill: white},
      headerPrice: {fill: white},
      headerVatPrice: {fill: white},
      headerVariance: {font: 'variance', fill: white},
      headerVat: {fill: white},
      headerAvailability: {fill: white},
      headerTotal: {fill: white},
      vatPrice: {numberFormat: 2},
      total: {font: 'text', fill: white, numberFormat: 2},
      text: {align: 'left'},
      giftsHeader: {border: giftsGrid, fill: giftsBlue, align: 'general'},
      giftsBody: {border: giftsGrid, align: 'general'}
    };
    const cache = new Map();

    function numberFormat(original, column, cell) {
      if (!cell || !['n', null].includes(cell.getAttribute('t')) || !firstText(cell, 'v')) return original;
      const fmt = formats.get(original) ?? root.XLSX.SSF._table[original] ?? '';
      const value = Number(firstText(cell, 'v'));
      if ([3, 18].includes(column) && original === 0 && Number.isInteger(value)) return 1;
      if ([3, 18].includes(column)) return original;
      const fixed = /^(0(?:\.0+)?)(%?)$/.exec(fmt);
      if (!fixed) return original;
      const [, mask, percent] = fixed;
      if (mask === '0' && !percent && /^-?\d+$/.test(firstText(cell, 'v'))) return original;
      if (value !== 0 && Math.abs(value) < 1e-14 && !percent) return 0;
      const expanded = value !== 0 && Math.abs(value) < 1e-14
        ? '0.##############E+00%'
        : mask + (mask.includes('.') ? '' : '.') + '#'.repeat(15) + percent;
      if (!formatIds.has(expanded)) {
        add(numFmts, 'numFmt', {numFmtId: nextNumFmt, formatCode: expanded});
        numFmts.setAttribute('count', children(numFmts, 'numFmt').length);
        formatIds.set(expanded, nextNumFmt++);
      }
      return formatIds.get(expanded);
    }

    return (kind, cell, originalColumn, wrap = false) => {
      const original = originals[Number(cell?.getAttribute('s') || 0)];
      if (!original) throw new Error('Riferimento a stile Excel non valido.');
      const look = looks[kind] ?? {};
      const numFmtId = look.numberFormat ?? numberFormat(Number(original.getAttribute('numFmtId') || 0), originalColumn, cell);
      const key = kind + ':' + numFmtId + ':' + wrap;
      if (!cache.has(key)) {
        const [id, style] = append(xfs, 'xf', {
          numFmtId, fontId: palette[look.font ?? kind], fillId: look.fill ?? 0, borderId: look.border ?? hair, xfId: 0,
          applyNumberFormat: 1, applyFont: 1, applyFill: 1, applyBorder: 1, applyAlignment: 1
        });
        add(style, 'alignment', {horizontal: look.align ?? 'center', vertical: 'center', wrapText: wrap ? 1 : 0});
        cache.set(key, id);
      }
      return cache.get(key);
    };
  }

  function setColumns(sheet, widths) {
    const cols = add(sheet, 'cols');
    sheet.insertBefore(cols, child(sheet, 'sheetData'));
    widths.forEach((width, index) => add(cols, 'col', {
      min: index + 1, max: index + 1, width, customWidth: 1
    }));
  }

  function view(sheet, freeze) {
    child(sheet, 'sheetViews')?.remove();
    const views = add(sheet, 'sheetViews');
    sheet.insertBefore(views, child(sheet, 'sheetFormatPr') || child(sheet, 'cols') || child(sheet, 'sheetData'));
    const sheetView = add(views, 'sheetView', {workbookViewId: 0});
    if (freeze) {
      add(sheetView, 'pane', freeze);
      add(sheetView, 'selection', {pane: freeze.activePane, activeCell: freeze.topLeftCell, sqref: freeze.topLeftCell});
    }
  }

  const COLUMN_STYLES = ['heading', 'ean', 'code', 'entry', 'quantity', 'description',
    'marker', 'price', 'vatPrice', 'variance', 'quantity', 'quantity', 'total'];
  const HEADER_STYLES = ['headerBlank', 'headerBlank', 'headerBlank', 'headerBlank', 'headerBlank', 'headerBlank',
    'headerBlank', 'headerPrice', 'headerVatPrice', 'headerVariance', 'headerVat', 'headerAvailability', 'headerTotal'];

  function kindFor(outputCol, heading, promotion) {
    if (heading && outputCol > 1 && outputCol !== 6 && outputCol !== 7) return 'section';
    if (promotion && outputCol === 6) return 'promotion';
    return COLUMN_STYLES[outputCol - 1];
  }

  function rawValue(cell, omitFormula = false) {
    return cell.getAttribute('t') + '|' + Array.from(cell.children)
      .filter(el => !omitFormula || el.localName !== 'f').map(el => serializer.serializeToString(el)).join('');
  }

  function inlineText(parent, ref, style, text) {
    if (text.length > 32767) throw new Error('Il testo in ' + ref + ' supera il limite Excel di 32.767 caratteri.');
    const node = add(add(add(parent, 'c', {r: ref, s: style, t: 'inlineStr'}), 'is'), 't');
    node.setAttributeNS('http://www.w3.org/XML/1998/namespace', 'xml:space', 'preserve');
    const escape = character => '_x' + character.charCodeAt(0).toString(16).padStart(4, '0') + '_';
    node.textContent = text.replace(/_(?=x[0-9a-f]{4}_)/gi, escape)
      .replace(/[\u0000-\u0008\u000B-\u001F\uFFFE\uFFFF]/g, escape);
  }

  function verify(canvas, dimensions, expected) {
    const outputDims = bounds(canvas);
    const outputRows = inputCells(canvas, outputDims);
    if (outputRows.size !== expected.size || outputDims.rows !== dimensions.rows + 1 ||
        outputDims.cols !== ORDER.length) {
      throw new Error('Controllo di integrità: è cambiata l’area del Canvas.');
    }
    for (const [rowNumber, row] of expected) {
      const actual = outputRows.get(rowNumber);
      if (!actual || actual.size !== row.size) throw new Error('Controllo di integrità: riga ' + rowNumber + '.');
      for (const [column, value] of row) {
        const cell = actual.get(column);
        if (!cell || rawValue(cell) !== value) {
          throw new Error('Controllo di integrità: cella ' + address(column, rowNumber) + '.');
        }
      }
    }
  }

  function wrappedLines(value, width) {
    if (typeof value !== 'string') return 1;
    return value.split(/\r\n|\n|\r/).reduce((total, line) =>
      total + Math.max(1, Math.ceil(line.length / (width * 0.9))), 0);
  }

  function isItem(row) {
    return String(row?.[1] ?? '').trim().toUpperCase() === 'I';
  }

  function project(cells, row) {
    const primary = ORDER.slice();
    if (!hasValue(cells.get(5))) {
      primary[4] = [9, 8].find(column => {
        const cell = cells.get(column);
        return hasValue(cell) && [null, 'n'].includes(cell.getAttribute('t'));
      }) ?? 5;
    }
    const extras = Array.from(cells.keys()).filter(col => col > SOURCE_COLS).sort((a, b) => a - b);
    const details = [7, ...DETAILS, ...extras]
      .filter(column => column !== primary[4] && hasValue(cells.get(column)));
    // P is a discount on item rows and can hold a note on other rows (e.g. PREMI).
    if (!isItem(row) && hasValue(cells.get(16)) &&
        (row?.[15] !== '' || details.length === 0)) details.push(16);
    return primary.map((column, i) => i === 5
      ? details
      : hasValue(cells.get(column)) ? [column] : []);
  }

  function valueText(cell, decoded) {
    if (!['s', 'str', 'inlineStr'].includes(cell.getAttribute('t'))) return firstText(cell, 'v') ?? '';
    return decoded ?? '';
  }

  function decimalNumber(value) {
    if (typeof value === 'string') {
      const text = value.trim();
      if (!/^(?:\d+(?:[.,]\d+)?|[.,]\d+)$/.test(text)) return null;
      value = Number(text.replace(',', '.'));
    }
    return typeof value === 'number' && Number.isFinite(value) && value >= 0 ? value : null;
  }

  function discountRate(value) {
    if (value == null || value === '') return 0;
    if (typeof value === 'string') {
      const text = value.trim().toUpperCase();
      if (!text || text === 'TP' || text === 'SM') return 0;
      if (text.endsWith('%')) {
        const percent = decimalNumber(text.slice(0, -1));
        return percent === null ? null : percent / 100;
      }
    }
    return decimalNumber(value);
  }

  function decimalFraction(value) {
    // Work at Excel's 15 significant digits while keeping the original cells intact.
    const [digits, power] = value.toExponential(14).split('e');
    const exponent = Number(power) - 14;
    const integer = BigInt(digits.replace('.', ''));
    if (exponent >= 0) return [integer * 10n ** BigInt(exponent), 1n];
    return [integer, 10n ** BigInt(-exponent)];
  }

  function roundRatio(numerator, denominator) {
    const cents = numerator / denominator;
    const remainder = numerator % denominator * 2n;
    return remainder > denominator || (remainder === denominator && cents % 2n === 1n) ? cents + 1n : cents;
  }

  function netPriceInCents(row, cells) {
    if ([15, 16].some(column => cells.get(column)?.getAttribute('t') === 'e')) return null;
    const price = decimalNumber(row?.[14]);
    const discount = discountRate(row?.[15]);
    if (price === null || discount === null || discount > 1) return null;
    const [priceUnits, priceScale] = decimalFraction(price);
    const [discountUnits, discountScale] = decimalFraction(discount);
    const netCents = roundRatio(100n * priceUnits * (discountScale - discountUnits), priceScale * discountScale);
    return netCents <= 999999999999999n ? netCents : null;
  }

  function priceWithVat(row, cells, netCents) {
    if (netCents === null || cells.get(17)?.getAttribute('t') === 'e') return null;
    const rawVat = row?.[16];
    const vat = decimalNumber(typeof rawVat === 'string' ? rawVat.trim().replace(/%$/, '') : rawVat);
    if (vat === null || vat > 100) return null;
    const [vatUnits, vatScale] = decimalFraction(vat);
    const grossCents = roundRatio(netCents * (100n * vatScale + vatUnits), 100n * vatScale);
    if (grossCents > 999999999999999n) return null;
    return (Number(grossCents) / 100).toFixed(2);
  }

  function orderTotalCell(row, ref, style, formula, cached = '') {
    const dest = add(row, 'c', {r: ref, s: style, t: cached === '' ? 'str' : 'n'});
    add(dest, 'f').textContent = formula;
    add(dest, 'v').textContent = cached;
    return dest;
  }

  function checkCell(cell, originalRef, anomalies) {
    const type = cell.getAttribute('t');
    const formula = child(cell, 'f');
    if (formula && (!hasValue(cell) || (firstText(cell, 'v') === '' && type !== 'str'))) {
      throw new Error('La formula in ' + originalRef + ' non ha un risultato salvato. Apri e salva il Canvas in Excel prima di riprovare.');
    }
    if (formula) anomalies.push(originalRef + ': copiato il risultato salvato della formula.');
    if (type === 'e') anomalies.push(originalRef + ': errore Excel già presente nell’originale, copiato invariato.');
    if (/^[CR]\d+$/.test(originalRef) && [null, 'n'].includes(type) &&
        Math.abs(Number(firstText(cell, 'v'))) >= 1e15) {
      anomalies.push(originalRef + ': identificativo numerico di almeno 16 cifre, verifica la precisione nel file madre.');
    }
    if (cell.hasAttribute('vm') || cell.hasAttribute('cm')) {
      throw new Error('La cella ' + originalRef + ' usa un tipo di dato Excel avanzato non supportato.');
    }
  }

  function makeCanvas(data, dimensions, values, styles, anomalies) {
    const doc = document.implementation.createDocument(NS, 'worksheet');
    const sheet = doc.documentElement;
    add(sheet, 'dimension', {ref: 'A1:M' + (dimensions.rows + 1)});
    add(sheet, 'sheetFormatPr', {defaultRowHeight: ROW_HEIGHT});
    const sheetData = add(sheet, 'sheetData');
    view(sheet);
    const widths = WIDTHS.slice();
    const vatPrices = new Map();
    const netOrderPrices = new Map();
    for (const [rowNumber, cells] of data) {
      const row = values[rowNumber - 1];
      if (!row) continue;
      const code = row[2];
      if (code != null) widths[2] = Math.max(widths[2], Math.min(24, String(code).length + 0.5));
      for (const [src, dest] of [[14, 7], [16, 10]]) {
        const number = row[src];
        if (typeof number === 'number' && Number.isFinite(number)) {
          widths[dest] = Math.max(widths[dest], String(Number(number.toPrecision(15))).length + 1);
        }
      }
      const netCents = netPriceInCents(row, cells);
      const ivato = priceWithVat(row, cells, netCents);
      if (ivato !== null) {
        vatPrices.set(rowNumber, ivato);
        widths[8] = Math.max(widths[8], ivato.length + 1);
      } else if (row[1] === 'I' && row[14] != null && row[14] !== '') {
        anomalies.push('Riga ' + rowNumber + ': PR. IVATO non calcolato. Verifica prezzo, sconto e aliquota nel file madre.');
      }
      if (netCents !== null && isItem(row) && Number.isFinite(row[4]) && row[4] > 0 &&
          [null, 'n'].includes(cells.get(5)?.getAttribute('t'))) {
        // H shows the original price. Order totals use the same net base as PR. IVATO.
        netOrderPrices.set(rowNumber, (Number(netCents) / 100).toFixed(2));
      }
    }
    setColumns(sheet, widths);

    const header = add(sheetData, 'row', {r: 1, ht: ROW_HEIGHT, customHeight: 1});
    HEADERS.forEach((text, i) => {
      const ref = address(i + 1, 1);
      const style = styles(HEADER_STYLES[i]);
      if (text === null) add(header, 'c', {r: ref, s: style});
      else inlineText(header, ref, style, text);
    });
    const expected = new Map([[1, new Map(children(header, 'c').map((cell, index) => [index + 1, rawValue(cell)]))]]);
    const orderStyle = styles('total');
    const orderSum = netOrderPrices.size > 0 && !netOrderPrices.has(1) ? 'SUM(M3:M' + (dimensions.rows + 1) + ')' : null;
    if (orderSum && !data.has(1)) {
      const row = add(sheetData, 'row', {r: 2});
      const cell = orderTotalCell(row, 'M2', orderStyle, orderSum, '0');
      expected.set(2, new Map([[13, rawValue(cell)]]));
    }
    let count = 0;
    for (const [rowNumber, cells] of data) {
      const rowOut = add(sheetData, 'row', {r: rowNumber + 1, customHeight: 1});
      const rowValues = values[rowNumber - 1];
      const heading = !hasValue(cells.get(3)) && (hasValue(cells.get(4)) || /^\s*premi\s*$/i.test(rowValues?.[9] ?? ''));
      const promotion = /^\s*(?:acquistando\b|per\s+ogni\b|in\s+omaggio\b|\+)/i.test(rowValues?.[6] ?? '');
      const projection = project(cells, rowValues);
      for (const [column, cell] of cells) {
        if (column > 2) checkCell(cell, address(column, rowNumber), anomalies);
      }
      const any = projection.some(columns => columns.length);
      const rowExpected = new Map();
      expected.set(rowNumber + 1, rowExpected);
      let height = ROW_HEIGHT;
      for (const [index, columns] of projection.entries()) {
        const outputCol = index + 1;
        const ref = address(outputCol, rowNumber + 1);
        if (outputCol === 9 && vatPrices.has(rowNumber)) {
          const dest = add(rowOut, 'c', {r: ref, s: styles('vatPrice'), t: 'n'});
          add(dest, 'v').textContent = vatPrices.get(rowNumber);
          rowExpected.set(outputCol, rawValue(dest));
          continue;
        }
        if (outputCol === 13 && (netOrderPrices.has(rowNumber) || (rowNumber === 1 && orderSum))) {
          const outputRow = rowNumber + 1;
          const formula = netOrderPrices.has(rowNumber)
            ? 'IF(D' + outputRow + '="","",D' + outputRow + '*E' + outputRow + '*' + netOrderPrices.get(rowNumber) + ')'
            : orderSum;
          const dest = orderTotalCell(rowOut, ref, orderStyle, formula, formula === orderSum ? '0' : '');
          rowExpected.set(outputCol, rawValue(dest));
          continue;
        }
        const kind = kindFor(outputCol, heading, promotion);
        const column = columns[0];
        const cell = cells.get(column);
        const multi = columns.length > 1;
        const value = multi
          ? columns.map(c => valueText(cells.get(c), rowValues?.[c - 1])).join('\n')
          : rowValues?.[column - 1];
        const lines = outputCol === 1 && heading ? 1 : wrappedLines(value, widths[index]);
        if (lines > 1) height = Math.max(height, (heading ? 18 : 14) * lines + 3);
        const style = styles(kind, multi ? null : cell, column, lines > 1);
        if (multi) {
          inlineText(rowOut, ref, style, value);
        } else if (cell) {
          const dest = doc.importNode(cell, true);
          dest.setAttribute('r', ref);
          dest.setAttribute('s', style);
          child(dest, 'f')?.remove();
          rowOut.appendChild(dest);
        } else if (any || index === 0) {
          add(rowOut, 'c', {r: ref, s: any ? style : 0});
        }
        count += columns.length;
        if (cell || any || index === 0) rowExpected.set(outputCol, multi || !cell ? rawValue(rowOut.lastElementChild) : rawValue(cell, true));
      }
      rowOut.setAttribute('ht', Math.min(409, height));
    }
    if (dimensions.rows > 0 && !data.has(dimensions.rows)) {
      const last = dimensions.rows + 1;
      const row = add(sheetData, 'row', {r: last});
      const cell = add(row, 'c', {r: address(1, last)});
      expected.set(last, new Map([[1, rawValue(cell)]]));
    }
    const bytes = write(doc);
    verify(parse(bytes, 'CANVAS').documentElement, dimensions, expected);
    return {bytes, count};
  }

  function giftStyles(bytes, styles) {
    const doc = parse(bytes, 'OMAGGI');
    const sheet = doc.documentElement;
    view(sheet, {ySplit: 1, topLeftCell: 'A2', activePane: 'bottomLeft', state: 'frozen'});
    const sheetData = child(sheet, 'sheetData');
    const width = bounds(sheet).cols;
    setColumns(sheet, Array.from({length: width}, (_, i) =>
      [31, 51, 15, 17, 33, 17, 41, 15, 16, 29, 46, 47, 49][i] ?? 28));
    for (const row of children(sheetData, 'row')) {
      const header = row.getAttribute('r') === '1';
      row.setAttribute('ht', header ? 31 : 48);
      row.setAttribute('customHeight', 1);
      const style = styles(header ? 'giftsHeader' : 'giftsBody', null, null, true);
      for (const cell of children(row, 'c')) cell.setAttribute('s', style);
    }
    return write(doc);
  }

  function addSharedStrings(out, strings) {
    const path = 'xl/sharedStrings.xml';
    const relPath = 'xl/_rels/workbook.xml.rels';
    const rels = parse(out[relPath], relPath);
    const used = new Set(children(rels.documentElement, 'Relationship').map(r => r.getAttribute('Id')));
    let id = 1;
    while (used.has('rId' + id)) id++;
    add(rels.documentElement, 'Relationship', {Id: 'rId' + id, Type: REL + '/sharedStrings', Target: 'sharedStrings.xml'});
    out[relPath] = write(rels);

    const types = parse(out['[Content_Types].xml'], '[Content_Types].xml');
    add(types.documentElement, 'Override', {
      PartName: '/' + path,
      ContentType: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml'
    });
    out['[Content_Types].xml'] = write(types);
    out[path] = strings;
  }

  function retainSharedStrings(bytes, data, values) {
    if (!bytes) return null;
    const source = parse(bytes, 'testi del Canvas originale');
    const strings = children(source.documentElement, 'si');
    const result = document.implementation.createDocument(NS, 'sst');
    const root = result.documentElement;
    const mapped = new Map();
    let count = 0;
    for (const [rowNumber, cells] of data) {
      for (const columns of project(cells, values[rowNumber - 1])) {
        if (columns.length !== 1) continue;
        const cell = cells.get(columns[0]);
        if (cell.getAttribute('t') !== 's') continue;
        const indexNode = child(cell, 'v');
        const index = Number(indexNode?.textContent);
        if (!strings[index]) throw new Error('Riferimento a un testo Excel non valido.');
        if (!mapped.has(index)) {
          mapped.set(index, mapped.size);
          root.appendChild(result.importNode(strings[index], true));
        }
        indexNode.textContent = String(mapped.get(index));
        count++;
      }
    }
    if (!count) return null;
    root.setAttribute('count', count);
    root.setAttribute('uniqueCount', mapped.size);
    return write(result);
  }

  function openSource(bytes) {
    let expanded = 0;
    const files = root.fflate.unzipSync(bytes, {filter: entry => {
      expanded += entry.originalSize;
      if (expanded > XML_LIMIT) throw new Error('Il contenuto decompresso supera 128 MB.');
      return true;
    }});
    const bookPath = related(parse(files['_rels/.rels'], '_rels/.rels').documentElement, '', 'officeDocument');
    const book = parse(files[bookPath], 'cartella di lavoro').documentElement;
    if (book.namespaceURI !== NS) throw new Error('Carica il formato standard Excel .xlsx del Canvas.');
    const tabs = children(child(book, 'sheets'), 'sheet');
    if (tabs.length !== 1) throw new Error('Il Canvas deve contenere un solo foglio originale. Il file caricato contiene ' + tabs.length + ' fogli.');
    const rels = relationships(files, bookPath);
    const sheetPath = related(rels, bookPath, 'worksheet', tabs[0].getAttributeNS(REL, 'id'));
    const sheet = parse(files[sheetPath], 'foglio di origine').documentElement;
    if (sheet.namespaceURI !== NS || sheet.localName !== 'worksheet') throw new Error('Foglio Excel non supportato.');
    const sheetRels = relationships(files, sheetPath);
    if (sheetRels && children(sheetRels, 'Relationship').some(r => /\/(?:comments|threadedComment)$/i.test(r.getAttribute('Type')))) {
      throw new Error('Il foglio contiene commenti Excel allegati alle celle. Questa versione supporta le note scritte nelle celle del Canvas.');
    }
    const name = tabs[0].getAttribute('name');
    const styles = files[related(rels, bookPath, 'styles')];
    const strings = files[related(rels, bookPath, 'sharedStrings')];
    const date1904 = child(book, 'workbookPr')?.getAttribute('date1904');
    return {sheet, name, styles, strings, date1904};
  }

  function readValues(bytes, source, data, dimensions, anomalies) {
    const book = root.XLSX.read(bytes, {type: 'array', cellFormula: false, cellDates: false, sheetStubs: true});
    const sheet = book.Sheets[source.name];
    const rows = new Array(dimensions.rows);
    for (const [rowNumber, cells] of data) {
      const row = [];
      for (const [column, raw] of cells) {
        const cell = sheet[address(column, rowNumber)];
        if (!hasValue(raw) || !cell) continue;
        row[column - 1] = (column === 3 || column === 18) && cell.t === 'n' && /^0\d+$/.test(cell.w)
          ? cell.w : cell.v;
      }
      if (row.some(value => typeof value === 'string' && /^PRODOTTI\s+ESCLUSI$/i.test(value.trim()))) {
        rows.length = rowNumber - 1;
        break;
      }
      if (row[1] === 'I' && (row[17] === '' || row[17] == null) && row[2] != null) {
        anomalies.push('R' + rowNumber + ': EAN vuoto nella riga articolo del file madre.');
      }
      rows[rowNumber - 1] = row;
    }
    return rows;
  }

  function convert(buffer) {
    const bytes = buffer instanceof Uint8Array ? buffer : new Uint8Array(buffer);
    if (!bytes.length || bytes.length > LIMIT || bytes[0] !== 0x50 || bytes[1] !== 0x4b) {
      throw new Error('Scegli un file Canvas .xlsx valido, fino a 30 MB.');
    }
    const source = openSource(bytes);
    const dimensions = bounds(source.sheet);
    const data = inputCells(source.sheet, dimensions);
    if (dimensions.cols < SOURCE_COLS || dimensions.cols > 16384 || dimensions.rows >= 1048576) {
      throw new Error('L’area usata non corrisponde al formato Canvas con colonne A–R.');
    }
    if (!data.size) throw new Error('Il Canvas originale è vuoto.');
    const anomalies = [];
    if (child(source.sheet, 'mergeCells')) anomalies.push('Le unioni visive dell’originale sono state rimosse per il layout A–M.');
    const values = readValues(bytes, source, data, dimensions, anomalies);
    const truncated = values.length < dimensions.rows;
    if (truncated) {
      for (const rowNumber of data.keys()) {
        if (rowNumber > values.length) data.delete(rowNumber);
      }
    }
    const gifts = root.CanvasGifts.analyze([{name: source.name, rows: values}]);
    const book = root.XLSX.utils.book_new();
    root.XLSX.utils.book_append_sheet(book, root.XLSX.utils.aoa_to_sheet([['Canvas']]), 'CANVAS');
    root.XLSX.utils.book_append_sheet(book, root.XLSX.utils.aoa_to_sheet(gifts), 'OMAGGI');
    const out = root.fflate.unzipSync(new Uint8Array(root.XLSX.write(book, {type: 'array', bookType: 'xlsx'})));
    const stylesDoc = parse(source.styles || out['xl/styles.xml'], 'stili Excel');
    const styles = styleFactory(stylesDoc);
    const strings = truncated ? retainSharedStrings(source.strings, data, values) : source.strings;
    const canvas = makeCanvas(data, {...dimensions, rows: values.length}, values, styles, anomalies);
    if (!canvas.count && !truncated) throw new Error('Il Canvas originale non contiene valori.');
    out['xl/worksheets/sheet1.xml'] = canvas.bytes;
    out['xl/worksheets/sheet2.xml'] = giftStyles(out['xl/worksheets/sheet2.xml'], styles);
    out['xl/styles.xml'] = write(stylesDoc);
    if (strings) addSharedStrings(out, strings);
    const workbook = parse(out['xl/workbook.xml'], 'cartella di lavoro generata');
    const workbookProps = child(workbook.documentElement, 'workbookPr');
    if (source.date1904 != null) workbookProps.setAttribute('date1904', source.date1904);
    if (!child(workbook.documentElement, 'bookViews')) {
      const views = add(workbook.documentElement, 'bookViews');
      workbook.documentElement.insertBefore(views, child(workbook.documentElement, 'sheets'));
      add(views, 'workbookView', {activeTab: 0});
    }
    const calc = child(workbook.documentElement, 'calcPr') || add(workbook.documentElement, 'calcPr', {calcId: 0});
    calc.setAttribute('calcMode', 'auto');
    calc.setAttribute('fullCalcOnLoad', '1');
    out['xl/workbook.xml'] = write(workbook);
    return {
      bytes: root.fflate.zipSync(out, {level: 6}),
      stats: {sourceSheets: 1, sourceRows: dimensions.rows, sourceCells: canvas.count,
        giftRows: gifts.slice(1).filter(row => row.length > 1).length},
      anomalies: anomalies.map(message => source.name + ' · ' + message)
    };
  }

  root.CanvasConverter = Object.freeze({convert});
})(typeof window !== 'undefined' ? window : globalThis);
