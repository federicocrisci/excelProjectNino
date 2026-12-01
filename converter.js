/* Copia dei valori OOXML e analisi separata degli omaggi, interamente locale. */
(function (root) {
  'use strict';

  const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  // A–M follow New Grieco. Null marks positions with no equivalent in the source.
  const ORDER = [4, 18, 3, null, 5, 7, null, 15, null, null, null, 6, null, 16, 17, 1, 2, 8, 9, 10, 11, 12, 13, 14];
  const SOURCE_COLS = 18;
  const EXTRA_COLS = ORDER.length - SOURCE_COLS;
  const REFERENCE_COLS = 13;
  const WIDTHS = [2.7109375, 16, 6.5703125, 4.28515625, 4.7109375, 47.7109375, 10.7109375,
    9.28515625, 9.28515625, 9.28515625, 5, 5, 9.28515625, 18, 10, 56, 9, 24, 24, 40, 35, 24, 35, 29];
  const ROW_HEIGHT = 12.75;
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

    function font(color, size, bold) {
      const [id, node] = append(fonts, 'font');
      if (bold) add(node, 'b');
      add(node, 'sz', {val: size});
      add(node, 'color', color ? {rgb: 'FF' + color} : {auto: 1});
      add(node, 'name', {val: 'Calibri'});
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
      discount: font('003366', 10, true),
      price: font('0066CC', 10, true),
      marker: font('FF0000', 9, true),
      variance: font('008000', 9, true),
      heading: font('FF0000', 13, true),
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
      total: {font: 'text', fill: white},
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
      const numFmtId = numberFormat(Number(original.getAttribute('numFmtId') || 0), originalColumn, cell);
      const key = kind + ':' + numFmtId + ':' + wrap;
      if (!cache.has(key)) {
        const look = looks[kind] ?? {};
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

  const COLUMN_STYLES = {
    3: 'code', 4: 'heading', 5: 'quantity', 6: 'quantity', 7: 'description',
    15: 'price', 16: 'discount', 17: 'discount', 18: 'ean'
  };
  const EMPTY_STYLES = {4: 'entry', 7: 'marker', 9: 'discount', 10: 'variance', 11: 'quantity', 13: 'total'};

  function kindFor(column, outputCol, heading, promotion) {
    if (heading && column === 10) return 'heading';
    if (heading && outputCol <= REFERENCE_COLS && outputCol !== 1) return 'section';
    if (column === null) return EMPTY_STYLES[outputCol];
    if (promotion && [7, 10].includes(column)) return 'promotion';
    return COLUMN_STYLES[column] ?? 'text';
  }

  function sourceColumn(outputCol) {
    return outputCol <= ORDER.length ? ORDER[outputCol - 1] : outputCol - EXTRA_COLS;
  }

  function rawValue(cell) {
    return cell.getAttribute('t') + '|' + Array.from(cell.children)
      .filter(el => el.localName !== 'f').map(el => serializer.serializeToString(el)).join('');
  }

  function verify(sourceRows, dest, columns, dimensions, expected) {
    const outputDims = bounds(dest);
    const outputRows = inputCells(dest, outputDims);
    if (outputRows.size !== sourceRows.size || outputDims.rows !== dimensions.rows ||
        outputDims.cols !== dimensions.cols + EXTRA_COLS) {
      throw new Error('Controllo di integrità: è cambiata l’area del Canvas.');
    }
    let count = 0;
    for (const [rowNumber, cells] of sourceRows) {
      const output = outputRows.get(rowNumber);
      if (!output) throw new Error('Controllo di integrità: riga ' + rowNumber + '.');
      for (const [column, moved] of output) {
        const originalColumn = sourceColumn(column);
        if (!cells.has(originalColumn) && (moved.children.length || moved.hasAttribute('t'))) {
          throw new Error('Controllo di integrità: valore aggiunto in ' + address(column, rowNumber) + '.');
        }
      }
      for (const [column, source] of cells) {
        const moved = output.get(columns[column] ?? column + EXTRA_COLS);
        if (!moved || rawValue(source) !== rawValue(moved)) {
          throw new Error('Controllo di integrità: cella ' + address(column, rowNumber) + '.');
        }
        if (hasValue(moved)) count++;
      }
    }
    if (count !== expected) throw new Error('Controllo di integrità: numero di valori diverso.');
  }

  function wrappedLines(value, width) {
    if (typeof value !== 'string') return 1;
    return value.split(/\r\n|\n|\r/).reduce((total, line) =>
      total + Math.max(1, Math.ceil(line.length / (width * 0.9))), 0);
  }

  function makeCanvas(source, data, dimensions, values, styles, anomalies) {
    const doc = document.implementation.createDocument(NS, 'worksheet');
    const sheet = doc.documentElement;
    add(sheet, 'dimension', {ref: 'A1:' + address(dimensions.cols + EXTRA_COLS, dimensions.rows)});
    const format = add(sheet, 'sheetFormatPr', {defaultRowHeight: ROW_HEIGHT});
    if (child(source, 'sheetFormatPr')?.hasAttribute('defaultColWidth')) {
      format.setAttribute('defaultColWidth', child(source, 'sheetFormatPr').getAttribute('defaultColWidth'));
    }
    const sheetData = add(sheet, 'sheetData');
    view(sheet);
    const widths = [...WIDTHS, ...Array(dimensions.cols - SOURCE_COLS).fill(24)];
    for (const row of values) {
      if (!row) continue;
      const code = row[2];
      if (code != null) widths[2] = Math.max(widths[2], Math.min(24, String(code).length + 0.5));
      const price = row[14];
      if (typeof price === 'number' && Number.isFinite(price)) {
        widths[7] = Math.max(widths[7], String(Number(price.toPrecision(15))).length + 1);
      }
    }
    setColumns(sheet, widths);
    const columns = [];
    ORDER.forEach((column, i) => {
      if (column !== null) columns[column] = i + 1;
    });

    let count = 0;
    for (const [rowNumber, cells] of data) {
      const rowOut = add(sheetData, 'row', {r: rowNumber});
      const rowValues = values[rowNumber - 1];
      const heading = !hasValue(cells.get(3)) && (hasValue(cells.get(4)) || /^\s*premi\s*$/i.test(rowValues?.[9] ?? ''));
      const promotion = /^\s*(?:acquistando\b|per\s+ogni\b|in\s+omaggio\b|\+)/i.test(rowValues?.[6] ?? '');
      let height = ROW_HEIGHT;
      rowOut.setAttribute('customHeight', 1);
      const styledCells = new Map(Array.from(cells, ([column, cell]) => [columns[column] ?? column + EXTRA_COLS, cell]));
      if (Array.from(cells.values()).some(hasValue)) {
        for (let column = 1; column <= REFERENCE_COLS; column++) {
          if (!styledCells.has(column)) styledCells.set(column, null);
        }
      }
      const ordered = Array.from(styledCells).sort(([a], [b]) => a - b);
      for (const [outputCol, cell] of ordered) {
        const column = sourceColumn(outputCol);
        const kind = kindFor(column, outputCol, heading, promotion);
        if (!cell) {
          add(rowOut, 'c', {r: address(outputCol, rowNumber), s: styles(kind)});
          continue;
        }
        const originalRef = address(column, rowNumber);
        const type = cell.getAttribute('t');
        const formula = child(cell, 'f');
        if (formula && !hasValue(cell)) {
          throw new Error('La formula in ' + originalRef + ' non ha un risultato salvato. Apri e salva il Canvas in Excel prima di riprovare.');
        }
        if (formula && firstText(cell, 'v') === '' && type !== 'str') {
          throw new Error('La formula in ' + originalRef + ' non ha un risultato salvato.');
        }
        if (formula) anomalies.push(originalRef + ': copiato il risultato salvato della formula.');
        if (type === 'e') anomalies.push(originalRef + ': errore Excel già presente nell’originale, copiato invariato.');
        if ([3, 18].includes(column) && (type === 'n' || type === null) && hasValue(cell) &&
            Math.abs(Number(firstText(cell, 'v'))) >= 1e15) {
          anomalies.push(originalRef + ': identificativo numerico di almeno 16 cifre, verifica la precisione nel file madre.');
        }
        if (cell.hasAttribute('vm') || cell.hasAttribute('cm')) {
          throw new Error('La cella ' + originalRef + ' usa un tipo di dato Excel avanzato non supportato.');
        }
        const dest = doc.importNode(cell, true);
        // Section titles flow into the empty cells to the right, as in New Grieco.
        const lines = outputCol === 1 && heading ? 1 : wrappedLines(rowValues?.[column - 1], widths[outputCol - 1]);
        const wrap = lines > 1;
        if (wrap) height = Math.max(height, (heading ? 18 : 14) * lines + 3);
        dest.setAttribute('r', address(outputCol, rowNumber));
        dest.setAttribute('s', styles(kind, cell, column, wrap));
        child(dest, 'f')?.remove();
        rowOut.appendChild(dest);
        if (hasValue(cell)) count++;
      }
      rowOut.setAttribute('ht', Math.min(409, height));
    }
    const bytes = write(doc);
    verify(data, parse(bytes, 'CANVAS').documentElement, columns, dimensions, count);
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
    if (dimensions.cols < SOURCE_COLS || dimensions.cols + EXTRA_COLS > 16384 || dimensions.rows > 1048576) {
      throw new Error('L’area usata non corrisponde al formato Canvas con colonne A–R.');
    }
    if (!data.size) throw new Error('Il Canvas originale è vuoto.');
    const anomalies = [];
    if (child(source.sheet, 'mergeCells')) anomalies.push('Le unioni visive sono state rimosse per spostare le colonne. I valori sono stati conservati.');
    const values = readValues(bytes, source, data, dimensions, anomalies);
    const gifts = root.CanvasGifts.analyze([{name: source.name, rows: values}]);
    const book = root.XLSX.utils.book_new();
    root.XLSX.utils.book_append_sheet(book, root.XLSX.utils.aoa_to_sheet([['Canvas']]), 'CANVAS');
    root.XLSX.utils.book_append_sheet(book, root.XLSX.utils.aoa_to_sheet(gifts), 'OMAGGI');
    const out = root.fflate.unzipSync(new Uint8Array(root.XLSX.write(book, {type: 'array', bookType: 'xlsx'})));
    const stylesDoc = parse(source.styles || out['xl/styles.xml'], 'stili Excel');
    const styles = styleFactory(stylesDoc);
    const canvas = makeCanvas(source.sheet, data, dimensions, values, styles, anomalies);
    if (!canvas.count) throw new Error('Il Canvas originale non contiene valori.');
    out['xl/worksheets/sheet1.xml'] = canvas.bytes;
    out['xl/worksheets/sheet2.xml'] = giftStyles(out['xl/worksheets/sheet2.xml'], styles);
    out['xl/styles.xml'] = write(stylesDoc);
    if (source.strings) addSharedStrings(out, source.strings);
    const workbook = parse(out['xl/workbook.xml'], 'cartella di lavoro generata');
    const workbookProps = child(workbook.documentElement, 'workbookPr');
    if (source.date1904 != null) workbookProps.setAttribute('date1904', source.date1904);
    if (!child(workbook.documentElement, 'bookViews')) {
      const views = add(workbook.documentElement, 'bookViews');
      workbook.documentElement.insertBefore(views, child(workbook.documentElement, 'sheets'));
      add(views, 'workbookView', {activeTab: 0});
    }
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
