#!/usr/bin/env python3
"""Compare a source and its New.xlsx without using the converter's Excel library.

Usage: python tests/verify_canvas.py Canvas-originale.xlsx New.xlsx
"""

import argparse
from decimal import Decimal, ROUND_HALF_EVEN, localcontext
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile


SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
ORDER = 'DRC-EGMO--QF-'
HEADERS = (None,) * 7 + ('PREZZO ORIG.', 'PR. IVATO', 'Varianza', 'IVA', 'CxB', 'TOTALE')
DESCRIPTION_COLUMNS = 'GHIJKLN'
ADDRESS = re.compile(r'^([A-Z]+)([1-9][0-9]*)$')
ESCAPE = re.compile(r'_x([0-9a-fA-F]{4})_')
DECIMAL_TEXT = re.compile(r'(?:[0-9]+(?:[.,][0-9]+)?|[.,][0-9]+)')
CENT = Decimal('0.01')
MAX_GROSS = Decimal('9999999999999.99')


def tag(name):
    return f'{{{SHEET_NS}}}{name}'


def column_number(letters):
    index = 0
    for letter in letters:
        index = index * 26 + ord(letter) - ord('A') + 1
    return index


def address(ref):
    match = ADDRESS.fullmatch(ref)
    if match is None:
        raise ValueError(f'Indirizzo Excel non valido: {ref}')
    return int(match[2]), column_number(match[1])


def cell_name(row, col):
    letters = ''
    while col:
        col, last = divmod(col - 1, 26)
        letters = chr(ord('A') + last) + letters
    return f'{letters}{row}'


def text(node):
    if node is None:
        return ''
    pieces = []
    for child in node:
        if child.tag == tag('t'):
            pieces.append(child.text or '')
        elif child.tag == tag('r'):
            pieces.append(child.findtext(tag('t'), ''))
    escaped = ESCAPE.sub(lambda match: chr(int(match[1], 16)), ''.join(pieces))
    return escaped.encode('utf-16', 'surrogatepass').decode('utf-16', 'surrogatepass')


def cell_value(cell, shared_strings):
    cell_type = cell.get('t', 'n')
    value = cell.findtext(tag('v'))
    if cell_type == 'inlineStr':
        return 'text', text(cell.find(tag('is')))
    if cell_type == 's':
        return 'text', shared_strings[int(value)]
    if cell_type == 'str' and value is not None:
        return 'text', ESCAPE.sub(lambda match: chr(int(match[1], 16)), value)
    if value is None or value == '':
        return None
    if cell_type == 'n':
        # Preserve the OOXML number spelling, including digits beyond Python floats.
        return 'number', value
    if cell_type == 'b':
        return 'boolean', value in ('1', 'true')
    return cell_type, value


def workbook_values(path, include_formulas=False):
    with ZipFile(path) as workbook:
        sheets = ET.fromstring(workbook.read('xl/workbook.xml')).find(tag('sheets'))
        names = [entry.get('name') for entry in sheets]
        relationships = ET.fromstring(workbook.read('xl/_rels/workbook.xml.rels'))
        relationships = relationships.findall(f'{{{PKG_REL_NS}}}Relationship')
        rel_id = sheets[0].get(f'{{{DOC_REL_NS}}}id')
        sheet = next(rel for rel in relationships if rel.get('Id') == rel_id)
        sst = next((rel for rel in relationships if rel.get('Type', '').endswith('/sharedStrings')), None)

        def read_rel(rel):
            target = rel.get('Target')
            location = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
            return ET.fromstring(workbook.read(location))

        shared_strings = [text(si) for si in read_rel(sst).findall(tag('si'))] if sst is not None else []
        worksheet = read_rel(sheet)
        bounds = address(worksheet.find(tag('dimension')).get('ref').split(':')[-1])
        values = {}
        formulas = {}
        for cell in worksheet.iter(tag('c')):
            value = cell_value(cell, shared_strings)
            formula = cell.find(tag('f')) if include_formulas else None
            if value is not None or formula is not None:
                coordinate = address(cell.get('r'))
            if formula is not None:
                formulas[coordinate] = formula.text or ''
            if value is not None:
                if coordinate in values:
                    raise ValueError(f'Coordinata duplicata: {cell.get("r")}')
                values[coordinate] = value
        return (names, bounds, values, formulas) if include_formulas else (names, bounds, values)


def price_argument(cell, strip_percent=False):
    if cell is None:
        return None
    kind, raw = cell
    if kind == 'text':
        raw = raw.strip()
        if strip_percent:
            raw = raw.removesuffix('%').strip()
        if DECIMAL_TEXT.fullmatch(raw) is None:
            return None
        raw = raw.replace(',', '.')
    elif kind != 'number':
        return None
    value = Decimal(raw)
    return value if value.is_finite() and value >= 0 else None


def discount_argument(cell):
    if cell is None:
        return Decimal(0)
    if cell[0] == 'text':
        text_value = cell[1].strip().upper()
        if text_value in ('', 'TP', 'SM'):
            return Decimal(0)
        if text_value.endswith('%'):
            percent = price_argument(cell, strip_percent=True)
            if percent is not None:
                return percent / 100
            return None
    return price_argument(cell)


def net_price(price_cell, discount_cell):
    price = price_argument(price_cell)
    discount = discount_argument(discount_cell)
    if price is None or discount is None or discount > 1:
        return None
    with localcontext() as context:
        context.prec = 15
        price, discount = +price, +discount
    with localcontext() as context:
        context.prec = max(50, price.adjusted() + 10)
        net = (price * (1 - discount)).quantize(CENT, rounding=ROUND_HALF_EVEN)
    return net if net <= MAX_GROSS else None


def price_with_vat(price_cell, discount_cell, vat_cell):
    net = net_price(price_cell, discount_cell)
    vat = price_argument(vat_cell, strip_percent=True)
    if net is None or vat is None or vat > 100:
        return None
    with localcontext() as context:
        context.prec = 15
        vat = +vat
    with localcontext() as context:
        context.prec = 50
        gross = (net * (1 + vat / 100)).quantize(CENT, rounding=ROUND_HALF_EVEN)
    return ('number', gross) if gross <= MAX_GROSS else None


def item_flag(flag):
    return flag is not None and flag[0] == 'text' and flag[1].strip().upper() == 'I'


def line_total(source, row):
    pieces = source.get((row, 5))
    if not item_flag(source.get((row, 2))) or pieces is None or pieces[0] != 'number':
        return None
    quantity = price_argument(pieces)
    if quantity is None or quantity <= 0:
        return None
    net = net_price(source.get((row, 15)), source.get((row, 16)))
    if net is None:
        return None
    out_row = row + 1
    return f'IF(D{out_row}="","",D{out_row}*E{out_row}*{net:.2f})'


def expected_row(source, row, cols):
    def original(col):
        return source.get((row, col))

    main = [None if letter == '-' else original(column_number(letter)) for letter in ORDER]
    main[8] = price_with_vat(main[7], original(16), main[10])
    quantity_column = None
    if main[4] is None:
        for column in (9, 8):  # Prefer I, then H, when E lacks a stored value.
            quantity = original(column)
            if quantity is not None and quantity[0] == 'number':
                quantity_column = column
                main[4] = quantity
                break

    desc_cols = [column_number(letter) for letter in DESCRIPTION_COLUMNS]
    desc_cols.extend(range(19, cols + 1))
    description = [original(col) for col in desc_cols if col != quantity_column and original(col) is not None]
    is_item = item_flag(original(2))
    p_value = original(16)
    has_p_note = not is_item and p_value is not None and (p_value != ('text', '') or not description)
    if has_p_note:
        description.append(p_value)
    if len(description) == 1:
        main[5] = description[0]
    elif description:
        main[5] = 'text', '\n'.join(str(int(value)) if kind == 'boolean' else value for kind, value in description)
    return main, has_p_note


def check(original, converted):
    incoming, in_bounds, source = workbook_values(original)
    outgoing, out_bounds, result, formulas = workbook_values(converted, include_formulas=True)
    if len(incoming) != 1 or outgoing != ['CANVAS', 'OMAGGI']:
        raise ValueError(f'Fogli inattesi: {incoming!r} → {outgoing!r}')
    source_rows, cols = in_bounds
    rows = min((row - 1 for (row, _), (kind, value) in source.items()
                if kind == 'text' and ' '.join(value.split()).upper() == 'PRODOTTI ESCLUSI'),
               default=source_rows)
    if out_bounds != (rows + 1, len(ORDER)):
        raise ValueError(f'Dimensioni inattese: {in_bounds} → {out_bounds}')
    if (any(row > source_rows or col > cols for row, col in source) or
            any(row > out_bounds[0] or col > out_bounds[1] for row, col in (*result, *formulas))):
        raise ValueError('Celle con valori fuori dalle dimensioni dichiarate.')
    for col, header in enumerate(HEADERS, 1):
        expected = None if header is None else ('text', header)
        actual = result.get((1, col))
        if actual != expected or formulas.get((1, col)) is not None:
            raise ValueError(f'Intestazione {cell_name(1, col)}: {expected!r} != {actual!r}')
    with ZipFile(converted) as workbook:
        calc = ET.fromstring(workbook.read('xl/workbook.xml')).find(tag('calcPr'))
        if calc is None or calc.get('calcMode') != 'auto' or calc.get('fullCalcOnLoad') not in ('true', '1'):
            raise ValueError('Ricalcolo automatico delle formule non impostato.')
        if rows != source_rows and 'xl/sharedStrings.xml' in workbook.namelist():
            strings = ET.fromstring(workbook.read('xl/sharedStrings.xml'))
            retained_text = {v for (row, _), (kind, v) in source.items() if row <= rows and kind == 'text'}
            tail_only = {v for (row, _), (kind, v) in source.items() if row > rows and kind == 'text'} - retained_text
            if any(text(entry) in tail_only for entry in strings.findall(tag('si'))):
                raise ValueError('La tabella delle stringhe contiene ancora valori esclusivi della coda.')
    gross_prices = 0
    row_totals = 0
    overall_totals = 0
    p_notes = 0
    line_formulas = {row: formula for row in range(1, rows + 1) if (formula := line_total(source, row)) is not None}
    for row in range(1, rows + 1):
        expected_cells, has_p_note = expected_row(source, row, cols)
        p_notes += int(has_p_note)
        total_formula = line_formulas.get(row)
        if total_formula is not None:
            expected_cells[12] = 'text', ''
            row_totals += 1
        elif row == 1 and line_formulas:
            total_formula = f'SUM(M3:M{rows + 1})'
            expected_cells[12] = 'number', '0'
            overall_totals += 1
        for col, expected in enumerate(expected_cells, 1):
            received = result.get((row + 1, col))
            expected_formula = total_formula if col == 13 else None
            actual_formula = formulas.get((row + 1, col))
            if actual_formula != expected_formula:
                raise ValueError(f'Formula {cell_name(row + 1, col)}: {expected_formula!r} != {actual_formula!r}')
            if col == 9 and received is not None and received[0] == 'number':
                received = 'number', Decimal(received[1])
                gross_prices += 1
            if expected != received:
                raise ValueError(
                    f'Riga madre {row} → {cell_name(row + 1, col)}: {expected!r} != {received!r}'
                )
    retained_values = sum(row <= rows for row, _ in source)
    projected = sum(row <= rows and col > 2 and col != 16 for row, col in source) + p_notes
    print(
        f'PASS OOXML: {out_bounds[0] * out_bounds[1]:,} celle di output verificate dal Canvas madre '
        f'({rows:,} di {source_rows:,} righe originali, {projected:,} valori inclusi, '
        f'{retained_values - projected:,} valori omessi da A/B e P, {len(source) - retained_values:,} valori della coda esclusi). '
        f'{gross_prices:,} prezzi ivati, {row_totals:,} totali di riga e {overall_totals} totale generale verificati. '
        'Dati originali verificati senza arrotondare.'
    )


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('original')
    parser.add_argument('converted')
    args = parser.parse_args()
    check(args.original, args.converted)
