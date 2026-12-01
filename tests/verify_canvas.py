#!/usr/bin/env python3
"""Compare a source and its New.xlsx without using the converter's Excel library.

Usage: python tests/verify_canvas.py Canvas-originale.xlsx New.xlsx
"""

import argparse
from decimal import Decimal
from itertools import product
import posixpath
import re
from xml.etree import ElementTree as ET
from zipfile import ZipFile


SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PKG_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
ORDER = 'DRC-EG-O---F-PQABHIJKLMN'
EXTRA_COLUMNS = len(ORDER) - 18
ADDRESS = re.compile(r'^([A-Z]+)([1-9][0-9]*)$')
ESCAPE = re.compile(r'_x([0-9a-fA-F]{4})_')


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
        return 'number', Decimal(value)
    if cell_type == 'b':
        return 'boolean', value in ('1', 'true')
    return cell_type, value


def workbook_values(path):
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
        for cell in worksheet.iter(tag('c')):
            value = cell_value(cell, shared_strings)
            if value is not None:
                coordinate = address(cell.get('r'))
                if coordinate in values:
                    raise ValueError(f'Coordinata duplicata: {cell.get("r")}')
                values[coordinate] = value
        return names, bounds, values


def check(original, converted):
    incoming, in_bounds, source = workbook_values(original)
    outgoing, out_bounds, result = workbook_values(converted)
    if len(incoming) != 1 or outgoing != ['CANVAS', 'OMAGGI']:
        raise ValueError(f'Fogli inattesi: {incoming!r} → {outgoing!r}')
    rows, cols = in_bounds
    if out_bounds != (rows, cols + EXTRA_COLUMNS):
        raise ValueError(f'Dimensioni inattese: {in_bounds} → {out_bounds}')
    if len(source) != len(result):
        raise ValueError(f'Numero di celle con valore diverso: {len(source)} → {len(result)}')
    if (any(row > rows or col > cols for row, col in source) or
            any(row > rows or col > out_bounds[1] for row, col in result)):
        raise ValueError('Celle con valori fuori dalle dimensioni dichiarate.')
    order = [None if letter == '-' else column_number(letter) for letter in ORDER]
    for row, new_col in product(range(1, rows + 1), range(1, out_bounds[1] + 1)):
        old_col = order[new_col - 1] if new_col <= len(order) else new_col - EXTRA_COLUMNS
        received = result.get((row, new_col))
        if old_col is None:
            if received is not None:
                raise ValueError(f'{cell_name(row, new_col)}: attesa cella aggiuntiva vuota.')
            continue
        expected = source.get((row, old_col))
        if expected != received:
            raise ValueError(f'{cell_name(row, old_col)} → {cell_name(row, new_col)}: {expected!r} != {received!r}')
    print(f'PASS OOXML: {rows * cols:,} coordinate, {len(source):,} valori e tipi corrispondenti; numeri confrontati senza arrotondare.')


if __name__ == '__main__':
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument('original')
    parser.add_argument('converted')
    args = parser.parse_args()
    check(args.original, args.converted)
