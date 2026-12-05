"""Build isolated failure fixtures by replacing only selected OOXML cells."""

import posixpath
import re
from xml.dom import Node, minidom
from zipfile import ZipFile


SHEET_NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
DOC_REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
PACKAGE_REL_NS = 'http://schemas.openxmlformats.org/package/2006/relationships'
XML_NS = 'http://www.w3.org/XML/1998/namespace'
WORKBOOK_PART = 'xl/workbook.xml'


def _children(node, local_name):
    return [child for child in node.childNodes
            if child.nodeType == Node.ELEMENT_NODE and child.localName == local_name]


def _add(parent, name, before=None):
    qualified = f'{parent.prefix}:{name}' if parent.prefix else name
    element = parent.ownerDocument.createElementNS(SHEET_NS, qualified)
    parent.insertBefore(element, before)
    return element


def _column_number(address):
    index = 0
    for char in re.match(r'[A-Z]+', address).group():
        index = index * 26 + ord(char) - ord('A') + 1
    return index


def _edit_sheet(data, edits):
    document = minidom.parseString(data)
    sheet_data = document.getElementsByTagNameNS(SHEET_NS, 'sheetData')[0]
    for address, value in edits.items():
        row_number = int(re.fullmatch(r'[A-Z]+([1-9][0-9]*)', address).group(1))
        rows = _children(sheet_data, 'row')
        row = next((item for item in rows if int(item.getAttribute('r')) == row_number), None)
        if row is None:
            following_row = next((item for item in rows if int(item.getAttribute('r')) > row_number), None)
            row = _add(sheet_data, 'row', following_row)
            row.setAttribute('r', str(row_number))
        cells = _children(row, 'c')
        cell = next((item for item in cells if item.getAttribute('r') == address), None)
        if cell is None:
            column = _column_number(address)
            following_cell = next((item for item in cells if _column_number(item.getAttribute('r')) > column), None)
            cell = _add(row, 'c', following_cell)
            cell.setAttribute('r', address)
        for child in list(cell.childNodes):
            cell.removeChild(child)
        if value is None:
            if cell.hasAttribute('t'):
                cell.removeAttribute('t')
            continue
        cell.setAttribute('t', 'inlineStr')
        text = _add(_add(cell, 'is'), 't')
        text.setAttributeNS(XML_NS, 'xml:space', 'preserve')
        text.appendChild(document.createTextNode(value))
    return document.toxml(encoding='utf-8')


def make_variant(source, destination, edits=None, *, sheet_name='研发部', new_sheet_name=None):
    """Copy a workbook and modify the named sheet's test inputs, preserving other ZIP parts."""
    if source.resolve() == destination.resolve():
        raise ValueError('测试副本必须与源清单使用不同路径')
    destination.parent.mkdir(parents=True, exist_ok=True)
    with ZipFile(source) as original:
        workbook = minidom.parseString(original.read(WORKBOOK_PART))
        sheet = next(sheet for sheet in workbook.getElementsByTagNameNS(SHEET_NS, 'sheet')
                     if sheet.getAttribute('name') == sheet_name)
        relation_id = sheet.getAttributeNS(DOC_REL_NS, 'id')
        relations = minidom.parseString(original.read('xl/_rels/workbook.xml.rels'))
        relation = next(item for item in relations.getElementsByTagNameNS(PACKAGE_REL_NS, 'Relationship')
                        if item.getAttribute('Id') == relation_id)
        target = relation.getAttribute('Target')
        sheet_part = target.lstrip('/') if target.startswith('/') else posixpath.normpath(posixpath.join('xl', target))
        replacements = {}
        if edits:
            replacements[sheet_part] = _edit_sheet(original.read(sheet_part), edits)
        if new_sheet_name is not None:
            sheet.setAttribute('name', new_sheet_name)
            replacements[WORKBOOK_PART] = workbook.toxml(encoding='utf-8')
        # Exclusive creation keeps the fixtures immutable after a case has written them.
        with ZipFile(destination, 'x') as variant:
            for part in original.infolist():
                data = replacements[part.filename] if part.filename in replacements else original.read(part)
                variant.writestr(part, data)
    return destination
