#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""Airbnb-only updater: Invoiced? is the last column; supports the user-edited compact template.

Select the merged property workbook, the global Airbnb export, cutoff month/year,
and the output destination. Preserves the original workbook, manually verified
financial amounts, monthly dividers, conditional formatting, and formula summaries.
New non-Airbnb IDs use the same financial calculations; existing historical
Booking.com figures remain intact. Standard-library-only Python 3.10+.
"""
from __future__ import annotations
import argparse
from collections import Counter
from calendar import monthrange
from datetime import datetime,timedelta
from decimal import Decimal,ROUND_HALF_UP
from pathlib import Path
import re,sys,unicodedata,zipfile,posixpath,tempfile
import xml.etree.ElementTree as ET
from xml.dom import minidom

S='{http://schemas.openxmlformats.org/spreadsheetml/2006/main}'
R='{http://schemas.openxmlformats.org/officeDocument/2006/relationships}'
XLSX_NS='http://schemas.openxmlformats.org/spreadsheetml/2006/main'
CENT=Decimal('0.01')
ALIASES={
 'codigo de confirmacao':'code','confirmation code':'code',
 'nome da pessoa':'guest','nome do hospede':'guest','guest name':'guest',
 'data de inicio':'start','start date':'start','check-in':'start','data de fim':'end','end date':'end','check-out':'end',
 '# de noites':'nights','number of nights':'nights','nights':'nights','reservado':'booked','booked on':'booked',
 'anuncio':'listing','listing':'listing','host_name':'host','host':'host',
 'ganhos':'earnings','earnings':'earnings','net bank':'earnings',
 'estadia':'stay','stay amount':'stay',
 'taxa_limpeza_hospede':'cleaning','taxa de limpeza':'cleaning','cleaning fee':'cleaning',
 'taxa_servico_anfitriao':'host_fee','airbnb service fee':'host_fee',
 'impostos_propriedade':'property_taxes','property taxes':'property_taxes',
 'link':'link','airbnb link':'link','descricao':'description','description':'description',
 'vat base':'vat_base','vat':'vat','calculated vat':'vat',
 'calculated tourist tax':'tax_expected','tourist tax':'tax_expected','tourist tax (tmt)':'tax_expected',
 'calculated invoice':'invoice_expected','invoice total':'invoice_expected',
 'commissionable amount':'commissionable','commissionable (excl. tmt)':'commissionable',
 'commission':'commission','calculated commission':'commission',
 'verification':'qa','verificacao':'qa','invoiced?':'billed','faturado?':'billed',
 'month':'month','year':'year','platform':'platform',
}
_OOXML_MC_PREFIXES={
 'x15':'http://schemas.microsoft.com/office/spreadsheetml/2010/11/main',
 'xr':'http://schemas.microsoft.com/office/spreadsheetml/2014/revision',
 'xr2':'http://schemas.microsoft.com/office/spreadsheetml/2015/revision2',
 'xr6':'http://schemas.microsoft.com/office/spreadsheetml/2016/revision6',
 'xr10':'http://schemas.microsoft.com/office/spreadsheetml/2016/revision10',
}
MONTH_DIVIDER_COLOR='FF859CAD'
MONTHS_EN=('January','February','March','April','May','June','July','August','September','October','November','December')


def key(s):
    return ''.join(x for x in unicodedata.normalize('NFKD',str(s or '').strip().casefold())
                   if not unicodedata.combining(x))


def money(x):
    return float(Decimal(str(x or 0)).quantize(CENT,rounding=ROUND_HALF_UP))


def date(x):
    if isinstance(x,datetime):return x
    if isinstance(x,(float,int)):return datetime(1899,12,30)+timedelta(days=x)
    if isinstance(x,str):
        # Legacy client records occasionally use month names in Portuguese.
        words=key(x)
        named=re.fullmatch(r'(\d{1,2})\s+de\s+([a-z]+),?\s+(\d{4})',words)
        if named:
            months={'janeiro':1,'fevereiro':2,'marco':3,'abril':4,'maio':5,
                    'junho':6,'julho':7,'agosto':8,'setembro':9,'outubro':10,
                    'novembro':11,'dezembro':12}
            if named.group(2) in months:
                return datetime(int(named.group(3)),months[named.group(2)],int(named.group(1)))
        for pat in ('%d/%m/%Y','%Y-%m-%d','%d-%m-%Y'):
            try:return datetime.strptime(x,pat)
            except ValueError:pass
        try:return datetime.fromisoformat(x.replace('Z','+00:00')).replace(tzinfo=None)
        except ValueError:pass
    raise ValueError(f'Data não reconhecida: {x!r}')


def serial(x):
    return x if isinstance(x,(float,int)) else (date(x)-datetime(1899,12,30)).total_seconds()/86400


def colname(j):
    n=j+1;s=''
    while n:n,rem=divmod(n-1,26);s=chr(rem+65)+s
    return s


def excel_rows(filename):
    """Leitor de valores XLSX por XML. Não executa fórmulas Excel."""
    with zipfile.ZipFile(filename) as z:
        strings=[]
        if 'xl/sharedStrings.xml' in z.namelist():
            for si in ET.fromstring(z.read('xl/sharedStrings.xml')).findall(S+'si'):
                strings.append(''.join(t.text or '' for t in si.findall('.//'+S+'t')))
        workbook=ET.fromstring(z.read('xl/workbook.xml'))
        wbpr=workbook.find(S+'workbookPr')
        if wbpr is not None and wbpr.get('date1904') in ('1','true'):
            raise ValueError('Excel com sistema de datas de 1904 não suportado.')
        rels={r.get('Id'):r.get('Target') for r in ET.fromstring(z.read('xl/_rels/workbook.xml.rels'))}
        result={}
        for sh in workbook.findall(S+'sheets/'+S+'sheet'):
            path=rels[sh.get(R+'id')].lstrip('/')
            if not path.startswith('xl/'):path='xl/'+path
            root=ET.fromstring(z.read(path))
            rows=[]
            for rr in root.findall(S+'sheetData/'+S+'row'):
                cells={}
                for c in rr.findall(S+'c'):
                    match=re.match(r'([A-Z]+)',c.get('r',''))
                    if not match:continue
                    v=c.find(S+'v');t=c.get('t','n')
                    if t=='inlineStr':val=''.join(el.text or '' for el in c.findall('.//'+S+'t'))
                    elif v is None or v.text is None:val=None
                    elif t=='s':val=strings[int(v.text)]
                    elif t=='b':val=v.text=='1'
                    elif t in ('str','e','d'):val=v.text
                    else:
                        try:val=float(v.text) if '.' in v.text or 'E' in v.text else int(v.text)
                        except ValueError:val=v.text
                    if val is not None:cells[match.group(1)]=val
                if cells:rows.append((int(rr.get('r','0')),cells))
            result[sh.get('name')]=rows
        return result


def table(rows, required=('code',)):
    for i,(_rn,cells) in enumerate(rows):
        headers={letter:ALIASES[key(val)] for letter,val in cells.items() if key(val) in ALIASES}
        if all(req in headers.values() for req in required):
            records=[]
            for _,values in rows[i+1:]:
                r={field:values.get(letter) for letter,field in headers.items()}
                if r.get('code') and key(r.get('code')) not in ('codigo de confirmacao','confirmation code'):
                    r['code']=str(r['code']).strip().upper()
                    records.append(r)
            return records
    raise ValueError(f'Cabeçalho não encontrado ({", ".join(required)}). Verifique o Excel.')


def cell(rows,r,c):
    return next((v.get(c) for rr,v in rows if rr==r),None)


def metadata(book):
    ins=book.get('Inputs',[])
    if key(cell(ins,5,'A')) in ('anfitriao','host'):
        return dict(host=cell(ins,5,'B'),listing=cell(ins,6,'B'),
                    property=cell(ins,7,'B'),year=cell(ins,8,'B'),
                    vat_rate=cell(ins,5,'E'),commission_rate=cell(ins,6,'E'))
    older=book.get('Airbnb Data',[])
    if key(cell(older,4,'A')) in ('anfitriao','host'):
        return dict(host=cell(older,4,'B'),listing=cell(older,4,'E'),
                    property=cell(older,3,'B'),year=None,
                    vat_rate=cell(older,4,'N'),commission_rate=cell(older,4,'Q'))
    rows=table(older)
    names=Counter(r.get('listing') for r in rows if r.get('listing'))
    return dict(host=None,listing=names.most_common(1)[0][0] if names else None,
                property=None,year=None,vat_rate=None,commission_rate=None)


def prompt_listing(host,available,previous):
    import tkinter as tk
    from tkinter import ttk
    result={'value':None}
    root=tk.Tk();root.title('Confirm listing');root.resizable(False,False)
    root.geometry('680x255')
    root.configure(bg='#F7FAF7')
    frame=ttk.Frame(root,padding=20);frame.pack(fill='both',expand=True)
    ttk.Label(frame,text='Which listing belongs to this workbook?',font=('Segoe UI',13,'bold')).pack(anchor='w')
    ttk.Label(frame,text=f'Host: {host}',wraplength=630).pack(anchor='w',pady=(7,2))
    ttk.Label(frame,text=f'Current listing name: {previous or "(blank)"}',wraplength=630).pack(anchor='w',pady=(0,10))
    chosen=tk.StringVar(value='')
    combo=ttk.Combobox(frame,textvariable=chosen,values=available,state='readonly',width=83)
    combo.pack(fill='x',pady=6)
    ttk.Label(frame,text='Select only the listing belonging to this workbook.').pack(anchor='w')
    buttons=ttk.Frame(frame);buttons.pack(anchor='e',pady=15)
    def accept():
        if chosen.get() in available:result['value']=chosen.get();root.destroy()
    ttk.Button(buttons,text='Cancel',command=root.destroy).pack(side='left',padx=8)
    ttk.Button(buttons,text='Use this listing',command=accept).pack(side='left')
    root.mainloop()
    return result['value']


def select_listing(host,listings,stored,gui,provided=None):
    exact=next((x for x in listings if key(x)==key(provided or stored)),None)
    if provided and not exact:raise ValueError(f'Anúncio indicado não pertence ao anfitrião: {provided}')
    if exact:return exact
    if len(listings)==1:return listings[0]
    if not gui:
        raise ValueError(f'{host} tem vários anúncios: {listings}. Informe --listing "nome exato".')
    selected=prompt_listing(host,listings,stored)
    if not selected:raise ValueError('Operation cancelled: no listing selected.')
    return selected


def reservation_month(start, end):
    """Assign the ENTIRE reservation to the month with most occupied nights.

    The night of check-in counts, the checkout date does not. All nights in
    the interval [check-in, checkout) are considered, including year changes.
    Where two or more months tie, choose the earliest of those months.
    Returns (year, month).
    """
    arrival = date(start).date()
    departure = date(end).date()
    if departure == arrival:
        # Legacy manual adjustment rows (e.g. 'Extra plataforma') sometimes
        # use a zero-night marker. Keep them in their entered calendar month.
        # Fresh Airbnb imports are checked independently by prepare().
        return arrival.year, arrival.month
    if departure < arrival:
        raise ValueError(
            f'Reserva com datas inválidas: entrada {arrival:%d/%m/%Y}, '
            f'saída {departure:%d/%m/%Y}.')
    from datetime import date as calendar_date
    monthly_nights = {}
    current = arrival
    while current < departure:
        if current.month == 12:
            next_month = calendar_date(current.year + 1, 1, 1)
        else:
            next_month = calendar_date(current.year, current.month + 1, 1)
        segment_end = min(next_month, departure)
        period = (current.year, current.month)
        monthly_nights[period] = monthly_nights.get(period, 0) + (segment_end - current).days
        current = segment_end
    # In a tie, sorting by negative night count then calendar month/year
    # makes the first (earliest) tied month win.
    return min(monthly_nights, key=lambda period: (-monthly_nights[period], period))


def month_cutoff(month, year):
    """End of the selected reporting month (reservation allocated by most nights)."""
    if month is None:
        raise ValueError('Choose a reporting cutoff month (or set --through-month).')
    try:
        month, year = int(month), int(year)
        return datetime(year, month, monthrange(year, month)[1])
    except (TypeError, ValueError, OverflowError) as exc:
        raise ValueError('Invalid month/year. Choose a month from 1 to 12 and a valid year.') from exc


def sheet_paths(archive):
    """Locate sheet XML files by name without assuming sheet1/sheet2 ordering."""
    workbook = ET.fromstring(archive.read('xl/workbook.xml'))
    relroot = ET.fromstring(archive.read('xl/_rels/workbook.xml.rels'))
    relationships = {rel.get('Id'): rel.get('Target') for rel in relroot}
    found = {}
    for sh in workbook.findall(S + 'sheets/' + S + 'sheet'):
        target = relationships[sh.get(R + 'id')]
        if target.startswith('/'):
            path = target.lstrip('/')
        else:
            path = posixpath.normpath(posixpath.join('xl', target))
        if path not in archive.namelist():
            raise ValueError(f'Folha {sh.get("name")} não encontrada no ficheiro Excel.')
        found[sh.get('name')] = path
    return found


def find_header(rows, mandatory):
    """Find table header by label, so users may change headings' positions."""
    for row_number, cells in rows:
        mapping = {letter: ALIASES[key(value)] for letter, value in cells.items()
                   if key(value) in ALIASES}
        if all(need in mapping.values() for need in mandatory):
            return row_number, mapping
    raise ValueError('Não encontrei os cabeçalhos necessários: ' + ', '.join(mandatory))


def _element_nodes(node, local):
    return [child for child in node.childNodes if child.nodeType == child.ELEMENT_NODE
            and child.localName == local]


def _first_node(node, local):
    return next(iter(_element_nodes(node, local)), None)


def _new_element(document, context, name):
    prefix = context.prefix
    return document.createElementNS(XLSX_NS, f'{prefix}:{name}' if prefix else name)


def _text_cell(row, letter):
    return next((c for c in _element_nodes(row, 'c')
                 if re.match(r'^([A-Z]+)', c.getAttribute('r'))
                 and re.match(r'^([A-Z]+)', c.getAttribute('r')).group(1) == letter), None)


def _column_number(letter):
    n = 0
    for c in letter:
        n = n * 26 + ord(c) - 64
    return n


def _cell_value(document, row, letter, value, allow_formula=False):
    """Set just a cell value, keeping its original style ID and cell attributes."""
    c = _text_cell(row, letter)
    if c is None:
        c = _new_element(document, row, 'c')
        c.setAttribute('r', letter + row.getAttribute('r'))
        # Keep worksheet cells in ascending column order.
        next_cell = next((node for node in _element_nodes(row, 'c')
                          if _column_number(re.match('[A-Z]+', node.getAttribute('r')).group())
                          > _column_number(letter)), None)
        if next_cell is None:
            row.appendChild(c)
        else:
            row.insertBefore(c, next_cell)
    if not allow_formula and _first_node(c, 'f') is not None:
        return  # Preserve user-created formula; Excel can recalculate it.
    for child in list(c.childNodes):
        if child.nodeType == child.ELEMENT_NODE and child.localName in ('is', 'v', 'f'):
            c.removeChild(child)
    if value is None:
        if c.hasAttribute('t'):
            c.removeAttribute('t')
        return
    if isinstance(value, bool):
        c.setAttribute('t', 'b')
        child = _new_element(document, c, 'v')
        child.appendChild(document.createTextNode('1' if value else '0'))
        c.appendChild(child)
    elif isinstance(value, (float, int, Decimal)):
        if c.hasAttribute('t'):
            c.removeAttribute('t')
        if isinstance(value, float) and not (float('-inf') < value < float('inf')):
            raise ValueError(f'Valor financeiro inválido: {value}')
        child = _new_element(document, c, 'v')
        child.appendChild(document.createTextNode(str(value)))
        c.appendChild(child)
    else:
        c.setAttribute('t', 'inlineStr')
        inline = _new_element(document, c, 'is')
        t = _new_element(document, inline, 't')
        strval = str(value)
        if strval != strval.strip():
            t.setAttribute('xml:space', 'preserve')
        t.appendChild(document.createTextNode(strval))
        inline.appendChild(t)
        c.appendChild(inline)


def _style_signature(row):
    """Cell-style pattern, excluding reservation-specific data and formulas."""
    return tuple((re.match(r'[A-Z]+', c.getAttribute('r')).group(),
                  c.getAttribute('s') if c.hasAttribute('s') else None)
                 for c in _element_nodes(row, 'c'))


def _style_template_for_next_row(rows, last_used, header_row):
    """Continue a two-row banding pattern when the last four rows repeat it."""
    last = rows.get(last_used)
    if last is None or last_used <= header_row:
        raise ValueError('Sem uma última reserva com formatação para copiar.')
    prev = rows.get(last_used - 1)
    older = rows.get(last_used - 2)
    oldest = rows.get(last_used - 3)
    if (prev is not None and older is not None and oldest is not None
            and _style_signature(last) == _style_signature(older)
            and _style_signature(prev) == _style_signature(oldest)
            and _style_signature(last) != _style_signature(prev)):
        return prev  # Alternate coloured row; follows the existing pattern.
    return last


def _copy_row_format(document, target, reference):
    """Copy formatting (styles, number formats, borders, alignment, row height).

    Cell style IDs point to the selected workbook's existing styles.xml, so
    user-made format changes carry forward automatically. Values, notes,
    formulas, hyperlinks and invoicing decisions are never copied.
    """
    row_attributes = ('ht', 'customHeight', 's', 'customFormat', 'spans',
                      'thickTop', 'thickBot')
    for attr in row_attributes:
        if target.hasAttribute(attr):
            target.removeAttribute(attr)
        if reference.hasAttribute(attr):
            target.setAttribute(attr, reference.getAttribute(attr))
    for source_cell in _element_nodes(reference, 'c'):
        letter = re.match(r'[A-Z]+', source_cell.getAttribute('r')).group()
        destination = _text_cell(target, letter)
        if destination is None:
            destination = _new_element(document, target, 'c')
            destination.setAttribute('r', f'{letter}{target.getAttribute("r")}')
            next_cell = next((c for c in _element_nodes(target, 'c')
                              if _column_number(re.match(r'[A-Z]+', c.getAttribute('r')).group())
                              > _column_number(letter)), None)
            if next_cell is None:
                target.appendChild(destination)
            else:
                target.insertBefore(destination, next_cell)
        if source_cell.hasAttribute('s'):
            destination.setAttribute('s', source_cell.getAttribute('s'))
        elif destination.hasAttribute('s'):
            destination.removeAttribute('s')


def _build_empty_row(document, sheet_data, number, styled_template):
    """Insert a data row with the matching formatting and no previous values."""
    tag = _new_element(document, sheet_data, 'row')
    tag.setAttribute('r', str(number))
    _copy_row_format(document, tag, styled_template)
    after = next((row for row in _element_nodes(sheet_data, 'row')
                  if int(row.getAttribute('r')) > number), None)
    if after is None:
        sheet_data.appendChild(tag)
    else:
        sheet_data.insertBefore(tag, after)
    return tag


def _row_is_unused(row):
    """Only use spare formatted rows that are actually empty."""
    for cell in _element_nodes(row, 'c'):
        if _first_node(cell, 'f') is not None:
            return False
        if _first_node(cell, 'v') is not None or _first_node(cell, 'is') is not None:
            return False
    return True


def _extend_auto_filter_and_dimension(document, sheet, first_data_row, last_data_row):
    for node in _element_nodes(sheet, 'autoFilter'):
        r = node.getAttribute('ref')
        match = re.fullmatch(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', r)
        if match and int(match.group(2)) == first_data_row - 1:
            node.setAttribute('ref', f'{match.group(1)}{match.group(2)}:{match.group(3)}{last_data_row}')
    for node in _element_nodes(sheet, 'dimension'):
        r = node.getAttribute('ref')
        match = re.fullmatch(r'([A-Z]+)(\d+):([A-Z]+)(\d+)', r)
        if match and int(match.group(4)) < last_data_row:
            node.setAttribute('ref', f'{match.group(1)}{match.group(2)}:{match.group(3)}{last_data_row}')


def _set_formula_with_cache(document, cell_element, formula, cached_text):
    """A3 updates in Excel when QA cells are edited; cache is for file previews."""
    for child in list(cell_element.childNodes):
        if child.nodeType == child.ELEMENT_NODE and child.localName in ('is', 'v', 'f'):
            cell_element.removeChild(child)
    cell_element.setAttribute('t', 'str')
    f = _new_element(document, cell_element, 'f')
    f.appendChild(document.createTextNode(formula.lstrip('=')))
    cell_element.appendChild(f)
    v = _new_element(document, cell_element, 'v')
    v.appendChild(document.createTextNode(cached_text))
    cell_element.appendChild(v)


def _set_number_formula_with_cache(doc,cell,formula,value):
    for child in list(cell.childNodes):
        if child.nodeType==child.ELEMENT_NODE and child.localName in ('is','v','f'):
            cell.removeChild(child)
    if cell.hasAttribute('t'):cell.removeAttribute('t')
    f=_new_element(doc,cell,'f')
    f.appendChild(doc.createTextNode(formula.lstrip('=')))
    cell.appendChild(f)
    v=_new_element(doc,cell,'v')
    v.appendChild(doc.createTextNode(str(round(float(value),8))))
    cell.appendChild(v)


def _fix_workbook_metadata(original_xml):
    """Preserve existing workbook XML prefixes and repair previously lost ones.

    Applies required auto-recalculation flags without a destructive XML
    namespace rewrite; also makes the updater work on the original v6.5
    file that erroneously removed the x15/xr declarations.
    """
    doc = minidom.parseString(original_xml)
    root = doc.documentElement
    required = set()
    for node in doc.getElementsByTagName('*'):
        for idx in range(node.attributes.length):
            attr = node.attributes.item(idx)
            if attr.localName == 'Ignorable' or attr.localName == 'Requires':
                required.update(attr.value.split())
    for prefix in sorted(required):
        if root.hasAttribute('xmlns:' + prefix):
            continue
        if prefix not in _OOXML_MC_PREFIXES:
            doc.unlink()
            raise ValueError('O Excel tem uma namespace não reconhecida: ' + prefix)
        root.setAttribute('xmlns:' + prefix, _OOXML_MC_PREFIXES[prefix])
    calc = _first_node(root, 'calcPr')
    if calc is None:
        calc = _new_element(doc, root, 'calcPr')
        root.appendChild(calc)
    for attr, value in (('calcMode', 'auto'), ('fullCalcOnLoad', '1'),
                        ('forceFullCalc', '1')):
        calc.setAttribute(attr, value)
    result = doc.toxml(encoding='utf-8')
    doc.unlink()
    return result


def _apply_month_dividers(sheet_xml, styles_xml, sheet_name):
    """Put a medium bottom border after each month's last reservation.

    Runs on the complete table, not only newly appended rows. Existing amounts,
    formulas, validations, statuses, fonts, number formats and fills are untouched.
    Also moves a previously inserted divider if a new reservation extends a month.
    """
    data_doc = minidom.parseString(sheet_xml)
    style_doc = minidom.parseString(styles_xml)
    root = data_doc.documentElement
    sheet_data = _first_node(root, 'sheetData')
    style_root = style_doc.documentElement
    borders = _first_node(style_root, 'borders')
    xfs = _first_node(style_root, 'cellXfs')
    if sheet_data is None or borders is None or xfs is None:
        raise ValueError(f'Formato Excel incompleto na folha {sheet_name}.')
    border_nodes = _element_nodes(borders, 'border')
    xf_nodes = _element_nodes(xfs, 'xf')
    default_year = 2026  # Airbnb Data has no separate year column.
    start_row = 6 if sheet_name == 'Airbnb Data' else 7
    period_column = None if sheet_name == 'Airbnb Data' else 'K'
    last_column = 'X' if sheet_name == 'Airbnb Data' else 'P'

    def text_of(c):
        if c is None: return None
        v = _first_node(c, 'v')
        if v is not None and v.firstChild: return v.firstChild.nodeValue
        i = _first_node(c, 'is')
        if i is not None:
            return ''.join(n.firstChild.nodeValue for n in i.getElementsByTagNameNS(XLSX_NS, 't')
                           if n.firstChild)
        return None

    def integer_of(c):
        val = text_of(c)
        try: return int(float(val))
        except (TypeError, ValueError): return None

    data_rows = []
    for row in _element_nodes(sheet_data, 'row'):
        nr = int(row.getAttribute('r'))
        if nr < start_row or not text_of(_text_cell(row, 'A')): continue
        if sheet_name == 'Airbnb Data':
            reporting_month = integer_of(_text_cell(row,'V'))
            reporting_year = integer_of(_text_cell(row,'W'))
            if reporting_month is not None and 1 <= reporting_month <= 12 and reporting_year:
                period=(reporting_year,reporting_month)
            else:
                start=integer_of(_text_cell(row,'C'))
                end=integer_of(_text_cell(row,'D'))
                try:
                    period=reservation_month(start,end)
                except (TypeError,ValueError) as exc:
                    raise ValueError(f'Invalid reporting period or dates on Airbnb Data row {nr}.') from exc
        else:
            month = integer_of(_text_cell(row, period_column))
            if month is None or not 1 <= month <= 12:
                raise ValueError(f'Invalid reporting month on {sheet_name}, row {nr}.')
            period = (integer_of(_text_cell(row,'L')) or default_year, month)
        data_rows.append((nr, row, period))
    boundaries = {nr for i, (nr, row, period) in enumerate(data_rows)
                  if i == len(data_rows)-1 or period != data_rows[i+1][2]}

    # Reuse a new style per original XF. Other style properties are cloned.
    border_cache = {}
    xf_cache = {}

    def border_signature(b):
        return tuple(n.toxml() for n in _element_nodes(b, 'left') +
                     _element_nodes(b, 'right') + _element_nodes(b, 'top') +
                     _element_nodes(b, 'diagonal') + _element_nodes(b, 'vertical') +
                     _element_nodes(b, 'horizontal'))

    def is_divider(border_id):
        if border_id >= len(border_nodes): return False
        bottom = _first_node(border_nodes[border_id], 'bottom')
        if bottom is None or bottom.getAttribute('style') != 'medium': return False
        color = _first_node(bottom, 'color')
        return color is not None and color.getAttribute('rgb').upper() == MONTH_DIVIDER_COLOR

    def modified_border(old_id, needs_divider):
        k = (old_id, needs_divider)
        if k in border_cache: return border_cache[k]
        if is_divider(old_id) == needs_divider:
            border_cache[k] = old_id
            return old_id
        source = border_nodes[old_id]
        target = source.cloneNode(True)
        old_bottom = _first_node(target, 'bottom')
        if old_bottom is not None: target.removeChild(old_bottom)
        if needs_divider:
            bottom = _new_element(style_doc, target, 'bottom')
            bottom.setAttribute('style', 'medium')
            color = _new_element(style_doc, bottom, 'color')
            color.setAttribute('rgb', MONTH_DIVIDER_COLOR)
            bottom.appendChild(color)
        else:
            # Look for the corresponding original border, retaining a hairline.
            originals = [b for b in border_nodes if border_signature(b) == border_signature(target)
                         and not is_divider(border_nodes.index(b))]
            if originals:
                result = border_nodes.index(originals[0])
                border_cache[k] = result
                return result
            bottom = _new_element(style_doc, target, 'bottom')
        next_node = next((n for n in list(target.childNodes) if n.nodeType == n.ELEMENT_NODE
                          and n.localName in ('diagonal','vertical','horizontal')), None)
        if next_node is not None: target.insertBefore(bottom, next_node)
        else: target.appendChild(bottom)
        xml = target.toxml()
        for j, other in enumerate(border_nodes):
            if other.toxml() == xml:
                border_cache[k] = j
                return j
        borders.appendChild(target)
        border_nodes.append(target)
        borders.setAttribute('count', str(len(border_nodes)))
        result = len(border_nodes)-1
        border_cache[k] = result
        return result

    def modified_xf(old_id, needs_divider):
        k=(old_id, needs_divider)
        if k in xf_cache: return xf_cache[k]
        if old_id >= len(xf_nodes):
            raise ValueError(f'Estilo de célula desconhecido: {old_id}')
        old = xf_nodes[old_id]
        old_border = int(old.getAttribute('borderId') or '0')
        new_border = modified_border(old_border, needs_divider)
        if new_border == old_border:
            xf_cache[k] = old_id
            return old_id
        new = old.cloneNode(True)
        new.setAttribute('borderId',str(new_border))
        new.setAttribute('applyBorder','1')
        fingerprint = new.toxml()
        for j, e in enumerate(xf_nodes):
            if e.toxml() == fingerprint:
                xf_cache[k]=j
                return j
        xfs.appendChild(new)
        xf_nodes.append(new)
        xfs.setAttribute('count',str(len(xf_nodes)))
        idx=len(xf_nodes)-1
        xf_cache[k]=idx
        return idx

    last_index = _column_number(last_column)
    for nr, row, period in data_rows:
        is_end = nr in boundaries
        for j in range(last_index):
            letter=colname(j)
            c=_text_cell(row, letter)
            if c is None:
                # Style missing cells as well so the rule makes a continuous line.
                if not is_end:continue
                c=_new_element(data_doc,row,'c')
                c.setAttribute('r',f'{letter}{nr}')
                next_cell=next((p for p in _element_nodes(row,'c') if
                                _column_number(re.match(r'[A-Z]+',p.getAttribute('r')).group())>j+1),None)
                if next_cell is None:row.appendChild(c)
                else:row.insertBefore(c,next_cell)
            idx=int(c.getAttribute('s') or '0')
            new_idx=modified_xf(idx,is_end)
            if new_idx != idx:c.setAttribute('s',str(new_idx))
    result_sheet=data_doc.toxml(encoding='utf-8')
    result_styles=style_doc.toxml(encoding='utf-8')
    data_doc.unlink();style_doc.unlink()
    return result_sheet, result_styles, len(boundaries), len(data_rows)


def choose_files(opts):
    """One window: workbook, Airbnb export, cutoff month/year and output path."""
    import tkinter as tk
    from tkinter import ttk, filedialog, messagebox

    root = tk.Tk()
    root.title('Airbnb Reservations Updater')
    root.geometry('830x545')
    root.minsize(720, 515)
    frame = ttk.Frame(root, padding=24)
    frame.pack(fill='both', expand=True)
    frame.columnconfigure(0, weight=1)

    current = tk.StringVar(value=opts.current or '')
    source = tk.StringVar(value=opts.source or '')
    destination = tk.StringVar(value=opts.output or '')
    current_month, current_year = datetime.now().month, datetime.now().year
    default_month = opts.through_month if opts.through_month in range(1, 13) else current_month
    month = tk.StringVar(value=MONTHS_EN[default_month-1])
    year = tk.StringVar(value=str(opts.through_year if opts.through_year is not None else current_year))
    result = {'selection': None}
    generated = {'path': ''}

    ttk.Label(frame, text='Airbnb reservations',
              font=('Segoe UI', 17, 'bold')).grid(row=0, column=0, columnspan=3,
                                                  sticky='w', pady=(0, 4))
    ttk.Label(frame, text='Select the two workbooks and reporting month (allocated by the most nights).',
              wraplength=745).grid(row=1, column=0, columnspan=3,
                                    sticky='w', pady=(0, 18))

    def default_destination(path):
        workbook = Path(path)
        return str(workbook.with_name(workbook.stem + '_updated.xlsx'))

    def change_current():
        chosen = filedialog.askopenfilename(parent=root,
            title='Existing property workbook (verified)',
            filetypes=[('Excel files', '*.xlsx')])
        if not chosen:
            return
        current.set(chosen)
        proposed = default_destination(chosen)
        if not destination.get().strip() or destination.get() == generated['path']:
            destination.set(proposed)
        generated['path'] = proposed

    def change_source():
        chosen = filedialog.askopenfilename(parent=root,
            title='All-host Airbnb reservation export',
            filetypes=[('Excel files', '*.xlsx')])
        if chosen:
            source.set(chosen)

    def change_destination():
        selected = destination.get().strip()
        if selected:
            base = Path(selected)
        elif current.get().strip():
            base = Path(default_destination(current.get()))
        else:
            base = Path.cwd() / 'Airbnb_reservations_updated.xlsx'
        chosen = filedialog.asksaveasfilename(parent=root,
            title='Save updated Excel workbook', initialdir=str(base.parent),
            initialfile=base.name, defaultextension='.xlsx',
            filetypes=[('Excel file', '*.xlsx')])
        if chosen:
            destination.set(chosen)

    def file_line(number, title, variable, callback, row):
        ttk.Label(frame, text=f'{number}. {title}', font=('Segoe UI', 10, 'bold')).grid(
            row=row, column=0, columnspan=3, sticky='w', pady=(0, 5))
        ttk.Entry(frame, textvariable=variable).grid(
            row=row+1, column=0, columnspan=2, sticky='ew', padx=(0, 10), pady=(0, 15))
        ttk.Button(frame, text='Browse...', width=15, command=callback).grid(
            row=row+1, column=2, sticky='ew', pady=(0, 15))

    file_line(1, 'Current property workbook (verified)', current, change_current, 2)
    file_line(2, 'Airbnb reservations export (all hosts)', source, change_source, 4)

    ttk.Label(frame, text='3. Include reservations allocated through:',
              font=('Segoe UI', 10, 'bold')).grid(row=6, column=0, columnspan=3,
                                                  sticky='w', pady=(0, 6))
    date_frame = ttk.Frame(frame)
    date_frame.grid(row=7, column=0, columnspan=3, sticky='w', pady=(0, 5))
    ttk.Label(date_frame, text='Month').pack(side='left', padx=(0, 7))
    ttk.Combobox(date_frame, textvariable=month, values=MONTHS_EN,
                 state='readonly', width=18).pack(side='left', padx=(0, 20))
    ttk.Label(date_frame, text='Year').pack(side='left', padx=(0, 7))
    ttk.Entry(date_frame, textvariable=year, width=9).pack(side='left')
    ttk.Label(frame, text='Counts nights in each calendar month. Ties go to the earlier month. Defaults to the current month.',
              foreground='#666666', wraplength=745).grid(row=8, column=0, columnspan=3,
                                                          sticky='w', pady=(0, 17))

    file_line(4, 'Output file (full path and filename)',
              destination, change_destination, 9)
    ttk.Label(frame, text='Your source files remain unchanged. Verified reservations are preserved.',
              foreground='#666666', wraplength=745).grid(
                  row=11, column=0, columnspan=3, sticky='w', pady=(0, 7))

    if current.get().strip() and not destination.get().strip():
        destination.set(default_destination(current.get()))
        generated['path'] = destination.get()

    def start():
        p1 = Path(current.get().strip()).expanduser()
        p2 = Path(source.get().strip()).expanduser()
        output_text = destination.get().strip()
        if not p1.is_file() or not p2.is_file():
            messagebox.showwarning('Missing files',
                'Select two existing Excel workbooks.', parent=root)
            return
        if not output_text:
            messagebox.showwarning('Missing destination',
                'Choose where to save the new workbook.', parent=root)
            return
        output = Path(output_text).expanduser()
        if output.suffix.lower() != '.xlsx':
            messagebox.showwarning('Invalid filename',
                'The output filename must end in .xlsx.', parent=root)
            return
        if not output.parent.is_dir():
            messagebox.showwarning('Folder not found',
                'The output folder does not exist.', parent=root)
            return
        if output.resolve() in (p1.resolve(), p2.resolve()) or p1.resolve() == p2.resolve():
            messagebox.showwarning('Conflicting files',
                'The source files and output file must be different.', parent=root)
            return
        try:
            selected_month = MONTHS_EN.index(month.get()) + 1
            selected_year = int(year.get())
            month_cutoff(selected_month, selected_year)
        except (ValueError, IndexError):
            messagebox.showwarning('Invalid date',
                'Select a month and enter a valid year.', parent=root)
            return
        if output.exists() and not messagebox.askyesno(
                'Overwrite existing file?',
                f'The file {output.name} already exists. Overwrite it?', parent=root):
            return
        result['selection'] = dict(current=str(p1), source=str(p2),
                                   output=str(output), month=selected_month,
                                   year=selected_year)
        root.destroy()

    buttons = ttk.Frame(frame)
    buttons.grid(row=12, column=0, columnspan=3, sticky='e', pady=(12, 0))
    ttk.Button(buttons, text='Cancel', command=root.destroy).pack(side='left', padx=10)
    ttk.Button(buttons, text='Update reservations', command=start).pack(side='left')
    root.mainloop()
    return result['selection']


def message(title,content,error=False):
    try:
        import tkinter as tk
        from tkinter import messagebox
        root=tk.Tk();root.withdraw()
        (messagebox.showerror if error else messagebox.showinfo)(title,content,parent=root)
        root.destroy()
    except Exception:print(title,content)


def prepare(current,source,opts,gui):
    if 'Airbnb Data' not in current or 'Inputs' not in current:
        raise ValueError('Select the supplied merged workbook with Inputs and Airbnb Data.')
    past=table(current['Airbnb Data'])
    if len({r['code'] for r in past})!=len(past):
        raise ValueError('Duplicate reservation codes in Airbnb Data.')
    header_row,mapping=find_header(current['Airbnb Data'],('code',))
    required={'code','qa','billed','month','year','earnings','invoice_expected','vat','tax_expected','commission'}
    if header_row!=5 or not required.issubset(set(mapping.values())):
        raise ValueError('Use the current merged workbook (headings in row 5).')
    column_by_field={value:letter for letter,value in mapping.items()}
    if any(column_by_field.get(k)!=v for k,v in {'qa':'U','month':'V','year':'W','billed':'X'}.items()):
        raise ValueError('Unexpected layout: expected U=Verification, V=Month, W=Year, X=Invoiced?.')
    export_name='Sheet1' if 'Sheet1' in source else next(iter(source))
    incoming=table(source[export_name],('code','host','listing'))
    info=metadata(current)
    host=getattr(opts, 'registry_host', None) or info.get('host') or opts.host
    if not host:raise ValueError('Set Host in Inputs!B5.')
    if opts.host and not getattr(opts,'registry_host',None) and key(opts.host)!=key(host):raise ValueError('Host does not match Inputs.')
    related=[r for r in incoming if key(r.get('host'))==key(host)]
    if not related:raise ValueError(f'No reservations found for host {host}.')
    groups={}
    for rec in related:groups.setdefault(rec.get('listing'),[]).append(rec)
    listing=getattr(opts,'resolved_listing',None) or select_listing(host,list(groups),info.get('listing'),gui,opts.listing)
    if listing not in groups: raise ValueError(f'Chosen listing {listing!r} is not present under host {host!r}.')
    chosen=groups[listing]
    if len({r['code'] for r in chosen})!=len(chosen):
        raise ValueError('Duplicate confirmation codes in the export.')
    cutoff=month_cutoff(opts.through_month,opts.through_year or datetime.now().year)
    period=(cutoff.year,cutoff.month)
    vat_value=opts.vat_rate if opts.vat_rate is not None else info.get('vat_rate')
    commission_value=opts.commission_rate if opts.commission_rate is not None else info.get('commission_rate')
    if vat_value is None or commission_value is None:
        raise ValueError('Specify VAT and commission rates in Inputs or on the command line.')
    vat_rate=float(vat_value)
    commission_rate=float(commission_value)
    if not (0<=vat_rate<=1 and 0<=commission_rate<=1):raise ValueError('Rates must be 0–100%.')
    records={r['code']:r.copy() for r in past}
    valid_listings={key(r.get('listing')) for r in past if r.get('listing') and
                    key(r.get('platform')) not in ('booking.com','booking') and
                    str(r.get('code','')).startswith('HM')}
    # Historical names can differ because a property listing was renamed. The
    # bulk wrapper has already verified this property's unique identity using
    # its Airbnb confirmation codes. Never block solely on historical names.
    listing_renamed = any(x != key(listing) for x in valid_listings)
    # A manually verified workbook is authoritative. Never overwrite existing amounts.
    untracked=[]
    for rec in records.values():
        # Booking.com reservations in a historically verified workbook are out of scope.
        # Keep their invoice decisions and financial figures exactly as they are.
        if key(rec.get('platform')) in ('booking.com','booking') or not str(rec['code']).startswith('HM'):
            continue
        if rec.get('billed') in (None,'') and reservation_month(rec['start'],rec['end'])<=period:
            rec['billed']='No'
            rec['_activate_billing']=True
            untracked.append(rec['code'])
        if rec.get('month') is None or rec.get('year') is None:
            y,m=reservation_month(rec['start'],rec['end'])
            rec.setdefault('month',m);rec.setdefault('year',y)
    new_codes=[];deferred=0;tmt_warnings=[]
    for row in chosen:
        if reservation_month(row['start'],row['end'])>period:
            deferred+=1;continue
        code=row['code']
        if code in records:
            # Already recorded: do not overwrite manually reviewed financial figures,
            # whether the historical reservation came from Airbnb or elsewhere.
            continue
        needed=('start','end','nights','earnings','stay','cleaning','host_fee','property_taxes')
        missing=[f for f in needed if row.get(f) in (None,'')]
        if missing:
            extra = (' The Property Taxes / impostos_propriedade source field is required to '
                     'calculate tourist tax; enter 0 explicitly only if no tourist tax applies. '
                     'Separate VAT/TMT input columns are not needed.') if 'property_taxes' in missing else ''
            raise ValueError(f'{code} is missing data: {missing}.{extra}')
        if date(row['end']) <= date(row['start']) or float(row['nights']) <= 0:
            raise ValueError(f'New reservation {code} has invalid or zero nights.')
        base=money(Decimal(str(row['stay']))+Decimal(str(row['cleaning'])))
        vat=money(Decimal(str(base))*Decimal(str(vat_rate)))
        tax=(0.0 if Decimal(str(row['property_taxes']))==0 else money(Decimal(str(row['property_taxes']))-Decimal(str(vat))))
        if tax<0:raise ValueError(f'Negative tourist tax calculated for {code}.')
        earnings=money(row['earnings'])
        host_fee=money(row['host_fee'])
        invoice=money(Decimal(str(earnings))+Decimal(str(host_fee)))
        comm_base=money(Decimal(str(earnings))-Decimal(str(vat))-Decimal(str(tax)))
        commission=money(Decimal(str(comm_base))*Decimal(str(commission_rate)))
        y,m=reservation_month(row['start'],row['end'])
        prop=str(info.get('property') or '').strip()
        start=date(row['start']).strftime('%d/%m/%Y');end=date(row['end']).strftime('%d/%m/%Y')
        is_airbnb = bool(re.fullmatch(r'HM[A-Z0-9]{8,}', code))
        reservation_label = 'Airbnb reservation' if is_airbnb else 'reservation'
        description=(f'Tourist accommodation service at {prop}, for {reservation_label} {code}. '
                     f'Stay from {start} to {end}.')
        rec={f:row.get(f) for f in ('code','guest','start','end','nights','booked',
                              'earnings','stay','cleaning','host_fee','property_taxes')}
        rec.update(listing=listing,vat_base=base,vat=vat,tax_expected=tax,
                   invoice_expected=invoice,commissionable=comm_base,commission=commission,
                   link='Open on Airbnb' if is_airbnb else (row.get('link') or ''),
                   description=description,qa='To review',
                   billed='No',month=m,year=y,_new=True)
        records[code]=rec;new_codes.append(code)
        if Decimal(str(tax))!=Decimal(str(tax)).to_integral_value():tmt_warnings.append(code)
    # Keep reporting months contiguous, then order by check-in within each month.
    # The official reporting month can be manually adjusted in older records.
    def reporting_sort(rec):
        reported=(rec.get('year'), rec.get('month'))
        if (reported[0] is None or reported[1] is None or
                not 1 <= int(reported[1]) <= 12):
            reported=reservation_month(rec['start'],rec['end'])
        return (int(reported[0]),int(reported[1]),serial(rec['start']),rec['code'])
    return dict(records=sorted(records.values(),key=reporting_sort),
                host=host,listing=listing,listing_renamed=listing_renamed,cutoff=cutoff,summary_year=int(info.get('year') or cutoff.year),added=new_codes,
                activated=untracked,deferred=deferred,tmt_warnings=tmt_warnings)


def _formula_references(expression, action):
    """Transform A1 references only in formula syntax, not quoted text.

    Preserve string literals and quoted worksheet names verbatim. Excel function
    names that resemble addresses (e.g. LOG10) are not cell references.
    """
    ref = re.compile(r'(?<![A-Za-z0-9_.])([\$]?)([A-Z]{1,3})([\$]?)([1-9][0-9]*)(?![A-Za-z0-9_])', re.I)
    # Excel escapes quotation marks by doubling them.
    quotes = re.compile(r'(\"(?:[^\"]|\"\")*\"|\'(?:[^\']|\'\')*\')')
    segments = quotes.split(expression)
    def change(segment):
        def replace(match):
            if segment[match.end():].lstrip().startswith('(') or segment[match.end():].startswith('!'):
                return match.group()
            return action(match)
        return ref.sub(replace, segment)
    return ''.join(part if i % 2 else change(part) for i,part in enumerate(segments))


def _column_letters(number):
    result=''
    while number:
        number, remainder = divmod(number-1, 26)
        result=chr(65+remainder)+result
    return result


def _shift_shared_formula(expression, source_address, target_address):
    """Expand a shared formula exactly as Excel's relative copy would."""
    src=re.fullmatch(r'([A-Z]+)([1-9][0-9]*)',source_address,re.I)
    dst=re.fullmatch(r'([A-Z]+)([1-9][0-9]*)',target_address,re.I)
    if src is None or dst is None:
        raise ValueError(f'Invalid shared formula address: {source_address} / {target_address}')
    dcol=_column_number(dst.group(1).upper())-_column_number(src.group(1).upper())
    drow=int(dst.group(2))-int(src.group(2))
    def shifted(m):
        acol,col,arow,row=m.groups()
        next_col=_column_number(col.upper())+(0 if acol else dcol)
        next_row=int(row)+(0 if arow else drow)
        if not 1<=next_col<=16384 or not 1<=next_row<=1048576:
            raise ValueError(f'Shared formula reference moved outside Excel limits: {m.group()}')
        return f'{acol}{_column_letters(next_col)}{arow}{next_row}'
    return _formula_references(expression,shifted)


def _expand_shared_formulas(sheet_data):
    """Materialize shared masters and followers as independent live formulas.

    Transform the entire sheet, not just the moved reservations, to prevent
    dangling shared groups after row reordering. Preserve each cell's own
    calculated cache (<v>) and styling.
    """
    shared=[];masters={}
    for row in _element_nodes(sheet_data,'row'):
        for cell in _element_nodes(row,'c'):
            formula=_first_node(cell,'f')
            if formula is None or formula.getAttribute('t')!='shared':
                continue
            si=formula.getAttribute('si')
            if not si:
                raise ValueError(f'Shared formula at {cell.getAttribute("r")} has no group ID.')
            expr=''.join(n.data for n in formula.childNodes if n.nodeType in (n.TEXT_NODE,n.CDATA_SECTION_NODE))
            if expr:
                if si in masters and masters[si]!=(cell.getAttribute('r'),expr):
                    raise ValueError(f'Multiple masters found for shared formula group {si}.')
                masters[si]=(cell.getAttribute('r'),expr)
            shared.append((cell,formula,si))
    for cell,formula,si in shared:
        if si not in masters:
            raise ValueError(f'Shared formula at {cell.getAttribute("r")} is missing its master formula (group {si}).')
        origin,expression=masters[si]
        formula_text=_shift_shared_formula(expression,origin,cell.getAttribute('r'))
        for attr in ('t','si','ref'):
            if formula.hasAttribute(attr):formula.removeAttribute(attr)
        for child in list(formula.childNodes):formula.removeChild(child)
        formula.appendChild(formula.ownerDocument.createTextNode(formula_text))
    return len(shared)


def _array_spans_multiple_rows(formula):
    """Return True for arrays/data tables that cannot move as one sorted row."""
    ref=formula.getAttribute('ref')
    if not ref:
        # A single-cell legacy array sometimes omits ref.
        return False
    parts=ref.replace('$','').split(':')
    matches=[re.fullmatch(r'[A-Z]+([1-9][0-9]*)',item,re.I) for item in parts]
    # An unexpected range format must not be altered accidentally.
    return not all(matches) or len({int(m.group(1)) for m in matches})>1


def _reorder_reservation_rows(document, sheet_data, code_rows, ordered_codes):
    """Sort complete reservation rows without discarding editable formulas.

    Shared formulas are expanded to normal formulas with equivalent references.
    Single-row array formulas keep their array metadata with a relocated ref.
    If a multi-row spill/data-table intersects rows that must move, leave the
    order unchanged to protect the workbook. An explicit warning is displayed.
    """
    positions=sorted(int(node.getAttribute('r')) for node in code_rows.values())
    if len(positions)!=len(ordered_codes) or set(code_rows)!=set(ordered_codes):
        raise ValueError('Reservation sort mismatch: cannot map every reservation to exactly one row.')
    existing_nodes={int(node.getAttribute('r')):node for node in _element_nodes(sheet_data,'row')}
    if len(set(positions))!=len(positions):
        raise ValueError('Reservation sort found two confirmation codes in the same Excel row.')
    movements=[(int(code_rows[code].getAttribute('r')),new) for new,code in zip(positions,ordered_codes)]
    if all(old==new for old,new in movements):
        return True  # No row moves means no need to expand or modify formulas.
    # Multi-row arrays can spill into other reservation rows. Do not destroy them.
    for row in _element_nodes(sheet_data,'row'):
        for cell in _element_nodes(row,'c'):
            formula=_first_node(cell,'f')
            if formula is not None and formula.getAttribute('t') in ('array','dataTable') and _array_spans_multiple_rows(formula):
                print('WARNING: Reservation sorting skipped to preserve a multi-row Excel array/data-table '
                      f'formula at {cell.getAttribute("r")}. New reservations are still appended; '
                      'existing validation formulas stay editable.')
                return False
    # All shared formulas, including followers without formula text, must be
    # materialized before their master is relocated.
    _expand_shared_formulas(sheet_data)
    replacements=[]
    for new_row,code in zip(positions,ordered_codes):
        original=code_rows[code]
        old_row=int(original.getAttribute('r'))
        clone=original.cloneNode(deep=True)
        clone.setAttribute('r',str(new_row))
        for c in _element_nodes(clone,'c'):
            old_address=c.getAttribute('r')
            col=re.match(r'[A-Z]+',old_address)
            if col is None:
                raise ValueError(f'Unexpected cell address {old_address!r} in {code}.')
            c.setAttribute('r',f'{col.group()}{new_row}')
            f=_first_node(c,'f')
            if f is None:continue
            kind=f.getAttribute('t')
            if kind in ('array','dataTable'):
                if _array_spans_multiple_rows(f):
                    raise ValueError(f'Reservation {code} has a multi-row array which cannot be moved safely.')
                old_ref=f.getAttribute('ref')
                if old_ref:
                    # Same-row arrays may cover several columns; move both ends.
                    f.setAttribute('ref',re.sub(r'(?<=\D)'+str(old_row)+r'(?=\D|$)',str(new_row),old_ref))
            if f.firstChild:
                expression=''.join(n.data for n in f.childNodes if n.nodeType in (n.TEXT_NODE,n.CDATA_SECTION_NODE))
                def same_row(m):
                    acol,col,arow,row=m.groups()
                    # Preserve absolute references and external sheet addresses.
                    if m.string[:m.start()].rstrip().endswith('!'):
                        return m.group()  # Explicit cross-sheet target is unchanged.
                    return f'{acol}{col}{arow}{new_row if not arow and int(row)==old_row else row}'
                f.firstChild.nodeValue=_formula_references(expression,same_row)
        replacements.append((existing_nodes[new_row],clone))
    for old_node,new_node in replacements:
        sheet_data.replaceChild(new_node,old_node)
    return True

def _patch_merged_sheet(sheet_xml, original_rows, model):
    doc=minidom.parseString(sheet_xml)
    root=doc.documentElement
    data=_first_node(root,'sheetData')
    rows={int(r.getAttribute('r')):r for r in _element_nodes(data,'row')}
    header,columns=find_header(original_rows,('code',))
    reverse={field:letter for letter,field in columns.items()}
    # Old converted workbooks sometimes have a copied Portuguese header line
    # below their last real reservation. Remove this artefact in OUTPUT ONLY;
    # leave the supplied input workbook byte-for-byte unchanged.
    for rn,cells in original_rows:
        if rn>header and key(cells.get(reverse['code'])) in ('codigo de confirmacao','confirmation code'):
            row=rows.pop(rn,None)
            if row is not None:data.removeChild(row)
    if header!=5 or reverse.get('billed')!='X' or reverse.get('qa')!='U' or reverse.get('month')!='V' or reverse.get('year')!='W':
        raise ValueError('Unexpected merged sheet layout (U=Verification, V=Month, W=Year, X=Invoiced?).')
    existing={str(cells.get(reverse['code'])).strip().upper():rn for rn,cells in original_rows
              if rn>header and cells.get(reverse['code']) and
              key(cells.get(reverse['code'])) not in ('codigo de confirmacao','confirmation code')}
    for rec in model['records']:
        if rec['code'] not in existing:continue
        rn=existing[rec['code']]
        if rec.get('_activate_billing'):
            _cell_value(doc,rows[rn],reverse['billed'],'No')
        if (model.get('listing_renamed') and 'listing' in reverse and
                key(rec.get('platform')) not in ('booking.com','booking') and
                str(rec['code']).startswith('HM')):
            _cell_value(doc,rows[rn],reverse['listing'],model['listing'])
    needed=[r for r in model['records'] if r['code'] not in existing]
    last=max(existing.values()) if existing else header
    code_rows={code:rows[rn] for code,rn in existing.items()}
    for rec in needed:
        if last<=header:raise ValueError('Workbook needs a preformatted example reservation row.')
        reference=_style_template_for_next_row(rows,last,header)
        spare=sorted(rn for rn,row in rows.items() if rn>last and _row_is_unused(row))
        if spare:
            rn=spare[0];target=rows[rn];_copy_row_format(doc,target,reference)
        else:
            rn=max(max(rows,default=last),last)+1
            target=_build_empty_row(doc,data,rn,reference);rows[rn]=target
        for letter,field in columns.items():
            value=rec.get(field)
            if field in ('start','end','booked') and value is not None:value=serial(value)
            if value is not None:_cell_value(doc,target,letter,value)
        # Live Excel formulas; historic formulas and checked values stay untouched.
        taxc=_text_cell(target,reverse['tax_expected'])
        if taxc is None:_cell_value(doc,target,reverse['tax_expected'],0);taxc=_text_cell(target,reverse['tax_expected'])
        _set_number_formula_with_cache(doc,taxc,f"IF({reverse['property_taxes']}{rn}=0,0,ROUND({reverse['property_taxes']}{rn}-{reverse['vat']}{rn},2))",rec['tax_expected'])
        link=_text_cell(target,reverse['link'])
        if link is None:_cell_value(doc,target,reverse['link'],'');link=_text_cell(target,reverse['link'])
        if re.fullmatch(r'HM[A-Z0-9]{8,}', rec['code']):
            expr=f'IFERROR(HYPERLINK("https://www.airbnb.com/hosting/stay/"&A{rn},"Open on Airbnb"),"Open on Airbnb")'
            _set_formula_with_cache(doc,link,expr,'Open on Airbnb')
        else:
            # No fictional Airbnb link for Booking.com/direct reservations.
            # If an actual source URL was provided, store it as supplied.
            _cell_value(doc,target,reverse['link'],rec.get('link') or '')
        code_rows[rec['code']]=target
        last=rn
    # Reorder ALL reservations (Airbnb + historical Booking) as full Excel rows.
    # Shared formulas are expanded; multi-row array spills are protected.
    # The check-in sort is secondary to the verified reporting month.
    _reorder_reservation_rows(doc,data,code_rows,[rec['code'] for rec in model['records']])
    _extend_auto_filter_and_dimension(doc,root,header+1,last)
    def formula_text(cell,expr,cached):
        if cell is None:raise ValueError('Missing summary cell in the workbook.')
        _set_formula_with_cache(doc,cell,expr,cached)
    all_records=model['records']
    tracked=[r for r in all_records if str(r.get('billed') or '').strip() in ('Yes','No')]
    n_review=sum(r.get('qa')=='To review' for r in all_records)
    n_yes=sum(r.get('billed')=='Yes' for r in tracked)
    n_no=sum(r.get('billed')=='No' for r in tracked)
    total_count=len(all_records)
    banner=(f'{total_count} reservations     ·     {n_review} to review'
            + ('     ·     All reviewed' if n_review==0 else '')
            + f'     ·     {n_yes} invoiced     ·     {n_no} not invoiced')
    first=header+1
    last=9998
    f1=(f'COUNTA($A${first}:$A${last})&" reservations     ·     "&'
        f'COUNTIF($U${first}:$U${last},"To review")&" to review"&'
        f'IF(COUNTIF($U${first}:$U${last},"To review")=0,"     ·     All reviewed","")&'
        f'"     ·     "&COUNTIF($X${first}:$X${last},"Yes")&" invoiced     ·     "&'
        f'COUNTIF($X${first}:$X${last},"No")&" not invoiced"')
    formula_text(_text_cell(rows[3],'A'),f1,banner)
    # The user's edited template has group headers in row 4 and column labels
    # in row 5. NEVER overwrite those rows with old v8.2 counter/KPI formulas.
    result=doc.toxml(encoding='utf-8');doc.unlink()
    return result,len(needed)


def _refresh_summary(sheet_xml,model):
    doc=minidom.parseString(sheet_xml)
    data=_first_node(doc.documentElement,'sheetData')
    rows={int(r.getAttribute('r')):r for r in _element_nodes(data,'row')}
    tracked=[r for r in model['records'] if r.get('billed') in ('Yes','No')]
    fields={'E':('invoice_expected','P'),'F':('earnings','H'),
            'G':('vat','N'),'I':('tax_expected','O'),'J':('commission','R')}
    annual={k:Decimal('0') for k in fields}
    first=6
    last=9998
    for n in range(7,19):
        month=n-6
        year=model['summary_year']
        records=[r for r in tracked if int(r.get('month') or 0)==month
                 and int(r.get('year') or 0)==year]
        for letter,(field,src) in fields.items():
            val=sum(Decimal(str(r.get(field) or 0)) for r in records)
            annual[letter]+=val
            expr=(f"SUMIFS('Airbnb Data'!${src}${first}:${src}${last},"
                  f"'Airbnb Data'!$V${first}:$V${last},$D{n},"
                  f"'Airbnb Data'!$W${first}:$W${last},$D$5,"
                  f"'Airbnb Data'!$X${first}:$X${last},\"<>\")")
            _set_number_formula_with_cache(doc,_text_cell(rows[n],letter),expr,float(val))
        amt=sum(Decimal(str(r.get('invoice_expected') or 0))-
                Decimal(str(r.get('vat') or 0)) for r in records)
        _set_number_formula_with_cache(doc,_text_cell(rows[n],'H'),f'E{n}-G{n}',float(amt))
    for letter in list(fields)+['H']:
        val=(annual['E']-annual['G']) if letter=='H' else annual[letter]
        _set_number_formula_with_cache(doc,_text_cell(rows[19],letter),
                                       f'SUM({letter}7:{letter}18)',float(val))
    result=doc.toxml(encoding='utf-8')
    doc.unlink()
    return result


def write_xlsx(model,current_file,target):
    a=Path(current_file);dest=Path(target)
    if a.resolve()==dest.resolve():raise ValueError('Cannot overwrite the original verified workbook.')
    if not dest.parent.is_dir():raise ValueError('Output folder does not exist.')
    original=excel_rows(a)
    if 'Total Reservations 2026' in original:
        raise ValueError('This is the old multi-sheet workbook. Select the supplied merged workbook.')
    updated={}
    with zipfile.ZipFile(a) as zin:
        paths=sheet_paths(zin)
        for name in ('Inputs','Airbnb Data','Summary'):
            if name not in paths:raise ValueError('The merged workbook requires Inputs, Airbnb Data and Summary.')
        merged,n_added=_patch_merged_sheet(zin.read(paths['Airbnb Data']),original['Airbnb Data'],model)
        styles=zin.read('xl/styles.xml')
        merged,styles,_,_=_apply_month_dividers(merged,styles,'Airbnb Data')
        updated[paths['Airbnb Data']]=merged
        updated['xl/styles.xml']=styles
        updated[paths['Summary']]=_refresh_summary(zin.read(paths['Summary']),model)
        in_doc=minidom.parseString(zin.read(paths['Inputs']))
        data=_first_node(in_doc.documentElement,'sheetData')
        rows={int(r.getAttribute('r')):r for r in _element_nodes(data,'row')}
        _cell_value(in_doc,rows[9],'B',datetime.now().strftime('%d/%m/%Y'))
        if model.get('listing_renamed') and 6 in rows:
            _cell_value(in_doc,rows[6],'B',model['listing'])
        updated[paths['Inputs']]=in_doc.toxml(encoding='utf-8');in_doc.unlink()
        updated['xl/workbook.xml']=_fix_workbook_metadata(zin.read('xl/workbook.xml'))
        with tempfile.NamedTemporaryFile(dir=dest.parent,suffix='.xlsx',delete=False) as t:
            tmp=Path(t.name)
        try:
            with zipfile.ZipFile(tmp,'w') as zout:
                for member in zin.infolist():
                    zout.writestr(member,updated.get(member.filename,zin.read(member.filename)))
            with zipfile.ZipFile(tmp) as check:
                if check.testzip() is not None:raise ValueError('Output file is not a valid Excel ZIP package.')
            tmp.replace(dest)
        finally:
            if tmp.exists():tmp.unlink()
    return dest


def main(argv=None):
    p=argparse.ArgumentParser(description=__doc__)
    for name in ('current','source','output','host','listing'):p.add_argument('--'+name)
    p.add_argument('--through-month',type=int)
    p.add_argument('--through-year',type=int)
    p.add_argument('--vat-rate',type=float)
    p.add_argument('--commission-rate',type=float)
    p.add_argument('--no-gui',action='store_true')
    args=p.parse_args(argv)
    gui=not args.no_gui
    if gui:
        chosen=choose_files(args)
        if not chosen:return None
        args.through_month,args.through_year=chosen['month'],chosen['year']
        current,source,out=chosen['current'],chosen['source'],chosen['output']
    else:
        if not args.current or not args.source:raise ValueError('Use --current and --source with --no-gui.')
        if args.through_month is None:args.through_month=datetime.now().month
        if args.through_year is None:args.through_year=datetime.now().year
        current,source=args.current,args.source
        out=args.output or str(Path(current).with_name(Path(current).stem+'_updated.xlsx'))
    if Path(out).resolve() in (Path(current).resolve(),Path(source).resolve()):
        raise ValueError('The output must be different from the source files.')
    model=prepare(excel_rows(current),excel_rows(source),args,gui)
    result=write_xlsx(model,current,out)
    count=sum(r.get('billed') in ('Yes','No') for r in model['records'])
    text=f"Saved: {result}" + chr(10) + chr(10) + f"Reservations: {len(model['records'])}" + chr(10)
    text+=f"Tracked for invoicing: {count}" + chr(10)
    text+=f"New Airbnb reservations: {len(model['added'])}" + chr(10)
    text+=f"Existing reservations newly included for invoicing: {len(model['activated'])}" + chr(10)
    text+=f"Deferred: {model['deferred']}"
    if model['tmt_warnings']:text+=chr(10)+'Fractional TMT to review: '+', '.join(model['tmt_warnings'])
    print(text)
    if gui:message('Update completed',text)
    return str(result)

if __name__=='__main__':
    try:main()
    except Exception as exc:
        print('ERROR:',str(exc),file=sys.stderr)
        if '--no-gui' not in sys.argv:message('Unable to update',str(exc),error=True)
        sys.exit(1)
